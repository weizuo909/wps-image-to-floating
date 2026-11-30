# -*- coding: utf-8 -*-
"""
WPS / Excel 嵌入单元格图片（DISPIMG）→ 浮动图片 转换引擎。

目标：只改「嵌入 → 浮动」，位置与显示大小尽量与嵌入时一致，绝不按原图像素放大。

策略：
  1. 从 cellimages.xml 解析 ID → 图片二进制
  2. 扫描并清除 DISPIMG 公式
  3. 清理 cellimages 部件
  4. 用 openpyxl 在原单元格插入浮动图：
     - 显示尺寸 = 原图像素装入单元格（contain）
     - 不超过单元格，也不超过原图像素（禁止放大）
"""

from __future__ import annotations

import io
import os
import re
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

from lxml import etree

# ---------------------------------------------------------------------------
# 命名空间
# ---------------------------------------------------------------------------

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "etc": "http://www.wps.cn/officeDocument/2017/etcustomdata",
}

REL_NS = NS["pr"]
MAIN_NS = NS["m"]
R_NS = NS["r"]
CT_NS = NS["ct"]

NSMAP_REL = {None: REL_NS}

WORKSHEET_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
)

DISPIMG_RE = re.compile(
    r"""
    ^\s*=?\s*@?
    (?:_xlfn\.)?
    DISPIMG
    \s*\(\s*
    ["']([^"']+)["']
    """,
    re.IGNORECASE | re.VERBOSE,
)

SUPPORTED_SUFFIX = {".xlsx", ".xlsm"}
OUTPUT_TAG = "_浮动图"

EMU_PER_PX = 9525  # 96 DPI
DEFAULT_COL_WIDTH_CHARS = 8.43
DEFAULT_ROW_HEIGHT_PT = 15.0


# ---------------------------------------------------------------------------
# 工具
# ---------------------------------------------------------------------------

def _qn(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


def _local(tag: str | bytes) -> str:
    if isinstance(tag, bytes):
        tag = tag.decode("utf-8", errors="ignore")
    if tag.startswith("{"):
        return tag.rsplit("}", 1)[-1]
    return tag


def _parse_xml(data: bytes) -> etree._Element:
    return etree.fromstring(data)


def _to_xml(root: etree._Element) -> bytes:
    return etree.tostring(
        root,
        xml_declaration=True,
        encoding="UTF-8",
        standalone=True,
    )


def _col_to_index(col: str) -> int:
    n = 0
    for ch in col.upper():
        if not ("A" <= ch <= "Z"):
            break
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _index_to_col(idx: int) -> str:
    """0-based -> A1 letters."""
    n = idx + 1
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _split_cell_ref(ref: str) -> tuple[str, int]:
    m = re.match(r"^([A-Za-z]+)(\d+)$", ref.strip())
    if not m:
        raise ValueError(f"非法单元格引用: {ref}")
    return m.group(1).upper(), int(m.group(2))


def _norm_zip_name(name: str) -> str:
    return name.replace("\\", "/").lstrip("/")


def _resolve_rel_target(base_part: str, target: str) -> str:
    target = target.replace("\\", "/")
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = "/".join(_norm_zip_name(base_part).split("/")[:-1])
    parts: list[str] = []
    for p in (base_dir + "/" + target).split("/"):
        if p in ("", "."):
            continue
        if p == "..":
            if parts:
                parts.pop()
            continue
        parts.append(p)
    return "/".join(parts)


def _chars_to_pixels(width_chars: float) -> int:
    """Excel 列宽（字符）→ 像素（96DPI 常用近似）。"""
    if width_chars <= 0:
        width_chars = DEFAULT_COL_WIDTH_CHARS
    return max(1, int(width_chars * 7 + 5))


def _points_to_pixels(height_pt: float) -> int:
    """行高（磅）→ 像素。"""
    if height_pt <= 0:
        height_pt = DEFAULT_ROW_HEIGHT_PT
    return max(1, int(round(height_pt * 96.0 / 72.0)))


def _image_pixel_size(data: bytes) -> tuple[int, int]:
    try:
        from PIL import Image

        with Image.open(io.BytesIO(data)) as im:
            w, h = im.size
            if w > 0 and h > 0:
                return int(w), int(h)
    except Exception:
        pass
    return 64, 64


def _fit_display_size(
    nat_w: int,
    nat_h: int,
    cell_w: int,
    cell_h: int,
    prefer_w: int = 0,
    prefer_h: int = 0,
) -> tuple[int, int]:
    """
    计算浮动图显示像素尺寸：
    - 必须装进单元格
    - 不得超过原图像素（禁止放大）
    - 若 cellimages 给出合理显示尺寸，优先采用（且同样受上面两条约束）
    """
    nat_w = max(1, nat_w)
    nat_h = max(1, nat_h)
    cell_w = max(1, cell_w)
    cell_h = max(1, cell_h)

    # 默认：原图按比例装入单元格，且不放大
    scale = min(cell_w / nat_w, cell_h / nat_h, 1.0)
    dw = max(1, int(round(nat_w * scale)))
    dh = max(1, int(round(nat_h * scale)))

    if prefer_w > 0 and prefer_h > 0:
        # cellimages 的 EMU 转 px 后，若看起来像「显示尺寸」而非「整图像素」
        # 条件：不超过单元格 1.05 倍，且不超过原图 1.05 倍
        if prefer_w <= cell_w * 1.05 and prefer_h <= cell_h * 1.05:
            if prefer_w <= nat_w * 1.05 and prefer_h <= nat_h * 1.05:
                dw = max(1, min(prefer_w, cell_w, nat_w))
                dh = max(1, min(prefer_h, cell_h, nat_h))

    return dw, dh


# ---------------------------------------------------------------------------
# 数据结构
# ---------------------------------------------------------------------------

@dataclass
class ImageRef:
    image_id: str
    media_path: str
    data: bytes = b""
    # cellimages 中记录的显示尺寸（像素，可能为 0）
    display_w: int = 0
    display_h: int = 0
    descr: str = ""


@dataclass
class DispImgHit:
    sheet_path: str
    sheet_name: str
    cell_ref: str
    image_id: str
    row: int  # 0-based
    col: int  # 0-based
    end_row: int = 0  # exclusive
    end_col: int = 0  # exclusive

    def __post_init__(self) -> None:
        if not self.end_row:
            self.end_row = self.row + 1
        if not self.end_col:
            self.end_col = self.col + 1


@dataclass
class ConvertResult:
    output_path: str
    images_converted: int = 0
    formulas_cleared: int = 0
    sheets_touched: int = 0
    image_ids: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    skipped_reason: str = ""

    @property
    def total(self) -> int:
        return self.images_converted


# ---------------------------------------------------------------------------
# 包读写
# ---------------------------------------------------------------------------

class XlsxPackage:
    def __init__(self, path: str | Path):
        self.path = Path(path)
        self.files: dict[str, bytes] = {}
        with zipfile.ZipFile(self.path, "r") as zf:
            for info in zf.infolist():
                name = _norm_zip_name(info.filename)
                if name.endswith("/"):
                    continue
                self.files[name] = zf.read(info)

    def has(self, name: str) -> bool:
        return _norm_zip_name(name) in self.files

    def read(self, name: str) -> bytes:
        return self.files[_norm_zip_name(name)]

    def write(self, name: str, data: bytes) -> None:
        self.files[_norm_zip_name(name)] = data

    def delete(self, name: str) -> None:
        self.files.pop(_norm_zip_name(name), None)

    def save(self, out_path: str | Path) -> None:
        out = Path(out_path)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for name in sorted(self.files.keys()):
                info = zipfile.ZipInfo(filename=name)
                info.compress_type = zipfile.ZIP_DEFLATED
                zf.writestr(info, self.files[name])
        out.write_bytes(buf.getvalue())


def _parse_rels(data: bytes) -> list[dict]:
    root = _parse_xml(data)
    rels = []
    for rel in root:
        if _local(rel.tag) != "Relationship":
            continue
        rels.append(
            {
                "Id": rel.get("Id", ""),
                "Type": rel.get("Type", ""),
                "Target": rel.get("Target", ""),
                "TargetMode": rel.get("TargetMode", ""),
            }
        )
    return rels


def _build_rels(rels: list[dict]) -> bytes:
    root = etree.Element(_qn(REL_NS, "Relationships"), nsmap=NSMAP_REL)
    for rel in rels:
        el = etree.SubElement(root, _qn(REL_NS, "Relationship"))
        el.set("Id", rel["Id"])
        el.set("Type", rel["Type"])
        el.set("Target", rel["Target"])
        if rel.get("TargetMode"):
            el.set("TargetMode", rel["TargetMode"])
    return _to_xml(root)


# ---------------------------------------------------------------------------
# cellimages
# ---------------------------------------------------------------------------

def _find_cellimages_part(pkg: XlsxPackage) -> str | None:
    for c in ("xl/cellimages.xml", "xl/cellImages.xml"):
        if pkg.has(c):
            return c
    if pkg.has("xl/_rels/workbook.xml.rels"):
        for rel in _parse_rels(pkg.read("xl/_rels/workbook.xml.rels")):
            t = rel.get("Target", "")
            if "cellimage" in t.lower():
                return _resolve_rel_target("xl/workbook.xml", t)
    for name in pkg.files:
        if name.lower().endswith("cellimages.xml"):
            return name
    return None


def parse_cellimage_map(pkg: XlsxPackage) -> dict[str, ImageRef]:
    part = _find_cellimages_part(pkg)
    if not part:
        return {}

    rels_path = f"{Path(part).parent.as_posix()}/_rels/{Path(part).name}.rels"
    alt_rels = "xl/_rels/" + Path(part).name + ".rels"
    if not pkg.has(rels_path) and pkg.has(alt_rels):
        rels_path = alt_rels

    rid_to_media: dict[str, str] = {}
    if pkg.has(rels_path):
        for rel in _parse_rels(pkg.read(rels_path)):
            target = rel.get("Target", "")
            if not target:
                continue
            media = _resolve_rel_target(part, target)
            rid_to_media[rel["Id"]] = media

    root = _parse_xml(pkg.read(part))
    result: dict[str, ImageRef] = {}

    for pic in root.iter():
        if _local(pic.tag) != "pic":
            continue
        image_id = ""
        descr = ""
        rid = ""
        cx_emu = 0
        cy_emu = 0

        for node in pic.iter():
            ln = _local(node.tag)
            if ln == "cNvPr":
                image_id = (node.get("name") or "").strip()
                descr = (node.get("descr") or node.get("title") or "").strip()
            elif ln == "blip":
                rid = (
                    node.get(_qn(R_NS, "embed"))
                    or node.get("{%s}embed" % R_NS)
                    or node.get("embed")
                    or ""
                )
            elif ln == "ext" and node.get("cx") and node.get("cy"):
                try:
                    # 取 xfrm 里的 ext（显示尺寸），后面可能被多次覆盖，保留最后非 0
                    x, y = int(node.get("cx")), int(node.get("cy"))
                    if x > 0 and y > 0:
                        cx_emu, cy_emu = x, y
                except ValueError:
                    pass

        if not rid:
            continue
        media = rid_to_media.get(rid)
        if not media or not pkg.has(media):
            continue
        data = pkg.read(media)
        if not data:
            continue

        # 没有 name 时用 ID 从 descr / 文件名兜底
        if not image_id:
            m = re.search(r"(ID_[0-9A-Fa-f]+)", descr or "")
            image_id = m.group(1) if m else f"IMG_{rid}"

        dw = int(cx_emu / EMU_PER_PX) if cx_emu > 0 else 0
        dh = int(cy_emu / EMU_PER_PX) if cy_emu > 0 else 0

        ref = ImageRef(
            image_id=image_id,
            media_path=media,
            data=data,
            display_w=dw,
            display_h=dh,
            descr=descr,
        )
        result[image_id] = ref
        # 额外用 descr 里的 ID 建索引
        m2 = re.search(r"(ID_[0-9A-Fa-f]+)", descr or "")
        if m2 and m2.group(1) not in result:
            result[m2.group(1)] = ref

    return result


def _lookup_image(image_map: dict[str, ImageRef], image_id: str) -> ImageRef | None:
    if image_id in image_map:
        return image_map[image_id]
    for k, v in image_map.items():
        if k.lower() == image_id.lower():
            return v
    return None


# ---------------------------------------------------------------------------
# 工作表扫描
# ---------------------------------------------------------------------------

def list_worksheets(pkg: XlsxPackage) -> list[tuple[str, str, str]]:
    """返回 [(sheet_path, rel_id, sheet_name), ...]。"""
    name_by_rid: dict[str, str] = {}
    if pkg.has("xl/workbook.xml"):
        root = _parse_xml(pkg.read("xl/workbook.xml"))
        for sh in root.iter():
            if _local(sh.tag) != "sheet":
                continue
            rid = sh.get(_qn(R_NS, "id")) or sh.get("id") or ""
            nm = sh.get("name") or ""
            if rid:
                name_by_rid[rid] = nm

    sheets: list[tuple[str, str, str]] = []
    if pkg.has("xl/_rels/workbook.xml.rels"):
        for rel in _parse_rels(pkg.read("xl/_rels/workbook.xml.rels")):
            if rel.get("Type") == WORKSHEET_REL_TYPE or rel.get("Type", "").endswith(
                "/worksheet"
            ):
                target = rel.get("Target", "")
                if not target:
                    continue
                path = _resolve_rel_target("xl/workbook.xml", target)
                if pkg.has(path):
                    rid = rel.get("Id", "")
                    sheets.append((path, rid, name_by_rid.get(rid, "")))
        if sheets:
            return sheets

    for name in sorted(pkg.files):
        if re.match(r"xl/worksheets/sheet\d+\.xml$", name):
            sheets.append((name, "", Path(name).stem))
    return sheets


def _parse_merge_map(root: etree._Element) -> dict[tuple[int, int], tuple[int, int]]:
    result: dict[tuple[int, int], tuple[int, int]] = {}
    for mc in root.iter():
        if _local(mc.tag) != "mergeCell":
            continue
        ref = (mc.get("ref") or "").strip()
        if not ref or ":" not in ref:
            continue
        left, right = ref.split(":", 1)
        try:
            c1_letters, r1 = _split_cell_ref(left)
            c2_letters, r2 = _split_cell_ref(right)
            c1, c2 = _col_to_index(c1_letters), _col_to_index(c2_letters)
            r1i, r2i = r1 - 1, r2 - 1
        except ValueError:
            continue
        sc, sr = min(c1, c2), min(r1i, r2i)
        ec, er = max(c1, c2) + 1, max(r1i, r2i) + 1
        result[(sc, sr)] = (ec, er)
    return result


def _lookup_span(
    merges: dict[tuple[int, int], tuple[int, int]],
    col: int,
    row: int,
) -> tuple[int, int]:
    if (col, row) in merges:
        return merges[(col, row)]
    for (sc, sr), (ec, er) in merges.items():
        if sc <= col < ec and sr <= row < er:
            return ec, er
    return col + 1, row + 1


def _extract_dispimg_id(formula: str) -> str | None:
    if not formula:
        return None
    m = DISPIMG_RE.search(formula.strip())
    if m:
        return m.group(1).strip()
    m2 = re.search(r'DISPIMG\s*\(\s*["\']([^"\']+)["\']', formula, re.IGNORECASE)
    if m2:
        return m2.group(1).strip()
    m3 = re.search(r"(ID_[0-9A-Fa-f]+)", formula)
    if m3:
        return m3.group(1)
    return None


def scan_and_clear_dispimg(
    pkg: XlsxPackage,
    sheet_path: str,
    sheet_name: str,
) -> list[DispImgHit]:
    root = _parse_xml(pkg.read(sheet_path))
    hits: list[DispImgHit] = []
    merges = _parse_merge_map(root)
    cells = [c for c in root.iter() if _local(c.tag) == "c"]

    for c in cells:
        f_el = v_el = is_el = None
        for child in list(c):
            ln = _local(child.tag)
            if ln == "f" and f_el is None:
                f_el = child
            elif ln == "v" and v_el is None:
                v_el = child
            elif ln == "is" and is_el is None:
                is_el = child

        formula = ""
        if f_el is not None and (f_el.text or "").strip():
            formula = f_el.text or ""
        elif v_el is not None and "DISPIMG" in (v_el.text or "").upper():
            formula = v_el.text or ""
        elif is_el is not None:
            texts = [
                t.text
                for t in is_el.iter()
                if _local(t.tag) == "t" and t.text
            ]
            joined = "".join(texts)
            if "DISPIMG" in joined.upper():
                formula = joined

        if not formula or "DISPIMG" not in formula.upper():
            continue

        image_id = _extract_dispimg_id(formula)
        if not image_id:
            continue
        ref = c.get("r")
        if not ref:
            continue
        try:
            col_letters, row_1 = _split_cell_ref(ref)
            col = _col_to_index(col_letters)
            row = row_1 - 1
        except ValueError:
            continue

        end_col, end_row = _lookup_span(merges, col, row)
        hits.append(
            DispImgHit(
                sheet_path=sheet_path,
                sheet_name=sheet_name,
                cell_ref=ref,
                image_id=image_id,
                row=row,
                col=col,
                end_row=end_row,
                end_col=end_col,
            )
        )

        if f_el is not None:
            c.remove(f_el)
        if v_el is not None:
            c.remove(v_el)
        if is_el is not None:
            c.remove(is_el)
        if c.get("t") in ("str", "inlineStr", "e"):
            del c.attrib["t"]

    if hits:
        pkg.write(sheet_path, _to_xml(root))
    return hits


def cleanup_cellimages(pkg: XlsxPackage) -> list[str]:
    notes: list[str] = []
    part = _find_cellimages_part(pkg)
    if not part:
        return notes

    for rp in (
        f"{Path(part).parent.as_posix()}/_rels/{Path(part).name}.rels",
        "xl/_rels/" + Path(part).name + ".rels",
    ):
        if pkg.has(rp):
            pkg.delete(rp)
    pkg.delete(part)
    notes.append(f"已移除 {part}")

    if pkg.has("xl/_rels/workbook.xml.rels"):
        rels = _parse_rels(pkg.read("xl/_rels/workbook.xml.rels"))
        new_rels = []
        for rel in rels:
            target = (rel.get("Target") or "").lower()
            rtype = (rel.get("Type") or "").lower()
            if "cellimage" in target or "cellimage" in rtype or "etcustomdata" in rtype:
                continue
            new_rels.append(rel)
        if len(new_rels) != len(rels):
            pkg.write("xl/_rels/workbook.xml.rels", _build_rels(new_rels))
            notes.append("已清理 workbook 对 cellimages 的关系")

    if pkg.has("[Content_Types].xml"):
        root = _parse_xml(pkg.read("[Content_Types].xml"))
        removed = False
        for child in list(root):
            if _local(child.tag) != "Override":
                continue
            if "cellimage" in (child.get("PartName") or "").lower():
                root.remove(child)
                removed = True
        if removed:
            pkg.write("[Content_Types].xml", _to_xml(root))
            notes.append("已清理 Content_Types 中的 cellimages")

    return notes


# ---------------------------------------------------------------------------
# 用 openpyxl 写入浮动图（可见性更稳）
# ---------------------------------------------------------------------------

def _sheet_cell_size_px(ws, col0: int, row0: int, end_col: int, end_row: int) -> tuple[int, int]:
    """合并单元格区域的宽高（像素）。col/row 为 0-based，end_* 为 exclusive。"""
    from openpyxl.utils import get_column_letter

    if end_col <= col0:
        end_col = col0 + 1
    if end_row <= row0:
        end_row = row0 + 1

    total_w = 0
    for c in range(col0, end_col):
        letter = get_column_letter(c + 1)
        dim = ws.column_dimensions[letter]
        w = dim.width
        if w is None:
            w = ws.sheet_format.defaultColWidth or DEFAULT_COL_WIDTH_CHARS
        total_w += _chars_to_pixels(float(w))

    total_h = 0
    # openpyxl 行号 1-based：0-based row0..end_row-1 → 1-based row0+1 .. end_row
    for r in range(row0 + 1, end_row + 1):
        dim = ws.row_dimensions[r]
        h = dim.height
        if h is None:
            h = ws.sheet_format.defaultRowHeight or DEFAULT_ROW_HEIGHT_PT
        total_h += _points_to_pixels(float(h))

    return max(1, total_w), max(1, total_h)


def _place_images_openpyxl(
    xlsx_path: Path,
    hits_by_sheet: dict[str, list[DispImgHit]],
    image_map: dict[str, ImageRef],
    keep_vba: bool,
) -> tuple[int, int, list[str], list[str]]:
    """
    返回 (converted, sheets_touched, used_ids, warnings)
    """
    from openpyxl import load_workbook
    from openpyxl.drawing.image import Image as XLImage

    warnings: list[str] = []
    used_ids: list[str] = []
    converted = 0
    sheets_touched = 0

    wb = load_workbook(xlsx_path, keep_vba=keep_vba)

    # sheet_path -> sheet_name 已在 hits 里
    # 按 sheet_name 分组
    by_name: dict[str, list[DispImgHit]] = {}
    for hits in hits_by_sheet.values():
        for h in hits:
            name = h.sheet_name
            if not name:
                # 回退：按顺序
                name = wb.sheetnames[0] if wb.sheetnames else ""
            by_name.setdefault(name, []).append(h)

    tmp_files: list[Path] = []
    try:
        for sheet_name, hits in by_name.items():
            if sheet_name not in wb.sheetnames:
                # 模糊匹配
                matched = None
                for sn in wb.sheetnames:
                    if sn == sheet_name or sn.lower() == sheet_name.lower():
                        matched = sn
                        break
                if matched is None and len(wb.sheetnames) == 1:
                    matched = wb.sheetnames[0]
                if matched is None:
                    warnings.append(f"找不到工作表: {sheet_name}")
                    continue
                sheet_name = matched

            ws = wb[sheet_name]
            placed_here = 0

            for hit in hits:
                ref = _lookup_image(image_map, hit.image_id)
                if ref is None or not ref.data:
                    warnings.append(
                        f"{sheet_name}!{hit.cell_ref} 找不到图片 {hit.image_id}"
                    )
                    continue

                nat_w, nat_h = _image_pixel_size(ref.data)
                cell_w, cell_h = _sheet_cell_size_px(
                    ws, hit.col, hit.row, hit.end_col, hit.end_row
                )
                disp_w, disp_h = _fit_display_size(
                    nat_w,
                    nat_h,
                    cell_w,
                    cell_h,
                    prefer_w=ref.display_w,
                    prefer_h=ref.display_h,
                )

                # 写临时文件供 openpyxl 读取
                suffix = Path(ref.media_path).suffix or ".png"
                fd, tmp_name = tempfile.mkstemp(prefix="wpsimg_", suffix=suffix)
                os.close(fd)
                tmp = Path(tmp_name)
                tmp.write_bytes(ref.data)
                tmp_files.append(tmp)

                try:
                    xl_img = XLImage(str(tmp))
                    xl_img.width = disp_w
                    xl_img.height = disp_h
                    # 锚定原单元格左上角
                    xl_img.anchor = hit.cell_ref
                    ws.add_image(xl_img)
                    converted += 1
                    placed_here += 1
                    used_ids.append(hit.image_id)
                except Exception as e:
                    warnings.append(
                        f"{sheet_name}!{hit.cell_ref} 写入浮动图失败: {e}"
                    )

            if placed_here:
                sheets_touched += 1

        wb.save(xlsx_path)
    finally:
        for t in tmp_files:
            try:
                t.unlink(missing_ok=True)
            except Exception:
                pass
        try:
            wb.close()
        except Exception:
            pass

    return converted, sheets_touched, used_ids, warnings


# ---------------------------------------------------------------------------
# 主入口
# ---------------------------------------------------------------------------

def convert_workbook(
    path: str | Path,
    overwrite: bool = False,
    output_path: str | Path | None = None,
) -> ConvertResult:
    src = Path(path)
    if not src.exists():
        raise FileNotFoundError(f"文件不存在: {path}")
    if src.suffix.lower() not in SUPPORTED_SUFFIX:
        raise ValueError("仅支持 .xlsx / .xlsm（请先把 .xls / .et 另存为 .xlsx）")

    if output_path:
        out = Path(output_path)
    elif overwrite:
        out = src
    else:
        out = src.with_name(f"{src.stem}{OUTPUT_TAG}{src.suffix}")

    pkg = XlsxPackage(src)
    image_map = parse_cellimage_map(pkg)
    result = ConvertResult(output_path=str(out))

    sheets = list_worksheets(pkg)
    all_hits: dict[str, list[DispImgHit]] = {}
    formulas_cleared = 0

    for sheet_path, _rid, sheet_name in sheets:
        hits = scan_and_clear_dispimg(pkg, sheet_path, sheet_name)
        if hits:
            all_hits[sheet_path] = hits
            formulas_cleared += len(hits)

    if not all_hits:
        if not image_map:
            result.skipped_reason = (
                "未发现 DISPIMG 嵌入图片（可能已是浮动图，或文件中无嵌入图）"
            )
            return result
        result.skipped_reason = (
            f"发现 {len(image_map)} 个 cellimages 资源，但工作表中没有 DISPIMG 公式，"
            "无法判断应放到哪个单元格。"
        )
        result.warnings.append("图片 ID: " + ", ".join(list(image_map.keys())[:8]))
        return result

    if not image_map:
        # 公式清了也没用
        result.warnings.append(
            "存在 DISPIMG 公式，但未找到 cellimages 图片资源，无法还原图片。"
        )
        # 不写出半残文件：仍清理公式以便不再显示错误公式
        notes = cleanup_cellimages(pkg)
        result.warnings.extend(notes)
        pkg.save(out)
        result.formulas_cleared = formulas_cleared
        result.skipped_reason = "已清除 DISPIMG 公式，但缺少图片资源，未能生成浮动图"
        return result

    # 先清理 cellimages，再保存中间包，最后用 openpyxl 挂浮动图
    notes = cleanup_cellimages(pkg)
    result.warnings.extend(notes)
    pkg.save(out)

    keep_vba = src.suffix.lower() == ".xlsm"
    converted, sheets_touched, used_ids, warns = _place_images_openpyxl(
        out, all_hits, image_map, keep_vba=keep_vba
    )
    result.warnings.extend(warns)
    result.images_converted = converted
    result.formulas_cleared = formulas_cleared
    result.sheets_touched = sheets_touched
    result.image_ids = sorted(set(used_ids))

    if converted == 0 and formulas_cleared:
        result.skipped_reason = "已清除公式，但未能成功写入浮动图（请查看警告）"
    return result


def collect_excel_paths(paths: list[str]) -> list[str]:
    result: list[str] = []
    seen: set[str] = set()

    def add_file(p: Path) -> None:
        if not p.is_file():
            return
        if p.suffix.lower() not in SUPPORTED_SUFFIX:
            return
        if p.stem.endswith(OUTPUT_TAG):
            return
        key = str(p.resolve()).lower()
        if key in seen:
            return
        seen.add(key)
        result.append(str(p))

    for raw in paths:
        s = str(raw).strip().strip('"')
        p = Path(s)
        if not p.exists():
            continue
        if p.is_file():
            add_file(p)
        elif p.is_dir():
            for nested in sorted(p.rglob("*")):
                if nested.is_file():
                    add_file(nested)
    return result


def preview_workbook(path: str | Path) -> dict:
    src = Path(path)
    pkg = XlsxPackage(src)
    image_map = parse_cellimage_map(pkg)
    formula_count = 0
    per_sheet: dict[str, int] = {}
    for sheet_path, _rid, _name in list_worksheets(pkg):
        root = _parse_xml(pkg.read(sheet_path))
        n = 0
        for c in root.iter():
            if _local(c.tag) != "c":
                continue
            for child in c:
                text = (child.text or "") if _local(child.tag) in ("f", "v") else ""
                if text and "DISPIMG" in text.upper():
                    n += 1
                    break
        if n:
            per_sheet[sheet_path] = n
            formula_count += n
    return {
        "cellimages": len(image_map),
        "formulas": formula_count,
        "sheets": per_sheet,
        "ids": list(image_map.keys())[:20],
    }
