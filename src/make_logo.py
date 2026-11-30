# -*- coding: utf-8 -*-
"""生成 WPS 图片转浮动 Logo / ICO（多尺寸，任务栏清晰可见）"""

from pathlib import Path

from PIL import Image, ImageDraw


def create_logo(size: int = 512) -> Image.Image:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    margin = max(4, size // 32)
    # 外圆 — 青绿实心，保证小尺寸也清晰
    d.ellipse(
        [margin, margin, size - margin, size - margin],
        fill=(15, 118, 110, 255),
    )
    # 内圆浅底
    m2 = max(8, size // 8)
    d.ellipse(
        [m2, m2, size - m2, size - m2],
        fill=(204, 251, 241, 255),
    )

    cx, cy = size // 2, size // 2

    # 左侧：单元格
    cell = size * 0.24
    left_x = cx - size * 0.30
    top_y = cy - cell * 0.55
    d.rounded_rectangle(
        [left_x, top_y, left_x + cell, top_y + cell],
        radius=max(3, size // 40),
        outline=(13, 148, 136, 255),
        width=max(2, size // 48),
    )
    mid_x = left_x + cell / 2
    mid_y = top_y + cell / 2
    d.line(
        [(mid_x, top_y + 2), (mid_x, top_y + cell - 2)],
        fill=(45, 212, 191, 255),
        width=max(1, size // 128),
    )
    d.line(
        [(left_x + 2, mid_y), (left_x + cell - 2, mid_y)],
        fill=(45, 212, 191, 255),
        width=max(1, size // 128),
    )
    pad = cell * 0.16
    d.rounded_rectangle(
        [
            left_x + pad,
            top_y + pad,
            left_x + cell / 2 - pad * 0.2,
            top_y + cell / 2 - pad * 0.2,
        ],
        radius=max(2, size // 80),
        fill=(20, 184, 166, 255),
    )

    # 箭头
    arrow = (8, 145, 178, 255)
    aw = max(3, size // 28)
    ax1 = cx - size * 0.05
    ax2 = cx + size * 0.04
    ay = cy
    d.line([(ax1, ay), (ax2, ay)], fill=arrow, width=aw)
    d.polygon(
        [
            (ax2 + size * 0.035, ay),
            (ax2 - size * 0.02, ay - size * 0.05),
            (ax2 - size * 0.02, ay + size * 0.05),
        ],
        fill=arrow,
    )

    # 右侧：浮动图
    pic_w = size * 0.28
    pic_h = size * 0.24
    rx = cx + size * 0.0
    ry = cy - pic_h * 0.40
    d.rounded_rectangle(
        [rx + size * 0.02, ry + size * 0.02, rx + pic_w + size * 0.02, ry + pic_h + size * 0.02],
        radius=max(4, size // 36),
        fill=(153, 246, 228, 255),
    )
    d.rounded_rectangle(
        [rx, ry, rx + pic_w, ry + pic_h],
        radius=max(4, size // 36),
        fill=(13, 148, 136, 255),
    )
    d.polygon(
        [
            (rx + pic_w * 0.12, ry + pic_h * 0.78),
            (rx + pic_w * 0.38, ry + pic_h * 0.32),
            (rx + pic_w * 0.55, ry + pic_h * 0.52),
            (rx + pic_w * 0.72, ry + pic_h * 0.28),
            (rx + pic_w * 0.90, ry + pic_h * 0.78),
        ],
        fill=(167, 243, 208, 255),
    )
    sun_r = max(3, size * 0.03)
    sx, sy = rx + pic_w * 0.72, ry + pic_h * 0.28
    d.ellipse([sx - sun_r, sy - sun_r, sx + sun_r, sy + sun_r], fill=(253, 224, 71, 255))

    return img


def save_all(out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    logo = create_logo(512)

    png_path = out_dir / "logo.png"
    logo.save(png_path, format="PNG", optimize=True)

    # 多尺寸 ICO：Windows 任务栏 / 标题栏需要 16~256
    # Pillow 从大图按 sizes 列表生成多帧 ICO
    ico_path = out_dir / "logo.ico"
    size_list = [(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    logo.save(ico_path, format="ICO", sizes=size_list)

    # 若仍过小，回退：把 256 PNG 当主图标再写一次
    if ico_path.stat().st_size < 5000:
        big = logo.resize((256, 256), Image.Resampling.LANCZOS)
        big.save(ico_path, format="ICO", sizes=size_list)

    print(f"PNG -> {png_path} ({png_path.stat().st_size} bytes)")
    print(f"ICO -> {ico_path} ({ico_path.stat().st_size} bytes)")
    check = Image.open(ico_path)
    print(f"ICO verify size={check.size} n_frames={getattr(check, 'n_frames', 1)}")


if __name__ == "__main__":
    save_all(Path(__file__).resolve().parent / "assets")
