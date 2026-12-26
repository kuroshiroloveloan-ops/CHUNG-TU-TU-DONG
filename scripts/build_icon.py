from pathlib import Path
from PIL import Image, ImageDraw


def _draw_thick_round_segment(
    draw: ImageDraw.ImageDraw,
    p1: tuple[float, float],
    p2: tuple[float, float],
    width: int,
    color: tuple[int, int, int, int],
) -> None:
    draw.line([p1, p2], fill=color, width=width)
    r = width / 2.0
    for px, py in (p1, p2):
        draw.ellipse([px - r, py - r, px + r, py + r], fill=color)


def render_customshub_rgba(canvas_px: int = 1024) -> Image.Image:
    """Render Option B (CustomsHub: Royal-Blue badge + 3D isometric cargo cube + amber export arrow)
    at high supersampled resolution with proper alpha compositing."""
    s = canvas_px / 64.0
    img = Image.new("RGBA", (canvas_px, canvas_px), (0, 0, 0, 0))

    # Diagonal gradient (#1D4ED8 -> #172554) built via fast 256-step LUT + bilinear resize
    lut = Image.new("RGBA", (64, 64), (0, 0, 0, 255))
    c_top = (29, 78, 216)
    c_bot = (23, 37, 84)
    l_px = lut.load()
    for y in range(64):
        for x in range(64):
            t = (x + y) / 126.0
            l_px[x, y] = (
                int(round(c_top[0] + (c_bot[0] - c_top[0]) * t)),
                int(round(c_top[1] + (c_bot[1] - c_top[1]) * t)),
                int(round(c_top[2] + (c_bot[2] - c_top[2]) * t)),
                255,
            )
    grad = lut.resize((canvas_px, canvas_px), Image.Resampling.BILINEAR)

    mask = Image.new("L", (canvas_px, canvas_px), 0)
    m_draw = ImageDraw.Draw(mask)
    m_draw.rounded_rectangle(
        [round(3 * s), round(3 * s), round(61 * s), round(61 * s)],
        radius=round(14 * s),
        fill=255,
    )
    img.paste(grad, (0, 0), mask)

    # Alpha-composited sky-blue inner glass frame (#93C5FD @ 30% alpha) — preserves 100% badge opacity
    frame_overlay = Image.new("RGBA", (canvas_px, canvas_px), (0, 0, 0, 0))
    f_draw = ImageDraw.Draw(frame_overlay)
    f_draw.rounded_rectangle(
        [round(5 * s), round(5 * s), round(59 * s), round(59 * s)],
        radius=round(12 * s),
        outline=(147, 197, 253, 78),
        width=max(1, round(1.5 * s)),
    )
    img = Image.alpha_composite(img, frame_overlay)

    draw = ImageDraw.Draw(img)
    # 3D Isometric Cargo Cube
    top_face = [(32 * s, 13 * s), (49 * s, 22.5 * s), (32 * s, 32 * s), (15 * s, 22.5 * s)]
    left_face = [(15 * s, 22.5 * s), (32 * s, 32 * s), (32 * s, 50 * s), (15 * s, 40.5 * s)]
    right_face = [(49 * s, 22.5 * s), (32 * s, 32 * s), (32 * s, 50 * s), (49 * s, 40.5 * s)]

    draw.polygon(top_face, fill=(248, 250, 252, 255))
    draw.polygon(left_face, fill=(147, 197, 253, 255))
    draw.polygon(right_face, fill=(59, 130, 246, 255))

    # Export Accent Arrow Badge at bottom-right (cx=46, cy=45, r=10, outer ring r=11.25)
    cx, cy = 46 * s, 45 * s
    r_outer = 11.25 * s
    r_inner = 10.0 * s
    draw.ellipse([cx - r_outer, cy - r_outer, cx + r_outer, cy + r_outer], fill=(23, 37, 84, 255))
    draw.ellipse([cx - r_inner, cy - r_inner, cx + r_inner, cy + r_inner], fill=(245, 158, 11, 255))

    stroke_w = max(2, round(2.5 * s))
    white = (255, 255, 255, 255)
    _draw_thick_round_segment(draw, (42.5 * s, 45 * s), (49.5 * s, 45 * s), stroke_w, white)
    _draw_thick_round_segment(draw, (46.5 * s, 41.5 * s), (50.0 * s, 45 * s), stroke_w, white)
    _draw_thick_round_segment(draw, (50.0 * s, 45 * s), (46.5 * s, 48.5 * s), stroke_w, white)

    return img


def generate_customshub_icon(out_ico: Path) -> None:
    hi_res = render_customshub_rgba(1024)
    base_256 = hi_res.resize((256, 256), Image.Resampling.LANCZOS)
    out_ico.parent.mkdir(parents=True, exist_ok=True)
    base_256.save(
        out_ico,
        format="ICO",
        sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
    )


# Backward-compatible alias
generate_tpv_icon = generate_customshub_icon


if __name__ == "__main__":
    proj = Path(__file__).resolve().parents[1]
    out = proj / "assets" / "app_icon.ico"
    generate_customshub_icon(out)
    print(f"Generated CustomsHub icon: {out} ({out.stat().st_size} bytes)")
