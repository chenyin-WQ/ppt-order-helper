"""05_grid_watermark_patch: Build contact-sheet grid previews with optional diagonal watermark."""
import math
import pathlib
from PIL import Image, ImageDraw, ImageFont, ImageStat


def _find_font(size_px: int) -> ImageFont.FreeTypeFont:
    for candidate in (
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
    ):
        if pathlib.Path(candidate).exists():
            try:
                return ImageFont.truetype(candidate, size_px)
            except Exception:
                pass
    return ImageFont.load_default()


def _is_dark_background(img: Image.Image, threshold: float = 140.0) -> bool:
    """Estimate whether an image has a dark background via fast 16x16 luma sampling."""
    thumb = img.convert("L").resize((16, 16), Image.Resampling.BILINEAR)
    return ImageStat.Stat(thumb).mean[0] < threshold


def add_diagonal_watermark(img: Image.Image, text: str = "样稿预览 · 仅供核对", opacity: int = 58) -> Image.Image:
    """Overlay tiled diagonal semi-transparent watermark with adaptive light/dark contrast."""
    base = img.convert("RGBA")
    w, h = base.size
    overlay = Image.new("RGBA", (w * 2, h * 2), (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)
    font = _find_font(max(18, w // 24))

    if _is_dark_background(base):
        fill_rgba = (255, 255, 255, min(255, opacity + 24))
    else:
        fill_rgba = (100, 116, 139, opacity)

    step_x = max(220, w // 2)
    step_y = max(140, h // 2)
    for yy in range(0, h * 2, step_y):
        for xx in range(0, w * 2, step_x):
            draw.text((xx, yy), text, fill=fill_rgba, font=font)

    rotated = overlay.rotate(24, resample=Image.BICUBIC)
    cx, cy = rotated.width // 2, rotated.height // 2
    cropped = rotated.crop((cx - w // 2, cy - h // 2, cx - w // 2 + w, cy - h // 2 + h))
    return Image.alpha_composite(base, cropped).convert("RGB")


def make_grid_sheet(
    png_paths: list[pathlib.Path],
    out_path: pathlib.Path,
    cols: int = 3,
    watermark_text: str | None = "样稿预览 · 仅供核对",
) -> pathlib.Path:
    """Stitch slide PNGs into a clean contact-sheet grid with P1..PN badges and optional watermark."""
    if not png_paths:
        raise ValueError("No PNG files provided for grid sheet")

    tile_w, tile_h = 640, 360
    pad = 24
    rows = math.ceil(len(png_paths) / cols)
    sheet_w = pad + cols * (tile_w + pad)
    sheet_h = pad + rows * (tile_h + pad)

    sheet = Image.new("RGB", (sheet_w, sheet_h), (241, 245, 249))
    draw = ImageDraw.Draw(sheet)
    badge_font = _find_font(16)

    for idx, p in enumerate(png_paths):
        r, c = divmod(idx, cols)
        x0 = pad + c * (tile_w + pad)
        y0 = pad + r * (tile_h + pad)

        tile = Image.open(p).convert("RGB").resize((tile_w, tile_h), Image.Resampling.LANCZOS)
        if watermark_text:
            tile = add_diagonal_watermark(tile, text=watermark_text)

        sheet.paste(tile, (x0, y0))
        draw.rectangle([x0, y0, x0 + tile_w, y0 + tile_h], outline=(203, 213, 225), width=2)

        # Top-left page badge P1..PN
        label = f"P{idx + 1}"
        draw.rectangle([x0 + 8, y0 + 8, x0 + 52, y0 + 34], fill=(15, 23, 42))
        draw.text((x0 + 16, y0 + 11), label, fill=(255, 255, 255), font=badge_font)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(str(out_path), "PNG")
    return out_path


if __name__ == "__main__":
    import sys
    if len(sys.argv) >= 3:
        in_dir = pathlib.Path(sys.argv[1])
        out_file = pathlib.Path(sys.argv[2])
        pngs = sorted(in_dir.glob("slide_*.png"))
        res = make_grid_sheet(pngs, out_file)
        print(f"GRID_SHEET_OK: {res} ({len(pngs)} slides)")
