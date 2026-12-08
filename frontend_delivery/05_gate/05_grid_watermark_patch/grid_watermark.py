"""05_grid_watermark_patch: Build contact-sheet grid previews and reversible PPTX/PNG watermarks."""
import math
import pathlib
from PIL import Image, ImageDraw, ImageFont, ImageStat
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

WATERMARK_SHAPE_NAME = "__PPT_ORDER_WATERMARK__"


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


def _is_slide_bg_dark(slide) -> bool:
    """Return True if a PPTX slide has a dark solid background fill."""
    try:
        if slide.background.fill.type == 1 and slide.background.fill.fore_color.rgb:
            rgb = slide.background.fill.fore_color.rgb
            luma = 0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]
            return luma < 140.0
    except Exception:
        pass
    return False


def _iter_watermark_elements(shapes):
    """Yield XML elements for shapes tagged with WATERMARK_SHAPE_NAME (including inside groups)."""
    for sh in shapes:
        if getattr(sh, "name", "") == WATERMARK_SHAPE_NAME:
            yield sh._element
        elif hasattr(sh, "shapes"):
            yield from _iter_watermark_elements(sh.shapes)


def count_pptx_watermarks(pptx_path: pathlib.Path) -> int:
    """Count tagged watermark shapes across all slides in a PPTX."""
    prs = Presentation(str(pptx_path))
    return sum(1 for slide in prs.slides for _ in _iter_watermark_elements(slide.shapes))


def add_pptx_watermark(
    in_pptx: pathlib.Path,
    out_pptx: pathlib.Path,
    text: str = "样稿预览 · 仅供核对",
    alpha_pct: int = 24,
) -> pathlib.Path:
    """Add a tagged diagonal semi-transparent watermark shape to every slide (idempotent)."""
    prs = Presentation(str(in_pptx))
    sw_in = prs.slide_width / 914400.0
    sh_in = prs.slide_height / 914400.0
    box_w = sw_in * 0.72
    box_h = 1.1
    left_in = (sw_in - box_w) / 2.0
    top_in = (sh_in - box_h) / 2.0
    alpha_val = str(max(5, min(90, alpha_pct)) * 1000)

    for slide in prs.slides:
        # Remove any pre-existing watermark tags first so repeated calls stay clean
        for el in list(_iter_watermark_elements(slide.shapes)):
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)

        tb = slide.shapes.add_textbox(Inches(left_in), Inches(top_in), Inches(box_w), Inches(box_h))
        tb.name = WATERMARK_SHAPE_NAME
        tb.rotation = -24.0
        tf = tb.text_frame
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = f"{text}    {text}"
        run.font.name = "微软雅黑"
        run.font.size = Pt(28)
        run.font.bold = True
        run.font.color.rgb = RGBColor(255, 255, 255) if _is_slide_bg_dark(slide) else RGBColor(100, 116, 139)

        # Apply OOXML alpha transparency on the run's srgbClr element
        rPr = run._r.get_or_add_rPr()
        solid_fill = rPr.find(qn("a:solidFill"))
        if solid_fill is not None:
            srgb = solid_fill.find(qn("a:srgbClr"))
            if srgb is not None:
                alpha_el = srgb.makeelement(qn("a:alpha"), {"val": alpha_val})
                srgb.append(alpha_el)

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    return out_pptx


def remove_pptx_watermark(in_pptx: pathlib.Path, out_pptx: pathlib.Path) -> dict:
    """Deterministically remove all tagged watermark shapes from a PPTX deck."""
    prs = Presentation(str(in_pptx))
    removed = 0
    for slide in prs.slides:
        for el in list(_iter_watermark_elements(slide.shapes)):
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
                removed += 1

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    remaining = count_pptx_watermarks(out_pptx)
    return {
        "removed_count": removed,
        "remaining_count": remaining,
        "out_pptx": str(out_pptx),
    }


if __name__ == "__main__":
    import sys
    if len(sys.argv) >= 3:
        in_dir = pathlib.Path(sys.argv[1])
        out_file = pathlib.Path(sys.argv[2])
        pngs = sorted(in_dir.glob("slide_*.png"))
        res = make_grid_sheet(pngs, out_file)
        print(f"GRID_SHEET_OK: {res} ({len(pngs)} slides)")
