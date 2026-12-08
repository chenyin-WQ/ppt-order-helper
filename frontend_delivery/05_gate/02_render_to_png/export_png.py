"""02_render_to_png: Export PPTX slides to PNG (LibreOffice/PowerPoint if available, else Pillow fallback)."""
import pathlib
import shutil
import subprocess
import sys
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
sys.path.insert(0, str(ROOT / "frontend_delivery" / "03_extractors"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "05_grid_watermark_patch"))
from shape_utils import iter_leaf_shapes
from grid_watermark import make_grid_sheet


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


def _pillow_render_slide(slide, sw_emu: int, sh_emu: int, out_png: pathlib.Path):
    W, H = 1280, int(1280 * sh_emu / sw_emu)
    bg_color = (255, 255, 255)
    try:
        if slide.background.fill.type == 1 and slide.background.fill.fore_color.rgb:
            rgb = slide.background.fill.fore_color.rgb
            bg_color = (rgb[0], rgb[1], rgb[2])
    except Exception:
        pass

    img = Image.new("RGB", (W, H), bg_color)
    draw = ImageDraw.Draw(img)

    for _, sh, abs_l, abs_t, abs_w, abs_h in iter_leaf_shapes(slide.shapes):
        x0 = int(abs_l / sw_emu * W)
        y0 = int(abs_t / sh_emu * H)
        x1 = int((abs_l + abs_w) / sw_emu * W)
        y1 = int((abs_t + abs_h) / sh_emu * H)
        if x1 <= x0 or y1 <= y0:
            continue

        # Draw shape fill if solid
        try:
            if sh.fill.type == 1 and sh.fill.fore_color.rgb:
                rgb = sh.fill.fore_color.rgb
                draw.rectangle([x0, y0, x1, y1], fill=(rgb[0], rgb[1], rgb[2]))
        except Exception:
            pass

        # Draw embedded picture thumbnail preserving alpha transparency
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                import io
                pic = Image.open(io.BytesIO(sh.image.blob)).convert("RGBA")
                pic = pic.resize((max(1, x1 - x0), max(1, y1 - y0)))
                img.paste(pic, (x0, y0), pic)
            except Exception:
                draw.rectangle([x0, y0, x1, y1], outline=(180, 190, 210), width=2)

        # Draw table cells in Pillow preview
        if sh.has_table:
            tbl = sh.table
            r_cnt = max(1, len(tbl.rows))
            c_cnt = max(1, len(tbl.columns))
            cw_px = (x1 - x0) / c_cnt
            rh_px = (y1 - y0) / r_cnt
            for ri, row in enumerate(tbl.rows):
                for ci, cell in enumerate(row.cells):
                    cx0, cy0 = int(x0 + ci * cw_px), int(y0 + ri * rh_px)
                    cx1, cy1 = int(x0 + (ci + 1) * cw_px), int(y0 + (ri + 1) * rh_px)
                    fill_c = (30, 91, 216) if ri == 0 else (248, 250, 252)
                    txt_c = (255, 255, 255) if ri == 0 else (30, 41, 59)
                    draw.rectangle([cx0, cy0, cx1, cy1], fill=fill_c, outline=(200, 210, 225), width=1)
                    draw.text((cx0 + 6, cy0 + 8), cell.text.strip()[:18], fill=txt_c, font=_find_font(14))

        # Draw actual bar chart in Pillow preview when COM/LibreOffice is unavailable
        if sh.has_chart:
            draw.rectangle([x0, y0, x1, y1], fill=(248, 250, 252), outline=(203, 213, 225), width=2)
            try:
                ch = sh.chart
                cats = [str(c) for c in ch.plots[0].categories] if ch.plots else []
                series_list = [(s.name, [float(v or 0) for v in s.values]) for s in ch.series]
                max_v = max([v for _, vals in series_list for v in vals] + [1.0])
                palette = [(30, 91, 216), (249, 115, 22), (13, 148, 136), (100, 116, 139)]

                # Legend at top
                lx = x0 + 18
                for si, (s_name, _) in enumerate(series_list[:4]):
                    col = palette[si % len(palette)]
                    draw.rectangle([lx, y0 + 14, lx + 14, y0 + 28], fill=col)
                    draw.text((lx + 20, y0 + 12), str(s_name)[:14], fill=(30, 41, 59), font=_find_font(13))
                    lx += 130

                # Plot bars
                px0, py0 = x0 + 36, y0 + 48
                px1, py1 = x1 - 20, y1 - 36
                draw.line([px0, py1, px1, py1], fill=(148, 163, 184), width=2)
                n_cat = max(1, len(cats))
                n_ser = max(1, len(series_list))
                grp_w = (px1 - px0) / n_cat
                bar_w = max(8, int((grp_w * 0.68) / n_ser))
                for ci, cat in enumerate(cats):
                    gx = px0 + ci * grp_w + grp_w * 0.16
                    for si, (_, vals) in enumerate(series_list):
                        val = vals[ci] if ci < len(vals) else 0.0
                        bh = int((val / max_v) * max(20, py1 - py0 - 20))
                        bx0 = int(gx + si * (bar_w + 4))
                        by0 = py1 - bh
                        draw.rectangle([bx0, by0, bx0 + bar_w, py1], fill=palette[si % len(palette)])
                        draw.text((bx0, max(py0, by0 - 16)), f"{val:g}", fill=(51, 65, 85), font=_find_font(11))
                    draw.text((int(gx), py1 + 6), cat[:10], fill=(30, 41, 59), font=_find_font(12))
            except Exception:
                draw.text((x0 + 16, y0 + 16), "[ Native PowerPoint Chart ]", fill=(30, 91, 216), font=_find_font(18))

        # Draw text
        if sh.has_text_frame and sh.text_frame.text.strip():
            cy = y0 + 6
            for p in sh.text_frame.paragraphs:
                txt = p.text.strip()
                if not txt:
                    continue
                pt = 16
                color = (30, 41, 59)
                if p.font.size is not None:
                    pt = max(11, int(p.font.size.pt * 1.33))
                try:
                    if p.font.color and p.font.color.rgb:
                        rgb = p.font.color.rgb
                        color = (rgb[0], rgb[1], rgb[2])
                except Exception:
                    pass
                for r in p.runs:
                    if r.font.size is not None:
                        pt = max(11, int(r.font.size.pt * 1.33))
                    try:
                        if r.font.color and r.font.color.rgb:
                            rgb = r.font.color.rgb
                            color = (rgb[0], rgb[1], rgb[2])
                    except Exception:
                        pass
                    break
                font = _find_font(pt)
                max_w = max(40, (x1 - x0) - 16)
                line_buf = ""
                for ch in txt:
                    if draw.textlength(line_buf + ch, font=font) <= max_w:
                        line_buf += ch
                    else:
                        if line_buf:
                            draw.text((x0 + 8, cy), line_buf, fill=color, font=font)
                            cy += int(pt * 1.35)
                        line_buf = ch
                        if cy > y1 - 8:
                            break
                if line_buf and cy <= y1 - 8:
                    draw.text((x0 + 8, cy), line_buf, fill=color, font=font)
                    cy += int(pt * 1.35)
                if cy > y1 - 8:
                    break

    out_png.parent.mkdir(parents=True, exist_ok=True)
    img.save(str(out_png), "PNG")


def _export_via_com(pptx_path: pathlib.Path, out_dir: pathlib.Path) -> list[pathlib.Path]:
    """Export PPTX slides to 1280x720 PNGs via PowerPoint or WPS COM on Windows."""
    import re
    import tempfile
    with tempfile.TemporaryDirectory() as tmp:
        ps_script = (
            "$ErrorActionPreference = 'Stop'\n"
            "$app = $null\n"
            "foreach ($prog in @('PowerPoint.Application', 'KWPP.Application')) {\n"
            "  try { $app = New-Object -ComObject $prog; break } catch {}\n"
            "}\n"
            "if (-not $app) { exit 2 }\n"
            f"$pres = $app.Presentations.Open('{str(pptx_path)}', $true, $false, $false)\n"
            f"$pres.Export('{tmp}', 'PNG', 1280, 720)\n"
            "$pres.Close()\n"
            "$app.Quit()\n"
        )
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=90,
        )
        if proc.returncode != 0:
            return []
        def _slide_num(p: pathlib.Path) -> int:
            m = re.search(r"(\d+)", p.stem)
            return int(m.group(1)) if m else 0

        raw_pngs = sorted(
            [p for p in pathlib.Path(tmp).iterdir() if p.is_file() and p.suffix.lower() == ".png"],
            key=_slide_num,
        )
        if not raw_pngs:
            return []
        pngs = []
        for idx, src in enumerate(raw_pngs, start=1):
            dst = out_dir / f"slide_{idx:02d}.png"
            shutil.copy2(src, dst)
            pngs.append(dst)
        return pngs


def export_pptx_to_pngs(pptx_path: pathlib.Path, out_dir: pathlib.Path) -> list[pathlib.Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    # 1. Prefer real Windows PowerPoint / WPS COM rendering for 100% visual fidelity
    if sys.platform == "win32":
        try:
            com_pngs = _export_via_com(pptx_path.resolve(), out_dir.resolve())
            if com_pngs:
                return com_pngs
        except Exception:
            pass

    # 2. LibreOffice headless fallback
    soffice = shutil.which("soffice")
    if soffice:
        try:
            subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
                           check=True, capture_output=True)
            pdf_path = out_dir / f"{pptx_path.stem}.pdf"
            if pdf_path.exists():
                import pymupdf
                doc = pymupdf.open(str(pdf_path))
                pngs = []
                for idx, page in enumerate(doc, start=1):
                    p = out_dir / f"slide_{idx:02d}.png"
                    page.get_pixmap(dpi=150).save(str(p))
                    pngs.append(p)
                return pngs
        except Exception:
            pass

    prs = Presentation(str(pptx_path))
    pngs = []
    for idx, slide in enumerate(prs.slides, start=1):
        p = out_dir / f"slide_{idx:02d}.png"
        _pillow_render_slide(slide, prs.slide_width, prs.slide_height, p)
        pngs.append(p)
    return pngs


def export_with_grid_watermark(
    pptx_path: pathlib.Path,
    out_dir: pathlib.Path,
    watermark_text: str | None = "样稿预览 · 仅供核对",
) -> dict:
    """Export clean slide PNGs into out_dir/full_preview and a watermarked contact sheet at out_dir/grid_preview.png."""
    png_dir = out_dir / "full_preview"
    pngs = export_pptx_to_pngs(pptx_path, png_dir)
    grid_name = "grid_preview.png" if watermark_text else "grid_preview_clean.png"
    grid_path = make_grid_sheet(pngs, out_dir / grid_name, watermark_text=watermark_text)
    return {"pngs": pngs, "grid_preview": grid_path}


if __name__ == "__main__":
    import sys
    if len(sys.argv) >= 3:
        res = export_pptx_to_pngs(pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2]))
        print(f"EXPORTED_{len(res)}_PNGS")
