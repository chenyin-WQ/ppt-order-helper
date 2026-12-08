"""batch_expand: Generate full deck inheriting locked theme_tokens.json from sample_preview."""
import json
import pathlib
import sys
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

ROOT = pathlib.Path(__file__).resolve().parents[3]
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "text_autofit"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "layouts_extra"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "01_code_checks"))

from autofit import fit_text_to_box
from extra_layouts import (
    render_section, render_2col_compare, render_4grid_matrix,
    render_data_evidence, render_kpi_hero, render_image_evidence,
)
from gate_check import check_pptx_deck


def _hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def render_full_deck(
    tokens_path: pathlib.Path, outline_slides: list[dict], out_pptx: pathlib.Path, *,
    final_delivery: bool = False,
) -> dict:
    tokens = json.loads(tokens_path.read_text(encoding="utf-8"))
    prs = Presentation()
    prs.slide_width = Inches(tokens["layout"]["slide_w_in"])
    prs.slide_height = Inches(tokens["layout"]["slide_h_in"])

    c_bg = _hex_to_rgb(tokens["colors"]["bg"])
    c_pri = _hex_to_rgb(tokens["colors"]["primary"])
    c_acc = _hex_to_rgb(tokens["colors"]["accent"])
    c_txt = _hex_to_rgb(tokens["colors"]["text_dark"])
    c_card = _hex_to_rgb(tokens["colors"]["card_bg"])
    font_name = tokens["typography"]["font_name"]

    for idx, spec in enumerate(outline_slides, start=1):
        chart_spec = spec.get("chart")
        if final_delivery and chart_spec and (not chart_spec.get("unit") or not spec.get("caption")):
            raise ValueError(f"Slide {idx}: provide a chart unit and a source or baseline caption.")
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        bg_fill = slide.background.fill
        bg_fill.solid()
        bg_fill.fore_color.rgb = c_pri if spec.get("role") in ("cover", "ending") else c_bg

        if spec.get("role") in ("cover", "ending"):
            tbox = slide.shapes.add_textbox(Inches(1.0), Inches(2.2), Inches(11.3), Inches(1.6))
            fit_text_to_box(tbox.text_frame, spec["title"], 11.3, 1.6, font_name, 36, min_pt=24, bold=True,
                            color_rgb=RGBColor(255, 255, 255))
            if spec.get("subtitle"):
                sbox = slide.shapes.add_textbox(Inches(1.0), Inches(4.0), Inches(11.3), Inches(1.0))
                fit_text_to_box(sbox.text_frame, spec["subtitle"], 11.3, 1.0, font_name, 18, min_pt=14, bold=False,
                                color_rgb=c_acc)
        elif spec.get("role") == "section":
            render_section(slide, spec, tokens)
        elif spec.get("layout") == "image_evidence":
            render_image_evidence(slide, spec, tokens)
        elif spec.get("layout") == "2col_compare" or spec.get("columns"):
            render_2col_compare(slide, spec, tokens)
        elif spec.get("layout") == "4grid_matrix" or spec.get("items"):
            render_4grid_matrix(slide, spec, tokens)
        elif spec.get("layout") == "data_evidence" or spec.get("table") or spec.get("chart"):
            render_data_evidence(slide, spec, tokens)
        elif spec.get("layout") == "kpi_hero" or spec.get("kpis"):
            render_kpi_hero(slide, spec, tokens)
        else:
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.75), Inches(0.45), Inches(0.12), Inches(0.65))
            bar.fill.solid()
            bar.fill.fore_color.rgb = c_acc
            bar.line.fill.background()

            tbox = slide.shapes.add_textbox(Inches(1.0), Inches(0.42), Inches(11.5), Inches(0.8))
            fit_text_to_box(tbox.text_frame, spec["title"], 11.5, 0.8, font_name,
                            tokens["typography"]["title_pt"], min_pt=20, bold=True, color_rgb=c_pri)

            cards = spec.get("cards", [])
            if cards:
                n = min(3, len(cards))
                total_w = 11.83
                gap = 0.28
                cw = (total_w - gap * (n - 1)) / n
                for ci, card in enumerate(cards[:n]):
                    cx = 0.75 + ci * (cw + gap)
                    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(1.65), Inches(cw), Inches(4.85))
                    shp.fill.solid()
                    shp.fill.fore_color.rgb = c_card
                    shp.line.color.rgb = c_pri

                    ch = slide.shapes.add_textbox(Inches(cx + 0.25), Inches(1.95), Inches(cw - 0.5), Inches(0.7))
                    fit_text_to_box(ch.text_frame, card["heading"], cw - 0.5, 0.7, font_name, 18, min_pt=14, bold=True, color_rgb=c_pri)

                    cb = slide.shapes.add_textbox(Inches(cx + 0.25), Inches(2.75), Inches(cw - 0.5), Inches(3.5))
                    btxt = "\n".join(f"• {pt}" for pt in card.get("points", []))
                    fit_text_to_box(cb.text_frame, btxt, cw - 0.5, 3.5, font_name,
                                    tokens["typography"]["body_pt"], min_pt=11, bold=False, color_rgb=c_txt)
            else:
                # Upgrade pure-bullet slides to Left-Text + Right-Visual placeholder split
                pts = spec.get("points", [])
                left_card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75), Inches(1.65), Inches(6.2), Inches(4.85))
                left_card.fill.solid()
                left_card.fill.fore_color.rgb = c_card
                left_card.line.color.rgb = c_pri

                bbox = slide.shapes.add_textbox(Inches(1.05), Inches(1.95), Inches(5.6), Inches(4.25))
                fit_text_to_box(bbox.text_frame, "\n\n".join(f"• {p}" for p in pts), 5.6, 4.25, font_name,
                                tokens["typography"]["body_pt"] + 1, min_pt=12, bold=False, color_rgb=c_txt)

                right_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.25), Inches(1.65), Inches(5.33), Inches(4.85))
                right_box.fill.solid()
                right_box.fill.fore_color.rgb = RGBColor(238, 244, 255)
                right_box.line.color.rgb = c_acc
                hint = spec.get("visual_hint", "建议配图：实物图 / 仿真对比图 / 数据图表")
                fit_text_to_box(right_box.text_frame, f"[ 视觉证据位 ]\n\n{hint}", 4.8, 3.0, font_name,
                                15, min_pt=12, bold=True, color_rgb=c_pri)

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    return check_pptx_deck(
        out_pptx, tokens["ppt_type"], expected_slides=len(outline_slides), final_delivery=final_delivery,
    )
