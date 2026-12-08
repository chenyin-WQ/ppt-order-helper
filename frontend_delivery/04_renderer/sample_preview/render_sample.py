"""sample_preview: Generate 1-page sample (.pptx + .png) and lock theme_tokens.json."""
import json
import pathlib
import sys
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "text_autofit"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "ooxml_effects_patch"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "02_render_to_png"))

from autofit import fit_text_to_box
from effects import apply_soft_shadow
from export_png import export_pptx_to_pngs


def _hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _is_dark_hex(hex_str: str) -> bool:
    h = hex_str.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return (0.299 * r + 0.587 * g + 0.114 * b) < 140.0


def build_theme_tokens(ppt_type: str) -> dict:
    mpath = ROOT / "frontend_delivery" / "02_profiles" / ppt_type / "metrics.json"
    metrics = json.loads(mpath.read_text(encoding="utf-8"))
    pal = metrics["palette_60_30_10"]
    typo = metrics["typography"]
    bg_hex = pal["background_60"]
    dark_bg = _is_dark_hex(bg_hex)
    if dark_bg:
        card_bg = "#1E293B"
        text_dark = "#F8FAFC"
        text_muted = "#94A3B8"
    else:
        card_bg = "#FFFFFF" if bg_hex.upper() != "#FFFFFF" else "#F8FAFC"
        text_dark = "#1E293B"
        text_muted = "#64748B"

    return {
        "ppt_type": ppt_type,
        "colors": {
            "bg": bg_hex,
            "primary": pal["primary_30"],
            "accent": pal["accent_10"],
            "text_dark": text_dark,
            "text_muted": text_muted,
            "card_bg": card_bg,
        },
        "typography": {
            "font_name": typo["recommended_fonts"][0],
            "title_pt": max(26, typo["title_pt_min"]),
            "body_pt": max(14, typo["body_pt_min"]),
        },
        "layout": {
            "slide_w_in": 13.333,
            "slide_h_in": 7.5,
            "margin_x_in": 0.75,
            "margin_y_in": 0.55,
            "card_radius": 0.06,
        },
    }


def render_sample_slide(ppt_type: str, sample_spec: dict, out_dir: pathlib.Path, output_format: str = "both") -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    tokens = build_theme_tokens(ppt_type)
    tokens_path = out_dir / "theme_tokens.json"
    tokens_path.write_text(json.dumps(tokens, ensure_ascii=False, indent=2), encoding="utf-8")

    prs = Presentation()
    prs.slide_width = Inches(tokens["layout"]["slide_w_in"])
    prs.slide_height = Inches(tokens["layout"]["slide_h_in"])
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    c_bg = _hex_to_rgb(tokens["colors"]["bg"])
    c_pri = _hex_to_rgb(tokens["colors"]["primary"])
    c_acc = _hex_to_rgb(tokens["colors"]["accent"])
    c_txt = _hex_to_rgb(tokens["colors"]["text_dark"])
    c_card = _hex_to_rgb(tokens["colors"]["card_bg"])
    font_name = tokens["typography"]["font_name"]

    # Background fill
    bg_fill = slide.background.fill
    bg_fill.solid()
    bg_fill.fore_color.rgb = c_bg

    # Top accent bar + header assertion title
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.75), Inches(0.45), Inches(0.12), Inches(0.65))
    bar.fill.solid()
    bar.fill.fore_color.rgb = c_acc
    bar.line.fill.background()

    title_box = slide.shapes.add_textbox(Inches(1.0), Inches(0.42), Inches(11.5), Inches(0.8))
    fit_text_to_box(title_box.text_frame, sample_spec["title"], 11.5, 0.8, font_name,
                    tokens["typography"]["title_pt"], min_pt=20, bold=True, color_rgb=c_pri)

    # Render 3-card sample layout
    cards = sample_spec.get("cards", [])[:3]
    card_w, card_h, gap = 3.75, 4.75, 0.29
    start_x, start_y = 0.75, 1.65
    for idx, card in enumerate(cards):
        cx = start_x + idx * (card_w + gap)
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(start_y), Inches(card_w), Inches(card_h))
        shp.fill.solid()
        shp.fill.fore_color.rgb = c_card
        shp.line.color.rgb = c_pri
        apply_soft_shadow(shp)

        # Card top badge
        badge = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx + 0.25), Inches(start_y + 0.25), Inches(0.85), Inches(0.32))
        badge.fill.solid()
        badge.fill.fore_color.rgb = c_acc if idx == 0 else c_pri
        badge.line.fill.background()
        fit_text_to_box(badge.text_frame, f"0{idx + 1}", 0.85, 0.32, font_name, 13, min_pt=11, bold=True,
                        color_rgb=RGBColor(255, 255, 255))

        ct_box = slide.shapes.add_textbox(Inches(cx + 0.25), Inches(start_y + 0.75), Inches(card_w - 0.5), Inches(0.7))
        fit_text_to_box(ct_box.text_frame, card["heading"], card_w - 0.5, 0.7, font_name, 18, min_pt=14, bold=True, color_rgb=c_pri)

        cb_box = slide.shapes.add_textbox(Inches(cx + 0.25), Inches(start_y + 1.55), Inches(card_w - 0.5), Inches(2.9))
        body_text = "\n".join(f"• {pt}" for pt in card["points"])
        fit_text_to_box(cb_box.text_frame, body_text, card_w - 0.5, 2.9, font_name,
                        tokens["typography"]["body_pt"], min_pt=11, bold=False, color_rgb=c_txt)

    pptx_out = out_dir / "sample_master.pptx"
    prs.save(str(pptx_out))

    pngs = []
    if output_format in ("png", "both"):
        pngs = [str(p) for p in export_pptx_to_pngs(pptx_out, out_dir / "preview")]

    return {
        "pptx": str(pptx_out),
        "tokens": str(tokens_path),
        "pngs": pngs,
    }


if __name__ == "__main__":
    demo_spec = {
        "title": "已打通 SolidWorks 参数化建模与 CNC 工艺评估的能力闭环",
        "cards": [
            {"heading": "参数化三维建模", "points": ["独立完成标准端板/法兰宏", "支持参数改型快速出图", "兼顾新能源电池/电机结构"]},
            {"heading": "CNC 机加工工艺", "points": ["熟悉 6061 铝/45钢切削规范", "严格把控内直角与壁厚 DFM", "独立编制工序卡与工时报价"]},
            {"heading": "AI 提效与知识库", "points": ["自建工艺与宏规范知识库", "自动抽取模板骨架与配色锁", "大幅缩短审图与出稿周期"]},
        ],
    }
    res = render_sample_slide("02_competition_pitch", demo_spec, ROOT / "frontend_delivery" / "04_renderer" / "sample_preview" / "_demo_out")
    print(json.dumps(res, ensure_ascii=False, indent=2))
