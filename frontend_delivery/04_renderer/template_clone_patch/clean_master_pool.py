"""clean_master_pool: Build 4 industry-agnostic, vector-icon-ready master PPTX templates."""
import json
import pathlib
import sys
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "sample_preview"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "batch_expand"))

from render_sample import build_theme_tokens
from render_deck import render_full_deck

ICONS_DIR = pathlib.Path(__file__).resolve().parent / "icons"
MASTERS_DIR = pathlib.Path(__file__).resolve().parent / "clean_masters"

PROFILE_ICONS = {
    "01_engineering_defense": "engineering_gear.svg",
    "02_competition_pitch": "competition_rocket.svg",
    "03_business_bp": "business_chart.svg",
    "04_workplace_report": "workplace_target.svg",
}


def _ensure_crisp_icon_png(ppt_type: str, primary_hex: str, accent_hex: str) -> pathlib.Path:
    """Render a 4x-supersampled transparent RGBA icon PNG (256x256) matching the profile palette."""
    stem = PROFILE_ICONS[ppt_type].replace(".svg", "")
    out_png = ICONS_DIR / f"{stem}.png"
    S = 512
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    dr = ImageDraw.Draw(im)
    p_rgb = tuple(int(primary_hex.lstrip("#")[i:i+2], 16) for i in (0, 2, 4)) + (255,)
    a_rgb = tuple(int(accent_hex.lstrip("#")[i:i+2], 16) for i in (0, 2, 4)) + (255,)
    w_rgb = (255, 255, 255, 255)

    dr.ellipse([24, 24, S - 24, S - 24], fill=p_rgb, outline=a_rgb, width=18)
    if ppt_type == "01_engineering_defense":
        dr.ellipse([146, 146, S - 146, S - 146], outline=w_rgb, width=36)
        for box in ([232, 84, 280, 146], [232, S - 146, 280, S - 84], [84, 232, 146, 280], [S - 146, 232, S - 84, 280]):
            dr.rectangle(box, fill=a_rgb)
    elif ppt_type == "02_competition_pitch":
        dr.polygon([(256, 100), (340, 290), (256, 360), (172, 290)], fill=w_rgb)
        dr.ellipse([226, 200, 286, 260], fill=a_rgb)
    elif ppt_type == "03_business_bp":
        dr.rounded_rectangle([136, 270, 196, 376], radius=12, fill=a_rgb)
        dr.rounded_rectangle([226, 200, 286, 376], radius=12, fill=w_rgb)
        dr.rounded_rectangle([316, 136, 376, 376], radius=12, fill=a_rgb)
    else:
        dr.ellipse([120, 120, S - 120, S - 120], outline=w_rgb, width=22)
        dr.ellipse([190, 190, S - 190, S - 190], outline=a_rgb, width=20)
        dr.ellipse([236, 236, S - 236, S - 236], fill=w_rgb)

    im.resize((256, 256), Image.Resampling.LANCZOS).save(str(out_png), "PNG")
    return out_png


def build_clean_master(ppt_type: str) -> pathlib.Path:
    """Generate a clean 6-slide industry-agnostic master PPTX for ppt_type."""
    MASTERS_DIR.mkdir(parents=True, exist_ok=True)
    tokens = build_theme_tokens(ppt_type)
    tpath = MASTERS_DIR / f"{ppt_type}_tokens.json"
    tpath.write_text(json.dumps(tokens, ensure_ascii=False, indent=2), encoding="utf-8")

    outline = [
        {"role": "cover", "title": "[主标题：一句话核心结论]", "subtitle": "[副标题：场景 · 汇报人 · 日期]"},
        {"role": "section", "section_num": "01", "title": "[章节标题：核心议题]", "subtitle": "[章节导语]"},
        {"role": "content", "layout": "2col_compare", "title": "[论断标题：方案对比结论]", "columns": [
            {"heading": "[旧方案/痛点基线]", "points": ["[痛点要点 1]", "[痛点要点 2]", "[痛点要点 3]"]},
            {"heading": "[新方案/推荐路径]", "points": ["[优势要点 1]", "[优势要点 2]", "[优势要点 3]"]},
        ]},
        {"role": "content", "title": "[论断标题：三栏要点拆解]", "cards": [
            {"heading": "[模块 01]", "points": ["[要点 A]", "[要点 B]"]},
            {"heading": "[模块 02]", "points": ["[要点 C]", "[要点 D]"]},
            {"heading": "[模块 03]", "points": ["[要点 E]", "[要点 F]"]},
        ]},
        {"role": "content", "layout": "data_evidence", "title": "[论断标题：实测数据与指标验证]",
         "table": [["指标", "基线", "本方案"], ["周期", "[待补充]", "[待补充]"], ["良率", "[待补充]", "[待补充]"]],
         "chart": {"categories": ["维度 A", "维度 B", "维度 C"], "series": [("基线", (40, 50, 60)), ("本方案", (80, 88, 95))]}},
        {"role": "content", "layout": "kpi_hero", "title": "[论断标题：核心量化成果战报]",
         "kpis": [
             {"value": "[指标 1]", "label": "[核心收益 A]", "detail": "[关键证据与对比基线]"},
             {"value": "[指标 2]", "label": "[核心收益 B]", "detail": "[关键证据与对比基线]"},
             {"value": "[指标 3]", "label": "[核心收益 C]", "detail": "[关键证据与对比基线]"},
         ],
         "takeaway": "[底部一句话结论：可量化交付价值总结]"},
        {"role": "ending", "title": "感谢聆听 · 欢迎指正", "subtitle": "[联系信息 / 交付说明]"},
    ]

    out_pptx = MASTERS_DIR / f"{ppt_type}.pptx"
    render_full_deck(tpath, outline, out_pptx)

    # Stamp clean top-right supersampled domain icon & subtle bottom accent strip on content slides
    prs = Presentation(str(out_pptx))
    icon_png = _ensure_crisp_icon_png(ppt_type, tokens["colors"]["primary"], tokens["colors"]["accent"])
    acc_hex = tokens["colors"]["accent"].lstrip("#")
    c_acc = RGBColor(int(acc_hex[0:2], 16), int(acc_hex[2:4], 16), int(acc_hex[4:6], 16))
    for idx, slide in enumerate(prs.slides, start=1):
        if icon_png.exists():
            slide.shapes.add_picture(str(icon_png), Inches(12.25), Inches(0.32), Inches(0.62), Inches(0.62))
        if idx not in (1, 2, 6):
            footer = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.75), Inches(7.15), Inches(11.83), Inches(0.05))
            footer.fill.solid()
            footer.fill.fore_color.rgb = c_acc
            footer.line.fill.background()
    prs.save(str(out_pptx))
    return out_pptx


def build_all_masters() -> list[str]:
    return [str(build_clean_master(pt)) for pt in PROFILE_ICONS]


if __name__ == "__main__":
    res = build_all_masters()
    print("CLEAN_MASTERS_OK:", json.dumps(res, ensure_ascii=False))
