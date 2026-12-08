"""sample_preview: Generate 1-page sample (.pptx + .png) and lock theme_tokens.json."""
import json
import pathlib
import sys
ROOT = pathlib.Path(__file__).resolve().parents[3]
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "batch_expand"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "02_render_to_png"))

from render_deck import render_full_deck
from export_png import export_pptx_to_pngs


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

    pptx_out = out_dir / "sample_master.pptx"
    gate = render_full_deck(tokens_path, [sample_spec], pptx_out)
    if gate["status"] != "PASS":
        raise ValueError("Sample failed layout checks: " + ", ".join(gate["issues"]))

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
