"""diagram_flow_patch: Render native editable PowerPoint process/timeline flowcharts instead of placeholders."""
import pathlib
import re
import sys
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "text_autofit"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "ooxml_effects_patch"))

from autofit import fit_text_to_box
from effects import apply_soft_shadow


def _hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def extract_flow_steps(spec: dict) -> list[dict]:
    """Derive 2..4 structured flow steps from flow_steps, points, or visual_hint."""
    if spec.get("flow_steps"):
        return [
            {
                "badge": str(st.get("badge", f"0{i}")),
                "title": str(st.get("title", f"步骤 {i}")),
                "desc": str(st.get("desc", "")),
            }
            for i, st in enumerate(spec["flow_steps"][:4], start=1)
        ]

    raw_items = spec.get("points", [])
    steps = []
    for i, pt in enumerate(raw_items[:4], start=1):
        txt = str(pt).strip()
        # Split "阶段/工序：说明" or "A → B"
        m = re.split(r"[：:]", txt, maxsplit=1)
        if len(m) == 2:
            steps.append({"badge": f"0{i}", "title": m[0].strip()[:18], "desc": m[1].strip()})
        else:
            steps.append({"badge": f"0{i}", "title": f"阶段 {i}", "desc": txt})

    if not steps and spec.get("visual_hint"):
        steps = [
            {"badge": "01", "title": "需求输入", "desc": spec["visual_hint"][:28]},
            {"badge": "02", "title": "工艺与仿真", "desc": "参数校准与可行性验证"},
            {"badge": "03", "title": "交付闭环", "desc": "质检门禁与批量落地"},
        ]
    return steps


def render_native_flowchart(
    slide,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    steps: list[dict],
    tokens: dict,
):
    """Draw a vertical native PowerPoint flowchart with numbered badges, cards, shadows, and arrows."""
    if not steps:
        return
    c_pri = _hex_to_rgb(tokens["colors"]["primary"])
    c_acc = _hex_to_rgb(tokens["colors"]["accent"])
    c_txt = _hex_to_rgb(tokens["colors"]["text_dark"])
    c_card = _hex_to_rgb(tokens["colors"]["card_bg"])
    font_name = tokens["typography"]["font_name"]

    n = min(4, len(steps))
    arrow_h = 0.24
    total_arrows = max(0, n - 1)
    gap_y = 0.10
    card_h = (height_in - total_arrows * (arrow_h + 2 * gap_y)) / n

    for idx, st in enumerate(steps[:n]):
        cy = top_in + idx * (card_h + arrow_h + 2 * gap_y)
        node = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left_in), Inches(cy), Inches(width_in), Inches(card_h))
        node.fill.solid()
        node.fill.fore_color.rgb = c_card
        node.line.color.rgb = c_acc if idx == n - 1 else c_pri
        apply_soft_shadow(node, blur_rad=260000, dist=24000, alpha=18000)

        badge_w = 0.72
        badge = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(left_in + 0.16),
            Inches(cy + (card_h - 0.50) / 2),
            Inches(badge_w),
            Inches(0.50),
        )
        badge.fill.solid()
        badge.fill.fore_color.rgb = c_acc if idx == 0 else c_pri
        badge.line.fill.background()
        fit_text_to_box(badge.text_frame, st["badge"], badge_w - 0.1, 0.45, font_name, 14, min_pt=11, bold=True,
                        color_rgb=RGBColor(255, 255, 255))

        t_left = left_in + 0.16 + badge_w + 0.16
        t_w = width_in - (t_left - left_in) - 0.18
        title_box = slide.shapes.add_textbox(Inches(t_left), Inches(cy + 0.08), Inches(t_w), Inches(0.38))
        fit_text_to_box(title_box.text_frame, st["title"], t_w, 0.38, font_name, 14, min_pt=11, bold=True, color_rgb=c_pri)

        if st.get("desc"):
            desc_box = slide.shapes.add_textbox(Inches(t_left), Inches(cy + 0.44), Inches(t_w), Inches(max(0.35, card_h - 0.50)))
            fit_text_to_box(desc_box.text_frame, st["desc"], t_w, max(0.35, card_h - 0.50), font_name, 12, min_pt=10,
                            bold=False, color_rgb=c_txt)

        if idx < n - 1:
            ay = cy + card_h + gap_y
            ax = left_in + width_in / 2 - 0.16
            arr = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(ax), Inches(ay), Inches(0.32), Inches(arrow_h))
            arr.fill.solid()
            arr.fill.fore_color.rgb = c_acc
            arr.line.fill.background()
