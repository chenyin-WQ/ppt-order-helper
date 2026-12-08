"""Reproduce the three-page engineering trial with synthetic evidence."""
import argparse
from pathlib import Path
import sys
from tempfile import TemporaryDirectory

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[2]
DELIVERY = ROOT / "frontend_delivery"
for directory in (
    DELIVERY / "04_renderer" / "sample_preview",
    DELIVERY / "04_renderer" / "batch_expand",
    DELIVERY / "05_gate" / "01_code_checks",
    DELIVERY / "05_gate" / "02_render_to_png",
):
    sys.path.insert(0, str(directory))

from export_png import export_pptx_to_pngs
from gate_check import check_pptx_deck
from render_deck import render_full_deck
from render_sample import render_sample_slide

PROFILE = "01_engineering_defense"


def make_trial_specs(out_dir):
    diagram_path = out_dir / "fixture.png"
    diagram = Image.new("RGB", (960, 576), "#E8EFF6")
    draw = ImageDraw.Draw(diagram)
    draw.rounded_rectangle((115, 130, 845, 446), 24, "#C0D0DF", "#0F2744", width=5)
    draw.rounded_rectangle((165, 170, 795, 406), 20, "#F5F7FA", "#0F2744", width=4)
    channel = [(90, 220), (727, 220), (727, 288), (225, 288), (225, 356), (870, 356)]
    draw.line(channel, fill="#255979", width=28, joint="curve")
    draw.polygon([(861, 333), (900, 356), (861, 379)], fill="#255979")
    for x, y in ((335, 220), (610, 288), (425, 356)):
        draw.ellipse((x - 19, y - 19, x + 19, y + 19), fill="#F97316", outline="#0F2744", width=3)
    diagram.save(diagram_path)
    return [
        {
            "layout": "image_evidence",
            "title": "三处测点覆盖液冷板的主要流道",
            "image_path": diagram_path,
            "image_alt": "蛇形流道示意图，三个橙色圆点沿流道标记测温位置",
            "points": [
                "测点布置\n沿流道选三处，记录局部温度。",
                "对照条件\n两组均按 200 W、2 L/min 比较。",
            ],
            "caption": "示意图与试验条件为模拟资料，仅用于验证排版。",
        },
        {
            "layout": "data_evidence",
            "title": "同一工况下，改型的三处测温均低于基线",
            "chart": {
                "unit": "温度（°C）",
                "categories": ["测点 A", "测点 B", "测点 C"],
                "series": [("原版基线", [68, 75, 70]), ("改型方案", [62, 66, 64])],
            },
            "caption": "模拟数据｜200 W、2 L/min｜对照基准为同工况下的原版液冷板",
        },
        {
            "layout": "kpi_hero",
            "title": "模拟对比显示，峰值温度降低 9 °C",
            "kpis": [
                {"value": "−9 °C", "label": "峰值温度差", "detail": "原版 75 °C，改型 66 °C"},
                {"value": "200 W", "label": "输入功率", "detail": "两组对照条件相同"},
                {"value": "2 L/min", "label": "冷却液流量", "detail": "两组对照条件相同"},
            ],
            "takeaway": "以上为模拟结果，后续用台架实测复核降温幅度。",
        },
    ]


def verify_trial(out_dir, previews):
    out_dir.mkdir(parents=True, exist_ok=True)
    slides = make_trial_specs(out_dir)
    sample = render_sample_slide(PROFILE, slides[0], out_dir, output_format="pptx")
    tokens = Path(sample["tokens"])
    deck_path = out_dir / "engineering-trial.pptx"
    gate = render_full_deck(tokens, slides, deck_path, final_delivery=True)
    assert gate["status"] == "PASS", gate["issues"]

    sample_slide = Presentation(sample["pptx"]).slides[0]
    deck = Presentation(str(deck_path))
    assert sample_slide._element.xml == deck.slides[0]._element.xml
    assert sample_slide.shapes[-3].image.blob == deck.slides[0].shapes[-3].image.blob
    chart = next(shape.chart for shape in deck.slides[1].shapes if shape.has_chart)
    assert chart.value_axis.axis_title.text_frame.text == "温度（°C）"
    assert list(chart.series[0].values) == [68, 75, 70]

    missing_unit = {**slides[1], "chart": {**slides[1]["chart"], "unit": ""}}
    try:
        render_full_deck(tokens, [missing_unit], out_dir / "bad-unit.pptx", final_delivery=True)
    except ValueError as exc:
        assert "provide a chart unit" in str(exc)
    else:
        raise AssertionError("A final-delivery chart without a unit was accepted")

    bad_path = out_dir / "bad-layout.pptx"
    bad_text = deck.slides[0].shapes.add_textbox(Inches(-0.2), Inches(-0.2), Inches(1), Inches(0.5))
    run = bad_text.text_frame.paragraphs[0].add_run()
    run.text = "[待补充]" + "长中文超量检查" * 30
    run.font.size = Pt(18)
    deck.save(str(bad_path))
    failures = check_pptx_deck(bad_path, PROFILE, final_delivery=True)["issues"]
    for expected in ("left boundary", "top boundary", "text overflow", "[待补充]"):
        assert any(expected in issue for issue in failures), failures

    too_many = {**slides[2], "kpis": slides[2]["kpis"] * 2}
    try:
        render_full_deck(tokens, [too_many], out_dir / "bad-kpis.pptx")
    except ValueError as exc:
        assert "Split additional metrics" in str(exc)
    else:
        raise AssertionError("Extra metrics were silently accepted")

    if previews:
        pngs = export_pptx_to_pngs(deck_path, out_dir / "preview")
        assert len(pngs) == 3 and all(image.is_file() for image in pngs)
    print("ENGINEERING_SLIDE_TRIAL_PASS")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out-dir", type=Path, help="Retain the demo files and export slide PNGs")
    args = parser.parse_args()
    if args.out_dir:
        verify_trial(args.out_dir.resolve(), previews=True)
    else:
        with TemporaryDirectory() as tmp:
            verify_trial(Path(tmp), previews=False)
