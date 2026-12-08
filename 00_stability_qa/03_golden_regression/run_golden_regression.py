"""Golden regression runner: verify historical bug cases and all 4 calibrated PPT profiles never regress."""
import json
import pathlib
import sys

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
GOLDEN_CFG = pathlib.Path(__file__).resolve().parent / "golden_cases.json"
REPORT_PATH = ROOT / "backend_kb_ops" / "01_ingestor" / "staging" / "batch_a113_report.json"

sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "sample_preview"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "batch_expand"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "01_code_checks"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "02_render_to_png"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "05_grid_watermark_patch"))

from render_sample import build_theme_tokens
from render_deck import render_full_deck
from gate_check import check_pptx_deck
from export_png import export_with_grid_watermark
from grid_watermark import add_pptx_watermark, remove_pptx_watermark, count_pptx_watermarks


def run_regression():
    cases = json.loads(GOLDEN_CFG.read_text(encoding="utf-8"))["cases"]
    report = json.loads(REPORT_PATH.read_text(encoding="utf-8"))
    by_name = {f["filename"]: f for f in report["files"]}

    for c in cases:
        fn = c["filename"]
        assert fn in by_name, f"Missing golden file in report: {fn}"
        s = by_name[fn]["summary"]
        assert s["avg_chars_per_slide"] >= c["min_avg_chars_per_slide"], (
            f"{fn} regression: avg_chars={s['avg_chars_per_slide']} < {c['min_avg_chars_per_slide']}"
        )
        assert s["total_tables"] == c["exact_tables"], (
            f"{fn} regression: tables={s['total_tables']} != {c['exact_tables']}"
        )
        assert s["total_charts"] == c["exact_charts"], (
            f"{fn} regression: charts={s['total_charts']} != {c['exact_charts']}"
        )
    print(f"GOLDEN_REGRESSION_PASS ({len(cases)} extractor cases)")


def run_profile_golden_regression():
    out_root = pathlib.Path(__file__).resolve().parent / "_golden_out"
    profiles = [
        ("01_engineering_defense", "高导热液冷板结构优化与台架实验验证", "工科答辩 / 科研汇报"),
        ("02_competition_pitch", "一体化 CNC 方案助力新能源降本增效", "创新创赛 / 职业规划路演"),
        ("03_business_bp", "面向中小制造企业的智能 DFM 协同平台 BP", "商业计划书 / 客户方案汇报"),
        ("04_workplace_report", "Q4 制造工程交付效率提升 32% 项目复盘", "职场述职 / 项目复盘"),
    ]
    for prof_id, title_text, subtitle_text in profiles:
        pdir = out_root / prof_id
        pdir.mkdir(parents=True, exist_ok=True)
        tokens = build_theme_tokens(prof_id)
        tpath = pdir / "theme_tokens.json"
        tpath.write_text(json.dumps(tokens, ensure_ascii=False, indent=2), encoding="utf-8")

        outline = [
            {"role": "cover", "title": title_text, "subtitle": subtitle_text},
            {"role": "section", "section_num": "01", "title": "核心痛点与量化目标", "subtitle": "论断-证据结构化呈现"},
            {"role": "content", "layout": "2col_compare", "title": f"{prof_id} 方案对比证明新路径综合最优", "columns": [
                {"heading": "传统方案基线", "points": ["周期长且返工多", "人工核对漏项风险高"]},
                {"heading": "本方案改进（推荐）", "points": ["标准化模板一键生成", "自动门禁零越界交付"]},
            ]},
            {"role": "content", "layout": "data_evidence", "title": "关键指标实测对比验证方案有效性",
             "table": [["指标", "基线", "本方案"], ["交付周期", "10天", "2天"], ["一次通过率", "72%", "98%"]],
             "chart": {"categories": ["周期(天)", "返工率(%)"], "series": [("基线", (10, 28)), ("本方案", (2, 2))]}},
            {"role": "content", "layout": "4grid_matrix", "title": "四项标准化控制确保交付质量稳定", "items": [
                {"heading": "版式锁定", "points": ["60-30-10 色板", "字体字号统一"]},
                {"heading": "自动缩放", "points": ["文本防溢出", "行距自适应"]},
                {"heading": "门禁硬查", "points": ["OOXML 完整性", "边界碰撞检测"]},
                {"heading": "水印闭环", "points": ["九宫格样稿预览", "付款后无损去水印"]},
            ]},
            {"role": "ending", "title": "感谢聆听 · 欢迎指正", "subtitle": subtitle_text},
        ]
        deck_pptx = pdir / "deck.pptx"
        gate_res = render_full_deck(tpath, outline, deck_pptx)
        assert gate_res["status"] == "PASS", f"{prof_id} gate failed: {gate_res}"

        bundle = export_with_grid_watermark(deck_pptx, pdir)
        assert len(bundle["pngs"]) == 6 and bundle["grid_preview"].exists(), f"{prof_id} grid preview missing"

        wm_pptx = pdir / "deck_watermarked.pptx"
        clean_pptx = pdir / "deck_clean.pptx"
        add_pptx_watermark(deck_pptx, wm_pptx)
        assert count_pptx_watermarks(wm_pptx) == 6, f"{prof_id} watermark add count mismatch"
        rm_res = remove_pptx_watermark(wm_pptx, clean_pptx)
        assert rm_res["removed_count"] == 6 and rm_res["remaining_count"] == 0, f"{prof_id} remove failed: {rm_res}"
        clean_gate = check_pptx_deck(clean_pptx, prof_id, expected_slides=6)
        assert clean_gate["status"] == "PASS", f"{prof_id} clean gate failed: {clean_gate}"

    print(f"PROFILE_GOLDEN_REGRESSION_PASS ({len(profiles)} profiles)")


if __name__ == "__main__":
    run_regression()
    run_profile_golden_regression()
