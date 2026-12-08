"""End-to-end pipeline test: DOCX intake -> 1-page sample -> 6-slide batch deck -> gate -> PNGs."""
import json
import pathlib
import sys
import zipfile

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
sys.path.insert(0, str(ROOT / "frontend_delivery" / "00_intake"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "sample_preview"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "batch_expand"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "02_render_to_png"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "05_grid_watermark_patch"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "01_code_checks"))

from normalize_intake import normalize_file
from render_sample import render_sample_slide
from render_deck import render_full_deck
from export_png import export_with_grid_watermark
from grid_watermark import add_pptx_watermark, remove_pptx_watermark, count_pptx_watermarks
from gate_check import check_pptx_deck


def _create_sample_docx(docx_path: pathlib.Path, paragraphs: list[str]):
    """Create a minimal valid DOCX archive using stdlib zipfile."""
    p_xml = "".join(f"<w:p><w:r><w:t>{p}</w:t></w:r></w:p>" for p in paragraphs)
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{p_xml}</w:body></w:document>"
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '</Types>'
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    )
    docx_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(docx_path, "w") as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", doc_xml)


def run_e2e():
    work_dir = pathlib.Path(__file__).resolve().parent / "_e2e_out"
    docx_path = work_dir / "client_brief.docx"
    _create_sample_docx(docx_path, [
        "项目名称：新能源汽车高导热电池包液冷端板结构优化与CNC快速制造",
        "行业痛点：传统电池包端板压铸模具开发周期长达45天，中小批量打样成本高，且流道设计常忽视三轴CNC可制造性。",
        "核心方案：采用6061-T6铝合金一体化铣削方案，内腔统一R3清角，流道深宽比控制在3.5以内。",
        "实测数据：热仿真与台架测试显示，电芯最高温度降低6.2℃，单件打样周期从45天缩短至5天。",
        "商业落地：已对接长三角3家CNC外协厂，形成设计+DFM审查+加工交付闭环。"
    ])

    # Step 1: Intake normalize
    md_text = normalize_file(docx_path)
    assert "新能源汽车高导热电池包液冷端板" in md_text, "DOCX intake failed"
    (work_dir / "normalized.md").write_text(md_text, encoding="utf-8")

    # Step 2: 1-page sample preview
    sample_spec = {
        "title": "一体化 CNC 液冷端板方案将打样周期从 45 天压至 5 天",
        "cards": [
            {"heading": "材料与结构选型", "points": ["6061-T6 铝合金高导热", "内腔统一 R3 避免电火花", "流道深宽比控制在 3.5 内"]},
            {"heading": "热管理实测表现", "points": ["电芯最高温降低 6.2℃", "温差控制在 2.8℃ 以内", "满足快充散热冗余要求"]},
            {"heading": "制造与交付闭环", "points": ["SolidWorks 参数化一键改型", "三轴 CNC 两次装夹完成", "打样周期缩短至 5 天内"]},
        ],
    }
    sample_res = render_sample_slide("02_competition_pitch", sample_spec, work_dir / "sample")

    # Step 3: Batch expand 8-slide full deck exercising all new extra layouts
    outline = [
        {"role": "cover", "title": "高导热电池包液冷端板结构优化与快速制造", "subtitle": "新能源汽车结构与 CNC 工艺实战路演"},
        {"role": "section", "section_num": "01", "title": "行业痛点与结构优化方案", "subtitle": "为什么传统压铸打样慢、成本高？"},
        {"role": "content", "layout": "2col_compare", "title": "一体化 CNC 方案将打样周期从 45 天压至 5 天", "columns": [
            {"heading": "传统压铸开模方案", "points": ["模具开发周期长达 45 天", "单套模具成本数万元", "设计改型一次返工成本极高"]},
            {"heading": "6061-T6 一体化 CNC 方案（本方案）", "points": ["免开模，5 天内完成首件交付", "内腔统一 R3 取消电火花清角", "参数化宏支持 1 小时快速改型"]},
        ]},
        {"role": "content", "title": sample_spec["title"], "cards": sample_spec["cards"]},
        {"role": "content", "layout": "data_evidence", "title": "台架实测与成本对比证明 CNC 方案综合最优",
         "table": [
             ["指标", "传统压铸", "本 CNC 方案"],
             ["打样周期", "45 天", "5 天"],
             ["电芯最高温", "44.8℃", "38.6℃"],
             ["装夹次数", "4 次", "2 次"],
         ],
         "chart": {
             "categories": ["打样周期(天)", "最高温(℃)", "工时(h)"],
             "series": [("传统方案", (45, 44.8, 12)), ("本方案", (5, 38.6, 8.1))],
         }},
        {"role": "content", "layout": "4grid_matrix", "title": "四项 DFM 工艺规范使单件工时降低 32%", "items": [
            {"heading": "清角标准化", "points": ["内腔圆角统一 R3", "避开昂贵电火花"]},
            {"heading": "装夹基准优化", "points": ["保留双平行工艺边", "装夹减至 2 次"]},
            {"heading": "公差分级管控", "points": ["仅销孔标 H7 公差", "其余按国标 m 级"]},
            {"heading": "流道深宽比", "points": ["严格控制 ≤ 3.5", "防止长刀震刀变形"]},
        ]},
        {"role": "content", "title": "三阶段推进从竞赛验证走向车企供应链小批量交付", "points": [
            "第 1 阶段（0–3 月）：完成台架散热测试与竞赛路演验证",
            "第 2 阶段（3–6 月）：沉淀 10 套标准化端板宏模板并接单",
            "第 3 阶段（6–12 月）：联合长三角 CNC 厂提供设计+加工打包交付"
        ], "visual_hint": "请拖入：三阶段里程碑路线图"},
        {"role": "ending", "title": "感谢各位评委老师聆听", "subtitle": "新能源结构与制造工程 · 请批评指正"},
    ]
    full_pptx = work_dir / "full_deck.pptx"
    gate_res = render_full_deck(pathlib.Path(sample_res["tokens"]), outline, full_pptx)
    assert gate_res["status"] == "PASS", f"Gate failed: {gate_res}"

    bundle = export_with_grid_watermark(full_pptx, work_dir)
    pngs = bundle["pngs"]
    assert len(pngs) == 8, f"Expected 8 PNGs, got {len(pngs)}"
    assert bundle["grid_preview"].exists(), "grid_preview.png missing"

    # Step 4: Reversible PPTX watermark add + deterministic remove
    wm_pptx = work_dir / "full_deck_watermarked.pptx"
    clean_pptx = work_dir / "full_deck_unwatermarked.pptx"
    add_pptx_watermark(full_pptx, wm_pptx)
    assert count_pptx_watermarks(wm_pptx) == 8, "Expected 8 watermark shapes in preview PPTX"
    rm_res = remove_pptx_watermark(wm_pptx, clean_pptx)
    assert rm_res["removed_count"] == 8 and rm_res["remaining_count"] == 0, f"Watermark removal failed: {rm_res}"
    clean_gate = check_pptx_deck(clean_pptx, "02_competition_pitch", expected_slides=8)
    assert clean_gate["status"] == "PASS", f"Clean deck gate failed: {clean_gate}"

    print("E2E_TEST_PASS:", json.dumps({
        "intake_chars": len(md_text),
        "gate": gate_res["status"],
        "png_count": len(pngs),
        "grid_preview": bundle["grid_preview"].name,
        "wm_removed": rm_res["removed_count"],
    }, ensure_ascii=False))


if __name__ == "__main__":
    run_e2e()
