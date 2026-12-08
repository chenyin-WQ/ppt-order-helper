"""hybrid_router_patch: Two-tier primary-shell routing + per-slide archetype selection with rhythm control."""
import json
import pathlib


PROFILE_KEYWORDS = {
    "01_engineering_defense": (
        "答辩", "实验", "仿真", "台架", "算法", "结构", "公差", "加工", "CNC", "DFM", "实测", "论文", "毕业"
    ),
    "02_competition_pitch": (
        "大赛", "路演", "创新创业", "互联网+", "挑战杯", "职业规划", "社会效益", "痛点", "评委"
    ),
    "03_business_bp": (
        "商业计划书", "BP", "融资", "投资人", "市场规模", "商业模式", "毛利", "ROI", "客户方案", "报价", "营收"
    ),
    "04_workplace_report": (
        "述职", "复盘", "季度", "Q1", "Q2", "Q3", "Q4", "KPI", "OKR", "汇报", "下阶段计划", "周报"
    ),
}

AUDIENCE_MAP = {
    "投资人": "03_business_bp",
    "客户": "03_business_bp",
    "导师": "01_engineering_defense",
    "评审": "01_engineering_defense",
    "评委": "02_competition_pitch",
    "领导": "04_workplace_report",
}


def route_primary_profile(brief_text: str, explicit_audience: str | None = None) -> dict:
    """Lock a single primary ppt_type while recording any secondary hybrid traits."""
    scores = {
        pid: sum(1 for kw in kws if kw.lower() in brief_text.lower())
        for pid, kws in PROFILE_KEYWORDS.items()
    }
    primary = max(scores, key=lambda k: scores[k])
    if scores[primary] == 0:
        primary = "03_business_bp"

    if explicit_audience:
        for aud_kw, target_pid in AUDIENCE_MAP.items():
            if aud_kw in explicit_audience:
                primary = target_pid
                break

    secondary_traits = [pid for pid, sc in sorted(scores.items(), key=lambda x: -x[1]) if pid != primary and sc > 0]
    return {
        "primary_profile": primary,
        "secondary_traits": secondary_traits,
        "is_hybrid": len(secondary_traits) > 0,
        "scores": scores,
    }


def select_slide_archetype(spec: dict, recent_layouts: list[str]) -> str:
    """Pick optimal slide archetype by semantic content while avoiding adjacent layout repetition."""
    if spec.get("role") in ("cover", "section", "ending"):
        return spec["role"]

    explicit = spec.get("layout")
    if explicit:
        chosen = explicit
    elif spec.get("table") or spec.get("chart"):
        chosen = "data_evidence"
    elif spec.get("kpis"):
        chosen = "kpi_hero"
    elif spec.get("columns"):
        chosen = "2col_compare"
    elif spec.get("flow_steps"):
        chosen = "diagram_flow"
    elif spec.get("items"):
        chosen = "4grid_matrix"
    elif spec.get("cards"):
        chosen = "3cards"
    else:
        txt = " ".join([spec.get("title", "")] + [str(p) for p in spec.get("points", [])])
        if any(k in txt for k in ("对比", "优势", "传统", "vs", "VS")):
            chosen = "2col_compare"
        elif any(k in txt for k in ("阶段", "流程", "工序", "路线", "步骤")):
            chosen = "diagram_flow"
        elif any(k in txt for k in ("%", "倍", "元", "天", "降本", "提升")):
            chosen = "kpi_hero"
        else:
            chosen = "3cards"

    # Rhythm controller: prevent two consecutive content slides from using the exact same layout
    if recent_layouts and recent_layouts[-1] == chosen:
        fallbacks = {
            "3cards": "4grid_matrix",
            "4grid_matrix": "3cards",
            "2col_compare": "3cards",
            "diagram_flow": "3cards",
            "kpi_hero": "3cards",
            "data_evidence": "kpi_hero",
        }
        alt = fallbacks.get(chosen)
        if alt and not (alt == "data_evidence" and not (spec.get("table") or spec.get("chart"))):
            # Only switch structural layout when compatible data exists or convert points cleanly
            if alt == "4grid_matrix" and spec.get("cards") and len(spec["cards"]) >= 3:
                pass
            elif chosen in ("3cards", "4grid_matrix") and spec.get("points"):
                chosen = alt

    return chosen


def plan_hybrid_deck(brief_text: str, outline_slides: list[dict], explicit_audience: str | None = None) -> dict:
    """Lock primary profile, assign varied slide archetypes with rhythm control, and return full plan."""
    routing = route_primary_profile(brief_text, explicit_audience=explicit_audience)
    recent: list[str] = []
    planned_slides = []

    for idx, slide in enumerate(outline_slides, start=1):
        s_copy = dict(slide)
        archetype = select_slide_archetype(s_copy, recent)
        if archetype not in ("cover", "section", "ending"):
            s_copy["layout"] = archetype
            recent.append(archetype)
        planned_slides.append(s_copy)

    return {
        "routing": routing,
        "layout_sequence": recent,
        "outline": planned_slides,
    }


if __name__ == "__main__":
    sample_brief = "新能源汽车液冷端板 CNC 加工台架实测与 DFM 工艺规范，面向投资人做商业计划书融资汇报，涵盖市场规模、ROI 与三阶段交付路线。"
    sample_outline = [
        {"role": "cover", "title": "高导热液冷端板 CNC 制造商业计划书", "subtitle": "技术实测壁垒与规模化融资方案"},
        {"role": "section", "section_num": "01", "title": "技术验证与商业机会", "subtitle": "工科硬核指标 × 商业化落地"},
        {"title": "分级 DFM 工艺对比证明本方案综合最优", "columns": [
            {"heading": "传统压铸开模", "points": ["开模周期 45 天", "改型返工成本高"]},
            {"heading": "一体化 CNC + DFM", "points": ["5 天首件交付", "单件工时降 32%"]},
        ]},
        {"title": "台架实测与批量成本对比", "table": [["指标", "基线", "本方案"], ["打样", "45天", "5天"]],
         "chart": {"categories": ["周期(天)", "最高温(℃)"], "series": [("基线", (45, 44.8)), ("本方案", (5, 38.6))]}},
        {"title": "核心量化战果与融资亮点", "kpis": [
            {"value": "45天→5天", "label": "打样提速", "detail": "免开模三轴直出"},
            {"value": "-32%", "label": "单件工时", "detail": "四项 DFM 规范落地"},
            {"value": "40%–60%", "label": "批量降本", "detail": "20–50 件摊薄 NRE"},
        ], "takeaway": "兼顾工科可制造性壁垒与清晰小批量盈利模型"},
        {"title": "三阶段融资与供应链落地路线", "points": [
            "第 1 阶段：完成车企台架认证与种子轮融资",
            "第 2 阶段：沉淀 10 套标准化 CNC 宏模板",
            "第 3 阶段：联合长三角外协厂规模交付",
        ]},
        {"role": "ending", "title": "感谢各位投资人聆听", "subtitle": "欢迎洽谈融资与技术合作"},
    ]
    res = plan_hybrid_deck(sample_brief, sample_outline, explicit_audience="投资人")
    print(json.dumps({"routing": res["routing"], "layout_sequence": res["layout_sequence"]}, ensure_ascii=False, indent=2))
