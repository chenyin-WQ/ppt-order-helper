"""strip_master_shell: Strip industry photos/logos from high-craft designer PPTXs into clean reusable shells."""
import json
import pathlib
import sys
from PIL import Image, ImageDraw
from pptx import Presentation

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
sys.path.insert(0, str(ROOT / "frontend_delivery" / "04_renderer" / "template_clone_patch"))

from template_cloner import clone_and_fill_deck, inspect_template_slots

SHELLS_DIR = pathlib.Path(__file__).resolve().parent / "designer_masters"


def _make_clean_tech_backdrop(out_png: pathlib.Path, w: int = 1280, h: int = 720,
                              c_top=(10, 32, 82), c_bot=(24, 82, 198)) -> pathlib.Path:
    """Create a smooth diagonal tech-blue gradient backdrop without any building/industry photos."""
    im = Image.new("RGB", (w, h))
    dr = ImageDraw.Draw(im)
    for y in range(h):
        t = y / max(1, h - 1)
        r = int(c_top[0] * (1 - t) + c_bot[0] * t)
        g = int(c_top[1] * (1 - t) + c_bot[1] * t)
        b = int(c_top[2] * (1 - t) + c_bot[2] * t)
        dr.line([(0, y), (w, y)], fill=(r, g, b))
    # Subtle geometric tech grid lines
    for gx in range(0, w, 160):
        dr.line([(gx, 0), (gx, h)], fill=(45, 110, 220), width=1)
    for gy in range(0, h, 160):
        dr.line([(0, gy), (w, gy)], fill=(45, 110, 220), width=1)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    im.save(str(out_png), "PNG")
    return out_png


def _make_neutral_slot_card(out_png: pathlib.Path, w: int = 480, h: int = 320) -> pathlib.Path:
    """Create a clean dark-blue frosted placeholder card for stripped content photo slots."""
    im = Image.new("RGBA", (w, h), (15, 39, 88, 210))
    dr = ImageDraw.Draw(im)
    dr.rounded_rectangle([4, 4, w - 5, h - 5], radius=16, outline=(56, 189, 248, 220), width=4)
    dr.line([(24, h // 2), (w - 24, h // 2)], fill=(56, 189, 248, 80), width=2)
    out_png.parent.mkdir(parents=True, exist_ok=True)
    im.save(str(out_png), "PNG")
    return out_png


def build_tech_blue_shell() -> dict:
    """Strip 10-高空外墙清洁无人机.pptx [1,2,4,6,7,22] into a clean, zero-industry-clutter designer shell."""
    src_pptx = pathlib.Path(r"d:\ppt制作\A113：创新创赛\01-主图款\10-高空外墙清洁无人机.pptx")
    if not src_pptx.exists():
        raise FileNotFoundError(f"Source template not found: {src_pptx}")

    SHELLS_DIR.mkdir(parents=True, exist_ok=True)
    bg_png = _make_clean_tech_backdrop(SHELLS_DIR / "_assets" / "tech_blue_bg.png")
    slot_png = _make_neutral_slot_card(SHELLS_DIR / "_assets" / "neutral_slot.png")
    gear_png = ROOT / "frontend_delivery" / "04_renderer" / "template_clone_patch" / "icons" / "engineering_gear.png"

    # Strip industry photos/logos/calligraphy while preserving glowing rings, gradients, charts, tables, and display fonts
    strip_plans = [
        {
            "template_slide_idx": 1,
            "replacements": {
                "第八届中国国际": "[顶部项目归属]",
                "Clean Angel": "[ENG TAG]",
                "高空外墙清洁无人机": "[封面主标题]",
                "——高空清洁行业先行者": "[封面副标题]",
                "高教主赛道": "[团队 / 部门信息]",
                "负责人：": "[日期 / 备注]",
            },
            "remove_image_indices": [1, 3, 4],
            "image_replacements": {
                0: str(bg_png),
                2: str(gear_png),
                5: str(slot_png),
            },
        },
        {
            "template_slide_idx": 2,
            "replacements": {
                "1.1 项目背景": "[1.1 页眉标题]",
                "2016年已现行业发展拐点": "[要点卡片 1]",
                "我国建筑墙行业始终保持": "[要点卡片 2]",
                "中国建筑幕墙工程总产值正在稳步增长": "[底部核心结论]",
                "突破5000亿元": "[要点卡片 3]",
            },
            "remove_image_indices": [0],
        },
        {
            "template_slide_idx": 4,
            "replacements": {
                "1.3 项目背景": "[1.2 四宫格页眉]",
                "清洁人员工作危险大": "[卡片 01 标题]",
                "仅依靠安全绳悬挂": "[卡片 01 正文]",
                "高空清洁行业规范不健全": "[卡片 02 标题]",
                "行业内对绳索的强度": "[卡片 02 正文]",
                "传统外墙清洁成本高": "[卡片 03 标题]",
                "市场价格在大城市": "[卡片 03 正文]",
                "清洁效果不佳": "[卡片 04 标题]",
                "污垢的种类": "[卡片 04 正文]",
                "强烈的需求冲突之下": "[底部总结横幅]",
            },
            # Keep glowing center ring (0), replace 4 corner photos (1..4) with neutral slots or remove logo
            "image_replacements": {
                0: str(gear_png),
                1: str(slot_png),
                2: str(slot_png),
                3: str(slot_png),
                4: str(slot_png),
            },
        },
        {
            "template_slide_idx": 6,
            "replacements": {
                "2.2 项目介绍": "[2.1 方案页眉]",
                "国内首创高层建筑": "[方案 01 标题]",
                "项目组自主研发": "[方案 01 正文]",
                "首创大容量承载": "[方案 02 标题]",
                "最大起飞重量18kg": "[方案 02 正文]",
                "首创适配于无人机": "[方案 03 标题]",
                "超声波震动辅助": "[方案 03 正文]",
                "独创“蜜蜂采蜜法”": "[方案 04 标题]",
                "高精度悬停": "[方案 04 正文]",
            },
            "image_replacements": {
                0: str(gear_png),
                1: str(slot_png),
                2: str(slot_png),
                3: str(slot_png),
                4: str(slot_png),
                5: str(slot_png),
                6: str(slot_png),
                7: str(slot_png),
            },
        },
        {
            "template_slide_idx": 7,
            "replacements": {
                "2.3 项目介绍": "[2.2 对比页眉]",
                "目前前高空清洁市场常见机器比较": "[表格标题]",
                "成本低": "[左侧优势要点]",
                "独创超声波": "[右侧优势要点]",
                "Clean Angel": "[中心徽章结论]",
            },
            "image_replacements": {
                2: str(gear_png),
            },
        },
        {
            "template_slide_idx": 22,
            "replacements": {
                "Clean Angel": "感谢审阅",
            },
            "remove_image_indices": [1, 2, 3, 4, 6],
            "image_replacements": {
                0: str(bg_png),
                5: str(gear_png),
            },
        },
    ]

    out_pptx = SHELLS_DIR / "tech_blue_shell.pptx"
    res = clone_and_fill_deck(src_pptx, strip_plans, out_pptx)
    slots_meta = inspect_template_slots(out_pptx)
    meta_path = SHELLS_DIR / "tech_blue_shell_slots.json"
    meta_path.write_text(json.dumps(slots_meta, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"shell_pptx": str(out_pptx), "slots_json": str(meta_path), "clone_res": res}


if __name__ == "__main__":
    print(json.dumps(build_tech_blue_shell(), ensure_ascii=False, indent=2))
