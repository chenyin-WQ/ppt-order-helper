"""03_vlm_judge: PPTEval-style visual + geometric audit and max-3-round auto-fix feedback loop."""
import json
import pathlib
import sys
from PIL import Image, ImageStat
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Pt

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
sys.path.insert(0, str(ROOT / "frontend_delivery" / "03_extractors"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "02_render_to_png"))

from shape_utils import iter_leaf_shapes
from export_png import export_pptx_to_pngs


VLM_RUBRIC_PROMPT = """你是一位商业级 PPT 视觉裁判（PPTEval Rubric）。请逐页检查导出的 PNG 截图并按 JSON 返回：
- 检查项 1（零重叠）：文字是否压住其他文字、卡片边框或前景主图？
- 检查项 2（无截断）：标题/正文是否被框体裁切或别扭断行？
- 检查项 3（对比度）：深浅底色上的文字是否一眼清晰可读？
- 检查项 4（留白与对齐）：整体留白是否均衡，无大面积死白或拥挤？
输出格式：{"slide_idx": 1, "status": "PASS|FAIL", "score": 0-100, "issues": [...]}"""


def _overlap_area(a, b) -> int:
    ax0, ay0, ax1, ay1 = a
    bx0, by0, bx1, by1 = b
    iw = max(0, min(ax1, bx1) - max(ax0, bx0))
    ih = max(0, min(ay1, by1) - max(ay0, by0))
    return iw * ih


def audit_pptx_layout(pptx_path: pathlib.Path, png_dir: pathlib.Path | None = None) -> dict:
    """Audit each slide for text-text overlaps, text-image overlaps, overflow, and PNG contrast."""
    prs = Presentation(str(pptx_path))
    sw, sh = prs.slide_width, prs.slide_height
    slides_report = []

    for idx, slide in enumerate(prs.slides, start=1):
        issues = []
        fix_actions = []
        text_boxes = []
        fg_images = []

        for _, sh_obj, l, t, w, h in iter_leaf_shapes(slide.shapes):
            if getattr(sh_obj, "name", "") == "__PPT_ORDER_WATERMARK__":
                continue
            if sh_obj.shape_type == MSO_SHAPE_TYPE.PICTURE:
                if w < sw * 0.82 and w > sw * 0.14 and h > sh * 0.14:
                    fg_images.append((l, t, l + w, t + h))
            if sh_obj.has_text_frame and sh_obj.text_frame.text.strip():
                txt = sh_obj.text_frame.text.strip()
                text_boxes.append((sh_obj, (l, t, l + w, t + h), txt))

                # Boundary check
                if l + w > sw + int(sw * 0.015) or t + h > sh + int(sh * 0.015):
                    issues.append(f"文本框越界: '{txt[:12]}'")
                    fix_actions.append({"type": "shrink_font", "text_prefix": txt[:12], "factor": 0.88})

                # Font overflow risk check (rough EMU-to-char capacity check)
                pt_est = 16.0
                for p in sh_obj.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.size is not None:
                            pt_est = r.font.size.pt
                            break
                    break
                w_pt = w / 12700.0
                h_pt = h / 12700.0
                chars_per_line = max(1.0, w_pt / max(8.0, pt_est * 0.95))
                est_lines = max(len(txt.split("\n")), len(txt) / chars_per_line)
                max_lines = max(1.0, h_pt / max(10.0, pt_est * 1.25))
                if est_lines > max_lines * 1.35 and len(txt) > 12:
                    issues.append(f"文本可能溢出或折行过多: '{txt[:12]}'")
                    fix_actions.append({"type": "shrink_font", "text_prefix": txt[:12], "factor": 0.86})

        # Pairwise text-text overlap
        for i in range(len(text_boxes)):
            for j in range(i + 1, len(text_boxes)):
                _, box_a, txt_a = text_boxes[i]
                _, box_b, txt_b = text_boxes[j]
                area = _overlap_area(box_a, box_b)
                min_area = max(1, min((box_a[2]-box_a[0])*(box_a[3]-box_a[1]), (box_b[2]-box_b[0])*(box_b[3]-box_b[1])))
                if area / min_area > 0.25:
                    issues.append(f"文本重叠: '{txt_a[:10]}' 与 '{txt_b[:10]}'")
                    fix_actions.append({"type": "nudge_down", "text_prefix": txt_b[:10], "shift_emu": 140000})

        # Text vs foreground image overlap
        for _, box_t, txt in text_boxes:
            t_area = max(1, (box_t[2] - box_t[0]) * (box_t[3] - box_t[1]))
            for box_img in fg_images:
                if _overlap_area(box_t, box_img) / t_area > 0.22:
                    issues.append(f"文字压图: '{txt[:12]}' 与前景图重叠")
                    fix_actions.append({"type": "clamp_width", "text_prefix": txt[:12], "img_left": box_img[0]})

        # Optional PNG visual contrast check
        if png_dir:
            png_p = png_dir / f"slide_{idx:02d}.png"
            if png_p.exists():
                im = Image.open(png_p).convert("L")
                w_px, h_px = im.size
                center_crop = im.crop((int(w_px * 0.2), int(h_px * 0.2), int(w_px * 0.8), int(h_px * 0.8)))
                stddev = ImageStat.Stat(center_crop).stddev[0]
                if stddev < 16.0:
                    issues.append(f"中心区域对比度偏低 (stddev={stddev:.1f} < 16.0)")
                    fix_actions.append({"type": "brighten_text", "rgb": [255, 255, 255]})

        score = max(40, 100 - len(issues) * 15)
        slides_report.append({
            "slide_idx": idx,
            "status": "PASS" if not issues else "FAIL",
            "score": score,
            "issues": issues,
            "fix_actions": fix_actions,
        })

    failed = [s for s in slides_report if s["status"] == "FAIL"]
    return {
        "overall_status": "PASS" if not failed else "FAIL",
        "total_slides": len(slides_report),
        "failed_slides": [s["slide_idx"] for s in failed],
        "slides": slides_report,
    }


def apply_auto_fixes(pptx_path: pathlib.Path, out_pptx: pathlib.Path, audit_report: dict) -> int:
    """Apply deterministic layout/font/contrast fixes for FAIL slides."""
    prs = Presentation(str(pptx_path))
    by_idx = {s["slide_idx"]: s for s in audit_report["slides"]}
    applied = 0

    for idx, slide in enumerate(prs.slides, start=1):
        rep = by_idx.get(idx)
        if not rep or rep["status"] == "PASS":
            continue
        for act in rep["fix_actions"]:
            atype = act["type"]
            for _, sh_obj, l, _, w, _ in iter_leaf_shapes(slide.shapes):
                if not (sh_obj.has_text_frame and sh_obj.text_frame.text.strip()):
                    continue
                txt = sh_obj.text_frame.text.strip()
                if atype == "brighten_text":
                    rgb = act.get("rgb", [255, 255, 255])
                    for p in sh_obj.text_frame.paragraphs:
                        for r in p.runs:
                            r.font.color.rgb = RGBColor(rgb[0], rgb[1], rgb[2])
                    applied += 1
                elif txt.startswith(act.get("text_prefix", "__NONE__")):
                    if atype == "shrink_font":
                        factor = act.get("factor", 0.88)
                        for p in sh_obj.text_frame.paragraphs:
                            for r in p.runs:
                                if r.font.size is not None:
                                    r.font.size = Pt(max(10.0, round(r.font.size.pt * factor, 1)))
                        applied += 1
                    elif atype == "nudge_down":
                        sh_obj.top = sh_obj.top + act.get("shift_emu", 140000)
                        applied += 1
                    elif atype == "clamp_width":
                        safe_w = max(int(w * 0.5), act["img_left"] - l - 150000)
                        if safe_w < w:
                            sh_obj.width = safe_w
                            applied += 1

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    return applied


def run_judge_loop(pptx_path: pathlib.Path, work_dir: pathlib.Path, max_rounds: int = 3) -> dict:
    """Run export -> audit -> auto-fix loop up to max_rounds (default 3)."""
    work_dir.mkdir(parents=True, exist_ok=True)
    cur_pptx = pptx_path
    history = []

    for rnd in range(1, max_rounds + 1):
        png_dir = work_dir / f"round_{rnd}_pngs"
        export_pptx_to_pngs(cur_pptx, png_dir)
        report = audit_pptx_layout(cur_pptx, png_dir)
        history.append({
            "round": rnd,
            "overall_status": report["overall_status"],
            "failed_slides": report["failed_slides"],
        })
        if report["overall_status"] == "PASS" or rnd == max_rounds:
            return {
                "final_status": report["overall_status"],
                "rounds_run": rnd,
                "final_pptx": str(cur_pptx),
                "final_png_dir": str(png_dir),
                "history": history,
                "final_report": report,
            }
        next_pptx = work_dir / f"round_{rnd}_fixed.pptx"
        apply_auto_fixes(cur_pptx, next_pptx, report)
        cur_pptx = next_pptx

    return {"final_status": "FAIL", "rounds_run": max_rounds, "history": history}


if __name__ == "__main__":
    if len(sys.argv) >= 3:
        res = run_judge_loop(pathlib.Path(sys.argv[1]), pathlib.Path(sys.argv[2]))
        print(json.dumps({"final_status": res["final_status"], "rounds_run": res["rounds_run"], "history": res["history"]}, ensure_ascii=False, indent=2))
