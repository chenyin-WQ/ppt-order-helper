"""01_code_checks: Deterministic quality gate for generated PPTX decks."""
import json
import pathlib
import sys
from pptx import Presentation

ROOT = pathlib.Path(__file__).resolve().parents[3]
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "04_ooxml_integrity_patch"))
from ooxml_check import check_ooxml_integrity


def check_pptx_deck(pptx_path: pathlib.Path, ppt_type: str, expected_slides: int | None = None) -> dict:
    metrics_path = ROOT / "frontend_delivery" / "02_profiles" / ppt_type / "metrics.json"
    metrics = json.loads(metrics_path.read_text(encoding="utf-8"))
    issues = check_ooxml_integrity(pptx_path)
    if issues:
        return {"status": "FAIL", "pptx": str(pptx_path), "ppt_type": ppt_type, "slide_count": 0, "issues": issues}
    prs = Presentation(str(pptx_path))
    sw, sh = prs.slide_width, prs.slide_height
    tolerance_x, tolerance_y = int(sw * 0.01), int(sh * 0.01)

    issues = []
    if expected_slides is not None and len(prs.slides) != expected_slides:
        issues.append(f"Slide count mismatch: got {len(prs.slides)}, expected {expected_slides}")

    banned_phrases = ("以此类推", "其余同上", "其余页同理", "完整内容略")
    for idx, slide in enumerate(prs.slides, start=1):
        for sh_obj in slide.shapes:
            if sh_obj.left < -tolerance_x:
                issues.append(f"Slide {idx}: shape exceeds left boundary")
            if sh_obj.top < -tolerance_y:
                issues.append(f"Slide {idx}: shape exceeds top boundary")
            if sh_obj.left + sh_obj.width > sw + tolerance_x:
                issues.append(f"Slide {idx}: shape exceeds right boundary")
            if sh_obj.top + sh_obj.height > sh + tolerance_y:
                issues.append(f"Slide {idx}: shape exceeds bottom boundary")
            if sh_obj.has_text_frame:
                txt = sh_obj.text_frame.text.strip()
                for bp in banned_phrases:
                    if bp in txt:
                        issues.append(f"Slide {idx}: lazy placeholder phrase '{bp}' detected")

    return {
        "status": "PASS" if not issues else "FAIL",
        "pptx": str(pptx_path),
        "ppt_type": ppt_type,
        "slide_count": len(prs.slides),
        "issues": issues,
    }


if __name__ == "__main__":
    import sys
    if len(sys.argv) >= 3:
        res = check_pptx_deck(pathlib.Path(sys.argv[1]), sys.argv[2])
        print(json.dumps(res, ensure_ascii=False, indent=2))
        if res["status"] != "PASS":
            raise SystemExit(1)
