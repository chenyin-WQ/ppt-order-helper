"""01_code_checks: Deterministic quality gate for generated PPTX decks."""
import json
import math
import pathlib
import unicodedata
import sys
from pptx import Presentation

ROOT = pathlib.Path(__file__).resolve().parents[3]
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "04_ooxml_integrity_patch"))
from ooxml_check import check_ooxml_integrity


def _text_may_overflow(frame, width, height) -> bool:
    """Screen for obvious overflow in directly styled text; verify in the target renderer."""
    width_pt = width.pt - frame.margin_left.pt - frame.margin_right.pt
    height_pt = height.pt - frame.margin_top.pt - frame.margin_bottom.pt
    needed_pt = 0.0
    for paragraph in frame.paragraphs:
        sizes = [run.font.size.pt for run in paragraph.runs if run.font.size is not None]
        if not sizes:
            continue
        size = max(sizes)
        for line in paragraph.text.splitlines() or [""]:
            units = sum(1.0 if unicodedata.east_asian_width(ch) in ("W", "F") else 0.55 for ch in line)
            lines = max(1, math.ceil(units * size / max(1, width_pt)))
            needed_pt += lines * size
    return needed_pt > height_pt


def check_pptx_deck(
    pptx_path: pathlib.Path, ppt_type: str, expected_slides: int | None = None, *,
    final_delivery: bool = False,
) -> dict:
    metrics_path = ROOT / "frontend_delivery" / "02_profiles" / ppt_type / "metrics.json"
    if not metrics_path.is_file():
        raise ValueError(f"Unknown PPT type: {ppt_type}")
    issues = check_ooxml_integrity(pptx_path)
    if issues:
        return {"status": "FAIL", "pptx": str(pptx_path), "ppt_type": ppt_type, "slide_count": 0, "issues": issues}
    prs = Presentation(str(pptx_path))
    sw, sh = prs.slide_width, prs.slide_height

    issues = []
    if expected_slides is not None and len(prs.slides) != expected_slides:
        issues.append(f"Slide count mismatch: got {len(prs.slides)}, expected {expected_slides}")

    banned_phrases = ("以此类推", "其余同上", "其余页同理", "完整内容略")
    if final_delivery:
        banned_phrases += ("[ 视觉证据位 ]", "[待补充]")
    for idx, slide in enumerate(prs.slides, start=1):
        for sh_obj in slide.shapes:
            if sh_obj.left < -int(sw * 0.01):
                issues.append(f"Slide {idx}: shape exceeds left boundary")
            if sh_obj.top < -int(sh * 0.01):
                issues.append(f"Slide {idx}: shape exceeds top boundary")
            if sh_obj.left + sh_obj.width > sw + int(sw * 0.01):
                issues.append(f"Slide {idx}: shape exceeds right boundary")
            if sh_obj.top + sh_obj.height > sh + int(sh * 0.01):
                issues.append(f"Slide {idx}: shape exceeds bottom boundary")
            if sh_obj.has_text_frame:
                txt = sh_obj.text_frame.text.strip()
                if final_delivery and txt and _text_may_overflow(sh_obj.text_frame, sh_obj.width, sh_obj.height):
                    issues.append(f"Slide {idx}: possible text overflow in {sh_obj.name!r}")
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
