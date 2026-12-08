"""Fast smoke tests for GroupShape recursion, coordinate bounds, and skeleton JSONL."""
import json
import pathlib
import sys
from tempfile import TemporaryDirectory
from pptx import Presentation
from pptx.util import Inches

ROOT = pathlib.Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "frontend_delivery" / "03_extractors"))
from shape_utils import iter_leaf_shapes


def test_group_recursion_not_empty():
    sample = pathlib.Path(r"d:\ppt制作\A113：创新创赛\01-主图款\03-薪火谣.pptx")
    if not sample.exists():
        print("SKIP: sample file not found")
        return
    prs = Presentation(str(sample))
    top_cnt = sum(len(s.shapes) for s in prs.slides)
    leaf_cnt = sum(1 for s in prs.slides for _ in iter_leaf_shapes(s.shapes))
    assert leaf_cnt >= top_cnt, f"Recursion bug! leaf_cnt={leaf_cnt} < top_cnt={top_cnt}"
    assert leaf_cnt >= 1000, f"Unexpectedly low leaf_cnt={leaf_cnt} on 03-薪火谣.pptx"


def test_skeleton_bounds():
    skel_path = ROOT / "backend_kb_ops" / "01_ingestor" / "staging" / "extracted_skeletons.jsonl"
    assert skel_path.exists(), "extracted_skeletons.jsonl missing"
    lines = skel_path.read_text(encoding="utf-8").splitlines()
    assert len(lines) == 349, f"Expected 349 slides, got {len(lines)}"
    for idx, ln in enumerate(lines, start=1):
        d = json.loads(ln)
        for ts in d["text_slots"]:
            assert -0.2 <= ts["left_ratio"] <= 1.2, f"Line {idx} left_ratio OOB: {ts}"
            assert -0.2 <= ts["top_ratio"] <= 1.2, f"Line {idx} top_ratio OOB: {ts}"


def test_delivery_uses_current_checkout():
    batch_dir = ROOT / "frontend_delivery" / "04_renderer" / "batch_expand"
    sys.path.insert(0, str(batch_dir))
    import render_deck

    # Before the fix, a worktree could silently import the author's installed copy.
    expected_gate = ROOT / "frontend_delivery" / "05_gate" / "01_code_checks" / "gate_check.py"
    assert pathlib.Path(render_deck.check_pptx_deck.__code__.co_filename).resolve() == expected_gate


def test_gate_reports_all_four_boundaries():
    batch_dir = ROOT / "frontend_delivery" / "04_renderer" / "batch_expand"
    sys.path.insert(0, str(batch_dir))
    from render_deck import check_pptx_deck

    with TemporaryDirectory() as tmp:
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(1), Inches(1))
        path = pathlib.Path(tmp) / "bounds.pptx"
        deck.save(path)
        profile = "01_engineering_defense"
        assert check_pptx_deck(path, profile)["status"] == "PASS"

        slide.shapes.add_textbox(Inches(-0.5), Inches(-0.5), Inches(1), Inches(1))
        slide.shapes.add_textbox(deck.slide_width - Inches(0.5), deck.slide_height - Inches(0.5),
                                 Inches(1), Inches(1))
        deck.save(path)
        result = check_pptx_deck(path, profile)
        assert result["status"] == "FAIL"
        assert set(result["issues"]) == {
            f"Slide 1: shape exceeds {edge} boundary"
            for edge in ("left", "top", "right", "bottom")
        }


if __name__ == "__main__":
    test_group_recursion_not_empty()
    test_skeleton_bounds()
    test_delivery_uses_current_checkout()
    test_gate_reports_all_four_boundaries()
    print("SMOKE_TESTS_PASS")
