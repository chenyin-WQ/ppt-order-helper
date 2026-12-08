"""Fast smoke tests for GroupShape recursion, coordinate bounds, and skeleton JSONL."""
import json
import pathlib
import sys
from pptx import Presentation

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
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


if __name__ == "__main__":
    test_group_recursion_not_empty()
    test_skeleton_bounds()
    print("SMOKE_TESTS_PASS")
