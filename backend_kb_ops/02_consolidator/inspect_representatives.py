"""Inspect exact metrics, colors, and PNG previews for the 9 canonical representative slides."""
import json
import pathlib
import sys
from pptx import Presentation

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "02_render_to_png"))
from export_png import _pillow_render_slide

SRC_DIR = pathlib.Path(r"d:\ppt制作\A113：创新创赛\01-主图款")
CANON_PATH = ROOT / "backend_kb_ops" / "02_consolidator" / "canonical_templates.json"
REPORT_PATH = ROOT / "backend_kb_ops" / "01_ingestor" / "staging" / "batch_a113_report.json"
OUT_PREVIEWS = ROOT / "backend_kb_ops" / "02_consolidator" / "_rep_previews"


def main():
    canons = json.loads(CANON_PATH.read_text(encoding="utf-8"))["templates"]
    report = json.loads(REPORT_PATH.read_text(encoding="utf-8"))
    by_file = {f["filename"]: f["slides"] for f in report["files"]}
    prs_cache = {}

    OUT_PREVIEWS.mkdir(parents=True, exist_ok=True)
    for c in canons:
        fn, pstr = c["best_source"].split("#p")
        pidx = int(pstr)
        s = by_file[fn][pidx - 1]
        g = s["geometry_and_text"]
        a = s["aesthetics_and_color"]
        im = s["image_and_visual"]
        cols = [x["hex"] for x in a["top_colors"]]

        if fn not in prs_cache:
            prs_cache[fn] = Presentation(str(SRC_DIR / fn))
        prs = prs_cache[fn]
        out_png = OUT_PREVIEWS / f"{c['cluster_role']}.png"
        _pillow_render_slide(prs.slides[pidx - 1], prs.slide_width, prs.slide_height, out_png)

        print(
            f"{c['cluster_role']} | {c['best_source']} | merged={c['merged_from_slides']} | "
            f"title={g['title_sample']!r} | pt={g['title_pt']}/{g['body_pt']} | "
            f"ws={g['fg_whitespace_ratio']} | txt={g['text_box_count']} | "
            f"tbl={g['tables_count']} | cht={g['charts_count']} | "
            f"img={im['image_count']}(cov={im['total_image_coverage']}) | colors={cols}"
        )


if __name__ == "__main__":
    main()
