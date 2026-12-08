"""Batch runner: extract metrics, compute empirical medians, and export clean layout skeletons."""
import json
import pathlib
import statistics
import sys
from pptx import Presentation

BASE = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))
sys.path.insert(0, str(BASE / "01_geometry_and_text"))
sys.path.insert(0, str(BASE / "02_aesthetics_and_color"))
sys.path.insert(0, str(BASE / "03_image_and_visual"))

from watermark_detector import detect_deck_watermarks
from extract_geo_text import extract_slide_geo_text
from extract_aesthetics import extract_slide_aesthetics
from extract_images import extract_slide_images


def _classify_substyle(avg_img_cov: float, avg_chars: float) -> str:
    if avg_img_cov >= 0.60:
        return "visual_immersive"
    if avg_chars >= 80.0:
        return "tech_dense"
    return "minimalist"


def analyze_folder(src_dir: pathlib.Path, out_json: pathlib.Path, out_skeletons: pathlib.Path, ppt_type: str = "02_competition_pitch"):
    files = sorted(src_dir.glob("*.pptx"))
    report = {"ppt_type": ppt_type, "file_count": len(files), "files": []}
    skeleton_lines = []

    all_ws, all_chars, all_hierarchy, all_img_cov = [], [], [], []

    for f in files:
        prs = Presentation(str(f))
        sw, sh = prs.slide_width, prs.slide_height
        total_slides = len(prs.slides)
        wm_info = detect_deck_watermarks(prs)
        slides_data = []

        for idx, slide in enumerate(prs.slides, start=1):
            geo = extract_slide_geo_text(slide, sw, sh, idx, total_slides, wm_texts=wm_info["wm_texts"])
            raw_tbs = geo.pop("text_boxes")
            aes = extract_slide_aesthetics(slide, raw_tbs)
            img = extract_slide_images(slide, sw, sh, wm_img_hashes=wm_info["wm_img_hashes"])
            slides_data.append({
                "slide_index": idx,
                "geometry_and_text": geo,
                "aesthetics_and_color": aes,
                "image_and_visual": img,
            })

            all_ws.append(geo["fg_whitespace_ratio"])
            all_chars.append(geo["total_chars"])
            if geo["hierarchy_ratio"] > 0:
                all_hierarchy.append(geo["hierarchy_ratio"])
            all_img_cov.append(img["total_image_coverage"])

            major_imgs = sum(1 for sl in img["slots"] if 0.015 <= sl["coverage_ratio"] < 0.70)
            icon_imgs = sum(1 for sl in img["slots"] if sl["coverage_ratio"] < 0.015)
            skel = {
                "source_file": f.name,
                "slide_index": idx,
                "ppt_type": ppt_type,
                "slide_role": geo["slide_role"],
                "title_sample": geo["title_sample"],
                "fg_whitespace_ratio": geo["fg_whitespace_ratio"],
                "tables_count": geo["tables_count"],
                "charts_count": geo["charts_count"],
                "text_slots": [
                    {
                        "left_ratio": round(tb["left_px"] / (sw / 914400 * 96), 3),
                        "top_ratio": round(tb["top_px"] / (sh / 914400 * 96), 3),
                        "width_ratio": round(tb["width_px"] / (sw / 914400 * 96), 3),
                        "height_ratio": round(tb["height_px"] / (sh / 914400 * 96), 3),
                    }
                    for tb in raw_tbs
                ],
                "image_slots_count": img["image_count"],
                "major_image_count": major_imgs,
                "icon_count": icon_imgs,
                "total_image_coverage": img["total_image_coverage"],
            }
            skeleton_lines.append(json.dumps(skel, ensure_ascii=False))

        avg_ws = round(sum(s["geometry_and_text"]["fg_whitespace_ratio"] for s in slides_data) / max(1, total_slides), 3)
        avg_img_cov = round(sum(s["image_and_visual"]["total_image_coverage"] for s in slides_data) / max(1, total_slides), 3)
        clash_slides = sum(1 for s in slides_data if s["aesthetics_and_color"]["multi_hue_clash"])
        unsafe_overlap_slides = sum(1 for s in slides_data if any(sl["unsafe_text_overlap"] for sl in s["image_and_visual"]["slots"]))
        avg_chars = round(sum(s["geometry_and_text"]["total_chars"] for s in slides_data) / max(1, total_slides), 1)
        total_tables = sum(s["geometry_and_text"]["tables_count"] for s in slides_data)
        total_charts = sum(s["geometry_and_text"]["charts_count"] for s in slides_data)
        substyle = _classify_substyle(avg_img_cov, avg_chars)

        file_entry = {
            "filename": f.name,
            "slide_count": total_slides,
            "substyle": substyle,
            "summary": {
                "avg_fg_whitespace_ratio": avg_ws,
                "avg_image_coverage": avg_img_cov,
                "avg_chars_per_slide": avg_chars,
                "total_tables": total_tables,
                "total_charts": total_charts,
                "multi_hue_clash_slides": clash_slides,
                "unsafe_text_over_img_slides": unsafe_overlap_slides,
            },
            "slides": slides_data,
        }
        report["files"].append(file_entry)
        s = file_entry["summary"]
        print(f"{f.name} | {total_slides}p | {substyle} | fg_ws={s['avg_fg_whitespace_ratio']} | img_cov={s['avg_image_coverage']} | chars={s['avg_chars_per_slide']} | tbl={total_tables} | cht={total_charts} | clash={s['multi_hue_clash_slides']} | unsafe_txt_img={s['unsafe_text_over_img_slides']}")

    report["empirical_medians"] = {
        "median_fg_whitespace_ratio": round(statistics.median(all_ws), 3),
        "median_chars_per_slide": round(statistics.median(all_chars), 1),
        "median_hierarchy_ratio": round(statistics.median(all_hierarchy), 2) if all_hierarchy else 1.8,
        "median_image_coverage": round(statistics.median(all_img_cov), 3),
    }

    out_json.parent.mkdir(parents=True, exist_ok=True)
    out_json.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    out_skeletons.write_text("\n".join(skeleton_lines) + "\n", encoding="utf-8")
    print(f"\nMEDIANS: {report['empirical_medians']}")
    print(f"SAVED_SKELETONS: {len(skeleton_lines)} slides -> {out_skeletons}")


if __name__ == "__main__":
    src = pathlib.Path(r"d:\ppt制作\A113：创新创赛\01-主图款")
    out_j = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper\backend_kb_ops\01_ingestor\staging\batch_a113_report.json")
    out_s = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper\backend_kb_ops\01_ingestor\staging\extracted_skeletons.jsonl")
    analyze_folder(src, out_j, out_s)
