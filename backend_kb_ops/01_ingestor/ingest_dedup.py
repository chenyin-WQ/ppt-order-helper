"""01_ingestor: Quality gate (with rejection log) + structural hash deduplication."""
import hashlib
import json
import pathlib

BASE = pathlib.Path(__file__).resolve().parent
STAGING_SKEL = BASE / "staging" / "extracted_skeletons.jsonl"
OUT_POOL = BASE / "ingested_pool.json"


def _quantize_slot(slot: dict) -> tuple:
    gx = min(5, max(0, int(slot["left_ratio"] * 6)))
    gy = min(3, max(0, int(slot["top_ratio"] * 4)))
    gw = min(6, max(1, int(round(slot["width_ratio"] * 6))))
    gh = min(4, max(1, int(round(slot["height_ratio"] * 4))))
    return (gx, gy, gw, gh)


def _layout_signature(skel: dict) -> str:
    q_slots = sorted(_quantize_slot(s) for s in skel.get("text_slots", []))
    sig_obj = {
        "ppt_type": skel["ppt_type"],
        "slide_role": skel["slide_role"],
        "major_img_bucket": min(4, skel.get("major_image_count", 0)),
        "has_tbl": skel.get("tables_count", 0) > 0,
        "has_cht": skel.get("charts_count", 0) > 0,
        "slots": q_slots[:8],
    }
    raw = json.dumps(sig_obj, sort_keys=True)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:16]


def run_ingest():
    lines = STAGING_SKEL.read_text(encoding="utf-8").splitlines()
    rejected_items = []
    dedup_map = {}

    for ln in lines:
        skel = json.loads(ln)
        ref = f"{skel['source_file']}#p{skel['slide_index']}"

        if len(skel["text_slots"]) == 0 and skel["image_slots_count"] == 0:
            rejected_items.append({"ref": ref, "reason": "empty_slide"})
            continue
        if skel["slide_role"] not in ("cover", "ending") and skel["fg_whitespace_ratio"] < 0.02:
            rejected_items.append({"ref": ref, "reason": f"fg_whitespace_too_low:{skel['fg_whitespace_ratio']}"})
            continue

        sig = _layout_signature(skel)
        if sig not in dedup_map:
            dedup_map[sig] = {
                "layout_hash": sig,
                "representative": skel,
                "hit_count": 1,
                "lineage": [ref],
            }
        else:
            dedup_map[sig]["hit_count"] += 1
            dedup_map[sig]["lineage"].append(ref)

    pool = list(dedup_map.values())
    OUT_POOL.write_text(json.dumps({
        "input_slides": len(lines),
        "rejected_by_gate": len(rejected_items),
        "rejected_log": rejected_items,
        "unique_layouts": len(pool),
        "items": pool,
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"INGEST_DONE: input={len(lines)}, rejected={len(rejected_items)}, unique_layouts={len(pool)}")
    if rejected_items:
        print("REJECTED_SAMPLE:", [r["ref"] for r in rejected_items[:10]])


if __name__ == "__main__":
    run_ingest()
