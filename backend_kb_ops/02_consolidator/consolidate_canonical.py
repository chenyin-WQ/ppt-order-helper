"""02_consolidator: Fine-grained layout clustering (2col/3cards/4grid/visual_split) + Canonical Templates."""
import json
import pathlib

BASE = pathlib.Path(__file__).resolve().parent
INGESTED_POOL = BASE.parent / "01_ingestor" / "ingested_pool.json"
OUT_CANONICAL = BASE / "canonical_templates.json"
OUT_CATALOG = BASE / "canonical_catalog.md"
OUT_CHUNKS = BASE.parent / "03_retriever" / "kb_chunks.jsonl"


def _count_horizontal_columns(text_slots: list) -> int:
    """Cluster body text boxes by horizontal center (within 0.14 slide width) to detect 2/3/4 columns."""
    body_slots = [s for s in text_slots if s["top_ratio"] >= 0.18 and s["width_ratio"] >= 0.08]
    if not body_slots:
        return 1
    centers = sorted(s["left_ratio"] + s["width_ratio"] / 2.0 for s in body_slots)
    cols = [[centers[0]]]
    for c in centers[1:]:
        if c - cols[-1][-1] <= 0.14:
            cols[-1].append(c)
        else:
            cols.append([c])
    return len(cols)


def _cluster_key(skel: dict) -> str:
    role = skel["slide_role"]
    if role in ("cover", "toc", "section", "ending"):
        return role
    if skel.get("charts_count", 0) > 0 or skel.get("tables_count", 0) > 0:
        return "content_data_evidence"

    major_img = skel.get("major_image_count", 0)
    cols = _count_horizontal_columns(skel.get("text_slots", []))

    if major_img == 1 and cols <= 2:
        return "content_visual_split"
    if cols == 2:
        return "content_2col_compare"
    if cols == 3:
        return "content_3cards"
    if cols >= 4:
        return "content_4grid_matrix"
    if len(skel.get("text_slots", [])) >= 6:
        return "content_dense_grid"
    return "content_visual_split" if major_img >= 1 else "content_standard"


def _score_candidate(item: dict) -> float:
    skel = item["representative"]
    ws_penalty = abs(skel["fg_whitespace_ratio"] - 0.193)
    return item["hit_count"] * 2.0 - ws_penalty * 10.0


def run_consolidate():
    pool_data = json.loads(INGESTED_POOL.read_text(encoding="utf-8"))
    clusters = {}
    for item in pool_data["items"]:
        ck = _cluster_key(item["representative"])
        clusters.setdefault(ck, []).append(item)

    canonical_list = []
    catalog_lines = ["# 唯一标准母体库（Canonical Templates · 精细分型版）\n"]
    chunk_lines = []

    for ck, items in sorted(clusters.items()):
        items_sorted = sorted(items, key=_score_candidate, reverse=True)
        best = items_sorted[0]
        rep = best["representative"]

        supports_table = any(it["representative"].get("tables_count", 0) > 0 for it in items_sorted)
        supports_chart = any(it["representative"].get("charts_count", 0) > 0 for it in items_sorted)
        max_major_imgs = max(it["representative"].get("major_image_count", 0) for it in items_sorted)
        total_merged = sum(it["hit_count"] for it in items_sorted)

        canon = {
            "canonical_id": f"{rep['ppt_type']}__{ck}",
            "ppt_type": rep["ppt_type"],
            "cluster_role": ck,
            "merged_from_slides": total_merged,
            "unique_variants_absorbed": len(items_sorted),
            "best_source": f"{rep['source_file']}#p{rep['slide_index']}",
            "fg_whitespace_ratio": rep["fg_whitespace_ratio"],
            "text_slots": rep["text_slots"],
            "major_image_count": rep.get("major_image_count", 0),
            "icon_count": rep.get("icon_count", 0),
            "capabilities": {
                "supports_table": supports_table,
                "supports_chart": supports_chart,
                "max_major_images": max_major_imgs,
            },
            "status": "active",
        }
        canonical_list.append(canon)
        catalog_lines.append(
            f"- **`{canon['canonical_id']}`**：由 {total_merged} 页（{len(items_sorted)} 个变体）合并提炼 | "
            f"代表样板 `{canon['best_source']}` | 前景留白 `{canon['fg_whitespace_ratio']}` | "
            f"文本框 `{len(canon['text_slots'])}` | 主图 `{canon['major_image_count']}` / 小图标 `{canon['icon_count']}`"
        )

        chunk = {
            "chunk_id": canon["canonical_id"],
            "ppt_type": canon["ppt_type"],
            "status": "active",
            "keywords": f"{ck} 竞赛路演 版式 留白{canon['fg_whitespace_ratio']} 文本框{len(canon['text_slots'])} 主图{canon['major_image_count']}",
            "content": (
                f"版式ID: {canon['canonical_id']}。适用页面类型: {ck}。"
                f"包含 {len(canon['text_slots'])} 个文本槽位与 {canon['major_image_count']} 个主图槽位，"
                f"前景留白率 {canon['fg_whitespace_ratio']}，"
                f"支持表格={supports_table}，支持图表={supports_chart}。"
            ),
            "layout_ref": canon,
        }
        chunk_lines.append(json.dumps(chunk, ensure_ascii=False))

    OUT_CANONICAL.write_text(json.dumps({
        "canonical_count": len(canonical_list),
        "templates": canonical_list,
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    OUT_CATALOG.write_text("\n".join(catalog_lines) + "\n", encoding="utf-8")
    OUT_CHUNKS.write_text("\n".join(chunk_lines) + "\n", encoding="utf-8")
    print(f"CONSOLIDATE_DONE: {len(canonical_list)} canonical templates from {pool_data['unique_layouts']} unique layouts")


if __name__ == "__main__":
    run_consolidate()
