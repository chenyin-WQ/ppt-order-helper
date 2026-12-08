"""03_retriever: Hybrid metadata-filtered retrieval with role priority."""
import json
import pathlib

BASE = pathlib.Path(__file__).resolve().parent
CHUNKS_PATH = BASE / "kb_chunks.jsonl"


def retrieve_templates(query: str, ppt_type: str = "02_competition_pitch", top_k: int = 3) -> list[dict]:
    chunks = [json.loads(ln) for ln in CHUNKS_PATH.read_text(encoding="utf-8").splitlines() if ln.strip()]
    filtered = [c for c in chunks if c.get("ppt_type") == ppt_type and c.get("status") == "active"]

    q_tokens = set(query.replace("，", " ").replace(",", " ").split())
    scored = []
    for c in filtered:
        text = c["keywords"] + " " + c["content"]
        score = sum(1 for tok in q_tokens if tok in text)
        cid = c["chunk_id"]
        # High-priority role boosts (+10) so structural slide_role beats content modifiers
        if any(k in query for k in ("封面", "首屏")) and cid.endswith("__cover"):
            score += 10
        if any(k in query for k in ("目录", "提纲")) and cid.endswith("__toc"):
            score += 10
        if any(k in query for k in ("结尾", "致谢")) and cid.endswith("__ending"):
            score += 10
        if any(k in query for k in ("过渡", "章节")) and cid.endswith("__section"):
            score += 10
        # Content layout intents
        if any(k in query for k in ("图表", "数据", "表格")) and "data_evidence" in cid:
            score += 7
        if any(k in query for k in ("三栏", "卡片")) and "3cards" in cid:
            score += 5
        if any(k in query for k in ("两栏", "对比", "双栏")) and "2col_compare" in cid:
            score += 5
        if any(k in query for k in ("四宫格", "矩阵", "多格")) and "4grid_matrix" in cid:
            score += 5
        if any(k in query for k in ("大图", "主图", "左文右图")) and "visual_split" in cid:
            score += 5
        scored.append((score, c))

    scored.sort(key=lambda x: x[0], reverse=True)
    return [{"score": sc, "chunk_id": c["chunk_id"], "best_source": c["layout_ref"]["best_source"]} for sc, c in scored[:top_k]]


if __name__ == "__main__":
    for q in ["封面 大图", "数据 图表 对比", "三栏 卡片 展示", "两栏 对比", "四宫格 矩阵"]:
        print(q, "->", retrieve_templates(q))
