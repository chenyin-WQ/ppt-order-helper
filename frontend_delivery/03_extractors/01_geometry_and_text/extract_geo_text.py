"""01_geometry_and_text: Extract foreground geometry, whitespace, alignment, tables, charts, and text hierarchy."""
import pathlib
import sys
from pptx.enum.shapes import MSO_SHAPE_TYPE

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))
from shape_utils import iter_leaf_shapes


def emu_to_px(emu: int, dpi: int = 96) -> float:
    return round(emu / 914400.0 * dpi, 2)


def extract_slide_geo_text(slide, slide_w: int, slide_h: int, slide_idx: int, total_slides: int, wm_texts: set = None) -> dict:
    """Extract foreground geometry, whitespace, alignment error, tables, charts, and text metrics."""
    wm_texts = wm_texts or set()
    fg_boxes = []
    text_boxes = []
    font_sizes = []
    bullets = []
    title_text = ""
    tables_count = 0
    charts_count = 0

    for z_idx, shape, l, t, w, h in iter_leaf_shapes(slide.shapes):
        if w <= 0 or h <= 0:
            continue
        if shape.has_text_frame and shape.text_frame.text.strip() in wm_texts:
            continue
        area_ratio = (w * h) / (slide_w * slide_h)

        is_bg_pic = (shape.shape_type == MSO_SHAPE_TYPE.PICTURE and area_ratio >= 0.65)
        is_bg_container = (not shape.has_text_frame and not shape.has_table and not shape.has_chart and area_ratio >= 0.60 and z_idx < 4)
        if not is_bg_pic and not is_bg_container and area_ratio < 0.85:
            fg_boxes.append((l, t, l + w, t + h))

        if shape.has_table:
            tables_count += 1
            table_lines = []
            for row in shape.table.rows:
                for cell in row.cells:
                    ct = cell.text.strip()
                    if ct:
                        table_lines.append(ct)
            if table_lines:
                bullets.extend(table_lines)
                text_boxes.append({
                    "left_px": emu_to_px(l),
                    "top_px": emu_to_px(t),
                    "width_px": emu_to_px(w),
                    "height_px": emu_to_px(h),
                    "lines": table_lines,
                })
            continue

        if shape.has_chart:
            charts_count += 1
            continue

        if shape.has_text_frame:
            raw_text = shape.text_frame.text.strip()
            if not raw_text:
                continue
            lines = [ln.strip() for ln in raw_text.splitlines() if ln.strip()]
            text_boxes.append({
                "left_px": emu_to_px(l),
                "top_px": emu_to_px(t),
                "width_px": emu_to_px(w),
                "height_px": emu_to_px(h),
                "lines": lines,
            })
            shape_sizes = []
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.size is not None:
                        sz = round(r.font.size.pt, 1)
                        font_sizes.append(sz)
                        shape_sizes.append(sz)
            max_sz = max(shape_sizes) if shape_sizes else 0.0
            if not title_text and (shape == getattr(slide.shapes, "title", None) or max_sz >= 20.0):
                title_text = lines[0] if lines else ""
            else:
                bullets.extend(lines)

    gx, gy = 96, 54
    occupied = [[False] * gx for _ in range(gy)]
    for l, t, r, b in fg_boxes:
        x0 = max(0, min(gx - 1, int(l / slide_w * gx)))
        x1 = max(0, min(gx, int(r / slide_w * gx + 0.99)))
        y0 = max(0, min(gy - 1, int(t / slide_h * gy)))
        y1 = max(0, min(gy, int(b / slide_h * gy + 0.99)))
        for yy in range(y0, y1):
            for xx in range(x0, x1):
                occupied[yy][xx] = True
    occ_cells = sum(1 for row in occupied for cell in row if cell)
    whitespace_ratio = round(1.0 - occ_cells / (gx * gy), 3)

    lefts = sorted(tb["left_px"] for tb in text_boxes)
    align_errors = []
    if len(lefts) >= 2:
        clusters = [[lefts[0]]]
        for lv in lefts[1:]:
            if lv - clusters[-1][-1] <= 20.0:
                clusters[-1].append(lv)
            else:
                clusters.append([lv])
        for c in clusters:
            if len(c) > 1:
                mean_x = sum(c) / len(c)
                align_errors.extend(abs(x - mean_x) for x in c)
    alignment_error_px = round(max(align_errors), 2) if align_errors else 0.0

    title_pt = max(font_sizes) if font_sizes else 0.0
    body_pt = min(font_sizes) if font_sizes else 0.0
    hierarchy_ratio = round(title_pt / body_pt, 2) if body_pt > 0 else 0.0

    if slide_idx == 1:
        role = "cover"
    elif slide_idx == total_slides:
        role = "ending"
    elif any(k in title_text for k in ("目录", "CONTENTS", "Contents", "汇报提纲")):
        role = "toc"
    elif len(bullets) <= 2 and title_pt >= 24.0 and len(text_boxes) <= 3:
        role = "section"
    else:
        role = "content"

    # Heuristic assertion-title check: >= 10 chars or contains verb/metric/punctuation
    is_assertion = len(title_text) >= 10 and any(ch in title_text for ch in ("：", ":", "，", ",", "%", "提升", "降低", "实现", "解决", "打造", "构建", "赋能", "突破", "使", "让"))

    return {
        "slide_role": role,
        "title_sample": title_text[:40],
        "is_assertion_title": is_assertion,
        "fg_whitespace_ratio": whitespace_ratio,
        "grid_alignment_error_px": alignment_error_px,
        "title_pt": title_pt,
        "body_pt": body_pt,
        "hierarchy_ratio": hierarchy_ratio,
        "text_box_count": len(text_boxes),
        "tables_count": tables_count,
        "charts_count": charts_count,
        "bullets_count": len(bullets),
        "max_chars_per_bullet": max((len(b) for b in bullets), default=0),
        "total_chars": len(title_text) + sum(len(b) for b in bullets),
        "text_boxes": text_boxes,
    }
