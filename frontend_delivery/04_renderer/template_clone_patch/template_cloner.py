"""template_clone_patch: Clone real reference PPTX slides and replace text slots in-place preserving full styling."""
import pathlib
import sys
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

ROOT = pathlib.Path(r"d:\ppt制作\.agents\skills\ppt-order-helper")
sys.path.insert(0, str(ROOT / "frontend_delivery" / "03_extractors"))
sys.path.insert(0, str(ROOT / "frontend_delivery" / "05_gate" / "04_ooxml_integrity_patch"))

from shape_utils import iter_leaf_shapes
from ooxml_check import check_ooxml_integrity


def inspect_template_slots(template_pptx: pathlib.Path, slide_indices: list[int] | None = None) -> list[dict]:
    """Return reading-order text, image, and table slots for selected 1-based slide indices."""
    prs = Presentation(str(template_pptx))
    sw, sh = prs.slide_width, prs.slide_height
    targets = slide_indices or list(range(1, len(prs.slides) + 1))
    result = []

    for idx in targets:
        slide = prs.slides[idx - 1]
        slots = []
        image_slots = []
        table_slots = []
        img_i = 0
        tbl_i = 0
        for _, sh_obj, l, t, w, h in iter_leaf_shapes(slide.shapes):
            pos = {
                "top_ratio": round(t / sh, 3),
                "left_ratio": round(l / sw, 3),
                "width_ratio": round(w / sw, 3),
                "height_ratio": round(h / sh, 3),
                "name": getattr(sh_obj, "name", ""),
            }
            if sh_obj.has_text_frame and sh_obj.text_frame.text.strip():
                slots.append({**pos, "text": sh_obj.text_frame.text.strip()})
            if sh_obj.shape_type == MSO_SHAPE_TYPE.PICTURE:
                image_slots.append({**pos, "image_idx": img_i})
                img_i += 1
            if sh_obj.has_table:
                tbl = sh_obj.table
                table_slots.append({
                    **pos,
                    "table_idx": tbl_i,
                    "rows": len(tbl.rows),
                    "cols": len(tbl.columns),
                    "header": [c.text.strip() for c in tbl.rows[0].cells] if len(tbl.rows) > 0 else [],
                })
                tbl_i += 1
        slots.sort(key=lambda s: (round(s["top_ratio"], 2), round(s["left_ratio"], 2)))
        result.append({
            "slide_idx": idx,
            "slots": slots,
            "image_slots": image_slots,
            "table_slots": table_slots,
        })
    return result


def _replace_text_preserve_style(tf, new_text: str, width_shrink_ratio: float = 1.0):
    """Replace text_frame content in-place at the run level, preserving original template styling."""
    orig_len = max(1, len(tf.text.strip()))
    tf.word_wrap = True
    new_lines = new_text.split("\n")
    paras = list(tf.paragraphs)
    if not paras:
        tf.text = new_text
        return

    # Scale font if new text is longer than original placeholder or box width was clamped
    scale = 1.0
    eff_len = len(new_text) / max(0.35, width_shrink_ratio)
    if eff_len > orig_len * 1.15:
        scale = max(0.62, (orig_len * 1.1 / max(1, eff_len)) ** 0.5)

    for pi, p in enumerate(paras):
        line_val = new_lines[pi] if pi < len(new_lines) else ""
        if pi == len(paras) - 1 and len(new_lines) > len(paras):
            line_val = "\n".join(new_lines[pi:])
        if p.runs:
            p.runs[0].text = line_val
            for r in p.runs[1:]:
                r.text = ""
            if scale < 1.0 and p.runs[0].font.size is not None:
                cur_pt = p.runs[0].font.size.pt
                p.runs[0].font.size = Pt(max(10.0, round(cur_pt * scale, 1)))
        else:
            p.text = line_val


def _update_chart_xml_fallback(chart, c_spec: dict):
    """Update chart series/categories directly in chartSpace XML when externalData link prevents replace_data."""
    cs = chart._chartSpace
    ext = cs.find(qn("c:externalData"))
    if ext is not None:
        cs.remove(ext)

    cats = [str(x) for x in c_spec["categories"]]
    series_list = c_spec["series"]
    ser_nodes = cs.findall(".//" + qn("c:ser"))
    for si, ser in enumerate(ser_nodes):
        if si >= len(series_list):
            break
        s_name, s_vals = series_list[si]
        # Update series title
        tx_v = ser.find(".//" + qn("c:tx") + "//" + qn("c:v"))
        if tx_v is not None:
            tx_v.text = str(s_name)
        # Update categories cache
        cat_cache = ser.find(".//" + qn("c:cat") + "//" + qn("c:strCache"))
        if cat_cache is None:
            cat_cache = ser.find(".//" + qn("c:cat") + "//" + qn("c:numCache"))
        if cat_cache is not None:
            for pt in list(cat_cache.findall(qn("c:pt"))):
                cat_cache.remove(pt)
            pc = cat_cache.find(qn("c:ptCount"))
            if pc is not None:
                pc.set("val", str(len(cats)))
            for ci, cval in enumerate(cats):
                pt_el = cat_cache.makeelement(qn("c:pt"), {"idx": str(ci)})
                v_el = pt_el.makeelement(qn("c:v"))
                v_el.text = cval
                pt_el.append(v_el)
                cat_cache.append(pt_el)
        # Update numeric values cache
        val_cache = ser.find(".//" + qn("c:val") + "//" + qn("c:numCache"))
        if val_cache is not None:
            for pt in list(val_cache.findall(qn("c:pt"))):
                val_cache.remove(pt)
            pc = val_cache.find(qn("c:ptCount"))
            if pc is not None:
                pc.set("val", str(len(s_vals)))
            for vi, nval in enumerate(s_vals):
                pt_el = val_cache.makeelement(qn("c:pt"), {"idx": str(vi)})
                v_el = pt_el.makeelement(qn("c:v"))
                v_el.text = str(nval)
                pt_el.append(v_el)
                val_cache.append(pt_el)


def clone_and_fill_deck(
    template_pptx: pathlib.Path,
    slide_plans: list[dict],
    out_pptx: pathlib.Path,
) -> dict:
    """Keep & reorder chosen template slides, replace matched text slots in-place, and validate OOXML."""
    prs = Presentation(str(template_pptx))
    sldIdLst = prs.slides._sldIdLst
    all_sldIds = list(sldIdLst)

    chosen_indices = [plan["template_slide_idx"] for plan in slide_plans]
    if len(set(chosen_indices)) != len(chosen_indices):
        raise ValueError("Duplicate template_slide_idx not supported in single-pass reorder; pick distinct slides.")

    # Remove unused slides cleanly from sldIdLst and package relationships
    keep_set = set(chosen_indices)
    kept_by_idx = {}
    for idx_1, sldId in enumerate(all_sldIds, start=1):
        if idx_1 in keep_set:
            kept_by_idx[idx_1] = sldId
        else:
            rId = sldId.rId
            prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)

    # Re-append in requested order
    for idx_1 in chosen_indices:
        sldIdLst.append(kept_by_idx[idx_1])

    # Apply text, table, chart, and image replacements per slide
    sw_emu, sh_emu = prs.slide_width, prs.slide_height
    replaced_count = 0
    replaced_tables = 0
    replaced_charts = 0
    replaced_images = 0
    for slide, plan in zip(prs.slides, slide_plans):
        rep_map = plan.get("replacements", {})
        tbl_map = plan.get("table_replacements", {})
        if not tbl_map and plan.get("table_rows"):
            tbl_map = {0: plan["table_rows"]}
        chart_map = plan.get("chart_replacements", {})
        img_map = plan.get("image_replacements", {})
        rm_img_set = set(int(x) for x in plan.get("remove_image_indices", []))

        # Collect foreground hero/content image boxes (exclude full-bleed backgrounds & tiny icons)
        fg_pic_boxes = []
        for _, sh_obj, l, t, w, h in iter_leaf_shapes(slide.shapes):
            if sh_obj.shape_type == MSO_SHAPE_TYPE.PICTURE:
                if w < sw_emu * 0.82 and w > sw_emu * 0.14 and h > sh_emu * 0.14:
                    fg_pic_boxes.append((l, t, l + w, t + h))

        pic_idx = 0
        tbl_idx = 0
        chart_idx = 0
        pics_to_remove = []
        for _, sh_obj, l, t, w, h in iter_leaf_shapes(slide.shapes):
            if rep_map and sh_obj.has_text_frame and sh_obj.text_frame.text.strip():
                cur = sh_obj.text_frame.text.strip()
                for key, new_val in rep_map.items():
                    if key == cur or key in cur:
                        width_shrink = 1.0
                        # Clamp textbox right edge if a foreground image sits to its right and overlaps vertically
                        for pl, pt_, pr, pb in fg_pic_boxes:
                            v_overlap = min(t + h, pb) - max(t, pt_)
                            if v_overlap > min(h, pb - pt_) * 0.25 and l < pl < l + w:
                                safe_w = max(Inches(1.8), pl - l - Inches(0.18))
                                if safe_w < w:
                                    width_shrink = safe_w / max(1, w)
                                    sh_obj.width = int(safe_w)
                        _replace_text_preserve_style(sh_obj.text_frame, new_val, width_shrink_ratio=width_shrink)
                        replaced_count += 1
                        break

            if sh_obj.has_table:
                tbl_rows = tbl_map.get(tbl_idx, tbl_map.get(str(tbl_idx)))
                if tbl_rows:
                    tbl = sh_obj.table
                    for ri, row_vals in enumerate(tbl_rows):
                        if ri >= len(tbl.rows):
                            break
                        for ci, val in enumerate(row_vals):
                            if ci >= len(tbl.columns):
                                break
                            _replace_text_preserve_style(tbl.cell(ri, ci).text_frame, str(val))
                    replaced_tables += 1
                tbl_idx += 1

            if sh_obj.has_chart:
                c_spec = chart_map.get(chart_idx, chart_map.get(str(chart_idx)))
                if c_spec:
                    try:
                        cd = CategoryChartData()
                        cd.categories = c_spec["categories"]
                        for s_name, s_vals in c_spec["series"]:
                            cd.add_series(s_name, s_vals)
                        sh_obj.chart.replace_data(cd)
                    except ValueError:
                        _update_chart_xml_fallback(sh_obj.chart, c_spec)
                    if c_spec.get("title") and sh_obj.chart.has_title:
                        _replace_text_preserve_style(sh_obj.chart.chart_title.text_frame, c_spec["title"])
                    replaced_charts += 1
                chart_idx += 1

            if sh_obj.shape_type == MSO_SHAPE_TYPE.PICTURE:
                if pic_idx in rm_img_set:
                    pics_to_remove.append(sh_obj._element)
                elif img_map and (pic_idx in img_map or str(pic_idx) in img_map):
                    new_img_path = pathlib.Path(img_map.get(pic_idx, img_map.get(str(pic_idx))))
                    if new_img_path.suffix.lower() == ".svg" and new_img_path.with_suffix(".png").exists():
                        new_img_path = new_img_path.with_suffix(".png")
                    if new_img_path.exists() and new_img_path.suffix.lower() != ".svg":
                        _, new_rId = slide.part.get_or_add_image_part(str(new_img_path))
                        blip = sh_obj._element.find(".//" + qn("a:blip"))
                        if blip is not None:
                            blip.set(qn("r:embed"), new_rId)
                            # Clear inherited horizontal/vertical flip so replaced images never mirror
                            xfrm = sh_obj._element.find(".//" + qn("a:xfrm"))
                            if xfrm is not None:
                                xfrm.attrib.pop("flipH", None)
                                xfrm.attrib.pop("flipV", None)
                            replaced_images += 1
                pic_idx += 1

        for el in pics_to_remove:
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    ooxml_issues = check_ooxml_integrity(out_pptx)
    return {
        "out_pptx": str(out_pptx),
        "slide_count": len(prs.slides),
        "replaced_slots": replaced_count,
        "replaced_tables": replaced_tables,
        "replaced_charts": replaced_charts,
        "replaced_images": replaced_images,
        "ooxml_status": "PASS" if not ooxml_issues else "FAIL",
        "ooxml_issues": ooxml_issues,
    }
