"""02_aesthetics_and_color: Extract explicit RGB + PowerPoint Theme schemeColor, clash guard, and proximity."""
import colorsys
import pathlib
import sys
import xml.etree.ElementTree as ET
from collections import Counter

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))
from shape_utils import iter_leaf_shapes

_A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _rgb_to_hex(rgb) -> str:
    return f"#{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}"


def _rgb_hsv(rgb) -> tuple[float, float, float]:
    r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0
    return colorsys.rgb_to_hsv(r, g, b)


def _extract_theme_scheme(slide) -> dict:
    """Resolve slide master theme clrScheme (dk1, lt1, accent1..6) into RGB tuples."""
    scheme = {}
    try:
        master = slide.slide_layout.slide_master
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                root = ET.fromstring(rel.target_part.blob)
                clr = root.find(f".//{_A_NS}clrScheme")
                if clr is not None:
                    for child in clr:
                        tag = child.tag.split("}")[-1]
                        srgb = child.find(f"{_A_NS}srgbClr")
                        sysclr = child.find(f"{_A_NS}sysClr")
                        val = None
                        if srgb is not None:
                            val = srgb.get("val")
                        elif sysclr is not None:
                            val = sysclr.get("lastClr")
                        if val and len(val) == 6:
                            scheme[tag] = (int(val[0:2], 16), int(val[2:4], 16), int(val[4:6], 16))
                break
    except Exception:
        pass
    return scheme


def _resolve_color(color_obj, scheme: dict):
    try:
        if color_obj.rgb:
            return tuple(color_obj.rgb)
    except Exception:
        pass
    try:
        if color_obj.theme_color is not None:
            name = str(color_obj.theme_color).split()[0].lower()
            mapping = {
                "dark_1": "dk1", "light_1": "lt1", "dark_2": "dk2", "light_2": "lt2",
                "accent_1": "accent1", "accent_2": "accent2", "accent_3": "accent3",
                "accent_4": "accent4", "accent_5": "accent5", "accent_6": "accent6",
            }
            key = mapping.get(name)
            if key and key in scheme:
                return scheme[key]
    except Exception:
        pass
    return None


def extract_slide_aesthetics(slide, text_boxes: list) -> dict:
    """Extract palette (explicit RGB + theme colors), flag multi-hue clash, and measure proximity."""
    scheme = _extract_theme_scheme(slide)
    color_counts = Counter()

    for _, shape, _, _, _, _ in iter_leaf_shapes(slide.shapes):
        try:
            if shape.fill and shape.fill.type == 1 and shape.fill.fore_color:
                rgb = _resolve_color(shape.fill.fore_color, scheme)
                if rgb:
                    color_counts[rgb] += 1
        except Exception:
            pass

        if shape.has_text_frame:
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    try:
                        if r.font.color:
                            rgb = _resolve_color(r.font.color, scheme)
                            if rgb:
                                color_counts[rgb] += 1
                    except Exception:
                        pass

    max_sat = 0.0
    high_sat_hue_buckets = set()
    top_colors = []
    for rgb, cnt in color_counts.most_common(8):
        h, s, v = _rgb_hsv(rgb)
        max_sat = max(max_sat, s)
        if s > 0.90 and v > 0.85:
            high_sat_hue_buckets.add(int(h * 12) % 12)
        if len(top_colors) < 4:
            top_colors.append({"hex": _rgb_to_hex(rgb), "count": cnt, "hsv_s": round(s, 2)})

    sorted_tbs = sorted(text_boxes, key=lambda x: (x["top_px"], x["left_px"]))
    gaps = []
    for i in range(1, len(sorted_tbs)):
        prev = sorted_tbs[i - 1]
        curr = sorted_tbs[i]
        gap = curr["top_px"] - (prev["top_px"] + prev["height_px"])
        if gap >= 0:
            gaps.append(round(gap, 1))

    return {
        "distinct_explicit_colors": len(color_counts),
        "top_colors": top_colors,
        "max_hsv_saturation": round(max_sat, 2),
        "high_sat_hue_count": len(high_sat_hue_buckets),
        "multi_hue_clash": len(high_sat_hue_buckets) >= 2,
        "intra_group_gap_px": min(gaps) if gaps else 0.0,
        "inter_group_gap_px": max(gaps) if gaps else 0.0,
    }
