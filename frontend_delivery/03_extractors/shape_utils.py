"""Shared recursive shape traversal with GroupShape coordinate mapping."""
from pptx.enum.shapes import MSO_SHAPE_TYPE

_A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _get_group_transform(group_shape) -> tuple[int, int, float, float]:
    """Return (ch_off_x, ch_off_y, scale_x, scale_y) for mapping child coords to group box."""
    try:
        grp_sp_pr = group_shape._element.grpSpPr
        xfrm = grp_sp_pr.find(f"{_A_NS}xfrm")
        if xfrm is not None:
            ch_off = xfrm.find(f"{_A_NS}chOff")
            ch_ext = xfrm.find(f"{_A_NS}chExt")
            if ch_off is not None and ch_ext is not None:
                cx0 = int(ch_off.get("x", 0))
                cy0 = int(ch_off.get("y", 0))
                cw = int(ch_ext.get("cx", 0))
                ch = int(ch_ext.get("cy", 0))
                sx = (group_shape.width / cw) if cw > 0 else 1.0
                sy = (group_shape.height / ch) if ch > 0 else 1.0
                return cx0, cy0, sx, sy
    except Exception:
        pass
    return 0, 0, 1.0, 1.0


def iter_leaf_shapes(shapes, parent_box=None, parent_ch=None):
    """Yield (z_idx, shape, abs_left, abs_top, abs_width, abs_height) recursively."""
    counter = [0]

    def _walk(shp_list, p_box, p_ch):
        for sh in shp_list:
            l, t, w, h = sh.left, sh.top, sh.width, sh.height
            if p_box is not None and p_ch is not None:
                px, py = p_box
                cx0, cy0, sx, sy = p_ch
                abs_l = int(px + (l - cx0) * sx)
                abs_t = int(py + (t - cy0) * sy)
                abs_w = int(w * sx)
                abs_h = int(h * sy)
            else:
                abs_l, abs_t, abs_w, abs_h = l, t, w, h

            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                ch_tf = _get_group_transform(sh)
                # Compose parent scale with child scale
                if p_box is not None and p_ch is not None:
                    _, _, psx, psy = p_ch
                    composed = (ch_tf[0], ch_tf[1], ch_tf[2] * psx, ch_tf[3] * psy)
                else:
                    composed = ch_tf
                yield from _walk(sh.shapes, (abs_l, abs_t), composed)
            else:
                idx = counter[0]
                counter[0] += 1
                yield idx, sh, abs_l, abs_t, abs_w, abs_h

    yield from _walk(shapes, parent_box, parent_ch)
