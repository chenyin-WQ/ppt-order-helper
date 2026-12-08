"""03_image_and_visual: Quantify image coverage, crop shape, safe overlap, and pixel stats (recursive)."""
import io
import pathlib
import sys
import warnings
import numpy as np
from PIL import Image
from pptx.enum.shapes import MSO_SHAPE_TYPE

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))
from shape_utils import iter_leaf_shapes

Image.MAX_IMAGE_PIXELS = None
warnings.simplefilter("ignore", Image.DecompressionBombWarning)


def _get_crop_shape(shape) -> str:
    try:
        spPr = shape._element.spPr
        prst = spPr.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}prstGeom")
        if prst is not None:
            return prst.get("prst", "rect")
    except Exception:
        pass
    return "rect"


def _analyze_image_blob(blob: bytes) -> dict:
    try:
        img = Image.open(io.BytesIO(blob))
        orig_w, orig_h = img.size
        has_alpha = img.mode in ("RGBA", "LA") or ("transparency" in img.info)
        # Use draft/thumbnail before full RGBA conversion to bound memory on huge images
        img.thumbnail((128, 128))
        rgba = img.convert("RGBA")
        arr = np.asarray(rgba, dtype=np.float32)
        rgb = arr[:, :, :3]
        alpha = arr[:, :, 3]

        transparent_ratio = float(np.mean(alpha < 240))
        lum = float(np.mean(0.2126 * rgb[:, :, 0] + 0.7152 * rgb[:, :, 1] + 0.0722 * rgb[:, :, 2]) / 255.0)

        top_edge = rgb[0, :, :]
        bot_edge = rgb[-1, :, :]
        edges = np.concatenate([top_edge, bot_edge], axis=0)
        edge_std = float(np.mean(np.std(edges, axis=0)))
        is_cutout = bool(transparent_ratio > 0.08 or edge_std < 12.0)

        mean_rgb = [int(x) for x in np.mean(rgb, axis=(0, 1))]
        return {
            "orig_px": f"{orig_w}x{orig_h}",
            "avg_luminance": round(lum, 3),
            "dominant_rgb_hex": f"#{mean_rgb[0]:02X}{mean_rgb[1]:02X}{mean_rgb[2]:02X}",
            "has_alpha": has_alpha,
            "is_cutout_or_solid_bg": is_cutout,
        }
    except Exception:
        return {
            "orig_px": None,
            "avg_luminance": None,
            "dominant_rgb_hex": None,
            "has_alpha": False,
            "is_cutout_or_solid_bg": False,
        }


def extract_slide_images(slide, slide_w: int, slide_h: int, wm_img_hashes: set = None) -> dict:
    """Extract all non-watermark image slots (including inside GroupShapes) and classify overlaps."""
    import hashlib
    wm_img_hashes = wm_img_hashes or set()
    leaf_items = list(iter_leaf_shapes(slide.shapes))
    text_items = []
    non_text_shapes = []
    for z, sh, l, t, w, h in leaf_items:
        if w <= 0 or h <= 0:
            continue
        if sh.has_text_frame and sh.text_frame.text.strip():
            text_items.append((z, l, t, l + w, t + h))
        elif sh.shape_type != MSO_SHAPE_TYPE.PICTURE:
            non_text_shapes.append((z, l, t, l + w, t + h))

    slots = []
    total_img_area = 0
    wm_skipped = 0
    for z_img, sh, l, t, w, h in leaf_items:
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            if w <= 0 or h <= 0:
                continue
            hsh = hashlib.md5(sh.image.blob).hexdigest()[:12]
            if hsh in wm_img_hashes:
                wm_skipped += 1
                continue
            cov = round((w * h) / (slide_w * slide_h), 3)
            total_img_area += w * h
            ar = round(w / h, 2)

            pix_stats = _analyze_image_blob(sh.image.blob)
            lum = pix_stats.get("avg_luminance")

            overlap = False
            unsafe_overlap = False
            for z_txt, tl, tt, tr, tb in text_items:
                if not (l + w <= tl or tr <= l or t + h <= tt or tb <= t):
                    overlap = True
                    has_overlay = any(
                        (z_img < z_ov < z_txt) and not (tl >= or_r or tr <= ol or tt >= ob or tb <= ot)
                        for z_ov, ol, ot, or_r, ob in non_text_shapes
                    )
                    is_dark = (lum is not None and lum < 0.45)
                    if not (is_dark or pix_stats["is_cutout_or_solid_bg"] or has_overlay):
                        unsafe_overlap = True

            slots.append({
                "slot_id": f"img_{z_img + 1}",
                "coverage_ratio": cov,
                "aspect_ratio": ar,
                "crop_shape": _get_crop_shape(sh),
                "text_overlap": overlap,
                "unsafe_text_overlap": unsafe_overlap,
                **pix_stats,
            })

    return {
        "image_count": len(slots),
        "wm_images_stripped": wm_skipped,
        "total_image_coverage": round(min(1.0, total_img_area / (slide_w * slide_h)), 3),
        "slots": slots,
    }
