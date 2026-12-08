"""watermark_detector: Detect and strip text/image watermarks & placeholder junk from sample PPTX decks."""
import hashlib
import pathlib
import sys
from collections import Counter
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
from shape_utils import iter_leaf_shapes

WATERMARK_KEYWORDS = (
    "水印", "模板", "样稿", "仅供参考", "严禁", "盗版", "盗图",
    "微信", "小红书", "淘宝", "闲鱼", "店铺", "VX", "vx", "QQ",
    "稻壳", "觅知", "千图", "摄图", "包图", "熊猫办公", "LOGO",
)

def is_watermark_text(txt: str) -> bool:
    """Only match actual commercial/brand watermarks; preserve layout placeholders as valid slots."""
    t = txt.strip()
    if not t:
        return False
    tl = t.lower()
    return any(k.lower() in tl for k in WATERMARK_KEYWORDS)


def detect_deck_watermarks(prs: Presentation) -> dict:
    """Detect repeated small/overlay image stamps (>=50% slides, cov<=0.15) and commercial watermark texts."""
    n = len(prs.slides)
    sw, sh = prs.slide_width, prs.slide_height
    threshold = max(3, int(n * 0.50)) if n >= 3 else 999
    img_cnt = Counter()
    img_meta = {}
    wm_texts = set()
    details = []

    for slide in prs.slides:
        seen_i = set()
        for _, shape, l, t, w, h in iter_leaf_shapes(slide.shapes):
            if w <= 0 or h <= 0:
                continue
            cov = (w * h) / (sw * sh)
            if shape.has_text_frame:
                txt = shape.text_frame.text.strip()
                if txt and is_watermark_text(txt):
                    if txt not in wm_texts:
                        wm_texts.add(txt)
                        details.append({"type": "text_wm", "value": txt[:30]})
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                hsh = hashlib.md5(shape.image.blob).hexdigest()[:12]
                if hsh not in seen_i:
                    seen_i.add(hsh)
                    img_cnt[hsh] += 1
                    img_meta[hsh] = round(cov, 3)

    wm_img_hashes = set()
    for hsh, cnt in img_cnt.items():
        if cnt >= threshold and img_meta.get(hsh, 0) <= 0.15:
            wm_img_hashes.add(hsh)
            details.append({"type": "image_stamp_wm", "md5": hsh, "cov": img_meta[hsh], "slides": cnt})

    return {"wm_texts": wm_texts, "wm_img_hashes": wm_img_hashes, "details": details}
