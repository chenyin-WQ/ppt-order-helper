"""ooxml_effects_patch: Inject OOXML gradient backgrounds, soft outer shadows, and glassmorphic cards."""
from pptx.dml.color import RGBColor
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn


def _hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _darken_hex(hex_str: str, factor: float = 0.72) -> str:
    h = hex_str.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return f"{int(r * factor):02X}{int(g * factor):02X}{int(b * factor):02X}"


def apply_gradient_background(slide, start_hex: str, end_hex: str | None = None, angle_deg: float = 135.0):
    """Apply a smooth 2-stop linear gradient to a slide background."""
    bg_fill = slide.background.fill
    bg_fill.gradient()
    bg_fill.gradient_angle = angle_deg
    stops = bg_fill.gradient_stops
    stops[0].color.rgb = _hex_to_rgb(start_hex)
    stops[1].color.rgb = _hex_to_rgb(end_hex if end_hex else _darken_hex(start_hex, 0.58))


def apply_soft_shadow(shape, blur_rad: int = 320000, dist: int = 30000, alpha: int = 20000):
    """Safely inject a soft outer drop shadow (<a:effectLst><a:outerShdw>) onto a shape."""
    spPr = shape._element.spPr
    old_eff = spPr.find(qn("a:effectLst"))
    if old_eff is not None:
        spPr.remove(old_eff)
    effect_xml = parse_xml(
        f'<a:effectLst {nsdecls("a")}>'
        f'  <a:outerShdw blurRad="{blur_rad}" dist="{dist}" dir="5400000" algn="b" rotWithShape="0">'
        f'    <a:srgbClr val="0F172A"><a:alpha val="{alpha}"/></a:srgbClr>'
        f'  </a:outerShdw>'
        f'</a:effectLst>'
    )
    spPr.append(effect_xml)


def apply_glass_overlay(shape, tint_hex: str = "FFFFFF", alpha: int = 16000, border_alpha: int = 40000):
    """Apply translucent glassmorphism fill + subtle light border + soft shadow."""
    spPr = shape._element.spPr
    for tag in ("a:solidFill", "a:gradFill", "a:noFill", "a:ln"):
        node = spPr.find(qn(tag))
        if node is not None:
            spPr.remove(node)
    fill_xml = parse_xml(
        f'<a:solidFill {nsdecls("a")}>'
        f'  <a:srgbClr val="{tint_hex.lstrip("#")}"><a:alpha val="{alpha}"/></a:srgbClr>'
        f'</a:solidFill>'
    )
    ln_xml = parse_xml(
        f'<a:ln {nsdecls("a")} w="12700">'
        f'  <a:solidFill><a:srgbClr val="FFFFFF"><a:alpha val="{border_alpha}"/></a:srgbClr></a:solidFill>'
        f'</a:ln>'
    )
    spPr.append(fill_xml)
    spPr.append(ln_xml)
    apply_soft_shadow(shape, blur_rad=360000, dist=35000, alpha=24000)
