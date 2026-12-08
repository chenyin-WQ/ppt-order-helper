"""font_ea_patch: Enforce run-level font styling and explicit <a:ea> East Asian font tag."""
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt


def apply_run_ea_font(run, text: str, font_name: str, size_pt: int, bold: bool = False, color_rgb=None):
    """Set run text, size, bold, color, and inject <a:ea typeface='...'/> for WPS/Office compatibility."""
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if color_rgb is not None:
        run.font.color.rgb = color_rgb

    r_pr = run._r.get_or_add_rPr()
    for child in list(r_pr):
        if child.tag.endswith("ea"):
            r_pr.remove(child)
    ea = OxmlElement("a:ea")
    ea.set("typeface", font_name)
    r_pr.append(ea)
