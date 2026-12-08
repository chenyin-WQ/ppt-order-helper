"""layouts_extra: Render section, 2col_compare, 4grid_matrix, and data_evidence slides."""
import pathlib
import sys
from PIL import Image
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

BASE = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(BASE.parent / "text_autofit"))
sys.path.insert(0, str(BASE.parent / "font_ea_patch"))
sys.path.insert(0, str(BASE.parent / "ooxml_effects_patch"))

from autofit import fit_text_to_box
from ea_font_patch import apply_run_ea_font
from effects import apply_gradient_background, apply_soft_shadow


def _hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _add_header(slide, title: str, c_pri, c_acc, font_name: str, title_pt: int):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.75), Inches(0.45), Inches(0.12), Inches(0.65))
    bar.fill.solid()
    bar.fill.fore_color.rgb = c_acc
    bar.line.fill.background()
    tbox = slide.shapes.add_textbox(Inches(1.0), Inches(0.42), Inches(11.5), Inches(0.8))
    fit_text_to_box(tbox.text_frame, title, 11.5, 0.8, font_name, title_pt, min_pt=20, bold=True, color_rgb=c_pri)


def render_section(slide, spec: dict, tokens: dict):
    c_pri = _hex_to_rgb(tokens["colors"]["primary"])
    c_acc = _hex_to_rgb(tokens["colors"]["accent"])
    font_name = tokens["typography"]["font_name"]

    apply_gradient_background(slide, tokens["colors"]["primary"], angle_deg=135.0)

    num_txt = spec.get("section_num", "01")
    nbox = slide.shapes.add_textbox(Inches(1.2), Inches(2.0), Inches(2.4), Inches(1.4))
    fit_text_to_box(nbox.text_frame, num_txt, 2.4, 1.4, font_name, 54, min_pt=36, bold=True, color_rgb=c_acc)

    tbox = slide.shapes.add_textbox(Inches(1.2), Inches(3.4), Inches(10.8), Inches(1.3))
    fit_text_to_box(tbox.text_frame, spec["title"], 10.8, 1.3, font_name, 34, min_pt=22, bold=True, color_rgb=RGBColor(255, 255, 255))
    if spec.get("subtitle"):
        sbox = slide.shapes.add_textbox(Inches(1.2), Inches(4.8), Inches(10.8), Inches(0.8))
        fit_text_to_box(sbox.text_frame, spec["subtitle"], 10.8, 0.8, font_name, 16, min_pt=13, bold=False, color_rgb=RGBColor(220, 232, 255))


def render_2col_compare(slide, spec: dict, tokens: dict):
    c_pri = _hex_to_rgb(tokens["colors"]["primary"])
    c_acc = _hex_to_rgb(tokens["colors"]["accent"])
    c_txt = _hex_to_rgb(tokens["colors"]["text_dark"])
    c_card = _hex_to_rgb(tokens["colors"]["card_bg"])
    font_name = tokens["typography"]["font_name"]

    _add_header(slide, spec["title"], c_pri, c_acc, font_name, tokens["typography"]["title_pt"])

    cols = spec.get("columns", [])[:2]
    col_w, col_h, gap = 5.75, 4.85, 0.33
    for idx, col in enumerate(cols):
        cx = 0.75 + idx * (col_w + gap)
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(1.65), Inches(col_w), Inches(col_h))
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor(238, 244, 255) if idx == 1 else c_card
        shp.line.color.rgb = c_acc if idx == 1 else c_pri
        apply_soft_shadow(shp)

        badge = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx + 0.3), Inches(1.9), Inches(5.15), Inches(0.45))
        badge.fill.solid()
        badge.fill.fore_color.rgb = c_acc if idx == 1 else c_pri
        badge.line.fill.background()
        fit_text_to_box(badge.text_frame, col["heading"], 5.0, 0.45, font_name, 16, min_pt=13, bold=True, color_rgb=RGBColor(255, 255, 255))

        b_box = slide.shapes.add_textbox(Inches(cx + 0.3), Inches(2.6), Inches(5.15), Inches(3.6))
        b_txt = "\n\n".join(f"• {pt}" for pt in col.get("points", []))
        fit_text_to_box(b_box.text_frame, b_txt, 5.15, 3.6, font_name, tokens["typography"]["body_pt"] + 1, min_pt=12, bold=False, color_rgb=c_txt)


def render_4grid_matrix(slide, spec: dict, tokens: dict):
    c_pri = _hex_to_rgb(tokens["colors"]["primary"])
    c_acc = _hex_to_rgb(tokens["colors"]["accent"])
    c_txt = _hex_to_rgb(tokens["colors"]["text_dark"])
    c_card = _hex_to_rgb(tokens["colors"]["card_bg"])
    font_name = tokens["typography"]["font_name"]

    _add_header(slide, spec["title"], c_pri, c_acc, font_name, tokens["typography"]["title_pt"])

    items = spec.get("items", [])[:4]
    cw, ch, gx, gy = 5.75, 2.30, 0.33, 0.25
    for idx, item in enumerate(items):
        row, col = divmod(idx, 2)
        cx = 0.75 + col * (cw + gx)
        cy = 1.65 + row * (ch + gy)
        shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(cw), Inches(ch))
        shp.fill.solid()
        shp.fill.fore_color.rgb = c_card
        shp.line.color.rgb = c_acc if idx == 0 else c_pri
        apply_soft_shadow(shp)

        hbox = slide.shapes.add_textbox(Inches(cx + 0.25), Inches(cy + 0.18), Inches(cw - 0.5), Inches(0.45))
        fit_text_to_box(hbox.text_frame, f"0{idx + 1}  {item['heading']}", cw - 0.5, 0.45, font_name, 16, min_pt=13, bold=True, color_rgb=c_pri)

        bbox = slide.shapes.add_textbox(Inches(cx + 0.25), Inches(cy + 0.72), Inches(cw - 0.5), Inches(1.4))
        btxt = "\n".join(f"• {pt}" for pt in item.get("points", []))
        fit_text_to_box(bbox.text_frame, btxt, cw - 0.5, 1.4, font_name, tokens["typography"]["body_pt"], min_pt=11, bold=False, color_rgb=c_txt)


def render_data_evidence(slide, spec: dict, tokens: dict):
    c_pri = _hex_to_rgb(tokens["colors"]["primary"])
    c_acc = _hex_to_rgb(tokens["colors"]["accent"])
    c_txt = _hex_to_rgb(tokens["colors"]["text_dark"])
    font_name = tokens["typography"]["font_name"]

    _add_header(slide, spec["title"], c_pri, c_acc, font_name, tokens["typography"]["title_pt"])

    # Left: native table (with explicit column widths & EA font for WPS stability)
    table_data = spec.get("table", [])
    if table_data:
        rows, cols = len(table_data), len(table_data[0])
        tbl_shape = slide.shapes.add_table(rows, cols, Inches(0.75), Inches(1.70), Inches(5.8), Inches(4.5))
        tbl = tbl_shape.table
        col_w = Inches(5.8 / cols)
        for col_obj in tbl.columns:
            col_obj.width = col_w
        for r_idx, row in enumerate(table_data):
            for c_idx, val in enumerate(row):
                cell = tbl.cell(r_idx, c_idx)
                cell.margin_left = Inches(0.08)
                cell.margin_right = Inches(0.08)
                cell.fill.solid()
                cell.fill.fore_color.rgb = c_pri if r_idx == 0 else RGBColor(248, 250, 252)
                p = cell.text_frame.paragraphs[0]
                p.clear()
                run = p.add_run()
                apply_run_ea_font(
                    run, str(val), font_name, 13 if r_idx == 0 else 12,
                    bold=(r_idx == 0),
                    color_rgb=RGBColor(255, 255, 255) if r_idx == 0 else c_txt,
                )

    # Right: native chart
    chart_spec = spec.get("chart")
    if chart_spec:
        cdata = CategoryChartData()
        cdata.categories = chart_spec["categories"]
        for s_name, s_vals in chart_spec["series"]:
            cdata.add_series(s_name, s_vals)
        x, width = (6.85, 5.73) if table_data else (0.75, 11.83)
        chart = slide.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(1.70), Inches(width), Inches(4.5), cdata,
        ).chart
        if chart_spec.get("unit"):
            chart.value_axis.major_gridlines.format.line.color.rgb = RGBColor(214, 223, 232)
            chart.value_axis.has_title = True
            chart.value_axis.axis_title.text_frame.text = chart_spec["unit"]
            chart.has_legend = True
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
            chart.plots[0].has_data_labels = True
            labels = chart.plots[0].data_labels
            labels.position = XL_LABEL_POSITION.OUTSIDE_END
            labels.number_format = "General"
            labels.font.size = Pt(13)
            for series, color in zip(chart.series, (c_pri, c_acc)):
                series.format.fill.solid()
                series.format.fill.fore_color.rgb = color
        if spec.get("caption"):
            _add_evidence_caption(slide, spec["caption"], c_txt, font_name)


def _add_evidence_caption(slide, caption: str, color, font_name: str):
    box = slide.shapes.add_textbox(Inches(0.75), Inches(6.48), Inches(11.83), Inches(0.58))
    fit_text_to_box(box.text_frame, caption, 11.83, 0.58, font_name, 15, min_pt=13, color_rgb=color)


def render_image_evidence(slide, spec: dict, tokens: dict):
    """Pair a customer-supplied image with the conditions needed to interpret it."""
    c_pri = _hex_to_rgb(tokens["colors"]["primary"])
    c_acc = _hex_to_rgb(tokens["colors"]["accent"])
    c_txt = _hex_to_rgb(tokens["colors"]["text_dark"])
    typography = tokens["typography"]
    font_name = typography["font_name"]
    _add_header(slide, spec["title"], c_pri, c_acc, font_name, typography["title_pt"])

    image_path = pathlib.Path(spec["image_path"])
    with Image.open(image_path) as image:
        pixel_w, pixel_h = image.size
    image_w, image_h = 7.35, 4.45
    scale = min(image_w / pixel_w, image_h / pixel_h)
    width, height = pixel_w * scale, pixel_h * scale
    picture = slide.shapes.add_picture(
        str(image_path), Inches(0.75 + (image_w - width) / 2), Inches(1.70 + (image_h - height) / 2),
        width=Inches(width), height=Inches(height),
    )
    if spec.get("image_alt"):
        picture._element.nvPicPr.cNvPr.set("descr", spec["image_alt"])

    text = "\n\n".join(spec["points"])
    box = slide.shapes.add_textbox(Inches(8.45), Inches(1.72), Inches(4.13), Inches(4.42))
    fit_text_to_box(box.text_frame, text, 4.13, 4.42, font_name, max(18, typography["body_pt"]),
                    min_pt=16, color_rgb=c_txt)
    if spec.get("caption"):
        _add_evidence_caption(slide, spec["caption"], c_txt, font_name)


def render_kpi_hero(slide, spec: dict, tokens: dict):
    """Render high-impact KPI metric callout cards (e.g. '45天→5天', '-32%工时') with takeaway bar."""
    c_pri = _hex_to_rgb(tokens["colors"]["primary"])
    c_acc = _hex_to_rgb(tokens["colors"]["accent"])
    c_txt = _hex_to_rgb(tokens["colors"]["text_dark"])
    c_card = _hex_to_rgb(tokens["colors"]["card_bg"])
    font_name = tokens["typography"]["font_name"]

    _add_header(slide, spec["title"], c_pri, c_acc, font_name, tokens["typography"]["title_pt"])

    kpis = spec.get("kpis", [])
    if not 1 <= len(kpis) <= 3:
        raise ValueError("kpi_hero requires 1–3 metrics per slide. Split additional metrics into another slide.")
    n = len(kpis)
    gap = 0.30
    total_w = 11.83
    cw = (total_w - gap * (n - 1)) / n

    for idx, k in enumerate(kpis):
        cx = 0.75 + idx * (cw + gap)
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(1.75), Inches(cw), Inches(3.85))
        card.fill.solid()
        card.fill.fore_color.rgb = c_card
        card.line.color.rgb = c_acc if idx == 0 else c_pri
        apply_soft_shadow(card)

        top_strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx), Inches(1.75), Inches(cw), Inches(0.14))
        top_strip.fill.solid()
        top_strip.fill.fore_color.rgb = c_acc if idx == 0 else c_pri
        top_strip.line.fill.background()

        vbox = slide.shapes.add_textbox(Inches(cx + 0.25), Inches(2.15), Inches(cw - 0.5), Inches(1.2))
        fit_text_to_box(vbox.text_frame, str(k.get("value", "")), cw - 0.5, 1.2, font_name, 40, min_pt=24, bold=True,
                        color_rgb=c_pri)

        lbox = slide.shapes.add_textbox(Inches(cx + 0.25), Inches(3.40), Inches(cw - 0.5), Inches(0.65))
        fit_text_to_box(lbox.text_frame, str(k.get("label", "")), cw - 0.5, 0.65, font_name, 17, min_pt=13, bold=True,
                        color_rgb=c_pri)

        dbox = slide.shapes.add_textbox(Inches(cx + 0.25), Inches(4.10), Inches(cw - 0.5), Inches(1.25))
        fit_text_to_box(dbox.text_frame, str(k.get("detail", "")), cw - 0.5, 1.25, font_name,
                        tokens["typography"]["body_pt"], min_pt=11, bold=False, color_rgb=c_txt)

    if spec.get("takeaway"):
        banner = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.75), Inches(5.85), Inches(11.83), Inches(0.82))
        banner.fill.solid()
        banner.fill.fore_color.rgb = c_pri
        banner.line.fill.background()
        tbox = slide.shapes.add_textbox(Inches(1.0), Inches(5.98), Inches(11.3), Inches(0.58))
        fit_text_to_box(tbox.text_frame, spec["takeaway"], 11.3, 0.58, font_name, 16, min_pt=12, bold=True,
                        color_rgb=RGBColor(255, 255, 255))
