"""text_autofit: Word-wrap + stepped font-size fitting delegating run styling to font_ea_patch."""
import pathlib
import sys

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent / "font_ea_patch"))
from ea_font_patch import apply_run_ea_font


def fit_text_to_box(text_frame, text: str, box_w_in: float, box_h_in: float,
                    font_name: str, base_pt: int, min_pt: int = 11,
                    bold: bool = False, color_rgb=None):
    """Set text with word_wrap=True, step down font size, and apply run-level EA font patch."""
    text_frame.word_wrap = True
    text_frame.clear()

    chosen_pt = base_pt
    while chosen_pt > min_pt:
        char_w_in = (chosen_pt / 72.0) * 0.90
        chars_per_line = max(4, int(box_w_in / char_w_in))
        lines_needed = 0
        for raw_ln in text.splitlines():
            ln_len = max(1, len(raw_ln))
            lines_needed += (ln_len + chars_per_line - 1) // chars_per_line
        line_h_in = (chosen_pt / 72.0) * 1.45
        if lines_needed * line_h_in <= box_h_in * 0.95:
            break
        chosen_pt -= 1

    for idx, raw_ln in enumerate(text.splitlines()):
        p = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
        run = p.add_run()
        apply_run_ea_font(run, raw_ln, font_name, chosen_pt, bold=bold, color_rgb=color_rgb)
    return chosen_pt
