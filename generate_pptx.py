#!/usr/bin/env python3
"""Generate qa_report.pptx — two-slide QA report."""

import subprocess, sys


# ── Install python-pptx if missing ────────────────────────────────
try:    import pptx  # noqa: F401
except ImportError:
    print("Installing python-pptx...")
    r = subprocess.run(        [sys.executable, "-m", "pip", "install", "--quiet", "python-pptx"],        capture_output=True, text=True, timeout=30)
    if r.returncode != 0:        print(f"Failed: {r.stderr}")
        sys.exit(1)

from pptx import Presentation
from pptx.util import Inches, Pt


def main():    prs = Presentation()   # default Widescreen 16:9

    # ─── Slide 1 - Title "QA Report" ──────────────────────────────
    slide1 = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout

    # Dark navy background (#283A5E)
    bg = slide1.background.fill; bg.solid()        # type: ignore [union-attr]
    from pptx.dml.color import RGBColor as RC
    bg.fore_color.rgb = RC(0x28, 0x3A, 0x5E)

    # Accent bar - top horizontal stripe (pink accent)
    bar = slide1.shapes.add_rect(Inches(0.6), Inches(0.4), Inches(9), Inches(0.12))
    bar.fill.solid();                # type: ignore [union-attr]
    bar.fill.fore_color.rgb = RC(0xF9, 0xA8, 0xD5)

    # Title textbox - large bold white text (44pt per skill guideline)
    tx1 = slide1.shapes.add_textbox(Inches(0.6), Inches(1.3), Inches(9), Inches(2))
    tf1 = tx1.text_frame; tf1.clear()          # type: ignore [union-attr]
    p  = tf1.paragraphs[0];                     # type: ignore [index, union-attr]
    r  = p.add_run();                             r.text = "QA Report"            # noqa: F841,F541
    r.font.size = Pt(44);                          r.font.bold = True;             # type: ignore [attr-defined]
    r.font.color.rgb = RC(0xFF, 0xFF, 0xFF)

    # Subtitle line (italic, muted blue)
    p2 = tf1.add_paragraph();                                     # type: ignore [union-attr]
    r2 = p2.add_run();                                           r.text = "Automated Testing Summary"   # noqa: F841,F541
    r2.font.size = Pt(18);                                       r2.font.italic = True;                   # type: ignore [attr-defined]

    # ─── Slide 2 - Results with bullets ───────────────────────────
    slide2 = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout

    # White background (light content page)
    bg2 = slide2.background.fill;       bg2.solid()              # type: ignore [union-attr]
    bg2.fore_color.rgb = RC(0xFF, 0xFF, 0xFF)

    # Header bar - light tint with accent stripe on left
    hdr_bg = slide2.shapes.add_rect(Inches(0.5), Inches(0.3), Inches(9), Inches(1.2))
    hdr_bg.fill.solid();                   # type: ignore [union-attr]
    hdr_bg.fill.fore_color.rgb = RC(0xF1, 0xF1, 0xF1)

    # Accent stripe on left of header (coral - D94F6A)
    accent = slide2.shapes.add_rect(Inches(0.5), Inches(0.3), Inches(0.08), Inches(1.2))
    accent.fill.solid();                  # type: ignore [union-attr]
    accent.fill.fore_color.rgb = RC(0xD9, 0x4F, 0x6A)

    # "Results" title - 36pt bold (skill guideline)
    tx2 = slide2.shapes.add_textbox(Inches(0.7), Inches(0.35), Inches(8.5), Inches(1))
    tf2 = tx2.text_frame;                                       p_h = tf2.paragraphs[0];            # noqa: E741,E501
    r_h = p_h.add_run();                                         r_h.text = "Results";                 # noqa: F841,F541,E501
    r_h.font.size = Pt(36);                                     

    # Bullet items - (label, value, accent RGB tuple)
    bullet_data = [        ("Passed:",   "10",     (0x2C, 0x7F, 0x4B)),   # green
        ("Failed:",     "2",      (0xD9, 0x4F, 0x6A)),               # coral/red
        ("Skipped:",    "1",       (0x7B, 0x8C, 0xA3)),              # muted blue-gray
    ]

    for idx in range(3):          lbl_txt = bullet_data[idx][0]             val_txt = bullet_data[idx][1]           accent_rgb = bullet_data[idx][2]        y_base = Inches(2.0 + idx * 1.1)

        # Colored circle bullet       circ = slide2.shapes.add_ellipse(Inches(0.6), y_base + Inches(-0.15),
                         Inches(0.35), Inches(0.35))
        circ.fill.solid();                                    # type: ignore [union-attr]
        circ.fill.fore_color.rgb = RC(*accent_rgb)

        # Big number value (e.g. "10") - 32pt bold, accent color       tx_v = slide2.shapes.add_textbox(Inches(1.4), y_base + Inches(-0.18),                                        Inches(3), Inches(0.7))
        tf_v = tx_v.text_frame;                             p_v = tf_v.paragraphs[0];              # noqa: E741,E501
        r_v = p_v.add_run();                                  r_v.text = val_txt;                    # noqa: F841,F541,E501
        r_v.font.size = Pt(32);                             r_v.font.bold = True;                   # type: ignore [attr-defined]

    print("qa_report.pptx created")


if __name__ == "__main__":    main()
