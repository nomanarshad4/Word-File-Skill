"""
Editorial PowerPoint (.pptx) Builder Helpers
============================================
Reusable python-pptx + matplotlib primitives implementing a clean 4-surface
editorial presentation theme (Vermilion Hero, Warm Cream Card, Deep Crimson
Ledger, Deep Espresso Directory, and Electric Cyan accents).

Key safeguards built in:
  - Uses verified Windows fonts (Impact, Cascadia Mono, Segoe UI; Consolas in matplotlib)
  - Preserves Slide 1 untouched when rebuilding a deck the user edited in PowerPoint
  - Safely writes speaker notes even when PowerPoint strips default notes placeholders

Requirements:
  pip install python-pptx matplotlib numpy
"""

from pathlib import Path
import numpy as np

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Circle, Polygon, Rectangle

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE


# ---------------------------------------------------------------------------
# Color Palette & Font Constants
# ---------------------------------------------------------------------------
PALETTE = {
    "vermilion":     "#C82800",
    "crimson":       "#9B1D00",
    "crimson_line":  "#C24E32",
    "crimson_muted": "#E8B6A8",
    "cream_hero":    "#F9F2E3",
    "cream":         "#F6EFE0",
    "oat":           "#EDE4D0",
    "oat_border":    "#D1C4AC",
    "espresso":      "#180B06",
    "espresso_tab":  "#1C0E08",
    "roast":         "#26120B",
    "roast_border":  "#4A2B1F",
    "roast_line":    "#3A2017",
    "roast_inner":   "#1B0D08",
    "cyan":          "#1CE6F5",
    "teal":          "#008B99",
    "ink_dark":      "#1A0E09",
    "ink_body":      "#3A2A22",
    "ink_muted":     "#6E5E53",
    "ink_cocoa":     "#B8A398",
}

FONT_DISPLAY   = "Impact"
FONT_MONO      = "Cascadia Mono"
FONT_MONO_BOLD = "Cascadia Mono SemiBold"
FONT_MONO_PLOT = "Consolas"  # Avoids matplotlib font-cache warnings on Windows
FONT_BODY      = "Segoe UI"


def hex_to_rgb(hex_color: str) -> RGBColor:
    """Convert a '#RRGGBB' hex string to a python-pptx RGBColor."""
    cleaned = hex_color.lstrip("#")
    return RGBColor(int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))


# ---------------------------------------------------------------------------
# Presentation Setup & Slide Preservation
# ---------------------------------------------------------------------------
def remove_slides_after_first(prs: Presentation) -> None:
    """Keep Slide 1 completely untouched and cleanly delete Slides 2..N."""
    slide_id_list = prs.slides._sldIdLst
    for slide_id in list(slide_id_list)[1:]:
        prs.part.drop_rel(slide_id.rId)
        slide_id_list.remove(slide_id)


def create_widescreen_deck(existing_pptx: Path = None) -> Presentation:
    """Create a fresh 16:9 presentation or load an existing deck preserving Slide 1."""
    if existing_pptx and existing_pptx.exists():
        prs = Presentation(str(existing_pptx))
        remove_slides_after_first(prs)
        return prs

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


# ---------------------------------------------------------------------------
# Hero Backdrop Renderer (4K Vermilion + Smooth Cream Wave & Cloud)
# ---------------------------------------------------------------------------
def render_hero_backdrop(output_path: Path) -> None:
    """Render a smooth 3840x2160 vermilion hero backdrop with an organic cream wave."""
    fig = plt.figure(figsize=(3840 / 300, 2160 / 300), dpi=300)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 16)
    ax.set_ylim(0, 9)
    ax.axis("off")

    ax.add_patch(Rectangle((0, 0), 16, 9, facecolor=PALETTE["vermilion"], edgecolor="none"))

    t = np.linspace(0, 1, 240)
    top_x = 14.9 * (1 - t) ** 2 + 12.6 * 2 * (1 - t) * t + 8.6 * t ** 2
    top_y = 9.35 * (1 - t) ** 2 + 6.75 * 2 * (1 - t) * t + 5.15 * t ** 2
    bot_x = 16.5 * (1 - t) ** 2 + 14.4 * 2 * (1 - t) * t + 8.6 * t ** 2
    bot_y = 7.35 * (1 - t) ** 2 + 4.75 * 2 * (1 - t) * t + 4.55 * t ** 2

    cap_angles = np.linspace(np.pi * 0.5, np.pi * 1.5, 40)
    cap_x = 8.6 + 0.30 * np.cos(cap_angles)
    cap_y = 4.85 + 0.30 * np.sin(cap_angles)

    wave_points = np.vstack([
        np.column_stack([top_x, top_y]),
        np.column_stack([cap_x, cap_y]),
        np.column_stack([bot_x[::-1], bot_y[::-1]]),
    ])
    ax.add_patch(Polygon(wave_points, closed=True, facecolor=PALETTE["cream_hero"], edgecolor="none", antialiased=True))

    cloud_circles = [
        (0.55, 0.70, 1.35),
        (2.05, 1.05, 1.32),
        (3.55, 0.35, 1.25),
        (4.55, -0.35, 1.15),
        (0.00, 1.45, 0.95),
    ]
    for cx, cy, radius in cloud_circles:
        ax.add_patch(Circle((cx, cy), radius, facecolor=PALETTE["cream_hero"], edgecolor="none", antialiased=True))

    ax.add_patch(Polygon([(0, 0), (5.2, 0), (3.8, 0.9), (0, 1.2)], closed=True, facecolor=PALETTE["cream_hero"], edgecolor="none"))

    fig.savefig(output_path, dpi=300, facecolor=PALETTE["vermilion"])
    plt.close(fig)


# ---------------------------------------------------------------------------
# Slide Drawing Primitives
# ---------------------------------------------------------------------------
def set_slide_background(slide, hex_color: str) -> None:
    """Fill a slide background with a solid hex color."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = hex_to_rgb(hex_color)


def set_speaker_notes(slide, notes_text: str) -> None:
    """Write speaker notes safely even if PowerPoint removed default notes placeholders."""
    notes_slide = slide.notes_slide
    if notes_slide.notes_text_frame is not None:
        notes_slide.notes_text_frame.text = notes_text
        return

    for shape in notes_slide.shapes:
        if shape.has_text_frame:
            shape.text_frame.text = notes_text
            return


def add_rectangle(slide, left, top, width, height, fill_hex=None, line_hex=None,
                  line_pt=1.0, rounded=False, radius=0.06):
    """Add a flat or rounded rectangle with optional solid fill and hairline border."""
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    if rounded:
        shape.adjustments[0] = radius

    if fill_hex:
        shape.fill.solid()
        shape.fill.fore_color.rgb = hex_to_rgb(fill_hex)
    else:
        shape.fill.background()

    if line_hex:
        shape.line.color.rgb = hex_to_rgb(line_hex)
        shape.line.width = Pt(line_pt)
    else:
        shape.line.fill.background()

    shape.shadow.inherit = False
    return shape


def add_pill_badge(slide, left, top, width, height, text, fill_hex=None, line_hex=None,
                   text_hex=PALETTE["ink_dark"], font_name=FONT_MONO_BOLD, font_size=10, bold=False):
    """Add a capsule-shaped pill badge with centered label text."""
    shape = add_rectangle(slide, left, top, width, height, fill_hex=fill_hex, line_hex=line_hex,
                          line_pt=1.0, rounded=True, radius=0.5)
    tf = shape.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.08)
    tf.margin_top = tf.margin_bottom = Inches(0.02)

    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = hex_to_rgb(text_hex)
    return shape


def add_text_box(slide, left, top, width, height, text="", font_name=FONT_BODY, font_size=13,
                 color_hex=PALETTE["ink_dark"], bold=False, italic=False,
                 align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.20):
    """Add a clean, wrapped text box with exact typography and line spacing."""
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.01)

    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    if text:
        run = p.add_run()
        run.text = text
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.color.rgb = hex_to_rgb(color_hex)
    return box


def add_horizontal_rule(slide, left, top, width, color_hex, thickness_pt=0.85):
    """Draw a crisp horizontal hairline divider."""
    return add_rectangle(slide, left, top, width, max(thickness_pt / 72.0, 0.012), fill_hex=color_hex)


def add_vertical_rule(slide, left, top, height, color_hex, thickness_pt=0.85):
    """Draw a crisp vertical hairline divider."""
    return add_rectangle(slide, left, top, max(thickness_pt / 72.0, 0.012), height, fill_hex=color_hex)
