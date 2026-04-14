"""
slide_builder.py — python-pptx slide generation for IEEE UTD Meeting Deck Generator.

One function per slide type.  Call generate_deck() to produce a full Presentation.

Asset paths
-----------
  TEMPLATE_PATH  – Canva-exported title slide (user must place here)
  BACKGROUND_PATH – Full-bleed background PNG for non-title slides (user must place here)
  LOGO_PATH       – IEEE UTD logo PNG; reserved for future use (not placed by default)
"""

from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

# DrawingML namespace used when building border XML elements
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _a(tag: str) -> str:
    """Return a fully-qualified DrawingML tag name, e.g. '{...}lnL'."""
    return f"{{{_A_NS}}}{tag}"

# ---------------------------------------------------------------------------
# Asset paths
# ---------------------------------------------------------------------------

TEMPLATE_PATH = Path("templates/base_template.pptx")
BACKGROUND_PATH = Path("assets/background.png")
LOGO_PATH = Path("assets/logo.png")  # reserved — not placed on slides by default

# ---------------------------------------------------------------------------
# Brand colors
# ---------------------------------------------------------------------------

ORANGE = RGBColor(0xC7, 0x5B, 0x12)
BLUE = RGBColor(0x00, 0x72, 0xA6)
CHARCOAL = RGBColor(0x3D, 0x3D, 0x3D)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------


def generate_deck(slide_data: dict, optional_slides: list[str]) -> Presentation:
    """
    Build and return the full Presentation object.

    Parameters
    ----------
    slide_data:     Parsed JSON dict from agent.parse_content().
    optional_slides: List of optional slide keys requested by the user.

    Returns
    -------
    A python-pptx Presentation ready to be saved.
    """
    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(
            f"Title slide template not found at '{TEMPLATE_PATH}'. "
            "Please place your Canva-exported base_template.pptx there."
        )

    prs = Presentation(str(TEMPLATE_PATH))

    # --- Fixed slides ---
    build_title_slide(prs, slide_data.get("meeting_date", "MM/DD"))
    add_events_slide(prs, slide_data.get("events_rundown", []))
    add_tasks_slide(prs, slide_data.get("task_assignments", []))

    # --- Optional slides (in the order the user selected them) ---
    for key in optional_slides:
        if key == "announcements":
            add_announcements_slide(prs, slide_data.get("announcements", []))
        elif key == "shoutouts":
            add_shoutouts_slide(prs, slide_data.get("shoutouts", []))
        elif key == "budget_logistics":
            add_budget_slide(prs, slide_data.get("budget_logistics", []))

    # --- Custom slide ---
    custom = slide_data.get("custom_slide")
    if custom:
        add_custom_slide(
            prs,
            custom.get("title", "Additional Information"),
            custom.get("bullets", []),
        )

    return prs


# ---------------------------------------------------------------------------
# Title slide (mutates existing template slide)
# ---------------------------------------------------------------------------


def build_title_slide(prs: Presentation, meeting_date: str) -> None:
    """
    Replace every "MM/DD" text run on the first template slide with
    the extracted meeting_date.  The title "initiatives committee meeting"
    is already present in the template and is left untouched.
    """
    slide = prs.slides[0]
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                if "MM/DD" in run.text:
                    run.text = run.text.replace("MM/DD", meeting_date)


# ---------------------------------------------------------------------------
# Non-title slide helpers
# ---------------------------------------------------------------------------


def _get_blank_layout(prs: Presentation):
    """Return the blank slide layout (by name, falling back to the last one)."""
    for layout in prs.slide_layouts:
        if "blank" in layout.name.lower():
            return layout
    return prs.slide_layouts[-1]


def _add_slide_with_bg(prs: Presentation):
    """
    Add a new blank slide, remove any inherited placeholders,
    and set the full-bleed background image.
    """
    layout = _get_blank_layout(prs)
    slide = prs.slides.add_slide(layout)

    # Remove any placeholder shapes inherited from the layout
    for ph in list(slide.placeholders):
        sp = ph._element
        sp.getparent().remove(sp)

    # Full-bleed background (insert behind all other shapes)
    if BACKGROUND_PATH.exists():
        pic = slide.shapes.add_picture(
            str(BACKGROUND_PATH), 0, 0, prs.slide_width, prs.slide_height
        )
        el = pic._element
        el.getparent().remove(el)
        slide.shapes._spTree.insert(2, el)

    return slide


def _add_slide_title(slide, prs: Presentation, title_text: str) -> None:
    """Add an orange bold Calibri title text box near the top of the slide."""
    txbox = slide.shapes.add_textbox(
        Inches(0.5),
        Inches(0.25),
        prs.slide_width - Inches(1),
        Inches(0.65),
    )
    tf = txbox.text_frame
    tf.word_wrap = False
    para = tf.paragraphs[0]
    run = para.add_run()
    run.text = title_text
    run.font.name = "Calibri"
    run.font.size = Pt(28)
    run.font.bold = True
    run.font.color.rgb = ORANGE


# ---------------------------------------------------------------------------
# Table helper (shared by events, tasks, budget slides)
# ---------------------------------------------------------------------------


def _set_cell_text(
    cell,
    text: str,
    bold: bool = False,
    color: RGBColor = CHARCOAL,
    font_size: int = 12,
    align=PP_ALIGN.LEFT,
) -> None:
    tf = cell.text_frame
    tf.word_wrap = True
    para = tf.paragraphs[0]
    para.alignment = align
    # Reuse or create the first run
    if para.runs:
        run = para.runs[0]
    else:
        run = para.add_run()
    run.text = text
    run.font.name = "Calibri"
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color


def _set_cell_border(cell, color: RGBColor = BLUE) -> None:
    """Apply a solid 1-pt border on all four sides of a table cell."""
    hex_color = f"{color[0]:02X}{color[1]:02X}{color[2]:02X}"
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()

    for side in ("lnL", "lnR", "lnT", "lnB"):
        # Remove any pre-existing border element for this side
        for existing in tcPr.findall(_a(side)):
            tcPr.remove(existing)

        ln = etree.SubElement(tcPr, _a(side))
        ln.set("w", "12700")   # 1 pt in EMU
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solid_fill = etree.SubElement(ln, _a("solidFill"))
        srgb = etree.SubElement(solid_fill, _a("srgbClr"))
        srgb.set("val", hex_color)
        prstDash = etree.SubElement(ln, _a("prstDash"))
        prstDash.set("val", "solid")


def _build_table(
    slide,
    prs: Presentation,
    headers: list[str],
    rows: list[list[str]],
    top_offset=None,
) -> None:
    """
    Add a formatted table to *slide*.

    Header row: orange fill, white bold text.
    Data rows:  white fill, charcoal text.
    All borders: blue.
    """
    if top_offset is None:
        top_offset = Inches(1.1)

    col_count = len(headers)
    row_count = len(rows) + 1  # +1 for header

    left = Inches(0.5)
    width = prs.slide_width - Inches(1)
    row_h = Inches(0.45)
    height = row_h * row_count

    tbl_shape = slide.shapes.add_table(row_count, col_count, left, top_offset, width, height)
    table = tbl_shape.table

    # Equal column widths
    col_width = width // col_count
    for i in range(col_count):
        table.columns[i].width = col_width

    # Header row
    for i, header in enumerate(headers):
        cell = table.cell(0, i)
        cell.fill.solid()
        cell.fill.fore_color.rgb = ORANGE
        _set_cell_text(cell, header, bold=True, color=WHITE, font_size=13, align=PP_ALIGN.CENTER)
        _set_cell_border(cell)

    # Data rows
    for r, row_data in enumerate(rows):
        for c, value in enumerate(row_data):
            cell = table.cell(r + 1, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = WHITE
            _set_cell_text(cell, str(value), color=CHARCOAL, font_size=11)
            _set_cell_border(cell)


# ---------------------------------------------------------------------------
# Fixed slides
# ---------------------------------------------------------------------------


def add_events_slide(prs: Presentation, events: list) -> None:
    """Upcoming Events — table with Event / Date / Description columns."""
    slide = _add_slide_with_bg(prs)
    _add_slide_title(slide, prs, "Upcoming Events")

    if not events:
        events = [{"name": "TBD", "date": "TBD", "description": "No events listed"}]

    rows = [
        [e.get("name", ""), e.get("date", ""), e.get("description", "")]
        for e in events
    ]
    _build_table(slide, prs, ["Event", "Date", "Description"], rows)


def add_tasks_slide(prs: Presentation, tasks: list) -> None:
    """Action Items — table with Owner / Task / Due Date columns."""
    slide = _add_slide_with_bg(prs)
    _add_slide_title(slide, prs, "Action Items")

    if not tasks:
        tasks = [{"owner": "TBD", "task": "No tasks listed", "due_date": "TBD"}]

    rows = [
        [t.get("owner", ""), t.get("task", ""), t.get("due_date", "")]
        for t in tasks
    ]
    _build_table(slide, prs, ["Owner", "Task", "Due Date"], rows)


# ---------------------------------------------------------------------------
# Optional slides
# ---------------------------------------------------------------------------


def _add_bullet_slide(prs: Presentation, title: str, bullets: list) -> None:
    """Generic bullet-list slide (used for Announcements, Shoutouts, Custom)."""
    slide = _add_slide_with_bg(prs)
    _add_slide_title(slide, prs, title)

    if not bullets:
        bullets = ["No items listed"]

    txbox = slide.shapes.add_textbox(
        Inches(0.5),
        Inches(1.1),
        prs.slide_width - Inches(1),
        prs.slide_height - Inches(1.6),
    )
    tf = txbox.text_frame
    tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.space_before = Pt(6)
        run = para.add_run()
        run.text = f"\u2022  {bullet}"
        run.font.name = "Calibri"
        run.font.size = Pt(18)
        run.font.color.rgb = CHARCOAL


def add_announcements_slide(prs: Presentation, bullets: list) -> None:
    _add_bullet_slide(prs, "Announcements", bullets)


def add_shoutouts_slide(prs: Presentation, bullets: list) -> None:
    _add_bullet_slide(prs, "Shoutouts", bullets)


def add_budget_slide(prs: Presentation, items: list) -> None:
    """Budget / Logistics — table with Item / Estimated Cost / Notes columns."""
    slide = _add_slide_with_bg(prs)
    _add_slide_title(slide, prs, "Budget / Logistics")

    if not items:
        items = [{"item": "TBD", "estimated_cost": "TBD", "notes": "No items listed"}]

    rows = [
        [item.get("item", ""), item.get("estimated_cost", ""), item.get("notes", "")]
        for item in items
    ]
    _build_table(slide, prs, ["Item", "Estimated Cost", "Notes"], rows)


def add_custom_slide(prs: Presentation, title: str, bullets: list) -> None:
    _add_bullet_slide(prs, title, bullets)
