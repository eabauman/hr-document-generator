#!/usr/bin/env python3
"""Generate editable Woolems-style Word job descriptions from a JSON file.

Examples:
    python3 woolems_job_description_generator.py
    python3 woolems_job_description_generator.py --list
    python3 woolems_job_description_generator.py --role HR-JD-014

Install the dependency with: python3 -m pip install python-docx
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

try:
    from docx import Document
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
    from docx.enum.text import WD_TAB_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, RGBColor
except ImportError:
    sys.exit("Missing python-docx. Install it with: python3 -m pip install python-docx")

HERE = Path(__file__).resolve().parent
DEFAULT_DATA = HERE / "woolems_positions.json"
DEFAULT_OUTPUT = HERE / "generated_job_descriptions"

# Visual identity. Changes here apply to every position.
FONT = "Arial"
TEXT = "232323"
MUTED = "606060"
RULE = "B8B8B8"
PAGE_WIDTH = 8.5
PAGE_HEIGHT = 11
SIDE_MARGIN = 0.78
CONTENT_WIDTH = PAGE_WIDTH - 2 * SIDE_MARGIN


def set_font(style, size, color=TEXT, bold=False):
    """Apply a consistent typeface and remove conflicting theme-font attributes."""
    style.font.name = FONT
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = RGBColor.from_string(color)
    fonts = style.element.get_or_add_rPr().find(qn("w:rFonts"))
    if fonts is not None:
        for attribute in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
            fonts.attrib.pop(qn(f"w:{attribute}"), None)


def add_style(document, name, size, before=0, after=0,
              bold=False, color=TEXT, keep_next=False):
    """Create or customize a named, editable Word paragraph style."""
    if name in document.styles:
        style = document.styles[name]
    else:
        style = document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    set_font(style, size, color, bold)
    fmt = style.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = 1.08
    fmt.keep_with_next = keep_next


def configure_document(document):
    """Page geometry and reusable paragraph styles."""
    section = document.sections[0]
    section.page_width = Inches(PAGE_WIDTH)
    section.page_height = Inches(PAGE_HEIGHT)
    section.left_margin = section.right_margin = Inches(SIDE_MARGIN)
    section.top_margin = Inches(0.72)
    section.bottom_margin = Inches(0.66)
    section.header_distance = Inches(0.27)
    section.footer_distance = Inches(0.29)

    add_style(document, "Normal", 10.5, after=5)
    add_style(document, "Title", 28, after=4, bold=True, keep_next=True)
    add_style(document, "JD Continued", 16, after=1, bold=True, keep_next=True)
    add_style(document, "Heading 1", 13, before=9, after=4, bold=True, keep_next=True)
    add_style(document, "Heading 2", 10.5, before=6, after=2, bold=True, keep_next=True)
    add_style(document, "JD Bullet", 10.5, after=3)
    add_style(document, "JD Meta", 9, after=3, color=MUTED)
    add_style(document, "JD Small", 9, after=4, color=MUTED)
    add_style(document, "JD Header", 9, bold=True, color=MUTED)
    add_style(document, "JD Footer", 8, color=MUTED)
    add_style(document, "JD Label", 8, after=2, bold=True, color=MUTED)
    add_style(document, "JD Value", 10, after=7)

    for name in ("Title", "Heading 1", "Heading 2"):
        properties = document.styles[name].element.get_or_add_pPr()
        border = properties.find(qn("w:pBdr"))
        if border is not None:
            properties.remove(border)

    # Native Word bullet numbering rather than typed bullet characters.
    bullets = document.styles["List Bullet"]
    set_font(bullets, 10.5)
    fmt = bullets.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(3)
    fmt.line_spacing = 1.06
    fmt.left_indent = Inches(0.17)
    fmt.first_line_indent = Inches(-0.17)


def add_rule(paragraph, above=False):
    """Thin architectural rule above/below a paragraph (Word XML)."""
    borders = OxmlElement("w:pBdr")
    edge = OxmlElement("w:top" if above else "w:bottom")
    for attribute, value in {
        "val": "single", "sz": "4", "space": "6", "color": RULE
    }.items():
        edge.set(qn(f"w:{attribute}"), value)
    borders.append(edge)
    paragraph._p.get_or_add_pPr().append(borders)


def add_page_number(paragraph):
    """Insert a native PAGE field so Word updates numbering as pages change."""
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    paragraph._p.append(field)


def add_header_footer(document, config, position):
    section = document.sections[0]
    header = section.header.paragraphs[0]
    header.style = "JD Header"
    header.paragraph_format.tab_stops.add_tab_stop(
        Inches(CONTENT_WIDTH), WD_TAB_ALIGNMENT.RIGHT
    )
    wordmark = header.add_run(config["header_wordmark"])
    wordmark.font.color.rgb = RGBColor.from_string(TEXT)
    wordmark.font.size = Pt(11)
    header.add_run("\t" + config["header_label"])
    add_rule(header)

    footer = section.footer.paragraphs[0]
    footer.style = "JD Footer"
    footer.paragraph_format.tab_stops.add_tab_stop(
        Inches(CONTENT_WIDTH), WD_TAB_ALIGNMENT.RIGHT
    )
    footer.add_run(
        position["document_id"] + "  /  " + config["footer_status"]
        + "  /  " + config["footer_date"]
    )
    footer.add_run("\t")
    add_page_number(footer)
    add_rule(footer, above=True)


def add_metadata_table(document, fields):
    """A 2 x 3 grid of position-specific labels and values."""
    table = document.add_table(rows=2, cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    width = Inches(CONTENT_WIDTH / 3)
    for column in table.columns:
        column.width = width
    for row in table.rows:
        for cell in row.cells:
            cell.width = width

    for i, field in enumerate(fields):
        cell = table.cell(i // 3, i % 3)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
        label = cell.paragraphs[0]
        label.style = "JD Label"
        label.add_run(field["label"])
        cell.add_paragraph(field["value"], "JD Value")

    borders = OxmlElement("w:tblBorders")
    bottom = OxmlElement("w:bottom")
    for attribute, value in {"val": "single", "sz": "4", "color": RULE}.items():
        bottom.set(qn(f"w:{attribute}"), value)
    borders.append(bottom)
    table._tbl.tblPr.append(borders)


def add_bullet_groups(document, groups):
    for group in groups:
        document.add_paragraph(group["heading"], "Heading 2")
        for item in group["bullets"]:
            document.add_paragraph(item, "List Bullet")


def add_paragraphs(document, paragraphs):
    for paragraph in paragraphs:
        document.add_paragraph(paragraph)


def add_acknowledgment_signature(document):
    table = document.add_table(rows=1, cols=2)
    table.autofit = False
    widths = (4.65, CONTENT_WIDTH - 4.65)
    for column, width in zip(table.columns, widths):
        column.width = Inches(width)
    # Keep the signature lines and labels together on one page.
    table.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    for index, (cell, width, label) in enumerate(zip(
        table.rows[0].cells, widths, ("Employee signature", "Date")
    )):
        cell.width = Inches(width)
        paragraph = cell.paragraphs[0]
        paragraph.paragraph_format.space_before = Pt(44)
        paragraph.paragraph_format.space_after = Pt(3)
        paragraph.add_run("_" * (32 if index == 0 else 16))
        cell.add_paragraph(label, "JD Small")


def build_document(config, position, destination):
    """Build one native .docx file from an editable position dictionary."""
    document = Document()
    configure_document(document)
    add_header_footer(document, config, position)

    document.add_paragraph(position["title"], "Title")
    document.add_paragraph(position["job_family"], "JD Meta")
    add_metadata_table(document, position["metadata"])

    document.add_paragraph("01   Position overview", "Heading 1")
    add_paragraphs(document, position["overview"])

    document.add_paragraph("02   Essential duties and responsibilities", "Heading 1")
    add_bullet_groups(document, position["duties_page_1"])

    # This intentional page split reproduces the two-page Woolems layout.
    # If duties_page_2 is empty, no manual break is inserted.
    if position["duties_page_2"]:
        document.add_page_break()
        document.add_paragraph(position["title"], "JD Continued")
        document.add_paragraph(
            "02   Essential duties and responsibilities (continued)", "Heading 1"
        )
        add_bullet_groups(document, position["duties_page_2"])

    document.add_paragraph("03   Qualifications", "Heading 1")
    add_bullet_groups(document, position["qualifications"])

    document.add_paragraph("04   Work environment and performance expectations", "Heading 1")
    add_paragraphs(document, position["work_environment_and_performance"])

    document.add_paragraph("05   Acknowledgment", "Heading 1")
    add_paragraphs(document, position["acknowledgment"])
    add_acknowledgment_signature(document)

    document.core_properties.title = config["company"] + " Position Description – " + position["title"]
    document.core_properties.subject = "Draft for management review" if config["footer_status"] == "DRAFT" else "Position description"
    document.core_properties.author = config["author"]
    document.save(destination)


def load_data(path):
    """Read and validate the data before creating any files."""
    with path.open(encoding="utf-8") as source:
        config = json.load(source)
    required_config = ("company", "header_wordmark", "header_label", "footer_status", "footer_date", "author")
    if any(not isinstance(config.get(key), str) or not config[key].strip() for key in required_config):
        raise ValueError("Every company and document-control field must be a nonempty string.")
    positions = config.get("positions")
    if not isinstance(positions, list) or not positions:
        raise ValueError("The JSON file must contain a nonempty positions list.")
    ids, filenames = set(), set()

    def validate_text_list(items, label, allow_empty=False):
        if not isinstance(items, list) or (not items and not allow_empty):
            raise ValueError(f"{label} must be a list of text items.")
        if any(not isinstance(item, str) or not item.strip() for item in items):
            raise ValueError(f"{label} contains blank or non-text items.")

    for position in positions:
        for key in ("document_id", "title", "filename", "job_family"):
            if not isinstance(position.get(key), str) or not position[key].strip():
                raise ValueError(f"A position is missing a nonempty {key}.")
        code = position["document_id"]
        filename = position["filename"]
        if Path(filename).name != filename or "/" in filename or "\\" in filename or not filename.lower().endswith(".docx"):
            raise ValueError(f"{code}: filename must be a plain .docx filename.")
        if code.casefold() in ids or filename.casefold() in filenames:
            raise ValueError(f"Duplicate ID or filename: {code}, {filename}")
        ids.add(code.casefold())
        filenames.add(filename.casefold())

        metadata = position.get("metadata")
        if not isinstance(metadata, list) or len(metadata) != 6:
            raise ValueError(f"{code}: metadata must contain exactly six entries.")
        for entry in metadata:
            if any(not isinstance(entry.get(key), str) or not entry[key].strip() for key in ("label", "value")):
                raise ValueError(f"{code}: every metadata entry needs a label and value.")
        for key in ("overview", "work_environment_and_performance", "acknowledgment"):
            validate_text_list(position.get(key), f"{code}: {key}")
        for key in ("duties_page_1", "duties_page_2", "qualifications"):
            groups = position.get(key)
            if not isinstance(groups, list) or (not groups and key != "duties_page_2"):
                raise ValueError(f"{code}: {key} must be a list of subsection groups.")
            for group in groups:
                if not isinstance(group.get("heading"), str) or not group["heading"].strip():
                    raise ValueError(f"{code}: {key} contains an empty heading.")
                validate_text_list(group.get("bullets"), f"{code}: {group['heading']}")
    return config


def select_positions(positions, requested):
    """Match document IDs or titles, including unique abbreviations/partial titles."""
    if not requested:
        return positions
    selected = []
    for name in requested:
        needle = name.strip().casefold()
        exact = [p for p in positions if needle in (
            p["document_id"].casefold(), p["title"].casefold(),
            p["filename"].casefold()
        )]
        matches = exact or [p for p in positions if needle in p["title"].casefold()]
        if len(matches) != 1:
            options = ", ".join(p["title"] for p in matches) or "none"
            raise ValueError(f"Role {name!r} is missing or ambiguous. Matches: {options}. Use --list.")
        if matches[0] not in selected:
            selected.append(matches[0])
    return selected


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--data", type=Path, default=DEFAULT_DATA, help="JSON data file")
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT, help="Destination directory")
    parser.add_argument("--role", action="append", help="Generate a specific document ID or title; repeat to select several")
    parser.add_argument("--list", action="store_true", help="List positions without generating files")
    parser.add_argument("--overwrite", action="store_true", help="Replace existing output files")
    args = parser.parse_args(argv)

    try:
        config = load_data(args.data)
        if args.list:
            for position in config["positions"]:
                print(f"{position['document_id']}  {position['title']}")
            return 0
        selected = select_positions(config["positions"], args.role)
        args.output_dir.mkdir(parents=True, exist_ok=True)
        destinations = [args.output_dir / position["filename"] for position in selected]
        existing = [path for path in destinations if path.exists()]
        if existing and not args.overwrite:
            names = ", ".join(path.name for path in existing)
            raise FileExistsError(f"Existing output: {names}. Choose a new folder or use --overwrite.")
        for position, path in zip(selected, destinations):
            build_document(config, position, path)
            print(f"Created {position['document_id']}: {path}")
        print(f"\nGenerated {len(destinations)} job description(s). Review page breaks in Word before issuing.")
        return 0
    except (OSError, ValueError, KeyError, TypeError, AttributeError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
