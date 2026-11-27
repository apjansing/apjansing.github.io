# /// script
# requires-python = ">=3.11"
# dependencies = ["pyyaml", "python-docx", "reportlab"]
# ///
"""Render _data/resume.yml into ATS-friendly DOCX, PDF and plain text, one set per variant.

ATS rules this layout follows: one column, standard section headings, contact
details in the body (not a page header), no tables, images or icons, real text
in the PDF, US Letter.

    uv run build.py              # every variant
    uv run build.py veteran      # just one
"""

import sys
from pathlib import Path

import yaml
from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import Flowable, KeepTogether, Paragraph, SimpleDocTemplate, Spacer

HERE = Path(__file__).parent
DATA = HERE.parent.parent / "_data" / "resume.yml"  # also feeds the Jekyll site
OUT = HERE / "out"
MARGIN = 0.6  # inches
ACCENT = "1F3A5F"
SEP = "  |  "


# --- variant filtering -------------------------------------------------------

def visible(item, variant):
    if not isinstance(item, dict):
        return True
    if "only" in item and variant not in item["only"]:
        return False
    return variant not in item.get("skip", [])


def text_of(item):
    return item["text"] if isinstance(item, dict) else item


def model_for(data, variant):
    """The resume as plain sections, with everything the variant hides removed."""
    sections = [("Summary", ("para", data["summary"]))]
    sections.append(("Skills", ("skills", data["skills"])))
    sections.append(("Experience", ("entries", [
        {**job, "bullets": [text_of(b) for b in job["bullets"] if visible(b, variant)]}
        for job in data["experience"] if visible(job, variant)
    ])))
    projects = [
        {"title": p["name"], "org": p.get("link", ""), "dates": str(p.get("dates", "")),
         "bullets": [text_of(b) for b in p["bullets"] if visible(b, variant)]}
        for p in data.get("projects", []) if visible(p, variant)
    ]
    if projects:
        sections.append(("Projects", ("entries", projects)))
    sections.append(("Education", ("education", data["education"])))
    mil = data.get("military")
    if mil and visible(mil, variant):
        entries = [text_of(e) for e in mil["entries"] if visible(e, variant)]
        if entries:
            sections.append((mil.get("heading", "Military Service"), ("lines", entries)))
    return sections


def entry_left(e):
    # Jobs read "Title, Company, Location"; projects read "Name, link".
    if "company" in e:
        return e["title"], f"{e['company']}{SEP}{e['location']}"
    return e["title"], e["org"]


def skill_items(s):
    return ", ".join(s["items"])


def contact_line(c):
    return SEP.join([c["location"], c["phone"], c["email"], *c["links"]])


# --- DOCX --------------------------------------------------------------------

def _docx_rule(paragraph):
    """Bottom border on a paragraph: a heading underline that is not a table or image."""
    ppr = paragraph._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    for k, v in {"w:val": "single", "w:sz": "6", "w:space": "1", "w:color": ACCENT}.items():
        bottom.set(qn(k), v)
    bdr.append(bottom)
    ppr.append(bdr)


def _docx_para(doc, space_after=2, space_before=0):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    return p


def build_docx(data, sections, path):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Inches(MARGIN))
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"  # present in Word, Google Docs and Pages alike
    normal.font.size = Pt(10)
    usable = Inches(8.5 - 2 * MARGIN)

    c = data["contact"]
    p = _docx_para(doc, 0)
    r = p.add_run(c["name"])
    r.bold, r.font.size, r.font.color.rgb = True, Pt(20), RGBColor.from_string(ACCENT)
    p = _docx_para(doc, 0)
    p.add_run(c["headline"]).font.size = Pt(12)
    _docx_para(doc, 4).add_run(contact_line(c)).font.size = Pt(9.5)

    for heading, (kind, body) in sections:
        h = _docx_para(doc, 3, 8)
        hr = h.add_run(heading.upper())
        hr.bold, hr.font.size, hr.font.color.rgb = True, Pt(11.5), RGBColor.from_string(ACCENT)
        _docx_rule(h)

        if kind == "para":
            _docx_para(doc, 2).add_run(body)
        elif kind == "skills":
            for s in body:
                p = _docx_para(doc, 1)
                p.add_run(f"{s['label']}: ").bold = True
                p.add_run(skill_items(s))
        elif kind == "lines":
            for line in body:
                _docx_para(doc, 1).add_run(line)
        elif kind == "education":
            for ed in body:
                p = _docx_para(doc, 1)
                p.paragraph_format.tab_stops.add_tab_stop(usable, WD_TAB_ALIGNMENT.RIGHT)
                p.add_run(ed["degree"]).bold = True
                p.add_run(f"\t{ed['dates']}")
                rest = f"{ed['school']}{SEP}{ed['location']}"
                if ed.get("detail"):
                    rest += f"{SEP}{ed['detail']}"
                _docx_para(doc, 3).add_run(rest)
        elif kind == "entries":
            for e in body:
                title, org = entry_left(e)
                p = _docx_para(doc, 1, 4)
                p.paragraph_format.keep_with_next = True
                p.paragraph_format.tab_stops.add_tab_stop(usable, WD_TAB_ALIGNMENT.RIGHT)
                p.add_run(title).bold = True
                p.add_run(f"{SEP}{org}\t{e['dates']}")
                for b in e["bullets"]:
                    bp = doc.add_paragraph(b, style="List Bullet")
                    fmt = bp.paragraph_format
                    fmt.space_after = Pt(1)
                    fmt.left_indent, fmt.first_line_indent = Inches(0.22), Inches(-0.16)
    doc.save(path)


# --- PDF ---------------------------------------------------------------------

class SplitLine(Flowable):
    """One line with text on the left and the right; extracts as a single line."""

    def __init__(self, left_bold, left_rest, right, width, size=10.5):
        super().__init__()
        self.parts, self.right, self.width, self.size = (left_bold, left_rest), right, width, size

    def wrap(self, *_):
        return self.width, self.size * 1.35

    def draw(self):
        cv, y = self.canv, self.size * 0.3
        cv.setFont("Helvetica-Bold", self.size)
        cv.drawString(0, y, self.parts[0])
        x = cv.stringWidth(self.parts[0], "Helvetica-Bold", self.size)
        cv.setFont("Helvetica", self.size)
        cv.drawString(x, y, self.parts[1])
        cv.drawRightString(self.width, y, self.right)


class Rule(Flowable):
    def __init__(self, width):
        super().__init__()
        self.width = width

    def wrap(self, *_):
        return self.width, 4

    def draw(self):
        self.canv.setStrokeColor(HexColor("#" + ACCENT))
        self.canv.setLineWidth(0.7)
        self.canv.line(0, 2, self.width, 2)


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def build_pdf(data, sections, path):
    width = (8.5 - 2 * MARGIN) * inch
    base = ParagraphStyle("base", fontName="Helvetica", fontSize=10, leading=12.6)
    styles = {
        "name": ParagraphStyle("name", parent=base, fontName="Helvetica-Bold", fontSize=20,
                               leading=24, textColor=HexColor("#" + ACCENT)),
        "headline": ParagraphStyle("headline", parent=base, fontSize=12, leading=15),
        "contact": ParagraphStyle("contact", parent=base, fontSize=9, leading=12, spaceAfter=2),
        "heading": ParagraphStyle("heading", parent=base, fontName="Helvetica-Bold", fontSize=11,
                                  leading=14, spaceBefore=8, textColor=HexColor("#" + ACCENT)),
        "body": ParagraphStyle("body", parent=base, spaceAfter=2),
        "bullet": ParagraphStyle("bullet", parent=base, leftIndent=14, bulletIndent=4, spaceAfter=1.5),
    }
    c = data["contact"]
    story = [
        Paragraph(esc(c["name"]), styles["name"]),
        Paragraph(esc(c["headline"]), styles["headline"]),
        Paragraph(esc(contact_line(c)), styles["contact"]),
    ]
    for heading, (kind, body) in sections:
        story += [Paragraph(heading.upper(), styles["heading"]), Rule(width), Spacer(1, 2)]
        if kind == "para":
            story.append(Paragraph(esc(body), styles["body"]))
        elif kind == "skills":
            story += [Paragraph(f"<b>{esc(s['label'])}:</b> {esc(skill_items(s))}", styles["body"])
                      for s in body]
        elif kind == "lines":
            story += [Paragraph(esc(line), styles["body"]) for line in body]
        elif kind == "education":
            for ed in body:
                rest = f"{ed['school']}{SEP}{ed['location']}"
                if ed.get("detail"):
                    rest += f"{SEP}{ed['detail']}"
                story += [SplitLine(ed["degree"], "", ed["dates"], width, 10),
                          Paragraph(esc(rest), styles["body"])]
        elif kind == "entries":
            for e in body:
                title, org = entry_left(e)
                block = [Spacer(1, 3), SplitLine(title, f"{SEP}{org}", e["dates"], width, 10)]
                block += [Paragraph(esc(b), styles["bullet"], bulletText="•") for b in e["bullets"]]
                # Keep the job line with its first bullets; long jobs may still split.
                story += [KeepTogether(block[:3]), *block[3:]]
    m = MARGIN * inch
    SimpleDocTemplate(str(path), pagesize=LETTER, leftMargin=m, rightMargin=m, topMargin=m,
                      bottomMargin=m, title=f"{c['name']} - Resume", author=c["name"],
                      invariant=1).build(story)  # no timestamp/ID: same input, same bytes


# --- plain text (for pasting into application forms) -------------------------

def build_txt(data, sections, path):
    c = data["contact"]
    out = [c["name"], c["headline"], contact_line(c)]
    for heading, (kind, body) in sections:
        out += ["", heading.upper()]
        if kind == "para":
            out.append(body)
        elif kind == "skills":
            out += [f"{s['label']}: {skill_items(s)}" for s in body]
        elif kind == "lines":
            out += body
        elif kind == "education":
            for ed in body:
                out.append(f"{ed['degree']}{SEP}{ed['school']}{SEP}{ed['location']}{SEP}{ed['dates']}")
        elif kind == "entries":
            for e in body:
                title, org = entry_left(e)
                out += ["", f"{title}{SEP}{org}{SEP}{e['dates']}", *[f"- {b}" for b in e["bullets"]]]
    path.write_text("\n".join(out) + "\n")


def main():
    data = yaml.safe_load(DATA.read_text())
    wanted = sys.argv[1:] or list(data["variants"])
    OUT.mkdir(exist_ok=True)
    slug = data["contact"]["name"].replace(" ", "_")
    for variant in wanted:
        sections = model_for(data, variant)
        stem = OUT / (slug if variant == "base" else f"{slug}_{variant}")
        build_docx(data, sections, stem.with_suffix(".docx"))
        build_pdf(data, sections, stem.with_suffix(".pdf"))
        build_txt(data, sections, stem.with_suffix(".txt"))
        print(f"{variant}: {stem.name}.{{docx,pdf,txt}}")


if __name__ == "__main__":
    main()
