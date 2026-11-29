# /// script
# requires-python = ">=3.11"
# dependencies = ["pyyaml", "python-docx", "reportlab"]
# ///
"""Assemble resumes from the content library, one per config.

    content/   one Markdown file per item (a bullet, a skill group, a degree...);
               a folder is a group. Optional YAML front matter holds metadata.
               Leading "NN-" in a file name sets order and is not part of its id.
    configs/   which items go in which sections, in what order (see README.md).

    uv run resume/build.py               # every config
    uv run resume/build.py veteran       # just one
    uv run resume/build.py --list        # every item id, for writing configs

Each config writes DOCX + PDF + TXT to out/, or with `jekyll: true` the data
file the website renders. The layout follows ATS rules: one column, standard
headings, contact details in the body, no tables or images, real text in the
PDF, US Letter.
"""

import re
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
CONTENT = HERE / "content"
CONFIGS = HERE / "configs"
OUT = HERE / "out"
VIEWS = HERE / "views"
SITE_DATA = HERE.parent / "_data" / "resume.yml"
ENTRY = "_entry.md"  # marks a folder as one job/project; holds its title, dates...
MARGIN = 0.6  # inches
ACCENT = "1F3A5F"
SEP = "  |  "


# --- content library ---------------------------------------------------------

def item_id(path):
    """content/skills/30-cloud-and-devops.md -> skills/cloud-and-devops"""
    rel = path.relative_to(CONTENT).with_suffix("")
    return "/".join(re.sub(r"^\d+-", "", part) for part in rel.parts)


def read_md(path):
    """(front matter dict, body text). Obsidian %%comments%% are dropped from the body."""
    text = path.read_text()
    meta = {}
    if text.startswith("---\n"):
        head, _, text = text[4:].partition("\n---\n")
        meta = yaml.safe_load(head) or {}
    body = re.sub(r"%%.*?%%", "", text, flags=re.S).strip()
    return meta, body


def children(folder):
    """Items in a folder in file-name order. Unnumbered job/project folders sort
    newest `start` first instead."""
    kids = [p for p in sorted(folder.iterdir())
            if not p.name.startswith((".", "_")) and (p.is_dir() or p.suffix == ".md")]
    entries = [p for p in kids if (p / ENTRY).exists()]
    numbered = any(re.match(r"\d+-", p.name) for p in kids)
    if entries and len(entries) == len(kids) and not numbered:
        kids.sort(key=lambda p: str(read_md(p / ENTRY)[0].get("start", "")), reverse=True)
    return kids


def prose(text):
    """Markdown reading of a paragraph: single line breaks are spaces."""
    return " ".join(text.split())


def resolve(ref):
    """A config reference ("skills/", "experience/horizon-next/dag-toolchain") -> path."""
    path = CONTENT
    for part in ref.strip("/").split("/"):
        match = [p for p in path.iterdir() if re.sub(r"^\d+-", "", p.stem if p.is_file() else p.name) == part]
        if not match:
            sys.exit(f"config refers to '{ref}', but there is no '{part}' in {path.relative_to(HERE)}")
        path = match[0]
    return path


def leaves(path):
    """Every item file under a path, in order."""
    if path.is_file():
        return [path]
    return [leaf for kid in children(path) for leaf in leaves(kid)]


# --- configs -----------------------------------------------------------------

def load_config(name):
    cfg = yaml.safe_load((CONFIGS / f"{name}.yml").read_text())
    if "extends" in cfg:
        parent = load_config(cfg.pop("extends"))
        parent["exclude"] = parent.get("exclude", []) + cfg.pop("exclude", [])
        parent["sections"] = cfg.pop("sections", parent["sections"]) + cfg.pop("add_sections", [])
        parent["contact"] = {**parent.get("contact", {}), **cfg.pop("contact", {})}
        parent.pop("jekyll", None)
        return {**parent, **cfg}
    cfg["sections"] = cfg.get("sections", []) + cfg.pop("add_sections", [])
    return cfg


def as_list(x):
    return x if isinstance(x, list) else [x] if x else []


def section_kind(sec, first):
    """How to lay a section out; defaults from the folder its items come from."""
    if "type" in sec:
        return sec["type"]
    top = item_id(first).split("/")[0]
    return {"summary": "para", "skills": "skills", "education": "education"}.get(
        top, "entries" if first.name != ENTRY and (first.parent / ENTRY).exists() else "lines")


def assemble(cfg):
    """The resume a config describes: contact, [(heading, (kind, body))], and the
    item files each section used (for the Obsidian view)."""
    contact = {**read_md(CONTENT / "contact.md")[0], **cfg.get("contact", {})}
    dropped = {resolve(r) for r in cfg.get("exclude", [])}

    def kept(p):
        return not any(p == d or d in p.parents for d in dropped)

    sections, used = [], []
    for sec in cfg["sections"]:
        sec_drop = {resolve(r) for r in as_list(sec.get("exclude"))}
        files = [f for ref in as_list(sec["include"]) for f in leaves(resolve(ref))
                 if kept(f) and not any(f == d or d in f.parents for d in sec_drop)]
        if not files:
            continue
        kind = section_kind(sec, files[0])
        if kind == "para":
            body = " ".join(prose(read_md(f)[1]) for f in files)
        elif kind == "skills":
            body = [{"label": read_md(f)[0]["label"],
                     "items": [ln[2:].strip() for ln in read_md(f)[1].splitlines() if ln.startswith("- ")]}
                    for f in files]
        elif kind == "education":
            body = [{k: str(v) for k, v in read_md(f)[0].items()} for f in files]
        elif kind == "entries":
            body, by_folder = [], {}
            for f in files:  # group bullets under their job/project, keeping order
                if f.parent not in by_folder:
                    meta = read_md(f.parent / ENTRY)[0]
                    by_folder[f.parent] = {
                        "title": meta["title"], "org": meta.get("company") or meta.get("link", ""),
                        "link": meta.get("link", ""), "location": meta.get("location", ""),
                        "dates": str(meta.get("dates", "")), "bullets": []}
                    body.append(by_folder[f.parent])
                by_folder[f.parent]["bullets"].append(prose(read_md(f)[1]))
        else:
            body = [prose(read_md(f)[1]) for f in files]
        sections.append((sec["heading"], (kind, body)))
        used.append((sec["heading"], files))
    return contact, sections, used


def entry_left(e):
    # Jobs read "Title | Company | Location"; projects read "Title | link".
    return e["title"], SEP.join(x for x in (e["org"], e["location"]) if x)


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




# --- Obsidian view ------------------------------------------------------------

def build_view(name, contact, used, path):
    """An Obsidian note showing this config's resume: every item with a body is
    embedded (![[...]]) so it stays editable in place; front-matter-only items
    (contact, job headers, degrees) are written out as text."""
    def rel(f):  # relative to views/, so links resolve wherever the folder sits in a vault
        return f"../{f.relative_to(HERE).with_suffix('')}"

    def link(f):
        return f"![[{rel(f)}]]"

    lines = [f"%% GENERATED by resume/build.py from configs/{name}.yml. Edit the items, not this note. %%",
             "", f"# {contact['name']}", contact_line(contact).replace("  |  ", " · ")]
    for heading, files in used:
        lines += ["", f"## {heading}", ""]
        current = None
        for f in files:
            meta, body = read_md(f)
            if f.parent != current and (f.parent / ENTRY).exists():
                current = f.parent
                e = read_md(f.parent / ENTRY)[0]
                where = " · ".join(str(x) for x in (e.get("company") or e.get("link"), e.get("location"), e.get("dates")) if x)
                lines += ["", f"### {e['title']}", f"*{where}* · [[{rel(f.parent / ENTRY)}|edit]]"]
            if body:
                lines.append(link(f))
            else:  # e.g. a degree: all front matter
                lines.append(" · ".join(str(v) for v in meta.values()) + f" · [[{rel(f)}|edit]]")
    path.write_text("\n".join(lines) + "\n")


# --- website data ------------------------------------------------------------

def build_jekyll(contact, sections, path):
    doc = {"contact": contact,
           "sections": [{"heading": h, "type": kind, "body": body} for h, (kind, body) in sections]}
    header = "# GENERATED by resume/build.py from resume/content + resume/configs/web.yml.\n# Do not edit; edit resume/content and rebuild.\n"
    path.parent.mkdir(exist_ok=True)  # _data/ holds only this generated file, so a fresh clone lacks it
    path.write_text(header + yaml.safe_dump(doc, sort_keys=False, allow_unicode=True, width=100))


def list_items():
    for f in sorted(CONTENT.rglob("*.md")):
        if f.name != ENTRY:
            print(item_id(f))


def main():
    args = sys.argv[1:]
    if args == ["--list"]:
        return list_items()
    names = args or sorted(p.stem for p in CONFIGS.glob("*.yml"))
    OUT.mkdir(exist_ok=True)
    for name in names:
        cfg = load_config(name)
        contact, sections, used = assemble(cfg)
        VIEWS.mkdir(exist_ok=True)
        build_view(name, contact, used, VIEWS / f"{name}.md")
        if cfg.get("jekyll"):
            build_jekyll(contact, sections, SITE_DATA)
            print(f"{name}: {SITE_DATA.relative_to(HERE.parent)}")
            continue
        data = {"contact": contact}
        stem = OUT / cfg["output"]
        build_docx(data, sections, stem.with_suffix(".docx"))
        build_pdf(data, sections, stem.with_suffix(".pdf"))
        build_txt(data, sections, stem.with_suffix(".txt"))
        print(f"{name}: {stem.relative_to(HERE.parent)}.{{docx,pdf,txt}}")


if __name__ == "__main__":
    main()
