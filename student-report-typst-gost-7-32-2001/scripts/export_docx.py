#!/usr/bin/env python3
"""Export this skill's modular Typst source to editable Word (not PDF-to-DOCX)."""
import argparse
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

from report_model import ReportError, asset_path, load_model, reference_id, reference_text

try:
    from docx import Document
    from docx.image.image import Image as DocxImage
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt, RGBColor
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
except ImportError:
    sys.exit("DOCX requires python-docx: python3 -m pip install -r scripts/requirements-docx.txt")


def element(tag, **attributes):
    node = OxmlElement(tag)
    for key, value in attributes.items():
        node.set(qn(key.replace('_', ':')), str(value))
    return node


def math_nodes(value):
    """Convert supported Typst math trees to native Office Math, failing on loss."""
    if value is None:
        return []
    if isinstance(value, str):
        value = {"func": "text", "text": value}
    if not isinstance(value, dict):
        raise ReportError(f"Unsupported math value: {value!r}")
    kind = value.get("func")
    if kind in ("equation", "lr"):
        return math_nodes(value["body"])
    if kind == "sequence":
        return [node for child in value["children"] for node in math_nodes(child)]
    if kind in ("text", "symbol", "space"):
        run = element("m:r")
        # Quoted units and textual indices are upright. Mathematical symbols
        # retain the equation font's normal treatment of variables.
        if kind == "text" and any(char.isalpha() for char in value["text"]):
            props = element("m:rPr")
            props.append(element("m:nor"))
            run.append(props)
        text = element("m:t")
        text.set(qn("xml:space"), "preserve")
        text.text = " " if kind == "space" else value["text"]
        run.append(text)
        return [run]
    if kind == "frac":
        frac = element("m:f")
        for tag, key in (("m:num", "num"), ("m:den", "denom")):
            child = element(tag); child.extend(math_nodes(value[key])); frac.append(child)
        return [frac]
    if kind == "attach":
        if any(value.get(k) is not None for k in ("tl", "tr", "bl", "br")):
            raise ReportError("Prescripts/side attachments are not supported in DOCX")
        top, bottom = value.get("t"), value.get("b")
        if top is None and bottom is None:
            return math_nodes(value["base"])
        node = element("m:sSubSup" if top is not None and bottom is not None else "m:sSup" if top is not None else "m:sSub")
        for tag, body in (("m:e", value["base"]), ("m:sub", bottom), ("m:sup", top)):
            if body is not None:
                child = element(tag); child.extend(math_nodes(body)); node.append(child)
        return [node]
    if kind == "root":
        node = element("m:rad")
        props = element("m:radPr")
        props.append(element("m:degHide", m_val="0" if value.get("index") is not None else "1"))
        node.append(props)
        for tag, body in (("m:deg", value.get("index")), ("m:e", value["radicand"])):
            child = element(tag); child.extend(math_nodes(body)); node.append(child)
        return [node]
    if kind in ("mat", "vec"):
        if value.get("augment") is not None:
            raise ReportError("Augmented matrices need an explicit DOCX implementation")
        rows = value["rows"] if kind == "mat" else [[v] for v in value["children"]]
        matrix = element("m:m")
        for row in rows:
            mr = element("m:mr")
            for cell in row:
                e = element("m:e"); e.extend(math_nodes(cell)); mr.append(e)
            matrix.append(mr)
        delim = value.get("delim", "(")
        if delim is None:
            return [matrix]
        pairs = {"(": ("(", ")"), "[": ("[", "]"), "{": ("{", "}"), "|": ("|", "|"), "||": ("‖", "‖")}
        if isinstance(delim, list) and len(delim) == 2:
            left, right = delim
        elif delim in pairs:
            left, right = pairs[delim]
        else:
            raise ReportError(f"Unsupported matrix delimiters: {delim}")
        d = element("m:d"); props = element("m:dPr")
        props.append(element("m:begChr", m_val=left)); props.append(element("m:endChr", m_val=right))
        d.append(props); e = element("m:e"); e.append(matrix); d.append(e)
        return [d]
    raise ReportError(f"Unsupported Typst math element '{kind}'; simplify it or extend math_nodes; no content was discarded")


class Exporter:
    def __init__(self, model, root):
        self.model, self.root = model, root
        self.cfg, self.info = model["config"], model["info"]
        self.doc = Document()
        self.pending_break = False
        self.targets = {b["id"]: b for b in model["blocks"] if b.get("id")}
        self.bookmarks = {key: (i, f"sr_{i}") for i, key in enumerate(self.targets, 1)}
        self.width = 210 - self.cfg["margins"]["left"] - self.cfg["margins"]["right"]
        self.toc_pages = {}
        self.has_title = model["title"] != "none"
        self.heading_num = self.source_num = None
        self.after_table = False
        self.setup()

    def setup(self):
        sec = self.doc.sections[0]
        sec.page_width, sec.page_height = Mm(210), Mm(297)
        for side, value in self.cfg["margins"].items():
            setattr(sec, side + "_margin", Mm(value))
        sec.footer_distance = Mm(10)
        sec.different_first_page_header_footer = self.has_title
        toc_styles = ("TOC Heading", "TOC 1", "TOC 2", "TOC 3")
        for name in toc_styles:
            if name not in self.doc.styles:
                self.doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            self.doc.styles[name].base_style = self.doc.styles["Normal"]
        for name in ("Normal", "Caption", "Heading 1", "Heading 2", "Heading 3", *toc_styles):
            style = self.doc.styles[name]
            style.font.name = self.cfg["font"]
            style.font.size = Pt(self.cfg["font-size"])
            style.font.color.rgb = RGBColor(0, 0, 0)
            style.font.bold = bool(self.cfg["heading-bold"]) if name.startswith("Heading") or name == "TOC Heading" else False
            style.font.italic = False
            rp = style.element.get_or_add_rPr()
            fonts = rp.find(qn("w:rFonts"))
            for attr in tuple(fonts.attrib):
                if "theme" in attr.lower(): del fonts.attrib[attr]
            for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
                fonts.set(qn("w:" + attr), self.cfg["font"])
            color = rp.find(qn("w:color"))
            for key in tuple(color.attrib):
                if "theme" in key.lower():
                    del color.attrib[key]
            rp.append(element("w:lang", w_val="ru-RU"))
            pf = style.paragraph_format
            pf.line_spacing = self.cfg["line-spacing"]
            pf.space_before = Pt(0)
            pf.space_after = Pt(self.cfg.get("paragraph-spacing", 0) if name == "Normal" else 0)
            props = style.element.get_or_add_pPr()
            props.append(element("w:suppressAutoHyphens", w_val="true" if name.startswith("Heading") or name == "TOC Heading" or not self.cfg.get("hyphenate", False) else "false"))
            pf.first_line_indent = Mm(self.cfg["first-indent"] if name == "Normal" else 0)
            pf.widow_control = True
            if name in toc_styles[1:]:
                pf.left_indent = Mm((int(name[-1]) - 1) * self.cfg["first-indent"])
                pf.tab_stops.add_tab_stop(Mm(self.width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
            if name.startswith("Heading") or name == "TOC Heading":
                level = int(name[-1]) if name.startswith("Heading") else 1
                pf.keep_with_next = True
                pf.keep_together = True
                pf.space_before = Pt(self.cfg.get("heading-space-before", [12, 9, 6])[level - 1])
                pf.space_after = Pt(self.cfg.get("heading-space-after", [6, 6, 3])[level - 1])
                props = style.element.get_or_add_pPr()
                outline = props.find(qn("w:outlineLvl"))
                if outline is None:
                    outline = element("w:outlineLvl"); props.append(outline)
                outline.set(qn("w:val"), str(level - 1 if name.startswith("Heading") else 9))
        p = sec.footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Mm(0)
        self.field(p, "PAGE", "2" if self.has_title else "1")
        settings = self.doc.settings.element
        settings.append(element("w:updateFields", w_val="true"))
        settings.append(element("w:autoHyphenation", w_val="true" if self.cfg.get("hyphenate", False) else "false"))
        mathpr = settings.find(qn("m:mathPr"))
        if mathpr is None:
            mathpr = element("m:mathPr"); settings.append(mathpr)
        old = mathpr.find(qn("m:mathFont"))
        if old is not None:
            mathpr.remove(old)
        mathpr.insert(0, element("m:mathFont", m_val=self.cfg["math-font"]))
        self.doc.core_properties.title = self.info["topic"]
        self.doc.core_properties.author = "; ".join(self.info["students"])

    @staticmethod
    def field_start(paragraph, code):
        paragraph.add_run()._r.append(element("w:fldChar", w_fldCharType="begin", w_dirty="true"))
        instruction = element("w:instrText"); instruction.text = " " + code + " "
        instruction.set(qn("xml:space"), "preserve")
        paragraph.add_run()._r.append(instruction)
        paragraph.add_run()._r.append(element("w:fldChar", w_fldCharType="separate"))

    @classmethod
    def field(cls, paragraph, code, cached=""):
        cls.field_start(paragraph, code)
        result = paragraph.add_run(cached)
        paragraph.add_run()._r.append(element("w:fldChar", w_fldCharType="end"))
        return result

    def paragraph(self, body=None, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=True, style=None):
        p = self.doc.add_paragraph(style=style)
        if self.pending_break:
            p.paragraph_format.page_break_before = True
            self.pending_break = False
        if self.after_table:
            if style is None and not p.paragraph_format.page_break_before:
                p.paragraph_format.space_before = Pt(6)
            self.after_table = False
        p.alignment = align
        if not indent:
            p.paragraph_format.first_line_indent = Mm(0)
        if body is not None:
            self.inline(p, body)
        return p

    def append_math(self, paragraph, value):
        node = element("m:oMath")
        node.extend(math_nodes(value))
        for run in node.iter(qn("m:r")):
            props = element("w:rPr")
            props.append(element("w:rFonts", w_ascii=self.cfg["math-font"], w_hAnsi=self.cfg["math-font"], w_cs=self.cfg["math-font"]))
            props.append(element("w:sz", w_val=round(self.cfg["font-size"] * 2)))
            run.insert(1 if run.find(qn("m:rPr")) is not None else 0, props)
        paragraph._p.append(node)

    def inline(self, p, value, bold=None, italic=None):
        if value is None:
            return
        if isinstance(value, str):
            r = p.add_run(value); r.bold, r.italic = bold, italic
            return
        if not isinstance(value, dict):
            raise ReportError(f"Unsupported inline value: {value!r}")
        kind = value.get("func")
        if kind == "sequence":
            for child in value["children"]:
                self.inline(p, child, bold, italic)
        elif kind in ("text", "symbol", "space", "raw"):
            if kind == "raw" and value.get("block"):
                raise ReportError("Use paragraph blocks for text; block code requires a dedicated exporter")
            self.inline(p, " " if kind == "space" else value["text"], bold, italic)
        elif kind == "strong":
            self.inline(p, value["body"], not bold, italic)
        elif kind == "emph":
            self.inline(p, value["body"], bold, not italic)
        elif kind == "linebreak":
            p.add_run().add_break(WD_BREAK.LINE)
        elif kind == "equation":
            self.append_math(p, value)
        elif kind == "ref":
            key = reference_id(value)
            if key not in self.targets:
                raise ReportError(f"Unknown reference: {key}")
            if set(value) - {"func", "target"}:
                raise ReportError("Custom ref supplements/forms are not supported; use plain @id")
            text = reference_text(self.targets[key], self.cfg["short-refs"])
            self.hyperlink(p, text, anchor=self.bookmarks[key][1])
        elif kind == "link":
            destination = value["dest"]
            if not isinstance(destination, str) or destination.startswith("<"):
                raise ReportError("Use @id for internal references")
            self.hyperlink(p, value["body"], url=destination)
        elif kind in ("sub", "super", "underline", "strike"):
            before = len(p.runs)
            self.inline(p, value["body"], bold, italic)
            for run in p.runs[before:]:
                if kind == "sub": run.font.subscript = True
                elif kind == "super": run.font.superscript = True
                elif kind == "underline": run.underline = True
                else: run.font.strike = True
        else:
            raise ReportError(f"Unsupported Typst inline element '{kind}'; use explicit report blocks (see references/docx.md)")

    def hyperlink(self, p, body, anchor=None, url=None):
        # Build runs with the same inline renderer, then move them into the link.
        start = len(p._p)
        self.inline(p, body)
        runs = list(p._p)[start:]
        link = element("w:hyperlink")
        if anchor:
            link.set(qn("w:anchor"), anchor)
        if url:
            link.set(qn("r:id"), p.part.relate_to(url, RT.HYPERLINK, is_external=True))
        for run in runs:
            link.append(run)
        p._p.append(link)

    def bookmark(self, p, block):
        if not block.get("id"):
            return
        number, name = self.bookmarks[block["id"]]
        p._p.append(element("w:bookmarkStart", w_id=number, w_name=name))
        p._p.append(element("w:bookmarkEnd", w_id=number))

    def title(self):
        info = self.info
        center, right = WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT
        organization = [info[k] for k in ("ministry", "organization", "university", "university-detail", "department") if info[k]]
        for line in organization:
            p = self.paragraph(line, center, False)
            if self.model["title"] == "mai-course" and self.cfg["profile"] != "gost-2001-strict" and line in (info["university"], info["university-detail"]):
                for run in p.runs: run.bold = True
        work = [info["work-kind"], "по дисциплине", f'«{info["discipline"]}»']
        if info["topic"]: work.append(f'на тему: «{info["topic"]}»')
        if info["variant"]: work.append(f'{info["variant"]} вариант')
        p = self.paragraph("\n".join(work), center, False)
        p.paragraph_format.space_before = Mm({"mai-course": 50, "generic": 35, "lab": 24}[self.model["title"]])
        p.paragraph_format.keep_together = True
        people = [info["student-label"]]
        for student in info["students"]:
            prefix = f'Студент группы {info["group"]} ' if self.model["title"] == "mai-course" and info["group"] else ""
            people.append(prefix + student)
        if self.model["title"] != "mai-course" and info["group"]:
            people.append("Группа " + info["group"])
        people += ["", info["teacher-label"], " ".join(x for x in (info["teacher-position"], info["teacher"]) if x)]
        p = self.paragraph("\n".join(people), right, False)
        p.paragraph_format.space_before = Mm(24 if self.model["title"] == "generic" else 30)
        p.paragraph_format.keep_together = True
        p = self.paragraph(info["city"] + "\n" + str(info["year"]), center, False)
        p.paragraph_format.space_before = Mm(12)
        p.paragraph_format.keep_together = True
        self.pending_break = True

    def numbering(self, kind):
        """One sequence per list, shared across chapters or bibliography entries."""
        numbering = self.doc.part.numbering_part.element
        abstract_id = max((int(n.get(qn("w:abstractNumId")))
                           for n in numbering.findall(qn("w:abstractNum"))), default=-1) + 1
        num_id = max((int(n.get(qn("w:numId")))
                      for n in numbering.findall(qn("w:num"))), default=0) + 1
        abstract = element("w:abstractNum", w_abstractNumId=abstract_id)
        heading = kind == "heading"
        source = kind == "source"
        hanging = source and self.cfg.get("source-layout", "hanging") == "hanging"
        abstract.append(element("w:multiLevelType", w_val="multilevel" if heading else "singleLevel"))
        for index in range(3 if heading else 1):
            lvl = element("w:lvl", w_ilvl=index)
            lvl.append(element("w:start", w_val=1))
            lvl.append(element("w:numFmt", w_val="bullet" if kind == "bullet" else "decimal"))
            if index:
                lvl.append(element("w:lvlRestart", w_val=index))
            if heading:
                label = ".".join(f"%{i+1}" for i in range(index + 1)) + self.cfg.get("heading-number-suffix", ".")
            elif kind == "bullet":
                label = "–"
            else:
                label = "%1" if source and not hanging else "%1."
            tab = hanging or kind in ("bullet", "ordered")
            lvl.append(element("w:suff", w_val="tab" if tab else "space"))
            lvl.append(element("w:lvlText", w_val=label))
            lvl.append(element("w:lvlJc", w_val="left"))
            props = element("w:pPr")
            if tab:
                offset = self.cfg.get("source-indent", 12.5) if hanging else 8
                left = offset if hanging else self.cfg["first-indent"] + offset
                tabs = element("w:tabs")
                tabs.append(element("w:tab", w_val="num", w_pos=Mm(left).twips))
                props.append(tabs)
                props.append(element("w:ind", w_left=Mm(left).twips, w_hanging=Mm(offset).twips))
            else:
                props.append(element("w:ind", w_left=0, w_firstLine=Mm(self.cfg["first-indent"]).twips if source else 0))
            lvl.append(props)
            font = self.cfg["font"]
            runs = element("w:rPr")
            runs.append(element("w:rFonts", w_ascii=font, w_hAnsi=font, w_eastAsia=font, w_cs=font))
            runs.append(element("w:color", w_val="000000"))
            runs.append(element("w:sz", w_val=round(self.cfg["font-size"] * 2)))
            lvl.append(runs)
            abstract.append(lvl)
        # OOXML orders all abstract definitions before the concrete instances.
        numbering.insert_element_before(abstract, "w:num", "w:numIdMacAtCleanup")
        num = element("w:num", w_numId=num_id)
        num.append(element("w:abstractNumId", w_val=abstract_id))
        numbering.insert_element_before(num, "w:numIdMacAtCleanup")
        return num_id

    @staticmethod
    def number_paragraph(p, num_id, level=0):
        props = p._p.get_or_add_pPr().get_or_add_numPr()
        props.get_or_add_ilvl().val = level
        props.get_or_add_numId().val = num_id

    def heading_text(self, p, block):
        first = len(p.runs)
        self.inline(p, block["body"])
        legacy = block["structural"] or (block["level"] == 1 and self.cfg["heading-uppercase"])
        if block.get("uppercase", legacy):
            for run in p.runs[first:]:
                run.text = run.text.upper()

    def contents(self):
        depth = self.cfg["contents-depth"]
        entries = [(i, b) for i, b in enumerate(self.model["blocks"])
                   if b["kind"] == "heading" and b["level"] <= depth]
        if not entries:
            raise ReportError("Contents requested without headings in the selected depth")
        title = self.paragraph(self.cfg.get("contents-title", "СОДЕРЖАНИЕ"),
                               WD_ALIGN_PARAGRAPH.CENTER, False, style="TOC Heading")
        control = element("w:sdt")
        props = element("w:sdtPr")
        gallery = element("w:docPartObj")
        gallery.append(element("w:docPartGallery", w_val="Table of Contents"))
        gallery.append(element("w:docPartUnique"))
        props.append(gallery)
        control.append(props)
        body = element("w:sdtContent")
        control.append(body)
        title._p.addprevious(control)
        body.append(title._p)
        # Cache the headings for readers that do not evaluate fields. Pagination
        # belongs to Word. A nested PAGEREF must never use a Typst page number.
        for i, block in entries:
            p = self.paragraph(align=WD_ALIGN_PARAGRAPH.LEFT, indent=False, style=f'TOC {block["level"]}')
            if i == entries[0][0]:
                self.field_start(p, f'TOC \\o "1-{depth}" \\h \\z \\u')
            if block["number"]:
                p.add_run(block["number"] + " ")
            self.heading_text(p, block)
            p.add_run("\t")
            self.toc_pages[i] = self.field(p, f"PAGEREF sr_heading_{i} \\h")
            body.append(p._p)
        p.add_run()._r.append(element("w:fldChar", w_fldCharType="end"))
        self.pending_break = True

    def add_report_picture(self, paragraph, path, block):
        """Use original media plus native DrawingML crop; preserve visible aspect ratio."""
        img = DocxImage.from_file(str(path))
        crop = block.get("crop") or {"left": 0, "top": 0, "right": 0, "bottom": 0}
        left, top, right, bottom = [crop[k] for k in ("left", "top", "right", "bottom")]
        if (any(v < 0 or v >= 1 for v in (left, top, right, bottom))
                or left + right >= 1 or top + bottom >= 1):
            raise ReportError("Crop margins must leave a nonempty image")
        ratio = img.px_width * (1 - left - right) / (img.px_height * (1 - top - bottom))
        limit = block.get("max-height")
        if limit is None:
            limit = self.cfg.get("figure-max-height", 80)
        if limit <= 0 or not 0 < block["width"] <= 1:
            raise ReportError("Image size limits must be positive; width must be in (0, 1]")
        width = min(self.width * block["width"], limit * ratio)
        height = width / ratio
        shape = paragraph.add_run().add_picture(str(path), width=Mm(width), height=Mm(height))
        if block.get("crop") is not None:
            rect = element("a:srcRect")
            for key, value in zip(("l", "t", "r", "b"), (left, top, right, bottom)):
                rect.set(key, str(round(value * 100000)))
            fill = shape._inline.graphic.graphicData.pic.blipFill
            fill.insert(1, rect)
        return shape

    def refresh_toc(self):
        """Cache page numbers from the DOCX layout without resaving Word XML in Writer."""
        if not self.toc_pages:
            return
        try:
            from pypdf import PdfReader
            from pypdf.errors import PyPdfError
        except ImportError as exc:
            raise ReportError("--refresh-toc requires pypdf") from exc
        office = shutil.which("soffice") or shutil.which("libreoffice")
        if not office:
            raise ReportError("--refresh-toc requires LibreOffice")
        headings = [(i, b) for i, b in enumerate(self.model["blocks"]) if b["kind"] == "heading"]
        titles = [p.text for p in self.doc.paragraphs if p.style.style_id in ("Heading1", "Heading2", "Heading3")]

        def flatten(items):
            for item in items:
                if isinstance(item, list):
                    yield from flatten(item)
                else:
                    yield item

        with tempfile.TemporaryDirectory(prefix="report-toc-") as directory:
            folder = Path(directory).resolve()
            for attempt in range(3):
                docx = folder / f"report-{attempt}.docx"
                self.doc.save(docx)
                try:
                    result = subprocess.run(
                        [office, "-env:UserInstallation=" + (folder / "profile").as_uri(),
                         "--headless", "--convert-to", "pdf", "--outdir", str(folder), str(docx)],
                        capture_output=True, text=True, timeout=120)
                except subprocess.TimeoutExpired as exc:
                    raise ReportError("DOCX pagination timed out") from exc
                pdf = docx.with_suffix(".pdf")
                if result.returncode or not pdf.is_file():
                    raise ReportError("DOCX pagination failed: " + (result.stderr or result.stdout).strip())
                try:
                    reader = PdfReader(pdf)
                    outline = [(item.title, reader.get_destination_page_number(item)) for item in flatten(reader.outline)]
                except PyPdfError as exc:
                    raise ReportError(f"Cannot read the rendered DOCX outline: {exc}") from exc
                if len(outline) != len(headings) or len(titles) != len(headings):
                    raise ReportError("Rendered DOCX outline does not match the report headings")
                changed = False
                for (i, block), title, (actual, page) in zip(headings, titles, outline):
                    expected = block["number"] + title
                    if "".join(actual.split()) != "".join(expected.split()) or page is None or page < 0:
                        raise ReportError(f"Check the rendered DOCX heading and its page: {actual}")
                    if i in self.toc_pages and self.toc_pages[i].text != str(page + 1):
                        self.toc_pages[i].text = str(page + 1)
                        changed = True
                if not changed:
                    return
            raise ReportError("DOCX pagination did not stabilize after updating the TOC")

    def render(self):
        if self.has_title:
            self.title()
        if self.cfg["contents"]:
            self.contents()
        separator = self.cfg.get("caption-separator", " – ")
        for index, block in enumerate(self.model["blocks"]):
            kind = block["kind"]
            if kind == "paragraph":
                self.paragraph(block["body"])
            elif kind == "heading":
                p = self.paragraph(indent=False, style=f'Heading {block["level"]}')
                p.paragraph_format.page_break_before = bool(block["new-page"] or p.paragraph_format.page_break_before)
                p.paragraph_format.keep_with_next = True
                p.paragraph_format.keep_together = True
                legacy = block["structural"] or (block["level"] == 1 and self.cfg["heading-uppercase"])
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if block.get("centered", legacy) else WD_ALIGN_PARAGRAPH.LEFT
                if block["number"]:
                    if self.heading_num is None:
                        self.heading_num = self.numbering("heading")
                    self.number_paragraph(p, self.heading_num, block["level"] - 1)
                in_contents = self.cfg["contents"] and block["level"] <= self.cfg["contents-depth"]
                if in_contents:
                    mark = len(self.bookmarks) + index + 1
                    p._p.append(element("w:bookmarkStart", w_id=mark, w_name=f"sr_heading_{index}"))
                self.heading_text(p, block)
                if in_contents:
                    p._p.append(element("w:bookmarkEnd", w_id=mark))
                self.bookmark(p, block)
            elif kind == "figure":
                path = asset_path(self.root, block["path"])
                if path.suffix.lower() not in (".png", ".jpg", ".jpeg"):
                    raise ReportError(f"DOCX images must be PNG/JPEG; convert explicitly: {path.name}")
                p = self.paragraph(align=WD_ALIGN_PARAGRAPH.CENTER, indent=False)
                p.paragraph_format.keep_with_next = True
                self.add_report_picture(p, path, block)
                p = self.paragraph(align=WD_ALIGN_PARAGRAPH.CENTER, indent=False, style="Caption")
                p.add_run(f'Рисунок {block["number"]}{separator}'); self.inline(p, block["caption"])
                p.paragraph_format.keep_together = True
                p.paragraph_format.space_after = Pt(6)
                self.bookmark(p, block)
            elif kind == "table":
                p = self.paragraph(align=WD_ALIGN_PARAGRAPH.LEFT, indent=False, style="Caption")
                p.add_run(f'Таблица {block["number"]}{separator}'); self.inline(p, block["caption"])
                p.paragraph_format.keep_with_next = True; self.bookmark(p, block)
                rows = [block["headers"]] + block["rows"]
                widths = block["widths"] or [1] * len(rows[0])
                table = self.doc.add_table(rows=0, cols=len(widths)); table.autofit = False
                table.style = "Table Grid"
                for column, width in zip(table.columns, widths):
                    column.width = Mm(self.width * width / sum(widths))
                borders = element("w:tblBorders")
                for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
                    borders.append(element("w:" + edge, w_val="single", w_sz=4, w_color="000000"))
                table._tbl.tblPr.append(borders)
                for i, row in enumerate(rows):
                    cells = table.add_row().cells
                    trpr = table.rows[-1]._tr.get_or_add_trPr()
                    trpr.append(element("w:cantSplit"))
                    if i == 0 and self.cfg.get("repeat-table-header", True): trpr.append(element("w:tblHeader", w_val="true"))
                    for cell, body, width in zip(cells, row, widths):
                        cell.width = Mm(self.width * width / sum(widths))
                        p = cell.paragraphs[0]
                        p.paragraph_format.first_line_indent = Mm(0)
                        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                        self.inline(p, body)
                self.after_table = True
            elif kind == "equation":
                p = self.paragraph(indent=False, align=WD_ALIGN_PARAGRAPH.LEFT)
                p.paragraph_format.tab_stops.add_tab_stop(Mm(self.width / 2), WD_TAB_ALIGNMENT.CENTER)
                p.paragraph_format.tab_stops.add_tab_stop(Mm(self.width), WD_TAB_ALIGNMENT.RIGHT)
                p.add_run("\t")
                self.append_math(p, block["body"])
                p.add_run("\t(" + block["number"] + ")")
                pf = p.paragraph_format
                pf.space_before = pf.space_after = Pt(6)
                pf.keep_together = True
                self.bookmark(p, block)
                if block.get("where") is not None:
                    pf.keep_with_next = True
                    explanation = self.paragraph(block["where"])
                    explanation.paragraph_format.keep_together = True
            elif kind == "list":
                num_id = self.numbering("ordered" if block["ordered"] else "bullet")
                for body in block["items"]:
                    p = self.paragraph(body, indent=False)
                    p.paragraph_format.left_indent = Mm(self.cfg["first-indent"] + 8)
                    p.paragraph_format.first_line_indent = Mm(-8)
                    self.number_paragraph(p, num_id)
            elif kind == "listing":
                # Plain text, with editable lines and no syntax highlighting.
                for line in block["code"].splitlines():
                    self.paragraph(line, WD_ALIGN_PARAGRAPH.LEFT, indent=False)
            elif kind == "source":
                if self.source_num is None:
                    self.source_num = self.numbering("source")
                hanging = self.cfg.get("source-layout", "hanging") == "hanging"
                align = WD_ALIGN_PARAGRAPH.JUSTIFY if self.cfg.get("source-justify", False) else WD_ALIGN_PARAGRAPH.LEFT
                p = self.paragraph(block["body"], indent=not hanging, align=align)
                self.number_paragraph(p, self.source_num)
                if hanging:
                    indent = Mm(self.cfg.get("source-indent", 12.5))
                    p.paragraph_format.left_indent = indent
                    p.paragraph_format.first_line_indent = -indent
                    p.paragraph_format.tab_stops.add_tab_stop(indent)
                self.bookmark(p, block)
            elif kind == "pagebreak":
                self.pending_break = True
            else:
                raise ReportError(f"Unsupported block: {kind}")
        return self.doc


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("source", type=Path)
    ap.add_argument("output", type=Path, nargs="?")
    ap.add_argument("--refresh-toc", action="store_true",
                    help="Cache verified TOC page numbers using LibreOffice and pypdf")
    args = ap.parse_args()
    source = args.source.resolve()
    output = (args.output or source.with_suffix(".docx")).resolve()
    if output.suffix.lower() != ".docx":
        ap.error("Output filename must end in .docx")
    temp = None
    try:
        model = load_model(source)
        exporter = Exporter(model, source.parent)
        doc = exporter.render()
        if args.refresh_toc:
            exporter.refresh_toc()
        output.parent.mkdir(parents=True, exist_ok=True)
        fd, temp = tempfile.mkstemp(suffix=".docx", dir=output.parent)
        os.close(fd)
        doc.save(temp)
        os.replace(temp, output)
        print(f"Created {output}")
        if model["config"]["contents"]:
            if args.refresh_toc:
                print("TOC page numbers checked in LibreOffice. Refresh fields after changing layout in Word.")
            else:
                print("TOC page numbers pending: update the field in Word or export with --refresh-toc.")
        print("Check Word pagination separately from Typst PDF; both use the same source content.")
    except (ReportError, OSError, ValueError) as exc:
        ap.exit(1, f"DOCX ERROR: {exc}\n")
    finally:
        if temp and Path(temp).exists(): Path(temp).unlink()


if __name__ == "__main__":
    main()
