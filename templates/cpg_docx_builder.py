"""
cpg_docx_builder.py
Reusable python-docx engine for generating Thai Hospital CPG and Practical Bedside Quick-Guide documents.
Adheres to HA (Hospital Accreditation), PCT (Patient Care Team), and Zero-Slop Swiss Editorial print standards:
  - Auto-calibrates installed Thai font ('Sarabun' vs 'TH Sarabun PSK') so Latin + Thai strokes always match.
  - Restrained 4-layer colour palette (<5% single accent footprint, zero rainbow boxes, zero dark header banners).
  - Left-biased Swiss grid, fixed-width OOXML horizontal-rule tables, borderless tinted wells, and frameless figures.
  - Built-in verify_zero_slop_docx() XML linter banning emojis, circled numerals, arrows, pipe separators, and em-dashes.
"""

import json
import os
import re
import zipfile
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

NBSP = "\u00a0"
WJ = "\u2060"

FORBIDDEN_SLOP_PATTERNS = [
    (
        re.compile(r"[\U0001F300-\U0001FAFF\u2600-\u27BF\u2460-\u2473]"),
        "Emoji, dingbat, or circled numeral icon",
    ),
    (
        re.compile(r"[•·|➔▸►▶⚡⛔⚠🔴🔵🚨💡📋📞🧰🔑✅☑]"),
        "Slop bullet, pipe separator, arrow, or badge glyph",
    ),
    (
        re.compile(r"—|--"),
        "Em-dash or double-hyphen",
    ),
]


def u(num_str: str, unit_str: str) -> str:
    """Joins a numeric value or range to its clinical unit without line-break tears."""
    safe_num = str(num_str).replace("–", f"{WJ}–{WJ}")
    return f"{safe_num}{NBSP}{unit_str}"


def detect_thai_font() -> tuple[str, dict]:
    """Detects installed Thai font on host OS and returns (font_family, calibrated_size_tokens_pt)."""
    font_dirs = [
        "/Library/Fonts",
        os.path.expanduser("~/Library/Fonts"),
        "/System/Library/Fonts",
        "/System/Library/Fonts/Supplemental",
        "/usr/share/fonts",
        os.path.expanduser("~/.local/share/fonts"),
        "C:\\Windows\\Fonts",
    ]
    found_files = []
    for d in font_dirs:
        if os.path.isdir(d):
            try:
                found_files.extend(f.lower() for f in os.listdir(d))
            except OSError:
                continue

    has_th_sarabun_psk = any("thsarabun" in f or "th sarabun" in f for f in found_files)
    has_sarabun = any(f.startswith("sarabun") for f in found_files)

    if has_sarabun or not has_th_sarabun_psk:
        return (
            "Sarabun",
            {
                "display": Pt(15.5),
                "h1": Pt(11.5),
                "h2": Pt(10),
                "h3": Pt(9.5),
                "body": Pt(9.5),
                "table": Pt(9),
                "caption": Pt(8.5),
                "folio": Pt(8.5),
            },
        )
    return (
        "TH Sarabun PSK",
        {
            "display": Pt(19),
            "h1": Pt(15),
            "h2": Pt(13.5),
            "h3": Pt(13),
            "body": Pt(13),
            "table": Pt(12.5),
            "caption": Pt(11.5),
            "folio": Pt(10),
        },
    )


def verify_zero_slop_docx(docx_path: str, expected_images: int | None = None) -> dict:
    """Validates OOXML integrity, embedded figure count, and zero AI-slop glyphs across all Word XML parts."""
    if not os.path.exists(docx_path):
        raise FileNotFoundError(f"Output DOCX not found: {docx_path}")

    size_kb = os.path.getsize(docx_path) / 1024.0
    with zipfile.ZipFile(docx_path, "r") as zf:
        bad_entry = zf.testzip()
        if bad_entry is not None:
            raise RuntimeError(f"Corrupted ZIP entry in DOCX: {bad_entry}")

        names = zf.namelist()
        media_files = [n for n in names if n.startswith("word/media/")]
        if expected_images is not None and len(media_files) != expected_images:
            raise AssertionError(
                f"Expected {expected_images} embedded images, found {len(media_files)}: {media_files}"
            )

        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        xml_targets = [
            n
            for n in names
            if n == "word/document.xml"
            or re.match(
                r"^word/(header|footer|firstPageHeader|firstPageFooter)\d*\.xml$", n
            )
        ]
        for xml_name in xml_targets:
            root = ET.fromstring(zf.read(xml_name))
            text = "".join(t.text or "" for t in root.findall(".//w:t", ns))
            for regex, reason in FORBIDDEN_SLOP_PATTERNS:
                match = regex.search(text)
                if match:
                    raise AssertionError(
                        f"[SLOP FAIL] {reason} found in {xml_name}: {match.group(0)!r}"
                    )

        doc_root = ET.fromstring(zf.read("word/document.xml"))
        tables = doc_root.findall(".//w:tbl", ns)
        paragraphs = doc_root.findall(".//w:p", ns)

    summary = {
        "path": docx_path,
        "size_kb": round(size_kb, 1),
        "figures": len(media_files),
        "tables": len(tables),
        "paragraphs": len(paragraphs),
    }
    print(
        f"[ZERO-SLOP VERIFIED] {docx_path} ({size_kb:.1f} KB) - "
        f"Figures: {len(media_files)}, Tables: {len(tables)}, Paragraphs: {len(paragraphs)}, "
        f"XML: VALID, SlopLint: 0 FAIL"
    )
    return summary


class CPGRegistryManager:
    """
    Manages sequential document codes and master registry for CPGs in Documents/CPG-ER.
    Ensures document codes increment continuously (e.g. PCT-CPG-ER-001, PCT-CPG-ER-002).
    Keeps cpg_registry.json and CPG_MASTER_INDEX.md synchronized.
    """

    DEFAULT_DIR = os.path.expanduser("~/Documents/CPG-ER")
    REGISTRY_FILENAME = "cpg_registry.json"
    INDEX_FILENAME = "CPG_MASTER_INDEX.md"

    @classmethod
    def get_registry_path(cls, base_dir=None):
        target_dir = base_dir or cls.DEFAULT_DIR
        os.makedirs(target_dir, exist_ok=True)
        return os.path.join(target_dir, cls.REGISTRY_FILENAME)

    @classmethod
    def get_index_path(cls, base_dir=None):
        target_dir = base_dir or cls.DEFAULT_DIR
        os.makedirs(target_dir, exist_ok=True)
        return os.path.join(target_dir, cls.INDEX_FILENAME)

    @classmethod
    def load_registry(cls, base_dir=None):
        reg_path = cls.get_registry_path(base_dir)
        if os.path.exists(reg_path):
            try:
                with open(reg_path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except (OSError, json.JSONDecodeError) as e:
                print(f"Warning: Could not read registry at {reg_path}: {e}")
        return {"prefix": "PCT-CPG-ER", "last_number": 0, "documents": []}

    @classmethod
    def save_registry(cls, data, base_dir=None):
        reg_path = cls.get_registry_path(base_dir)
        with open(reg_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        cls.update_master_index(data, base_dir)

    @classmethod
    def get_next_code(cls, prefix="PCT-CPG-ER", base_dir=None):
        """
        Calculates the next sequential document code (e.g. PCT-CPG-ER-002).
        Finds the highest existing sequence number for the given prefix.
        """
        registry = cls.load_registry(base_dir)
        max_num = 0
        pattern = re.compile(rf"^{re.escape(prefix)}-(\d+)$")

        for doc in registry.get("documents", []):
            code = doc.get("doc_code", "")
            match = pattern.match(code)
            if match:
                max_num = max(max_num, int(match.group(1)))

        if registry.get("prefix") == prefix:
            max_num = max(max_num, registry.get("last_number", 0))

        next_num = max_num + 1
        return f"{prefix}-{next_num:03d}"

    @classmethod
    def register_document(
        cls,
        doc_code,
        title_th,
        title_en,
        filename,
        version="01",
        effective_date="01/09/2569",
        base_dir=None,
    ):
        """
        Registers or updates a document in cpg_registry.json and regenerates CPG_MASTER_INDEX.md.
        """
        registry = cls.load_registry(base_dir)
        docs = registry.get("documents", [])

        existing_idx = None
        for i, d in enumerate(docs):
            if d.get("doc_code") == doc_code:
                existing_idx = i
                break

        doc_entry = {
            "doc_code": doc_code,
            "title_th": title_th,
            "title_en": title_en,
            "filename": os.path.basename(filename),
            "effective_date": effective_date,
            "version": str(version).zfill(2),
        }

        if existing_idx is not None:
            docs[existing_idx] = doc_entry
        else:
            docs.append(doc_entry)

        # Update last_number if matching prefix
        prefix = registry.get("prefix", "PCT-CPG-ER")
        pattern = re.compile(rf"^{re.escape(prefix)}-(\d+)$")
        max_num = 0
        for d in docs:
            m = pattern.match(d.get("doc_code", ""))
            if m:
                max_num = max(max_num, int(m.group(1)))
        registry["last_number"] = max_num
        registry["documents"] = docs

        cls.save_registry(registry, base_dir)
        print(
            f"Registered CPG: [{doc_code}] {title_th} in {cls.get_registry_path(base_dir)}"
        )
        return doc_entry

    @classmethod
    def update_master_index(cls, registry_data, base_dir=None):
        """
        Renders human-readable CPG_MASTER_INDEX.md.
        """
        index_path = cls.get_index_path(base_dir)
        docs = registry_data.get("documents", [])

        lines = [
            "# ทะเบียนควบคุมแนวทางเวชปฏิบัติ (CPG Master Index)\n\n",
            "**หน่วยงาน**: กลุ่มงานอุบัติเหตุและฉุกเฉิน (ER) / ทีมนำทางคลินิก (PCT) โรงพยาบาลชุมชน  \n",
            "**ตำแหน่งจัดเก็บเอกสาร**: `Documents/CPG-ER/`  \n",
            f"**จำนวนเอกสารในระบบ**: {len(docs)} ฉบับ  \n",
            "\n",
            "| ลำดับ | รหัสเอกสาร | ชื่อแนวทางเวชปฏิบัติ (ภาษาไทย) | ชื่อภาษาอังกฤษ | ฉบับที่ | วันที่เริ่มใช้ | ชื่อไฟล์เอกสาร |\n",
            "| :---: | :--- | :--- | :--- | :---: | :---: | :--- |\n",
        ]

        for i, d in enumerate(docs, 1):
            fname = d.get("filename", "")
            file_link = f"[{fname}](./{fname})" if fname else "-"
            eff = d.get("effective_date", d.get("created_at", "-"))
            lines.append(
                f"| {i} | `{d.get('doc_code')}` | {d.get('title_th')} | {d.get('title_en')} | {d.get('version')} | {eff} | {file_link} |\n"
            )

        with open(index_path, "w", encoding="utf-8") as f:
            f.writelines(lines)
        print(f"Updated Master Index at: {index_path}")


class ThaiHospitalCPGBuilder:
    """Zero-Slop Swiss Editorial Word (.docx) builder for Thai Hospital CPGs and Practical Guides."""

    CONTENT_WIDTH_IN = 6.77  # A4 8.27 in - 2 * 0.75 in margins
    INK = RGBColor(0x19, 0x1D, 0x23)
    INK_HEX = "191D23"
    MUTED = RGBColor(0x52, 0x5B, 0x68)
    ACCENT = RGBColor(0x1B, 0x4D, 0x7E)
    ACCENT_HEX = "1B4D7E"
    WELL_HEX = "F5F7F9"
    RULE_HEX = "DCE1E7"

    def __init__(
        self,
        cpg_title_th,
        cpg_title_en="",
        doc_code="auto",
        version="01",
        effective_date="01/09/2569",
        hospital_name="โรงพยาบาลชุมชน",
        prefix="PCT-CPG-ER",
        font_family=None,
    ):
        self.doc = Document()
        self.cpg_title_th = cpg_title_th
        self.cpg_title_en = cpg_title_en
        self.version = str(version).zfill(2)
        self.effective_date = effective_date
        self.hospital_name = hospital_name
        self.prefix = prefix

        detected_font, detected_sizes = detect_thai_font()
        self.font_family = font_family or detected_font
        self.sizes = detected_sizes

        if doc_code == "auto" or not doc_code:
            self.doc_code = CPGRegistryManager.get_next_code(prefix=self.prefix)
        else:
            self.doc_code = doc_code

        self._setup_page()
        self._setup_styles()

    def _set_run_font(
        self, run, size_pt, bold: bool = False, color: RGBColor | None = None
    ):
        run.font.name = self.font_family
        run.font.size = size_pt
        run.font.bold = bold
        run.font.italic = False
        run.font.color.rgb = color or self.INK
        rPr = run._r.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rFonts.set(qn(attr), self.font_family)

    def _append_xml_field(self, paragraph, instr_text: str):
        run = paragraph.add_run()
        self._set_run_font(run, self.sizes["folio"], bold=False, color=self.MUTED)
        b = OxmlElement("w:fldChar")
        b.set(qn("w:fldCharType"), "begin")
        i = OxmlElement("w:instrText")
        i.set(qn("xml:space"), "preserve")
        i.text = f" {instr_text} "
        s = OxmlElement("w:fldChar")
        s.set(qn("w:fldCharType"), "separate")
        e = OxmlElement("w:fldChar")
        e.set(qn("w:fldCharType"), "end")
        run._r.extend([b, i, s, e])

    def _setup_page(self):
        for idx, s in enumerate(self.doc.sections):
            s.page_width = Inches(8.27)  # A4
            s.page_height = Inches(11.69)
            s.top_margin = Inches(0.72)
            s.bottom_margin = Inches(0.68)
            s.left_margin = Inches(0.75)
            s.right_margin = Inches(0.75)
            s.header_distance = Inches(0.36)
            s.footer_distance = Inches(0.36)
            s.different_first_page_header_footer = idx == 0

            # Running header on pages 2+ only (left-aligned, hairline bottom rule, no pipe glyphs)
            hp = s.header.paragraphs[0]
            hp.text = ""
            hp.alignment = WD_ALIGN_PARAGRAPH.LEFT
            hp.paragraph_format.space_after = Pt(2)
            hp._p.get_or_add_pPr().append(
                parse_xml(
                    f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="3" w:color="{self.RULE_HEX}"/></w:pBdr>'
                )
            )
            hrun = hp.add_run(f"{self.cpg_title_th}   รหัสเอกสาร {self.doc_code}")
            self._set_run_font(hrun, self.sizes["folio"], bold=False, color=self.MUTED)

            # Running folio with right-aligned tab stop (no pipes, no middle-dots)
            for footer_obj in (s.first_page_footer, s.footer):
                fp = footer_obj.paragraphs[0]
                fp.text = ""
                fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
                fp.paragraph_format.space_before = Pt(2)
                fp._p.get_or_add_pPr().append(
                    parse_xml(
                        f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="3" w:color="{self.RULE_HEX}"/></w:pBdr>'
                    )
                )
                tabs = OxmlElement("w:tabs")
                tab = OxmlElement("w:tab")
                tab.set(qn("w:val"), "right")
                tab.set(qn("w:pos"), str(round(self.CONTENT_WIDTH_IN * 1440)))
                tabs.append(tab)
                fp._p.get_or_add_pPr().append(tabs)

                frun_l = fp.add_run(
                    f"{self.hospital_name} (ฉบับบังคับใช้ {self.effective_date})\tหน้า "
                )
                self._set_run_font(
                    frun_l, self.sizes["folio"], bold=False, color=self.MUTED
                )
                self._append_xml_field(fp, "PAGE")
                frun_m = fp.add_run(" จาก ")
                self._set_run_font(
                    frun_m, self.sizes["folio"], bold=False, color=self.MUTED
                )
                self._append_xml_field(fp, "NUMPAGES")

    def _setup_styles(self):
        style_normal = self.doc.styles["Normal"]
        style_normal.font.name = self.font_family
        style_normal.font.size = self.sizes["body"]
        style_normal.font.color.rgb = self.INK
        style_normal.paragraph_format.line_spacing = 1.26
        style_normal.paragraph_format.space_after = Pt(2.5)

    @staticmethod
    def set_cell_bg(cell, fill_hex):
        tcPr = cell._tc.get_or_add_tcPr()
        tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))

    @staticmethod
    def set_cell_padding(cell, top=58, bottom=58, left=75, right=75):
        tcPr = cell._tc.get_or_add_tcPr()
        tcPr.append(
            parse_xml(
                f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>'
            )
        )

    @staticmethod
    def set_cell_borders(cell, top="none", bottom="none", left="none", right="none"):
        def _edge(tag, spec):
            if spec == "none":
                return f'<w:{tag} w:val="none"/>'
            sz, col = spec
            return f'<w:{tag} w:val="single" w:sz="{sz}" w:space="0" w:color="{col}"/>'

        cell._tc.get_or_add_tcPr().append(
            parse_xml(
                f"<w:tcBorders {nsdecls('w')}>"
                f"{_edge('top', top)}{_edge('bottom', bottom)}{_edge('left', left)}{_edge('right', right)}"
                f"</w:tcBorders>"
            )
        )

    @staticmethod
    def set_table_borders(table, color="DCE1E7", sz="4"):
        """Sets horizontal-only editorial borders (no vertical gridlines or outer box cage)."""
        tblPr = table._tbl.tblPr
        tblPr.append(
            parse_xml(
                f"<w:tblBorders {nsdecls('w')}>"
                f'<w:top w:val="single" w:sz="6" w:space="0" w:color="191D23"/>'
                f'<w:bottom w:val="single" w:sz="6" w:space="0" w:color="191D23"/>'
                f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
                f'<w:insideV w:val="none"/>'
                f'<w:left w:val="none"/>'
                f'<w:right w:val="none"/>'
                f"</w:tblBorders>"
            )
        )

    @staticmethod
    def lock_table_grid(tbl, col_widths_in: list):
        """Forces strict OOXML fixed table width and column grid across Word, Pages, and QuickLook."""
        total_dxa = sum(round(w * 1440) for w in col_widths_in)
        tblPr = tbl._tbl.tblPr
        for tag in ("w:tblW", "w:tblLayout"):
            old = tblPr.find(qn(tag))
            if old is not None:
                tblPr.remove(old)
        tblPr.append(
            parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>')
        )
        tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))

        old_grid = tbl._tbl.find(qn("w:tblGrid"))
        if old_grid is not None:
            tbl._tbl.remove(old_grid)
        new_grid = OxmlElement("w:tblGrid")
        for w in col_widths_in:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(round(w * 1440)))
            new_grid.append(gc)
        tbl._tbl.insert(1, new_grid)

        for i, w in enumerate(col_widths_in):
            tbl.columns[i].width = Inches(w)
            dxa = round(w * 1440)
            for row in tbl.rows:
                tcPr = row.cells[i]._tc.get_or_add_tcPr()
                old_tcW = tcPr.find(qn("w:tcW"))
                if old_tcW is not None:
                    tcPr.remove(old_tcW)
                tcPr.insert(
                    0, parse_xml(f'<w:tcW {nsdecls("w")} w:w="{dxa}" w:type="dxa"/>')
                )

    def add_masthead(self, title: str | None = None, subtitle: str | None = None):
        """Flush-left Swiss editorial masthead anchored by a 1.5pt horizontal ink rule."""
        pt = self.doc.add_paragraph()
        pt.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pt.paragraph_format.space_before = Pt(0)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.line_spacing = 1.08
        rt = pt.add_run(title or self.cpg_title_th)
        self._set_run_font(rt, self.sizes["display"], bold=True, color=self.INK)

        sub = subtitle if subtitle is not None else self.cpg_title_en
        if sub:
            ps = self.doc.add_paragraph()
            ps.alignment = WD_ALIGN_PARAGRAPH.LEFT
            ps.paragraph_format.space_before = Pt(0)
            ps.paragraph_format.space_after = Pt(10)
            ps.paragraph_format.line_spacing = 1.22
            ps._p.get_or_add_pPr().append(
                parse_xml(
                    f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="6" w:color="{self.INK_HEX}"/></w:pBdr>'
                )
            )
            rs = ps.add_run(sub)
            self._set_run_font(rs, self.sizes["body"], bold=False, color=self.MUTED)

    def add_section_heading(
        self, num_str: str, title: str, top_rule: bool = True, page_break: bool = False
    ):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.page_break_before = page_break
        p.paragraph_format.space_before = Pt(11 if (top_rule and not page_break) else 2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.keep_with_next = True
        if top_rule and not page_break:
            p._p.get_or_add_pPr().append(
                parse_xml(
                    f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="6" w:space="5" w:color="{self.RULE_HEX}"/></w:pBdr>'
                )
            )
        rn = p.add_run(f"{num_str}   ")
        self._set_run_font(rn, self.sizes["h1"], bold=True, color=self.ACCENT)
        rt = p.add_run(title)
        self._set_run_font(rt, self.sizes["h1"], bold=True, color=self.INK)
        return p

    def add_heading_1(self, text: str, page_break: bool = False):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.page_break_before = page_break
        p.paragraph_format.space_before = Pt(11 if not page_break else 2)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        if not page_break:
            p._p.get_or_add_pPr().append(
                parse_xml(
                    f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="6" w:space="5" w:color="{self.RULE_HEX}"/></w:pBdr>'
                )
            )
        r = p.add_run(text)
        self._set_run_font(r, self.sizes["h1"], bold=True, color=self.INK)
        return p

    def add_heading_2(self, text: str):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(7.5)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        self._set_run_font(r, self.sizes["h2"], bold=True, color=self.INK)
        return p

    def add_heading_3(self, text: str):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(5.5)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(text)
        self._set_run_font(r, self.sizes["h3"], bold=True, color=self.ACCENT)
        return p

    def add_body_paragraph(self, text: str, bold_lead: str = ""):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.line_spacing = 1.26
        if bold_lead:
            rb = p.add_run(bold_lead)
            self._set_run_font(rb, self.sizes["body"], bold=True, color=self.INK)
        r = p.add_run(text)
        self._set_run_font(r, self.sizes["body"], bold=False, color=self.INK)
        return p

    def style_table_header(self, row, col_widths, bg_hex=None):
        """Editorial table header: clean white paper, top/bottom ink rules, left-aligned bold ink."""
        _ = bg_hex  # Retains signature compatibility; suppresses dark header fills
        for i, cell in enumerate(row.cells):
            cell.width = col_widths[i]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
            self.set_cell_padding(
                cell, top=55, bottom=55, left=(0 if i == 0 else 75), right=75
            )
            self.set_cell_borders(
                cell, top=("6", self.INK_HEX), bottom=("8", self.INK_HEX)
            )
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.18
                for r in p.runs:
                    self._set_run_font(
                        r, self.sizes["table"], bold=True, color=self.INK
                    )

    def style_table_body(self, table, col_widths, alternate_shading=False):
        _ = alternate_shading
        last_idx = len(table.rows) - 2
        for r_idx, row in enumerate(table.rows[1:]):
            bot_spec = (
                ("6", self.INK_HEX) if r_idx == last_idx else ("4", self.RULE_HEX)
            )
            for c_idx, cell in enumerate(row.cells):
                cell.width = col_widths[c_idx]
                cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
                self.set_cell_padding(
                    cell, top=52, bottom=52, left=(0 if c_idx == 0 else 75), right=75
                )
                self.set_cell_borders(cell, bottom=bot_spec)
                for p in cell.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.24
                    for r in p.runs:
                        self._set_run_font(
                            r, self.sizes["table"], bold=bool(r.bold), color=self.INK
                        )

    def add_horizontal_table(self, headers: list, rows: list, widths_ratio: list):
        """Full-width horizontal-rules-only Swiss editorial table."""
        total = sum(widths_ratio)
        col_widths_in = [self.CONTENT_WIDTH_IN * (w / total) for w in widths_ratio]
        tbl = self.doc.add_table(rows=1 + len(rows), cols=len(headers))
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        self.lock_table_grid(tbl, col_widths_in)
        tbl.rows[0]._tr.get_or_add_trPr().append(
            parse_xml(f"<w:tblHeader {nsdecls('w')}/>")
        )

        for i, h_text in enumerate(headers):
            tbl.rows[0].cells[i].paragraphs[0].text = h_text
        self.style_table_header(tbl.rows[0], [Inches(w) for w in col_widths_in])

        for r_idx, r_vals in enumerate(rows):
            row = tbl.rows[r_idx + 1]
            row._tr.get_or_add_trPr().append(
                parse_xml(f"<w:cantSplit {nsdecls('w')}/>")
            )
            for c_idx, val in enumerate(r_vals):
                p = row.cells[c_idx].paragraphs[0]
                p.text = ""
                if isinstance(val, tuple):
                    rb = p.add_run(val[0])
                    rb.bold = True
                    p.add_run(val[1])
                else:
                    p.add_run(str(val))
        self.style_table_body(tbl, [Inches(w) for w in col_widths_in])

        sp = self.doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(2)
        return tbl

    def add_split_columns(
        self, left_head: str, left_rows: list, right_head: str, right_rows: list
    ):
        """Two-column Swiss comparison separated strictly by whitespace gutter and top/bottom rules."""
        gutter_in = 0.25
        col_w = (self.CONTENT_WIDTH_IN - gutter_in) / 2.0
        tbl = self.doc.add_table(rows=1, cols=3)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        self.lock_table_grid(tbl, [col_w, gutter_in, col_w])
        tbl.rows[0]._tr.get_or_add_trPr().append(
            parse_xml(f"<w:cantSplit {nsdecls('w')}/>")
        )

        gc = tbl.rows[0].cells[1]
        self.set_cell_borders(gc)
        self.set_cell_padding(gc, top=0, bottom=0, left=0, right=0)
        rg = gc.paragraphs[0].add_run(NBSP)
        self._set_run_font(rg, Pt(6), bold=False, color=self.MUTED)

        for idx, head, items in (
            (0, left_head, left_rows),
            (2, right_head, right_rows),
        ):
            c = tbl.rows[0].cells[idx]
            self.set_cell_padding(c, top=35, bottom=50, left=0, right=20)
            self.set_cell_borders(
                c, top=("8", self.INK_HEX), bottom=("4", self.RULE_HEX)
            )
            ph = c.paragraphs[0]
            ph.paragraph_format.space_before = Pt(2)
            ph.paragraph_format.space_after = Pt(3)
            rh = ph.add_run(head)
            self._set_run_font(rh, self.sizes["h2"], bold=True, color=self.INK)
            for lead, desc in items:
                pi = c.add_paragraph()
                pi.paragraph_format.space_after = Pt(2)
                pi.paragraph_format.line_spacing = 1.25
                rl = pi.add_run(lead)
                self._set_run_font(rl, self.sizes["table"], bold=True, color=self.INK)
                rd = pi.add_run(desc)
                self._set_run_font(rd, self.sizes["table"], bold=False, color=self.INK)

        sp = self.doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(2)

    def add_marginalia_steps(self, steps: list):
        """Numbered clinical steps (01..08) in a narrow left marginalia gutter separated by hairlines."""
        num_w_in = 0.36
        body_w_in = self.CONTENT_WIDTH_IN - num_w_in
        tbl = self.doc.add_table(rows=len(steps), cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        self.lock_table_grid(tbl, [num_w_in, body_w_in])

        last_idx = len(steps) - 1
        for idx, (num_label, lead, detail) in enumerate(steps):
            row = tbl.rows[idx]
            row._tr.get_or_add_trPr().append(
                parse_xml(f"<w:cantSplit {nsdecls('w')}/>")
            )
            top_spec = ("4", self.RULE_HEX) if idx == 0 else "none"
            bot_spec = ("6", self.RULE_HEX) if idx == last_idx else ("4", self.RULE_HEX)

            cn = row.cells[0]
            cn.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            self.set_cell_padding(cn, top=52, bottom=52, left=0, right=30)
            self.set_cell_borders(cn, top=top_spec, bottom=bot_spec)
            rn = cn.paragraphs[0].add_run(num_label)
            self._set_run_font(rn, self.sizes["body"], bold=True, color=self.ACCENT)

            cb = row.cells[1]
            cb.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            self.set_cell_padding(cb, top=52, bottom=52, left=15, right=15)
            self.set_cell_borders(cb, top=top_spec, bottom=bot_spec)
            pb = cb.paragraphs[0]
            pb.paragraph_format.space_after = Pt(0)
            pb.paragraph_format.line_spacing = 1.25
            rl = pb.add_run(lead)
            self._set_run_font(rl, self.sizes["body"], bold=True, color=self.INK)
            rd = pb.add_run(detail)
            self._set_run_font(rd, self.sizes["table"], bold=False, color=self.INK)

        sp = self.doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(2)

    def add_editorial_figure(
        self,
        image_path: str,
        fig_label: str,
        caption_body: str,
        img_width_in: float = 4.10,
    ):
        """Frameless figure on clean paper with flush-left caption below."""
        if not os.path.exists(image_path):
            raise FileNotFoundError(image_path)

        tbl = self.doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        self.lock_table_grid(tbl, [self.CONTENT_WIDTH_IN])
        tbl.rows[0]._tr.get_or_add_trPr().append(
            parse_xml(f"<w:cantSplit {nsdecls('w')}/>")
        )

        c = tbl.cell(0, 0)
        self.set_cell_padding(c, top=28, bottom=42, left=0, right=0)
        self.set_cell_borders(c, bottom=("4", self.RULE_HEX))

        pi = c.paragraphs[0]
        pi.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pi.paragraph_format.space_after = Pt(3.5)
        pi.add_run().add_picture(image_path, width=Inches(img_width_in))

        pc = c.add_paragraph()
        pc.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pc.paragraph_format.space_after = Pt(0)
        pc.paragraph_format.line_spacing = 1.22
        rl = pc.add_run(f"{fig_label}  ")
        self._set_run_font(rl, self.sizes["caption"], bold=True, color=self.INK)
        rb = pc.add_run(caption_body)
        self._set_run_font(rb, self.sizes["caption"], bold=False, color=self.MUTED)

        sp = self.doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(2)

    def add_callout_box(self, title, text_lines, box_type="info"):
        """Quiet borderless tinted well with a single 2pt left accent rule (replaces rainbow callout boxes)."""
        _ = box_type
        tbl = self.doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        self.lock_table_grid(tbl, [self.CONTENT_WIDTH_IN])
        tbl.rows[0]._tr.get_or_add_trPr().append(
            parse_xml(f"<w:cantSplit {nsdecls('w')}/>")
        )

        cell = tbl.cell(0, 0)
        self.set_cell_bg(cell, self.WELL_HEX)
        self.set_cell_padding(cell, top=70, bottom=70, left=130, right=110)
        self.set_cell_borders(cell, left=("18", self.ACCENT_HEX))

        p0 = cell.paragraphs[0]
        p0.paragraph_format.space_before = Pt(0)
        p0.paragraph_format.space_after = Pt(2)
        p0.paragraph_format.line_spacing = 1.24
        rt = p0.add_run(title)
        self._set_run_font(rt, self.sizes["table"], bold=True, color=self.INK)

        for line in text_lines:
            p = cell.add_paragraph()
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.line_spacing = 1.25
            if isinstance(line, tuple):
                rb = p.add_run(line[0])
                self._set_run_font(rb, self.sizes["table"], bold=True, color=self.INK)
                rl = p.add_run(line[1])
                self._set_run_font(rl, self.sizes["table"], bold=False, color=self.INK)
            else:
                rl = p.add_run(str(line))
                self._set_run_font(rl, self.sizes["table"], bold=False, color=self.INK)

        p_sp = self.doc.add_paragraph()
        p_sp.paragraph_format.space_after = Pt(2)

    def add_empty_vena_cava_warning(self):
        self.add_callout_box(
            "ข้อห้ามเด็ดขาดเรื่องการจัดท่าผู้ป่วย (Empty Vena Cava / Pumphrey 2003 Fatal Posture)",
            [
                f"1. จัดให้ผู้ป่วยนอนหงายราบและยกขาสูง {u('30–45', 'องศา')} (Strict recumbent position with leg elevation) หรือ Trendelenburg ทันที เพื่อเพิ่มปริมาณเลือดไหลกลับสู่หัวใจห้องขวา",
                "2. สตรีมีครรภ์: จัดให้นอนหงายราบตะแคงซ้าย (Left lateral decubitus) ป้องกันมดลูกกดทับเส้นเลือด Inferior vena cava",
                "3. ห้ามผู้ป่วยลุกขึ้นนั่ง ยืน หรือเดินโดยเด็ดขาด เพราะแรงโน้มถ่วงจะดึงเลือดไปคั่งในช่องท้องและขาส่วนล่าง เกิดภาวะ Empty vena cava syndrome หัวใจบีบตัวบนห้องที่ว่างเปล่า (Zero preload) จนหัวใจหยุดเต้นเฉียบพลันชนิด PEA/Asystole",
                "4. กรณีคลื่นไส้อาเจียนหรือสำลัก: ให้นอนตะแคงข้างในแนวราบ (Recovery position) โดยลำตัวยังคงขนานกับพื้นเสมอ",
            ],
        )

    def add_iv_catheter_preservation_box(self):
        self.add_callout_box(
            "เหตุผลทางคลินิก 4 ประการที่ห้ามถอนเข็ม IV เดิมออก (In-situ IV Catheter Preservation)",
            [
                "1. ป้องกันภาวะหลอดเลือดดำส่วนปลายแฟบ (Peripheral venous collapse): ในภาวะช็อกหากถอนเข็มเดิมออกจะแทงเปิดเส้นใหม่ไม่ได้ เกิดภาวะ Zero IV access",
                f"2. สารก่อภูมิแพ้ค้างอยู่ในสายน้ำเกลือ มิได้ค้างในเข็ม: การปลดชุดสายน้ำเกลือเดิมออกยุติการได้รับสารแพ้ทันที ปริมาตรค้างในเข็มพลาสติกมีเพียง {u('0.05–0.1', 'mL')} ไม่มีนัยสำคัญทางคลินิก",
                f"3. ใช้เปิดสารน้ำกู้ชีพได้ทันที: ต่อสายน้ำเกลือใหม่เปิด Free flow โหลด 0.9% NSS {u('1,000–2,000', 'mL')} กู้ความดันโลหิตได้ในเสี้ยววินาที",
                "4. รองรับการเปิดเส้นเลือดดำขนาดใหญ่ 2 เส้น (Dual large-bore IV lines): เส้นที่ 1 (เข็มเดิม) โหลดสารน้ำ และเส้นที่ 2 (แทงใหม่) ต่อ Infusion pump ให้ Adrenaline drip แยกอิสระ",
            ],
        )

    def save(
        self,
        target_path=None,
        auto_register=True,
        verify_slop=True,
        expected_images=None,
    ):
        target_dir = os.path.expanduser("~/Documents/CPG-ER")
        os.makedirs(target_dir, exist_ok=True)

        if target_path is None:
            safe_name = (
                self.cpg_title_en.replace(" ", "_") if self.cpg_title_en else "Document"
            )
            target_path = os.path.join(
                target_dir, f"CPG_{safe_name}_Community_Hospital.docx"
            )
        elif not os.path.isabs(target_path):
            target_path = os.path.join(target_dir, target_path)
        else:
            os.makedirs(os.path.dirname(os.path.abspath(target_path)), exist_ok=True)

        final_path = target_path
        try:
            self.doc.save(target_path)
            print(f"Document successfully created at: {target_path}")
        except PermissionError:
            base, ext = os.path.splitext(target_path)
            alt_path = f"{base}_updated{ext}"
            self.doc.save(alt_path)
            print(
                f"Notice: '{target_path}' is locked. Successfully saved to: {alt_path}"
            )
            final_path = alt_path

        if verify_slop:
            verify_zero_slop_docx(final_path, expected_images=expected_images)

        if auto_register:
            CPGRegistryManager.register_document(
                doc_code=self.doc_code,
                title_th=self.cpg_title_th,
                title_en=self.cpg_title_en,
                filename=os.path.basename(final_path),
                version=self.version,
                effective_date=self.effective_date,
            )

        return final_path
