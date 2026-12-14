# Thai Hospital CPG & Practical Bedside Guide Skill (`thai-hospital-cpg`)

An Antigravity agent skill and `python-docx` publishing engine for authoring **Clinical Practice Guidelines (CPG)**, **Clinical Pathways**, and **Practical Bedside Quick-Guides** for Thai Community Hospitals (รพช.), General Hospitals (รพท.), and Regional Hospitals (รพศ.) aligned with **Hospital Accreditation (HA Part III)**, **Patient Care Team (PCT)**, and **SIMPLE** patient safety standards.

## Key Capabilities

- **Three Clinical Document Formats**:
  1. **Comprehensive HA/PCT CPG (8–10 Chapters + Appendices)** for high-risk emergency and procedural protocols.
  2. **Compact Clinical Pathway (5–6 Domains)** mapped to the HA Patient Journey.
  3. **Bedside Practical Quick-Guide (3–4 Pages A4)** focused strictly on indications, sizing, contraindications, step-by-step procedures, and equipment setup.
- **Zero-Slop Swiss Editorial Print Layout**:
  - Automatic host Thai font detection and optical scale calibration (`Sarabun` vs `TH Sarabun PSK`) so Thai and Latin glyphs always match.
  - Restrained 4-layer palette (`#191D23` ink, `#525B68` muted slate, `#F5F7F9` borderless well, `#DCE1E7` hairlines, and `<5%` `#1B4D7E` single accent signal).
  - Left-biased editorial hierarchy, strict OOXML fixed-grid (`<w:tblLayout w:type="fixed"/>`) horizontal-rule tables across full `6.77 in` printable A4 width, marginalia step sequences (`01`..`08`), frameless figures, and non-breaking clinical unit formatting (`u("1,500", "mL")`).
- **Dual-Gate Quality Verification**:
  1. **Automated XML SlopLint (`verify_zero_slop_docx`)**: Scans `word/document.xml`, headers, and footers to block emojis, circled numerals, unicode arrows, pipe separators, em-dashes, and malformed OOXML.
  2. **Visual Page Render QA**: Renders pages (`qlmanage -t -s 1600` or headless PDF) to verify headline balance, full-width table grids, and matched font strokes before delivery.
- **Sequential Document Coding & Master Registry**:
  - `CPGRegistryManager` automatically assigns sequential codes (`PCT-CPG-ER-001`, `PCT-CPG-ER-002`, ...) and synchronizes `cpg_registry.json` and `CPG_MASTER_INDEX.md` in `~/Documents/CPG-ER/`.

## Repository Structure

```text
thai-hospital-cpg/
├── SKILL.md                           # Agent workflow, editorial rules, and dual-gate criteria
├── references/
│   └── cpg_chapter_standards.md       # HA Part III alignment and critical care safety tenets
├── templates/
│   └── cpg_docx_builder.py            # Zero-Slop python-docx builder, registry manager, and XML linter
├── scripts/
│   └── check_repo_safety.py           # Pre-commit & CI secret/path/manifest scanner
└── .github/workflows/ci.yml           # Automated repository safety CI workflow
```

## Installation

Clone into your Antigravity skills directory:

```bash
git clone https://github.com/<your-username>/thai-hospital-cpg.git ~/.gemini/config/skills/thai-hospital-cpg
```

## Quick Usage

```bash
uv run --with python-docx python3 -c '
import sys, os
sys.path.insert(0, os.path.expanduser("~/.gemini/config/skills/thai-hospital-cpg/templates"))
from cpg_docx_builder import ThaiHospitalCPGBuilder, u

doc = ThaiHospitalCPGBuilder(
    cpg_title_th="แนวทางเวชปฏิบัติการดูแลผู้ป่วยฉุกเฉิน",
    cpg_title_en="Clinical Practice Guideline for Emergency Care",
    doc_code="PCT-CPG-ER-001",
)
doc.add_masthead()
doc.add_section_heading("01", "ข้อบ่งชี้และการประเมินแรกรับ", top_rule=False)
doc.add_horizontal_table(
    ["พารามิเตอร์", "เกณฑ์เฝ้าระวัง"],
    [("ความอิ่มตัวออกซิเจน", "ต่ำกว่า 92%"), ("อัตราการไหลสารน้ำ", u("1,000–1,500", "mL"))],
    [1.0, 2.0],
)
doc.save("sample_cpg.docx", auto_register=False)
'
```
