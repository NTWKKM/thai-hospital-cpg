---
name: thai-hospital-cpg
description: Clinical Practice Guideline (CPG) and Practical Bedside Quick-Guide architect and Word (.docx) generator for Thai Community Hospitals (รพช.), General Hospitals (รพท.), and Regional Hospitals (รพศ.) aligned with HA, PCT, and MOPH standards using a Zero-Slop Swiss Editorial print layout. Use whenever the user asks to create, update, format, or generate a clinical practice guideline, CPG document, clinical pathway, bedside practical guide, or hospital protocol into a Word (.docx) document. Trigger on 'cpg', 'clinical practice guideline', 'แนวทางเวชปฏิบัติ', 'รพช.', 'pct cpg', or 'hospital guideline'.
---

# Thai Hospital CPG Architect & Document Generator

แนวทางและระบบสร้างเอกสารแนวทางเวชปฏิบัติ (Clinical Practice Guideline - CPG) สำหรับโรงพยาบาลในประเทศไทย โดยเฉพาะโรงพยาบาลชุมชน (รพช. ระดับ F1-F3, M2) และโรงพยาบาลทั่วไป/ศูนย์ (รพท./รพศ.) ให้สอดคล้องกับมาตรฐาน **Hospital Accreditation (HA) ตอนที่ III กระบวนการดูแลผู้ป่วย (Patient Care Processes - PCP)**, การตรวจประเมินของ **ทีมนำทางคลินิก (Patient Care Team - PCT)**, เกณฑ์ความปลอดภัย **SIMPLE** ของ สรพ., และคู่มือการพัฒนาแนวทางเวชปฏิบัติของ **กรมการแพทย์ กระทรวงสาธารณสุข**

---

## 1. เกณฑ์มาตรฐาน HA (สรพ.) และ PCT ต่อการจัดทำ CPG (HA Standard Alignment)

จากการสืบค้นและทบทวนมาตรฐานของสถาบันรับรองคุณภาพสถานพยาบาล (สรพ.):
1. **สรพ. ไม่ได้บังคับจำนวนบทแบบตายตัว (No Fixed Chapter Mandate)**:
   - สรพ. ใช้กรอบแนวคิด **3P (Purpose, Process, Performance)** และประเมินคุณภาพการดูแลทางคลินิกผ่าน **มาตรฐานตอนที่ III กระบวนการดูแลผู้ป่วย (Patient Care Processes - PCP)** 6 หมวดหลักตลอดเส้นทางของผู้ป่วย (Patient Journey):
     - **III-1 การเข้าถึงและเข้ารับบริการ (Access and Entry - AEN)**: การคัดกรอง, Triage, ระบบ Fast-track
     - **III-2 การประเมินผู้ป่วย (Patient Assessment - ASM)**: เกณฑ์วินิจฉัยโรคตามหลักฐานเชิงประจักษ์, การประเมินแรกรับและประเมินซ้ำ, Vital signs cutoff, การตรวจคลื่นไฟฟ้าหัวใจ (12-Lead EKG) และเอนไซม์หัวใจในรายที่สงสัยภาวะแทรกซ้อน
     - **III-3 การวางแผนการดูแล (Care Planning - PLN)**: แผนการดูแลแบบสหวิชาชีพ (Multidisciplinary Care Plan), การตั้งเป้าหมายทางคลินิกร่วมกัน
     - **III-4 การดูแลผู้ป่วย (Patient Care Delivery - DEL)**: การช่วยชีวิตฉุกเฉิน (Resuscitation), การบริหารยาความเสี่ยงสูง (High-Alert Drugs), ข้อควรระวังการจัดท่าผู้ป่วย (Empty Vena Cava Prevention), การดูแลภาวะวิกฤต/ดื้อต่อการรักษา, การบริหารเส้นเลือดดำ (Dual IV Lines)
     - **III-5 การเสริมพลังผู้ป่วยและครอบครัว (Patient & Family Empowerment - PFE)**: การให้ข้อมูล, แผนเผชิญเหตุฉุกเฉิน (Action Plan), การดูแลตนเอง, บัตรเตือนภัยทางการแพทย์ (Allergy Alert Card)
     - **III-6 การดูแลต่อเนื่อง (Continuity of Care - COC)**: เกณฑ์การรับไว้ใน รพ. (Admit IPD), เกณฑ์การส่งต่อ (Referral Criteria) ไปยังศูนย์เฉพาะทาง (เช่น Cath Lab เพื่อทำ CAG / Primary PCI), รายการความปลอดภัยบนรถพยาบาลฉุกเฉิน (Safe Transport Checklist), การติดตามผลระยะยาว
2. **การบูรณาการเครื่องมือคุณภาพทางคลินิก (Clinical Quality Tools)**:
   - **CPG (Clinical Practice Guidelines)**: อ้างอิงหลักฐานทางวิชาการระดับชาติของราชวิทยาลัย/สมาคมวิชาชีพ (Evidence-based)
   - **Clinical Pathway (CPW / Flowchart)**: แปลง CPG เป็นขั้นตอนปฏิบัติการที่มีกรอบเวลา (Timeline) และผู้รับผิดชอบชัดเจน
   - **Clinical Quality Indicators (KPIs)**: ติดตามผลลัพธ์การดูแลผู้ป่วย (Performance) สอดคล้องกับ Service Plan กระทรวงสาธารณสุข และเกณฑ์ SIMPLE ของ สรพ.

---

## 2. ทางเลือกของโครงสร้าง CPG ตามความซับซ้อนของโรค (Format Selection)

### รูปแบบที่ 1: Comprehensive Format (10 บท + 5 ภาคผนวก)
- **การใช้งาน**: เหมาะสำหรับกลุ่มโรคฉุกเฉินวิกฤต ความเสี่ยงสูง หรือมีอัตราตายสูง (High-Risk / High-Mortality Conditions) เช่น **Anaphylaxis, Sepsis & Septic Shock, STEMI, Acute Stroke, Severe Head Injury, Postpartum Hemorrhage (PPH), DKA**
- **โครงสร้าง 10 บท + 5 ภาคผนวก**:
  - **ส่วนนำ**: รหัสโรค ICD-10, ตารางควบคุมเอกสาร (รหัสเอกสาร, วันที่บังคับใช้, รอบทบทวน, ผู้จัดทำ, ประธาน PCT/PTC, ผู้อำนวยการ รพ.)
  - **บทที่ 1**: วัตถุประสงค์ ขอบข่าย และความรับผิดชอบของทีมสหวิชาชีพ
  - **บทที่ 2**: คำจำกัดความ พยาธิสรีรวิทยา (รวม Empty Vena Cava Syndrome และ Kounis Syndrome) และสาเหตุที่พบบ่อยในไทย
  - **บทที่ 3**: การประเมินทางคลินิก การคัดแยก (Triage) เกณฑ์การวินิจฉัย และการตรวจพิเศษ (12-Lead EKG Workup & Troponin)
  - **บทที่ 4**: แนวทางการรักษาในระยะเฉียบพลัน (Acute Resuscitation Protocol: A-B-C-D-E, ท่าทางป้องกัน Empty Vena Cava, ข้อห้ามถอนเข็ม IV เดิมพร้อม 4 เหตุผล, Adrenaline IM, สารน้ำและ Dual IV lines)
  - **บทที่ 5**: ภาวะดื้อต่อการรักษา (Refractory State), การให้ยาหยด IV Infusion, ผู้ป่วยกลุ่มพิเศษ (Beta-blockers), ยาเสริม, และแนวทางจัดการ Kounis Syndrome (ห้าม Beta-blockers, ระวัง Vasodilators)
  - **บทที่ 6**: การเฝ้าระวังภาวะแทรกซ้อน (Biphasic reaction), ระยะเวลาสังเกตอาการ, เกณฑ์ Admit IPD
  - **บทที่ 7**: เกณฑ์การส่งต่อไปยัง รพท./รพศ. (Referral Criteria: ช็อกดื้อยา, ท่อช่วยหายใจ, สงสัย Kounis Syndrome เพื่อทำ CAG / Cath Lab) และ Safe Transport Checklist บนรถพยาบาล ALS
  - **บทที่ 8**: การดูแลระยะยาว การจำหน่าย ยารับประทานกลับบ้าน (ระบุยา Prednisolone ว่า "สามารถพิจารณาให้" 3 วันเฉพาะรายที่มีข้อบ่งชี้), Action Plan, บัตรแพ้ยา, การส่งต่อพบ Allergist
  - **บทที่ 9**: ตัวชี้วัดคุณภาพทางคลินิก (Clinical Quality KPIs) สอดคล้อง HA & Service Plan
  - **บทที่ 10**: เอกสารอ้างอิงวิชาการฉบับสมบูรณ์ (References)
  - **ภาคผนวก 5 รายการ**: Fast-track Flowchart, ตารางคำนวณขนาดยาตามน้ำหนัก, ตารางสูตรปรับหยดยา IV Drip, แบบบันทึกทางการพยาบาลและการเฝ้าระวังสัญญาณชีพ (มีช่องประเมิน EKG 12 leads / Troponin / ท่ายกขาสูง / Dual IV), แผนเผชิญเหตุสำหรับผู้ป่วย (Action Plan)

### รูปแบบที่ 2: Compact / Clinical Pathway Format (5-6 หมวดตาม Patient Journey)
- **การใช้งาน**: เหมาะสำหรับกลุ่มโรคความเสี่ยงปานกลางหรือโรคเรื้อรังทั่วไป เช่น **Community-Acquired Pneumonia (CAP), Acute Diarrhea, Dengue Fever (Non-shock), Hypertension, Type 2 DM**
- **โครงสร้าง**:
  - ส่วนนำและข้อมูลควบคุมเอกสาร CPG
  - หมวดที่ 1: การคัดกรองและการประเมินแรกรับ (Triage & Diagnosis) [III-1, III-2]
  - หมวดที่ 2: แนวทางการรักษาและการใช้ยา (Clinical Management & Medication) [III-3, III-4]
  - หมวดที่ 3: เกณฑ์การรับไว้ใน รพ. และเกณฑ์การส่งต่อ (Admission & Referral) [III-6]
  - หมวดที่ 4: การวางแผนจำหน่ายและการดูแลตนเอง (Discharge & Empowerment) [III-5, III-6]
  - หมวดที่ 5: ตัวชี้วัดคุณภาพทางคลินิกและเอกสารอ้างอิง (KPIs & References)
  - ภาคผนวก: Clinical Pathway Flowchart & Medication Sheet

### รูปแบบที่ 3: Bedside Practical Quick-Guide (3–4 หน้า A4 อ้างอิงหน้างาน)
- **การใช้งาน**: เมื่อผู้ใช้ต้องการคู่มือใช้งานเร็วข้างเตียง (Practical Action Guide) สำหรับแพทย์เวร/พยาบาลหน้างาน ตัดตารางบริหารควบคุมเอกสาร ตัวชี้วัด KPI และบรรณานุกรมออก
- **โครงสร้าง**: เน้นเฉพาะ 4 หมวดปฏิบัติการจริง ได้แก่ `01 ข้อบ่งชี้และการเลือกขนาดอุปกรณ์/ยา` · `02 ข้อห้ามและจุดคัดกรองความเสี่ยง` · `03 ขั้นตอนหัตถการแบบลำดับขั้น (Marginalia 01..06)` · `04 การต่ออุปกรณ์/ระบบขวดและการตรวจสอบหลังทำ`

> **เกณฑ์รายละเอียดรายบทและโรคฉุกเฉินวิกฤต**: เมื่อสร้าง CPG ฉบับสมบูรณ์ตามมาตรฐาน HA ตอนที่ III (III-1 ถึง III-6) หรือกลุ่มโรค Shock / Anaphylaxis (Empty Vena Cava, การคงเข็ม IV เดิม 4 เหตุผล, 12-Lead EKG & Kounis Syndrome) ให้อ่านรายละเอียดใน [`references/cpg_chapter_standards.md`](references/cpg_chapter_standards.md)

---

## 3. มาตรฐานการจัดหน้าสิ่งพิมพ์ทางการแพทย์แบบปลอด AI Slop (Zero-Slop Swiss Editorial Standard)

เอกสารทุกฉบับที่สร้างจากสกิลนี้ต้องดูเหมือนสิ่งพิมพ์วิชาการของโรงพยาบาลที่ออกแบบโดยนักออกแบบสิ่งพิมพ์ ไม่ใช่เอกสารที่สร้างจากแม่แบบ AI ทั่วไป:

1. **ระบบฟอนต์และสเกลตามฟอนต์ที่ติดตั้งจริงในเครื่อง (Host Font Auto-Calibration)**:
   - ใช้ `detect_thai_font()` ใน `templates/cpg_docx_builder.py` ตรวจหาฟอนต์ก่อนสร้างเอกสารเสมอ
   - หากเครื่องติดตั้ง **`Sarabun`** (ตัวอักษรไทยและละตินเข้าชุดกัน ไม่ตกไปเป็น Times New Roman) ให้ใช้สเกลสิ่งพิมพ์มาตรฐาน: หัวเรื่อง `15.5–16 pt` · หัวบท `11.5–12 pt` · หัวข้อย่อย `10–10.5 pt` · เนื้อหา `9.5–10 pt` · ตาราง/กล่องเน้น `9–9.5 pt` · คำบรรยายภาพ/เลขหน้า `8.5 pt`
   - ใช้ `TH Sarabun PSK` (`19 / 15 / 13.5 / 13 / 12 / 10 pt`) เฉพาะเมื่อตรวจพบไฟล์ฟอนต์ `TH Sarabun PSK` ติดตั้งอยู่ในระบบจริงเท่านั้น
   - จำกัดน้ำหนักฟอนต์เพียง **2 น้ำหนัก (`Regular` และ `Bold`)** ตลอดทั้งเล่ม งดใช้ตัวเอียงผสมในหัวเรื่อง
2. **ระบบสีแบบสำรวม 4 ระดับ (Restrained Palette, สัดส่วนสีเน้นต่ำกว่า 5%)**:
   - พื้นกระดาษขาวสะอาด · หมึกหลักสีเทาเข้มอมน้ำเงิน (`#191D23`) · ข้อความรองและคำบรรยายภาพ (`#525B68`) · เส้นคั่นบาง (`#DCE1E7`) · พื้นหลุมเน้นข้อความไร้กรอบนอก (`#F5F7F9`) · สีเน้นสัญญาณเดียว (`#1B4D7E` ใช้เฉพาะเลขลำดับบท `01..08`, เลขขั้นตอนริมซ้าย และเส้นตั้งด้านซ้าย `2 pt` ของกล่องเน้นข้อความ)
   - งดแถบแบนเนอร์ทึบสีพาดหัวกระดาษ งดแถบหัวตารางสีน้ำเงินเข้ม และงดกล่องเตือนหลากสี (แดง/เหลือง/เขียว/ฟ้า)
3. **แกนชิดซ้ายและตารางเส้นแนวนอนล้วนเต็มความกว้าง (Left-Biased Grid & Horizontal-Rule Tables)**:
   - จัดหัวเรื่อง หัวบท หัวตาราง และคำบรรยายใต้ภาพชิดซ้ายทั้งหมด ปรับความยาวชื่อเรื่องหลักให้จบสมดุลไม่ทิ้งคำติ่งคำเดียวในบรรทัดสุดท้าย (No orphan stub)
   - ตารางทุกตารางล็อกความกว้างคงที่เต็มพื้นที่พิมพ์ (`6.77 นิ้ว` บน A4 ขอบซ้าย-ขวา `0.75 นิ้ว`) ด้วย `<w:tblLayout w:type="fixed"/>`, `<w:tblW/>`, `<w:tblGrid/>` และ `<w:tcW/>` ใช้เฉพาะเส้นคั่นแนวนอนด้านบน-ล่างของหัวตารางและเส้นแบ่งแถวบางๆ ไร้เส้นแนวตั้งและไร้กรอบล้อมรอบ
   - ภาพประกอบวางบนพื้นขาวสะอาดไร้กรอบซ้อนกรอบ พร้อมคำบรรยายชิดซ้ายด้านล่างภาพ
4. **ความสะอาดของอักขระและหน่วยวัดทางคลินิก (Zero Slop Glyphs & Atomic Units)**:
   - สื่อลำดับความสำคัญด้วยวลีเปิดย่อหน้าตัวหนา (Bold lead-in) หรือตารางลำดับเลขริมซ้าย (`add_marginalia_steps`: `01`, `02`, ...)
   - **ห้ามมีอักขระ AI Slop ใน XML เอกสารเด็ดขาด**: ห้ามใช้อีโมจิทุกชนิด, สัญลักษณ์เตือน, ตัวเลขในวงกลม (`① ②`), ลูกศร (`➔ ▸`), จุดกลมนำรายการ (`• ·`), เส้นคั่นแนวตั้ง (`|`), และขีดยาว (`—`, `--`) ทั้งในเนื้อหา หัวกระดาษ และท้ายกระดาษ
   - เชื่อมตัวเลขและช่วงตัวเลขเข้ากับหน่วยวัดด้วย `u("1,500", "mL")`, `u("10–20", "cmH2O")` (ใช้ Non-breaking space `\u00A0` และ Word Joiner `\u2060`) เพื่อไม่ให้หน่วยวัดหรือช่วงตัวเลขฉีกขาดข้ามบรรทัด
   - การขึ้นหน้าใหม่ใช้ `paragraph_format.page_break_before = True` เท่านั้น (งด `doc.add_page_break()` ซึ่งทำให้เกิดสัญลักษณ์กล่องว่าง `▯` ใน QuickLook)

---

## 4. ขั้นตอนการสร้างและเกณฑ์ตรวจสอบคุณภาพก่อนส่งมอบ (Build & Dual-Gate Verification)

ดำเนินการตามลำดับขั้นและต้องผ่านเกณฑ์ตรวจสอบทั้ง 2 ด่านก่อนส่งมอบไฟล์ทุกครั้ง:

1. **เตรียมเนื้อหาและตรวจฟอนต์**: สอบทานเกณฑ์คลินิกจากแนวทางราชวิทยาลัย รหัสมาตรฐาน (ICD-10, RxNorm) และภาษาทางการแพทย์ไทย ("สามารถพิจารณาให้..." สำหรับยาตามดุลยพินิจ)
2. **ประกอบเอกสารด้วย `templates/cpg_docx_builder.py`**: สร้างไฟล์ด้วย `ThaiHospitalCPGBuilder`ผ่าน `uv run --with python-docx python3 ...` (บันทึกที่ `~/Documents/CPG-ER/` หรือพาธที่ผู้ใช้ระบุ พร้อมอัปเดตทะเบียนอัตโนมัติ)
3. **ด่านที่ 1 — Automated XML SlopLint (`verify_zero_slop_docx`)**:
   - ระบบเรียก `verify_zero_slop_docx(docx_path)` ตรวจความสมบูรณ์ของ ZIP/OOXML, จำนวนไฟล์ภาพใน `word/media/` และสแกนข้อความทั้งหมดใน `word/document.xml`, `header*.xml`, `footer*.xml`
   - **เกณฑ์ผ่าน (Completion Criterion 1)**: เทอร์มินัลแสดงผล `SlopLint: 0 FAIL` และ `XML: VALID`
4. **ด่านที่ 2 — Visual Page Render QA**:
   - เรนเดอร์ภาพหน้าเอกสารจริงด้วย `qlmanage -t -s 1600 -o <preview_dir> <file.docx>` (หรือแปลง PDF ด้วย `soffice --headless --convert-to pdf`) แล้วเปิดตรวจภาพจริงด้วย `read_file`
   - **เกณฑ์ผ่าน (Completion Criterion 2)**: ยืนยันจากภาพเรนเดอร์จริงครบ 4 ข้อ: (ก) หัวเรื่องหลักไม่ทิ้งคำติ่งหล่นบรรทัดท้าย, (ข) ตารางทุกตารางรวมถึงตารางแบ่ง 2 คอลัมน์กางเต็มความกว้าง `6.77 นิ้ว` เท่ากันทุกตาราง, (ค) ตัวอักษรไทยและอังกฤษเป็นฟอนต์ชุดเดียวกันทั้งหมด, (ง) ไม่มีอักขระกล่องว่าง `▯` หรือคำฉีกขาดผิดตำแหน่ง หากพบจุดบกพร่องต้องแก้สคริปต์และเรนเดอร์ตรวจซ้ำจนสะอาด

---

## 5. ระบบออกรหัสเอกสารต่อเนื่องอัตโนมัติ (Sequential Document Coding & Master Registry)

เพื่อให้เอกสารแนวทางเวชปฏิบัติของโรงพยาบาลมีรหัสควบคุมต่อเนื่องกันตามมาตรฐานงานคุณภาพและสารบรรณ HA/PCT:

1. **รูปแบบรหัสเอกสารมาตรฐาน (Document Code Format)**:
   - รหัสแผนก/กลุ่มงาน: `PCT-CPG-ER-XXX` (3 หลักต่อเนื่อง เช่น `PCT-CPG-ER-001`, `PCT-CPG-ER-002`, `PCT-CPG-ER-003`)
   - รองรับการแยกตาม PCT อื่นๆ ได้ เช่น `PCT-CPG-MED-XXX`, `PCT-CPG-PED-XXX`, `PCT-CPG-SURG-XXX`, `PCT-CPG-OBGYN-XXX`

2. **ระบบทะเบียนควบคุมกลาง (Central Registry Files)**:
   - จัดเก็บไว้ที่โฟลเดอร์ `Documents/CPG-ER/`:
     - **`cpg_registry.json`**: ฐานข้อมูลควบคุมรหัสเอกสาร, ลำดับล่าสุด (`last_number`), ประวัติเวอร์ชัน, ชื่อไทย/อังกฤษ, และชื่อไฟล์
     - **`CPG_MASTER_INDEX.md`**: ตารางสารบัญรวมเอกสาร CPG ทั้งหมดในกลุ่มงาน เพื่อให้ทีมงานและผู้ตรวจประเมิน HA ตรวจสอบได้ทันที

3. **กลไกอัตโนมัติใน Python Builder (`templates/cpg_docx_builder.py`)**:
   - คลาส `CPGRegistryManager` จัดการอ่าน-เขียนทะเบียนและคำนวณรหัสถัดไปอัตโนมัติ (`get_next_code()`)
   - เมื่อสร้างเอกสารใหม่ด้วย `ThaiHospitalCPGBuilder(doc_code="auto")` ตัวสร้างจะดึงรหัสต่อเนื่องลำดับถัดไปมาใช้โดยอัตโนมัติ
   - เมื่อเรียก `builder.save()` ระบบจะบันทึกข้อมูลลงใน `cpg_registry.json` และเรนเดอร์อัปเดตไฟล์ `CPG_MASTER_INDEX.md` ให้ทันทีโดยไม่ต้องทำด้วยมือ


