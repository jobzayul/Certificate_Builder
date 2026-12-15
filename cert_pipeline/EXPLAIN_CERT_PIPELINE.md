# 📘 คู่มือเจาะลึกโค้ด `cert_pipeline` ฉบับเข้าใจง่าย (สำหรับผู้เริ่มต้น Python)

เอกสารนี้เขียนขึ้นเพื่ออธิบาย **ภาพรวมโครงสร้างทั้งหมด**, **ทำไมโค้ดถึงยาวและแยกหลายไฟล์**, **อธิบายโค้ดทีละไฟล์-ทีละช่วงบรรทัดอย่างละเอียด**, และ **อธิบายบั๊กการใส่เลขชีท `1,2` ที่เพิ่งแก้ไข** โดยใช้ภาษาง่ายๆ สำหรับคนที่เขียน Python พื้นฐาน

---

## 📑 สารบัญ

1. [ทำไมเขียนมาเยอะจัง? (โครงสร้างภาพรวม)](#1-ทำไมเขียนมาเยอะจัง-โครงสร้างภาพรวม)
2. [ปูพื้นฐานคำศัพท์ Python ที่เจอในโปรเจกต์นี้](#2-ปูพื้นฐานคำศัพท์-python-ที่เจอในโปรเจกต์นี้)
3. [สรุปบั๊กใส่เลขชีท `1,2` แล้วแปลงทุกชีท — เกิดจากอะไร และแก้ตรงไหน?](#3-สรุปบั๊กใส่เลขชีท-12-แล้วแปลงทุกชีท--เกิดจากอะไร-และแก้ตรงไหน)
4. [เจาะลึกทีละไฟล์ ทีละช่วงบรรทัด (ครบทุกไฟล์)](#4-เจาะลึกทีละไฟล์-ทีละช่วงบรรทัด-ครบทุกไฟล์)
   - [4.0 `run_app.py` — ปุ่มสวิตช์เปิดโปรแกรม](#40-run_apppy-17-บรรทัด--ปุ่มสวิตช์เปิดโปรแกรม)
   - [4.1 `cert_pipeline/__init__.py` — ป้ายหน้าร้านรวมชื่อคลาส](#41-cert_pipeline__init__py-34-บรรทัด--ป้ายหน้าร้านรวมชื่อคลาส)
   - [4.2 `cert_pipeline/config_manager.py` — สมุดจดค่า Default ของผู้ใช้](#42-cert_pipelineconfig_managerpy-98-บรรทัด--สมุดจดค่า-default-ของผู้ใช้)
   - [4.3 `cert_pipeline/mea_reader.py` — แผนกอ่านไฟล์ `.mea` และคัดเลือกค่า SD ต่ำสุด](#43-cert_pipelinemea_readerpy-356-บรรทัด--แผนกอ่านไฟล์-mea-และคัดเลือกค่า-sd-ต่ำสุด)
   - [4.4 `cert_pipeline/excel_populator.py` — แผนกเลือก Template 1/2/3, วางลงชีท `data` และ Save As](#44-cert_pipelineexcel_populatorpy-519-บรรทัด--แผนกเลือก-template-123-วางลงชีท-data-และ-save-as)
   - [4.5 `cert_pipeline/excel_exporter.py` — แผนกแปลง Excel เป็น PDF](#45-cert_pipelineexcel_exporterpy-541-บรรทัด--แผนกแปลง-excel-เป็น-pdf)
   - [4.6 `cert_pipeline/pdf_composer.py` — แผนกรวม PDF และใส่พื้นหลังหน้าปก/เนื้อหา](#46-cert_pipelinepdf_composerpy-265-บรรทัด--แผนกรวม-pdf-และใส่พื้นหลังหน้าปกเนื้อหา)
   - [4.7 `cert_pipeline/pdf_signer.py` — แผนกวางกรอบลายเซ็น 2 ช่องบนหน้าปก + ล็อก Read-Only](#47-cert_pipelinepdf_signerpy-478-บรรทัด--แผนกวางกรอบลายเซ็น-2-ช่องบนหน้าปก--ล็อก-read-only)
   - [4.8 `cert_pipeline/pipeline_engine.py` — ผู้จัดการใหญ่เชื่อมทุกแผนกเข้าด้วยกัน](#48-cert_pipelinepipeline_enginepy-389-บรรทัด--ผู้จัดการใหญ่เชื่อมทุกแผนกเข้าด้วยกัน)
   - [4.9 `cert_pipeline/app_gui.py` — หน้าต่างโปรแกรมกราฟิก (GUI)](#49-cert_pipelineapp_guipy-831-บรรทัด--หน้าต่างโปรแกรมกราฟิก-gui)
5. [Cheat Sheet: ถ้าอยากแก้เอง ต้องเปิดไฟล์ไหน บรรทัดไหน?](#5-cheat-sheet-ถ้าอยากแก้เอง-ต้องเปิดไฟล์ไหน-บรรทัดไหน)

---

## 1. ทำไมเขียนมาเยอะจัง? (โครงสร้างภาพรวม)

ทั้งระบบมีโค้ดประมาณ **3,500 บรรทัด** แบ่งเป็น **9 ไฟล์ใน `cert_pipeline/`** + **1 ไฟล์เปิดโปรแกรม (`run_app.py`)** เหตุผลที่ไม่ได้เขียนรวมกันไฟล์เดียวและดูเหมือนเยอะ เพราะมี 3 สาเหตุหลักครับ:

1. **แบ่งหน้าที่ชัดเจนแบบ "แผนกในโรงงาน" (Separation of Concerns)**
   - แทนที่จะเอาโค้ดหน้าต่าง GUI, โค้ดอ่านไฟล์ `.mea`, โค้ดสั่ง Excel, โค้ดตัดต่อ PDF และโค้ดลายเซ็นมาปนกันเป็นก้อนเดียว เวลาอยากแก้จุดไหน (เช่น อยากแก้แค่เรื่องเลือกชีท `1,2`) ก็เข้าไปแก้แค่ไฟล์เดียวโดยไม่พังส่วนอื่น
2. **รองรับทั้ง macOS และ Windows + รองรับไฟล์ `.xls` แบบเก่า**
   - ไฟล์ Template ของคุณเป็น `.xls` (Excel 97-2003) ซึ่งไลบรารี `openpyxl` ของ Python อ่านไม่ได้ จึงต้องเขียนโค้ดสั่ง Microsoft Excel จริงๆ ทั้งฝั่ง **macOS** (ผ่าน AppleScript + `xlwings` + โฟลเดอร์ Sandbox) และฝั่ง **Windows** (ผ่าน `win32com` / `xlwings`) รวมถึงตัวอ่านชื่อชีทจากไบนารี `.xls` โดยตรง
3. **โค้ดป้องกันความผิดพลาด (Safety & Error Handling) + หน้าจอ GUI**
   - แค่ไฟล์หน้าต่าง GUI (`app_gui.py`) อย่างเดียวก็ ~830 บรรทัดแล้ว เพราะต้องวาดปุ่ม กล่องข้อความ หน้าต่างเลือก Sheet แบบ Checkbox, หน้าต่าง Save As, ตัวกันเซฟทับ template และ Thread แยกไม่ให้หน้าต่างค้าง

### แผนผังการทำงานของทุกไฟล์ในระบบ

```mermaid
flowchart TD
    START["run_app.py (เปิดโปรแกรม)"] --> GUI["app_gui.py (หน้าต่างรับคำสั่งจากผู้ใช้)"]
    GUI --> ENG["pipeline_engine.py (ผู้จัดการใหญ่ควบคุมลำดับงาน)"]

    ENG --> CFG["config_manager.py<br/>จำค่า Default Sheet เช่น Cert-1, Cert-2"]

    subgraph PHASE1 ["ขั้นตอนที่ 1: .mea ➔ Excel (Save As)"]
        ENG --> MEA["mea_reader.py<br/>อ่านบล็อก 108 บรรทัด<br/>ตรวจ Volt ซ้ำ เลือก SD ต่ำสุด"]
        MEA --> POP["excel_populator.py<br/>เลือก template1/2/3 อัตโนมัติ<br/>คัดลอกลง data1..3 แล้ว Save As"]
    end

    subgraph PHASE2 ["ขั้นตอนที่ 2: Excel ➔ PDF ➔ ใส่ BG ➔ ช่องลายเซ็น"]
        ENG --> EXP["excel_exporter.py<br/>อ่านชื่อชีท / แปลงเลข 1,2 เป็นชื่อชีท<br/>สั่ง Excel Export เป็น PDF"]
        EXP --> COMP["pdf_composer.py<br/>รวม PDF เป็นเล่มเดียว<br/>ใส่ cover_Main/CIPM (หน้า 1) + BG_body (หน้า 2+)"]
        COMP --> SIGN["pdf_signer.py<br/>วางกรอบ Performed_by + Approved_by (หน้า 1)<br/>ตั้ง /Lock Read-Only ที่ช่อง Approved_by"]
    end

    SIGN --> OUT["🏆 ไฟล์ PDF ใบรับรองพร้อมลงนาม"]
```

### ตารางสรุปไฟล์ทั้งหมด

| ไฟล์ | จำนวนบรรทัด | เปรียบเทียบเป็นแผนก | หน้าที่หลัก |
|---|---:|---|---|
| `run_app.py` | 17 | สวิตช์เปิดเครื่อง | เรียกเปิดหน้าต่าง GUI |
| `cert_pipeline/__init__.py` | 34 | สารบัญหน้ากล่อง | ทำให้ `from cert_pipeline import ...` ใช้งานง่าย |
| `cert_pipeline/config_manager.py` | 98 | สมุดบันทึกการตั้งค่า | อ่าน/เขียนไฟล์ `user_settings.json` จำค่า Default Sheet |
| `cert_pipeline/mea_reader.py` | 356 | แผนกอ่านผลวัด | อ่าน `.mea` แยกบล็อก 108 บรรทัด เช็ก Volt ซ้ำ เลือก SD น้อยสุด |
| `cert_pipeline/excel_populator.py` | 519 | แผนกกรอก Excel | เลือก `template1/2/3.xls` วางลง `data1..3` และ Save As |
| `cert_pipeline/excel_exporter.py` | 541 | แผนกพิมพ์ PDF | อ่านชื่อชีท `.xls/.xlsx`, แปลงชื่อ/เลขชีท, สั่ง Excel ออก PDF |
| `cert_pipeline/pdf_composer.py` | 265 | แผนกเข้าเล่ม | รวม PDF หลายชีท และซ้อนพื้นหลังหน้าปก/เนื้อหา |
| `cert_pipeline/pdf_signer.py` | 478 | แผนกลายเซ็น | สร้างกรอบ `Performed_by` & `Approved_by` (+ ล็อก Read-Only) บนหน้าแรก |
| `cert_pipeline/pipeline_engine.py` | 389 | ผู้จัดการใหญ่ | เชื่อมทุกแผนกให้ทำงานต่อกัน (Phase 1, Phase 2, Full Pipeline) |
| `cert_pipeline/app_gui.py` | 831 | หน้าเคาน์เตอร์รับงาน | หน้าต่างปุ่มกด เลือกไฟล์ แสดง Log และหน้าต่างย่อย |

---

## 2. ปูพื้นฐานคำศัพท์ Python ที่เจอในโปรเจกต์นี้

ก่อนไล่อ่านโค้ดทีละไฟล์ มาทำความเข้าใจคำสั่ง Python ที่เจอบ่อยในโปรเจกต์นี้ก่อนครับ:

| คำศัพท์ / รูปแบบโค้ด | แปลเป็นภาษาคนง่ายๆ | ตัวอย่างในโปรเจกต์ |
|---|---|---|
| `class ชื่อคลาส:` | "พิมพ์เขียว" ที่รวมข้อมูล (ตัวแปร) และฟังก์ชันที่เกี่ยวข้องกันไว้ด้วยกัน | `class MeaBlock:` เก็บข้อมูลของ 1 รอบการวัด |
| `def __init__(self, ...):` | ฟังก์ชันที่ทำงานอัตโนมัติ **ตอนสร้างวัตถุใหม่** จากพิมพ์เขียว (`self` คือ "ตัวฉันเอง") | `self.voltage = 20.0` |
| `def _ชื่อฟังก์ชัน(self):` | ฟังก์ชันที่มีขีดล่าง `_` นำหน้า เป็นธรรมเนียมบอกว่า "ฟังก์ชันช่วยงานภายในคลาสนี้เท่านั้น" | `_read_all_lines()` |
| `@dataclass` | ตัวช่วยสร้างคลาสสำหรับเก็บข้อมูลเฉยๆ โดยไม่ต้องเขียน `__init__` ยาวๆ เอง | `@dataclass class MeasurementReport:` |
| `@property` | ทำให้เมธอด (ฟังก์ชันในคลาส) เรียกใช้เหมือนตัวแปรธรรมดาโดยไม่ต้องใส่วงเล็บ `()` | `report.unique_volt_count` |
| `@staticmethod` | ฟังก์ชันที่ฝากไว้ในคลาส แต่ไม่ได้ใช้ `self` (เรียกใช้ได้เลยไม่ต้องสร้างอ็อบเจกต์) | `ExcelPopulator.open_in_excel(path)` |
| `x: Optional[str] = None` | **Type Hint** (คำใบ้ชนิดข้อมูลให้คนอ่านโค้ดเข้าใจ ไม่ได้เปลี่ยนการทำงาน) แปลว่า `x` เป็นข้อความ `str` หรือเป็น `None` ก็ได้ | `template_path: Optional[str] = None` |
| `try: ... except: ... finally:` | `try` = ลองทำดู, `except` = ถ้าพังให้ทำตรงนี้แทน, `finally` = ไม่ว่าจะสำเร็จหรือพัง **ต้องทำตรงนี้เสมอ** (เช่น ปิดไฟล์/ลบไฟล์ชั่วคราว) | ใช้ตอนเปิด Excel เพื่อรับรองว่าจะปิดไฟล์และลบไฟล์ temp เสมอ |
| `threading.Thread(...)` | แตกงานไปทำ "เบื้องหลัง" เพื่อไม่ให้หน้าต่าง GUI ค้าง (หมุนติ้วๆ) ระหว่างรอ Excel ทำงาน | ใช้ตอนกดปุ่ม 1, 2, 3 ใน `app_gui.py` |
| `self.after(0, func)` | สั่งให้หน้าต่างหลัก (Main Thread) เป็นคนอัปเดตข้อความ/ปุ่มบนหน้าจอ (Tkinter ห้าม Thread เบื้องหลังแตะหน้าจอโดยตรง) | `self.log()` ใน `app_gui.py` |
| `os.path` / `shutil` / `tempfile` | ไลบรารีมาตรฐาน Python: `os.path` จัดการพาธไฟล์, `shutil` คัดลอก/ลบไฟล์, `tempfile` สร้างโฟลเดอร์ชั่วคราว | `shutil.copy2(src, dst)` |

---

## 3. สรุปบั๊กใส่เลขชีท `1,2` แล้วแปลงทุกชีท — เกิดจากอะไร และแก้ตรงไหน?

### 🔍 สาเหตุที่เกิดขึ้นจริง (Root Cause)

สมมติไฟล์ `template1.xls` มีทั้งหมด **9 ชีท** เรียงตามลำดับ:
`1: List-Readme`, `2: input`, `3: Cal Record`, `4: data1`, `5: Mean`, `6: Uncert`, `7: Cert-1`, `8: Cert-2`, `9: check`

ตอนที่คุณพิมพ์ `1,2` ลงในช่อง **Sheet ที่จะแปลง PDF** ใน GUI ข้อมูลไหลไปตามลำดับนี้:

1. **ใน `app_gui.py`**: อ่านข้อความจากกล่อง `self.entry_sheets.get()` ได้ข้อความ `"1,2"`
2. **ส่งเข้า `normalize_sheet_list("1,2")`**: ตัดด้วยเครื่องหมาย `,` ได้ลิสต์ของ **ข้อความ (string)** คือ `["1", "2"]` (สังเกตว่ามีเครื่องหมายคำพูด มันคือ `str` ไม่ใช่ตัวเลข `int`!)
3. **ส่งเข้าไปที่ `excel_exporter.py` เมธอด `_resolve_sheet_names(sheets, all_sheets)`**:

ดูโค้ด **ก่อนแก้** ใน `cert_pipeline/excel_exporter.py`:
```python
for s in sheets:
    if isinstance(s, int):                   # ❌ "1" เป็น str ไม่ใช่ int -> ไม่เข้าเงื่อนไขนี้!
        if 1 <= s <= len(all_sheets):
            selected.append(all_sheets[s - 1])
    elif isinstance(s, str):                 # ✅ เข้าตรงนี้แทน
        s_clean = s.strip()
        if s_clean in all_sheets:            # ❌ ไม่มีชีทที่ชื่อ "1"
            selected.append(s_clean)
        elif s_clean.lower() in lower_lookup:# ❌ ไม่มีชีทที่ชื่อ "1" (ตัวเล็ก)
            selected.append(lower_lookup[s_clean.lower()])

return selected if selected else all_sheets  # 💥 selected ว่างเปล่า [] -> คืนค่า all_sheets (ทุกชีท 9 ชีท!)
```

**สรุปสั้นๆ:**
1. โค้ดเดิมรองรับเลขลำดับเฉพาะตอนส่งมาเป็น `int` (`[1, 2]`) แต่ช่องกรอกข้อความใน GUI ส่งมาเป็น `str` (`["1", "2"]`)
2. พอหาชื่อชีท `"1"` กับ `"2"` ไม่เจอ ตัวแปร `selected` จึงว่างเปล่า `[]`
3. บรรทัดสุดท้าย `return selected if selected else all_sheets` ดันตีความว่า "ถ้าหาไม่เจอ ให้เอา **ทุกชีท** ไปเลย!" มันเลยแปลงออกมาทั้ง 9 ชีทครับ!

---

### ✅ จุดที่แก้ไขทั้งหมด (3 จุด ไม่กระทบฟังก์ชันอื่น)

#### จุดที่ 1: [`cert_pipeline/excel_exporter.py` (บรรทัด 207–268)](file:///Users/jobjab/Documents/Python/Automate_HK/cert_pipeline/excel_exporter.py#L207-L268) — เมธอด `_resolve_sheet_names()`
แก้ให้รองรับทั้ง **ชื่อชีท** และ **เลขลำดับชีท (ทั้งที่เป็น `int` และที่เป็นข้อความตัวเลข `str` เช่น `"1,2"`)** ตามลำดับความสำคัญ:
1. ถ้าส่งเป็นข้อความคั่นด้วยจุลภาคโดยตรง เช่น `"1,2"` หรือ `"Cert-1, Cert-2"` -> ตัดเป็นลิสต์ให้อัตโนมัติ
2. สำหรับแต่ละรายการที่กรอกมา:
   - ตรวจก่อนว่ามีชีทที่ชื่อตรงเป๊ะ (หรือตัวพิมพ์เล็ก/ใหญ่ตรงกัน) หรือไม่ *(เผื่อไฟล์ไหนตั้งชื่อชีทว่า `"1"` จริงๆ จะได้ไม่สับสน)*
   - ถ้าไม่ตรงชื่อชีท และข้อความนั้นเป็นตัวเลขล้วน (`s_clean.isdigit()` เช่น `"1"`, `"2"`, `"7"`, `"8"`) -> แปลงเป็น `idx = int(s_clean)` แล้วดึงชีทลำดับที่ `idx` (`all_sheets[idx - 1]` เพราะลิสต์ Python นับเริ่มจาก 0 แต่คนเรานับเริ่มจาก 1)
   - ป้องกันชีทซ้ำ (เช่น กรอก `"Cert-1, 7"` ซึ่งทั้งคู่คือชีทเดียวกัน จะไม่แปลงซ้ำ 2 รอบ)
3. ถ้าผู้ใช้กรอกมาแล้ว **ไม่ตรงกับชีทไหนเลย** (เช่น กรอก `"99"` หรือพิมพ์ชื่อผิด) -> **ห้ามแอบแปลงทุกชีท!** แต่ให้ `raise ValueError(...)` แจ้งเตือนพร้อมแสดงรายชื่อชีทและเลขลำดับทั้งหมดที่มีในไฟล์ *(ส่วนกรณีเว้นว่าง `sheets=None` ยังคงแปลว่า "เอาทุกชีท" เหมือนเดิม)*

#### จุดที่ 2: [`cert_pipeline/pipeline_engine.py` (บรรทัด 266–282)](file:///Users/jobjab/Documents/Python/Automate_HK/cert_pipeline/pipeline_engine.py#L266-L282)
เพิ่มให้แสดงใน Live Log ด้วยว่าเลขที่คุณกรอกถูกแปลงเป็นชีทชื่ออะไร เช่น:
`📄 กำลังสั่ง Excel Export Sheet: ['7', '8'] ➔ ['Cert-1', 'Cert-2']...`
เพื่อให้คุณเช็กได้ทันทีว่าเลขที่กรอกตรงกับชีทที่ต้องการจริงไหม

#### จุดที่ 3: [`cert_pipeline/app_gui.py` (บรรทัด 201–204 และ 496–504)](file:///Users/jobjab/Documents/Python/Automate_HK/cert_pipeline/app_gui.py#L201-L204)
- ปรับข้อความตัวอย่างในช่องกรอกให้บอกว่าใส่ได้ทั้งชื่อและลำดับ (`เช่น Cert-1, Cert-2 หรือ 7, 8`)
- ปรับปุ่ม **📋 เลือก Sheet** ให้แปลงเลขที่กรอกไว้ (เช่น `7, 8`) เป็นชื่อชีทก่อน เพื่อให้ตอนเปิดหน้าต่าง Checkbox มันติ๊กถูกตรงชีทที่เลือกไว้ถูกต้อง

> 💡 **ข้อควรรู้เรื่องลำดับชีท:** ใน `template1.xls` ชีทลำดับที่ 1, 2 คือ `List-Readme` และ `input` นะครับ ส่วน `Cert-1` และ `Cert-2` จะอยู่ที่ลำดับที่ **7, 8** (สำหรับ `template1`), **8, 9** (สำหรับ `template2`) และ **9, 10** (สำหรับ `template3`) ดังนั้นถ้าอยากได้หน้าใบรับรอง แนะนำให้ใช้ชื่อ `Cert-1, Cert-2` เป็นหลัก หรือกดปุ่ม **📋 เลือก Sheet** เพื่อดูลำดับครับ

---

## 4. เจาะลึกทีละไฟล์ ทีละช่วงบรรทัด (ครบทุกไฟล์)

---

### 4.0 `run_app.py` (17 บรรทัด) — ปุ่มสวิตช์เปิดโปรแกรม

ไฟล์นี้สั้นที่สุด เป็นแค่ตัวกลางสำหรับสั่งรันโปรแกรมจากโฟลเดอร์หลักด้วยคำสั่ง `python run_app.py`

| ช่วงบรรทัด | โค้ดทำอะไร |
|---|---|
| **L1–L6** | คอมเมนต์อธิบายไฟล์ และ `import sys, os` เพื่อจัดการพาธโฟลเดอร์ |
| **L9–L11** | หาโฟลเดอร์ที่ `run_app.py` ตั้งอยู่ แล้วเพิ่มเข้าไปใน `sys.path` เพื่อให้ Python หาแพ็กเกจ `cert_pipeline` เจอ ไม่ว่าจะรันคำสั่งจากโฟลเดอร์ไหน |
| **L13** | ดึงฟังก์ชัน `launch` จากไฟล์ `cert_pipeline/app_gui.py` |
| **L15–L17** | `if __name__ == "__main__":` แปลว่า "ถ้าผู้ใช้สั่งรันไฟล์นี้โดยตรง" ให้พิมพ์ข้อความแล้วเรียก `launch()` เพื่อเปิดหน้าต่าง GUI |

---

### 4.1 `cert_pipeline/__init__.py` (34 บรรทัด) — ป้ายหน้าร้านรวมชื่อคลาส

ใน Python โฟลเดอร์ที่มีไฟล์ `__init__.py` จะถูกนับว่าเป็น **Package** (กลุ่มโค้ดที่ `import` เข้ามาใช้ได้)

| ช่วงบรรทัด | โค้ดทำอะไร |
|---|---|
| **L6–L17** | ดึงคลาสและฟังก์ชันสำคัญจากไฟล์ย่อยทุกไฟล์มารวมไว้ที่หน้าประตู เช่น `MeaDataReader`, `ExcelPopulator`, `ExcelToPdfExporter`, `PDFComposer`, `DigitalSignatureManager`, `CertificatePipelineEngine`, `UserSettingsManager` |
| **L19–L34** | ประกาศตัวแปร `__all__` บอกว่าคลาส/ฟังก์ชันไหนบ้างที่เปิดให้คนภายนอกเรียกใช้ได้ ช่วยให้เขียนโค้ดสั้นลงเป็น `from cert_pipeline import CertificatePipelineEngine` ได้ทันที |

---

### 4.2 `cert_pipeline/config_manager.py` (98 บรรทัด) — สมุดจดค่า Default ของผู้ใช้

**หน้าที่:** เก็บและอ่านการตั้งค่าส่วนตัวของผู้ใช้ลงในไฟล์ JSON (`cert_pipeline/user_settings.json`) โดยเฉพาะรายชื่อ Sheet Default สำหรับแปลง PDF (ค่าเริ่มต้นคือ `["Cert-1", "Cert-2"]`)

| ช่วงบรรทัด | ชื่อฟังก์ชัน / คลาส | โค้ดทำอะไรอย่างละเอียด |
|---|---|---|
| **L1–L12** | Imports & Constants | `import json, os` และกำหนดค่าคงที่ `FACTORY_DEFAULT_PDF_SHEETS = ["Cert-1", "Cert-2"]` เป็นค่ามาตรฐานจากโรงงาน |
| **L15–L17** | `_default_settings_path()` | หาพาธของไฟล์ `user_settings.json` ให้อยู่ในโฟลเดอร์ `cert_pipeline/` เดียวกับไฟล์นี้ |
| **L20–L34** | `normalize_sheet_list(sheets)` | ทำความสะอาดรายชื่อชีท: ไม่ว่าจะรับมาเป็นข้อความ `"Cert-1, Cert-2"` หรือลิสต์ `["Cert-1", "Cert-2"]` จะตัดช่องว่างหน้า-หลังออก ลบค่าว่าง และลบชื่อที่ซ้ำกันออก คืนค่าเป็น `List[str]` ที่สะอาดเสมอ |
| **L37–L43** | `UserSettingsManager.__init__` | เก็บพาธไฟล์ JSON (`self.settings_path`) ที่จะใช้อ่าน/เขียน |
| **L45–L65** | `load()` | อ่านไฟล์ `user_settings.json` ด้วย `json.load(f)` ถ้ายังไม่มีไฟล์ หรือไฟล์เสียหาย จะคืนค่ามาตรฐาน `{"default_pdf_sheets": ["Cert-1", "Cert-2"]}` แทนไม่ให้โปรแกรมพัง |
| **L67–L71** | `save(data)` | เขียน dictionary `data` ลงไฟล์ JSON ด้วย `json.dump(..., ensure_ascii=False, indent=2)` (`ensure_ascii=False` เพื่อให้ภาษาไทยอ่านรู้เรื่อง ไม่กลายเป็น `\u0e...`) |
| **L73–L81** | `get_default_pdf_sheets()` / `_str()` | ดึงรายชื่อชีท Default ออกมาเป็นลิสต์ `["Cert-1", "Cert-2"]` หรือเป็นข้อความ `"Cert-1, Cert-2"` สำหรับเอาไปแสดงในช่องกรอกของ GUI |
| **L83–L91** | `set_default_pdf_sheets(sheets)` | รับค่าใหม่จากผู้ใช้ ทำความสะอาดด้วย `normalize_sheet_list` ถ้าว่างจะแจ้ง error (`ValueError`) ถ้าไม่ว่างจะเซฟลง JSON ทันที |
| **L93–L98** | `reset_default_pdf_sheets()` | รีเซ็ตค่าใน JSON กลับไปเป็น `["Cert-1", "Cert-2"]` |

---

### 4.3 `cert_pipeline/mea_reader.py` (356 บรรทัด) — แผนกอ่านไฟล์ `.mea` และคัดเลือกค่า SD ต่ำสุด

**หน้าที่:** อ่านไฟล์ผลการวัด `.mea` จากเครื่อง MI 6000C แบ่งเป็นบล็อกละ 108 บรรทัด ตรวจสอบว่ามีค่า Volt ไหนวัดซ้ำหลายรอบหรือไม่ แล้วเลือกเฉพาะรอบที่ **Standard Deviation น้อยที่สุด** พร้อมแปลงข้อมูลทั้ง 108 บรรทัดเป็นตาราง 2 มิติสำหรับแปะลง Excel

#### ส่วนที่ 1: คลาส `MeaBlock` (บรรทัด 14–122) — เก็บข้อมูลของ "1 รอบการวัด" (108 บรรทัด)

| ช่วงบรรทัด | เมธอด | โค้ดทำอะไรอย่างละเอียด |
|---|---|---|
| **L17–L37** | `__init__(block_index, raw_lines)` | เก็บเลขลำดับบล็อก (1, 2, 3...) และข้อความดิบทั้ง 108 บรรทัด แล้วดึงค่าจากบรรทัดมาตรฐานของไฟล์ `.mea`: <br>• บรรทัด 12 = ชื่อเครื่องมือ (`Fluke 5700A`) <br>• บรรทัด 14 = วันที่/เวลา <br>• บรรทัด 15 = อุณหภูมิ, บรรทัด 17 = ความชื้น <br>• **บรรทัด 23 = ค่า Voltage (`20`, `50`, `100`)** <br>• บรรทัด 96 = Ratio Mean, **บรรทัด 97 = Ratio SD** <br>• บรรทัด 98 = Rx Mean, **บรรทัด 100 = Rx SD** <br>• และสั่งคำนวณ `calculated_sd` จากจุดวัดจริง 10 จุดด้วย |
| **L39–L44** | `_get_line(line_num)` | ดึงข้อความบรรทัดที่ระบุแบบนับเริ่มจาก 1 (`line_num - 1` เพื่อแปลงเป็น index ของ Python) และตัดช่องว่างหัว-ท้ายออก |
| **L47–L51** | `_parse_float(val_str)` | แปลงข้อความตัวเลข (รวมถึงเลขยกกำลังแบบ `6.89E-02`) เป็นทศนิยม `float` ถ้าแปลงไม่ได้ให้คืนค่า `0.0` แทนที่จะ crash |
| **L53–L65** | `_calculate_stdev_from_data()` | วนอ่านบรรทัด 84–93 (`raw_lines[83:93]`) แยกคอลัมน์ด้วย `;` เอาคอลัมน์ที่ 2 (ค่า Rx) มาใส่ลิสต์ แล้วคำนวณส่วนเบี่ยงเบนมาตรฐานด้วย `statistics.stdev(readings)` |
| **L67–L82** | `get_sd_value(sd_criterion)` | คืนค่า SD ตามเกณฑ์ที่เลือก (ค่าเริ่มต้นคือ `ratio_sd` บรรทัด 97) และถ้าค่านั้นเป็น `0` (เช่น ไฟล์ไม่มีข้อมูลบรรทัดนั้น) จะสลับไปใช้ `calculated_sd` หรือ `rx_sd` ให้อัตโนมัติ |
| **L84–L110** | `to_excel_matrix()` | **หัวใจสำคัญของการแปะลงชีท `data1..3`:** แปลงข้อความดิบ 108 บรรทัดให้เป็นตาราง 2 มิติ (list ซ้อน list) ที่วางตรงเซลล์ที่สูตรในชีท `Mean` อ้างอิงเป๊ะๆ: <br>• บรรทัดที่มี `;` (เช่น บรรทัด 83–94) ➔ แยกเป็นคอลัมน์ A, B, C... <br>• บรรทัดที่ขึ้นต้นด้วยช่องว่าง (เช่น `' 20 '`, `' 10000.01947 '`) ➔ ใส่ `""` ในคอลัมน์ A และใส่ตัวเลขในคอลัมน์ B (ตรงกับสูตร `=data1!B33` และ `=data1!B23`!) <br>• บรรทัดทั่วไป ➔ ใส่คอลัมน์ A <br>• สุดท้ายเติม `""` ให้ทุกแถวมีความกว้างเท่ากันเป็นสี่เหลี่ยมมุมฉาก (Rectangular Matrix) เพราะ `xlwings` ต้องการตารางที่ทุกแถวมีจำนวนคอลัมน์เท่ากัน |
| **L113–L122** | `_clean_cell_value(val)` | แปลงข้อความที่เป็นตัวเลขให้เป็น `int` หรือ `float` จริงๆ เพื่อให้สูตร `AVERAGE`, `STDEV` ใน Excel คำนวณได้ (ถ้าทิ้งไว้เป็นข้อความ Excel จะคำนวณไม่ได้) |

#### ส่วนที่ 2: คลาส `MeasurementReport` (บรรทัด 126–154) — กล่องรวมผลลัพธ์ทั้งหมดของไฟล์ `.mea`

| ช่วงบรรทัด | ส่วนประกอบ | โค้ดทำอะไร |
|---|---|---|
| **L126–L140** | Fields | เก็บพาธไฟล์, metadata, `blocks` (ทุกบล็อกในไฟล์), `selected_blocks` (เฉพาะบล็อกที่ชนะการคัดเลือกแยกตาม Volt), `selection_summary` (รายงานสรุปว่าบล็อกไหนถูกเลือก/ถูกข้ามเพราะอะไร) |
| **L142–L154** | `@property` 3 ตัว | • `unique_volt_count`: นับจำนวนค่า Volt ที่ไม่ซ้ำกัน (ใช้ตัดสินใจเลือก `template1`, `template2`, หรือ `template3`) <br>• `selected_voltages`: เรียงค่า Volt จากน้อยไปมาก เช่น `[20.0, 50.0, 100.0]` <br>• `ordered_selected_blocks`: คืนลิสต์ของบล็อกที่เลือกแล้วเรียงตาม Volt น้อย ➔ มาก |

#### ส่วนที่ 3: ฟังก์ชัน `select_best_blocks_by_volt` (บรรทัด 157–211) — ตรรกะตรวจ Volt ซ้ำและเลือก SD ต่ำสุด

| ช่วงบรรทัด | โค้ดทำอะไรอย่างละเอียด |
|---|---|
| **L176–L178** | จัดกลุ่มบล็อกทั้งหมดด้วย dictionary `groups` โดยมี `voltage` เป็น key เช่น `{20.0: [Block1, Block2], 50.0: [Block3, Block4]}` |
| **L183–L189** | วนทีละค่า Volt (เรียงจากน้อยไปมากด้วย `sorted(groups.keys())`) เช็กว่ากลุ่มนี้มีมากกว่า 1 รอบไหม (`is_duplicate = len(group) > 1`) แล้วใช้ `min(group, key=lambda b: b.get_sd_value(sd_criterion))` หาบล็อกที่ **SD ต่ำสุด** ในกลุ่มนั้น |
| **L191–L209** | บันทึกรายละเอียดของทุกบล็อกลงใน `summary` (บอกว่าบล็อกไหน `⭐ เลือก` และบล็อกไหน `ข้าม` พร้อมเหตุผลเปรียบเทียบค่า SD) เพื่อเอาไปพิมพ์แสดงใน Live Log |

#### ส่วนที่ 4: คลาส `MeaDataReader` (บรรทัด 214–356) — ตัวอ่านไฟล์ `.mea` จากดิสก์

| ช่วงบรรทัด | เมธอด | โค้ดทำอะไร |
|---|---|---|
| **L223–L243** | `__init__` | ตั้งค่าขนาดบล็อก (`block_size=108`), เกณฑ์ SD (`sd_criterion="ratio_sd"`), และรายการ encoding (`utf-8`, `cp874`, `tis-620`, `latin-1`) |
| **L245–L289** | `read_file(file_path)` | ฟังก์ชันหลัก: (1) เช็กว่าไฟล์มีจริง (2) อ่านทุกบรรทัด (3) สกัดหัวเอกสาร (4) แบ่งบล็อกทีละ 108 บรรทัด (5) เรียก `select_best_blocks_by_volt()` คัดเลือก SD ต่ำสุด แล้วคืน `MeasurementReport` |
| **L291–L301** | `_read_all_lines()` | ลองเปิดไฟล์ด้วย encoding ทีละตัว (ป้องกัน error เวลาเจอภาษาไทยหรืออักขระพิเศษจากเครื่องวัด) |
| **L303–L324** | `_extract_header_metadata()` | สแกน 35 บรรทัดแรกหาชื่อเครื่องมือ วันที่ อุณหภูมิ (15–35°C) และความชื้น (30–80%RH) |
| **L326–L356** | `_extract_blocks()` | ใช้ `while idx < total_lines:` ตัดบรรทัดทีละ 108 บรรทัด (`lines[idx : idx + 108]`) สร้าง `MeaBlock` เก็บเข้า `report.blocks` จนจบไฟล์ |

---

### 4.4 `cert_pipeline/excel_populator.py` (519 บรรทัด) — แผนกเลือก Template 1/2/3, วางลงชีท `data` และ Save As

**หน้าที่:** เลือก `template1.xls`, `template2.xls` หรือ `template3.xls` จากโฟลเดอร์ `template/` ตามจำนวนค่า Volt, ป้องกันไม่ให้เซฟทับไฟล์ template เด็ดขาด, คัดลอกข้อมูลลงชีท `data1`, `data2`, `data3` แล้วบันทึกเป็นไฟล์ใหม่ (Save As)

#### ฟังก์ชันช่วยงานด้านบนของไฟล์ (บรรทัด 22–155)

| ช่วงบรรทัด | ฟังก์ชัน | โค้ดทำอะไรอย่างละเอียด |
|---|---|---|
| **L22–L37** | `resolve_template_dir()` | หาโฟลเดอร์ `template/` ที่อยู่ชั้น root ของโปรเจกต์อัตโนมัติ |
| **L40–L66** | `resolve_template_path(volt_count)` | รับจำนวนค่า Volt (1, 2, หรือ 3) แล้วค้นหา `template1.xls`, `template2.xls`, `template3.xls` (หรือ `.xlsx`) ในโฟลเดอร์ `template/` ถ้าหาไม่เจอจะแจ้ง error พร้อมบอกว่าเจอ Volt กี่ค่าและมีเทมเพลตอะไรบ้าง |
| **L69–L79** | `_norm_path()` / `is_path_inside_dir()` | ปรับพาธไฟล์ให้เป็นรูปแบบมาตรฐานและเช็กว่าไฟล์ปลายทางอยู่ข้างในโฟลเดอร์ `template/` หรือไม่ |
| **L82–L102** | `assert_safe_output_path()` | **เกราะป้องกันเซฟทับ Template:** ถ้าระบุไฟล์ปลายทางตรงกับไฟล์ template ต้นฉบับ **หรือ** อยู่ในโฟลเดอร์ `template/` จะโยน `ValueError` หยุดทำงานทันที |
| **L105–L155** | `resolve_target_data_sheets()` | จับคู่บล็อกข้อมูลที่เรียงตาม Volt น้อย ➔ มาก เข้ากับชีทเป้าหมาย: <br>1. ถ้าผู้ใช้กำหนด `sheet_mapping` เอง ใช้ตามนั้น <br>2. มาตรฐานใหม่: บล็อกที่ 1 ➔ `data1`, บล็อกที่ 2 ➔ `data2`, บล็อกที่ 3 ➔ `data3` <br>3. Fallback สำหรับเทมเพลตเก่า: หา `data20V`, `data50V`, `data100V` หรือ `data` |

#### คลาส `ExcelPopulator` (บรรทัด 158–519)

| ช่วงบรรทัด | เมธอด | โค้ดทำอะไรอย่างละเอียด |
|---|---|---|
| **L164–L181** | `__init__` / `select_template_for_report()` | เก็บพาธโฟลเดอร์ `template/` และเลือกเทมเพลตจาก `report.unique_volt_count` |
| **L183–L208** | `suggest_output_path()` | คิดชื่อไฟล์ Save As แนะนำให้ (เช่น `data1_template1.xls`) โดยวางไว้โฟลเดอร์เดียวกับไฟล์ `.mea` และรับประกันว่าไม่ชี้เข้าไปในโฟลเดอร์ `template/` |
| **L210–L301** | `populate()` | **ฟังก์ชันหลัก:** <br>1. ถ้าไม่ได้ระบุ `template_path` ➔ เลือก `template1/2/3` อัตโนมัติ <br>2. ตรวจ `assert_safe_output_path()` กันเซฟทับ template <br>3. เลือกเครื่องมือเขียน Excel ตามลำดับ: `xlwings` (ใช้ได้ทั้ง Mac & Windows, รองรับ `.xls` และ `.xlsx`) ➔ `win32com` (Windows) ➔ `openpyxl` (เฉพาะ `.xlsx`) |
| **L304–L317** | `_can_use_xlwings()` / `_can_use_win32com()` | ลอง `import` เพื่อเช็กว่าเครื่องนี้ติดตั้งไลบรารีไหนไว้บ้าง |
| **L319–L408** | `_populate_with_xlwings()` | ทำงานแบบ Save As อย่างปลอดภัย: <br>• ถ้านามสกุลเหมือน template (`.xls` ➔ `.xls`) ใช้ `shutil.copy2` สำเนา template ไปยังไฟล์ปลายทางก่อน แล้วค่อยเปิดไฟล์สำเนา (ไฟล์ template ต้นฉบับจึงไม่ถูกแตะต้องเลย!) <br>• ถ้านามสกุลต่างกัน (`.xls` ➔ `.xlsx`) สำเนาไปไฟล์ temp ก่อนแล้วสั่ง `wb.save(output_path)` แปลงนามสกุล <br>• บน macOS สั่งเปิดผ่าน `osascript` `open POSIX file` เพื่อไม่ให้ติด Sandbox <br>• ในแต่ละชีท `data1..3`: สั่ง `ws.clear_contents()` ล้างข้อมูลเก่าทิ้งก่อน (ไม่ลบชีท สูตรในชีท `Mean`/`Cert-1` จึงไม่พัง) แล้ววางตารางใหม่ด้วย `ws.range("A1").value = matrix` <br>• สุดท้าย `wb.save()` และ `wb.close()` (และลบไฟล์ temp ใน `finally`) |
| **L411–L420** | `_find_open_xlwings_book()` | หาอ็อบเจกต์ workbook ที่เปิดอยู่ใน Excel บน macOS โดยเทียบจากพาธเต็มก่อนแล้วค่อยเทียบชื่อไฟล์ |
| **L422–L463** | `_populate_with_win32com()` | วิธีสำรองสำหรับ Windows: เปิด template แบบ `ReadOnly=True` ล้างและวางค่าลง `data1..3` แล้วเรียก `wb.SaveAs(output_path, FileFormat=56 หรือ 51)` |
| **L465–L497** | `_populate_with_openpyxl()` | วิธีสำรองสำหรับไฟล์ `.xlsx` ล้วน (กรณีไม่มี MS Excel): โหลด template, ล้างเซลล์เก่าใน `data1..3`, วนลูปเขียนค่าทีละเซลล์ แล้ว `wb.save(output_path)` |
| **L500–L519** | `open_in_excel(file_path)` | สั่งเปิดไฟล์ Excel ขึ้นมาบนหน้าจอให้ผู้ใช้ตรวจทาน (Mac ใช้ `open`, Windows ใช้ `os.startfile`, Linux ใช้ `xdg-open`) |

---

### 4.5 `cert_pipeline/excel_exporter.py` (541 บรรทัด) — แผนกแปลง Excel เป็น PDF

**หน้าที่:** อ่านรายชื่อชีทใน Excel (ได้ทั้ง `.xls` และ `.xlsx`), แปลงรายชื่อ/เลขลำดับชีทที่ผู้ใช้กรอกเป็นชื่อชีทจริง, แล้วสั่ง Microsoft Excel ส่งออกเฉพาะชีทที่เลือกเป็นไฟล์ PDF

| ช่วงบรรทัด | เมธอด | โค้ดทำอะไรอย่างละเอียด |
|---|---|---|
| **L30–L100** | `export_sheets()` | **ฟังก์ชันหลัก:** ตรวจว่าไฟล์มีจริง ➔ อ่านชื่อชีททั้งหมด (`get_sheet_names`) ➔ แปลงอินพุต `sheets` เป็นชื่อชีทจริง (`_resolve_sheet_names`) ➔ เลือกวิธี Export ตามระบบปฏิบัติการ (`_export_windows` หรือ `_export_mac`) ➔ ถ้าไม่ได้ลอง LibreOffice ➔ ถ้ายังไม่ได้และเป็น `.xlsx` ลอง ReportLab ➔ ถ้าไม่ได้เลยให้ `raise RuntimeError` แจ้งสาเหตุ (ไม่สร้างหน้าเปล่าหลอก!) |
| **L102–L119** | `get_sheet_names(excel_path)` | อ่านชื่อชีททั้งหมด: ถ้าเป็น `.xls` เรียก `_read_xls_sheet_names()` ก่อน ถ้าเป็น `.xlsx` ใช้ `openpyxl` |
| **L122–L205** | `_read_xls_sheet_names(excel_path)` | **ตัวอ่านไบนารี `.xls` ด้วย Python ล้วน (ไม่ต้องมี `xlrd` หรือเปิด Excel):** อ่านโครงสร้างไฟล์ OLE2 Compound Document (หัวไฟล์ `\xd0\xcf\x11\xe0...`, ตาราง FAT/DIFAT, โฟลเดอร์ Directory) เพื่อดึงสตรีม `Workbook` แล้วสแกนหาเรคคอร์ด `0x0085` (`BOUNDSHEET`) ซึ่งเก็บชื่อชีททุกชีทของไฟล์ `.xls` ไว้ (ทำให้ปุ่มเลือกชีทและการเช็กชื่อชีททำงานเร็วมากในเสี้ยววินาที!) |
| **L207–L268** | `_resolve_sheet_names(sheets, all_sheets)` | **จุดที่เพิ่งแก้บั๊ก `1,2`!** รองรับทั้ง `None` (ทุกชีท), ข้อความคั่นจุลภาค `"1,2"` / `"Cert-1, Cert-2"`, ลิสต์ข้อความ, ลิสต์ตัวเลข, และแบบผสม โดยเช็กชื่อชีทตรงก่อน ถ้าไม่ตรงและเป็นตัวเลข (`isdigit()`) จะแปลงเป็นลำดับชีท (1-based) ป้องกันซ้ำ และแจ้ง `ValueError` ถ้าไม่พบชีทใดๆ เลย |
| **L273–L369** | `_export_windows()` / `_export_windows_xlwings()` | ส่งออก PDF บน Windows: เปิดไฟล์แบบ `ReadOnly=True` (ไม่ชนกับไฟล์ที่ผู้ใช้เปิดตรวจอยู่) แล้วสั่ง `ExportAsFixedFormat(0, pdf_path)` (เลข `0` = รูปแบบ PDF ใน Excel VBA) หรือใช้ `xlwings` `to_pdf()` |
| **L375–L388** | `_get_mac_excel_staging_root()` | หาโฟลเดอร์ชั่วคราวที่ Microsoft Excel บน macOS ได้รับอนุญาตอยู่แล้วภายใต้ App Sandbox (`~/Library/Group Containers/UBF8T346G9.Office`) เพื่อให้สั่ง Export PDF ได้โดยไม่ติดหน้าต่างถามสิทธิ์ Grant Access |
| **L390–L467** | `_export_mac()` | ส่งออก PDF บน macOS: <br>1. สร้างโฟลเดอร์ชั่วคราวใน Group Container แล้วสำเนาไฟล์ Excel เข้าไปพร้อมตั้งชื่อสุ่ม (`exp_xxxxxxxxxx.xls`) เพื่อไม่ชนไฟล์ที่เปิดค้างใน Excel <br>2. เปิดไฟล์สำเนาด้วย `osascript` <br>3. สั่ง `wb.sheets[s_name].to_pdf(tmp_pdf)` ทีละชีทที่เลือก <br>4. คัดลอก PDF กลับมายัง `output_dir` พร้อมตั้งชื่อ `ชื่อไฟล์_ชื่อชีท.pdf` <br>5. ปิดเฉพาะไฟล์สำเนา (`wb.close()`) และลบโฟลเดอร์ชั่วคราวใน `finally` |
| **L472–L491** | `_export_libreoffice_fallback()` | วิธีสำรองกรณีเครื่องไม่มี MS Excel แต่ติดตั้ง LibreOffice (เรียกคำสั่ง `soffice --headless --convert-to pdf`) |
| **L493–L541** | `_export_fallback_reportlab_xlsx()` | วิธีสำรองเฉพาะไฟล์ `.xlsx` ที่มีข้อมูลจริงเท่านั้น (ถ้าอ่านไม่ได้จะคืนลิสต์ว่าง ไม่สร้างหน้าเปล่าหลอกเหมือนโค้ดเวอร์ชันก่อน) |

---

### 4.6 `cert_pipeline/pdf_composer.py` (265 บรรทัด) — แผนกรวม PDF และใส่พื้นหลังหน้าปก/เนื้อหา

**หน้าที่:** นำไฟล์ PDF แต่ละชีทมารวมเป็นเล่มเดียว และนำไฟล์พื้นหลัง (หน้าปก `cover_Main.pdf` หรือ `cover_CIPM.pdf` สำหรับหน้า 1 และ `BG_body.pdf` สำหรับหน้า 2 เป็นต้นไป) มาซ้อนไว้ด้านหลังเนื้อหา

| ช่วงบรรทัด | เมธอด | โค้ดทำอะไรอย่างละเอียด |
|---|---|---|
| **L22–L117** | `add_certificate_backgrounds()` | **ฟังก์ชันหลักใส่ BG แยกหน้าปก/เนื้อหา:** <br>• โหลดไฟล์ PDF ต้นทางด้วย `PdfWriter(clone_from=input_path)` <br>• โหลดหน้าปก (`cover_bg_path`) และเนื้อหา (`body_bg_path`) <br>• วนลูปทุกหน้า `for idx in range(total_pages):` <br>&nbsp;&nbsp;– ถ้า `idx == 0` (หน้าแรก) ➔ ใช้พื้นหลังหน้าปก (`cover_page`) <br>&nbsp;&nbsp;– ถ้า `idx >= 1` (หน้า 2 เป็นต้นไป) ➔ ใช้พื้นหลังเนื้อหา (`body_page`) <br>• คำนวณอัตราส่วนขยาย (`sx`, `sy`) ตาม `fit_mode` (`contain`/`cover`/`fill`) คูณกับ `fit_percent / 100.0` <br>• จัดตำแหน่งกึ่งกลาง (`_calculate_alignment`) สร้างเมทริกซ์แปลงพิกัด `Transformation().translate(...).scale(...).translate(...)` <br>• สั่ง `target_page.merge_transformed_page(bg_p, ctm=trans, over=False)` (`over=False` แปลว่าวาง **ใต้** เนื้อหาเดิม) แล้วเซฟไฟล์ |
| **L119–L189** | `add_background()` | เหมือนด้านบนแต่ใช้พื้นหลังลายเดียวกันกับทุกหน้า (หรือเฉพาะหน้าที่ระบุ) |
| **L191–L222** | `combine(pdf_paths, output_path)` | รวมหลายไฟล์ PDF เข้าเป็นเล่มเดียว โดยวนเปิดแต่ละไฟล์ด้วย `PdfReader` แล้ว `writer.add_page(page)` ต่อท้ายไปเรื่อยๆ พร้อมใส่ Bookmark ชื่อไฟล์ในสารบัญ PDF (`add_outline_item`) |
| **L224–L241** | `_calculate_alignment()` | คำนวณระยะขยับ `(tx, ty)` เพื่อให้พื้นหลังชิดซ้าย/ขวา/กึ่งกลาง/บน/ล่างตามค่า `align` |
| **L243–L265** | `_parse_target_pages()` | แปลงข้อความเลขหน้า เช่น `"1,3-5"` ให้เป็นลิสต์ index ของหน้าใน Python (เริ่มจาก 0) |

---

### 4.7 `cert_pipeline/pdf_signer.py` (478 บรรทัด) — แผนกวางกรอบลายเซ็น 2 ช่องบนหน้าปก + ล็อก Read-Only

**หน้าที่:** วางช่อง Digital Signature มาตรฐาน PDF 1.7 (`/FT /Sig`) จำนวน **2 ช่องบนหน้าแรก (หน้าปก)** ให้ตรงช่อง **Approved by** และ **Performed by** พอดี, ตั้งค่าให้ช่อง `Approved_by` ล็อกไฟล์เป็น **อ่านได้อย่างเดียว (Read-Only)** ทันทีเมื่อลงนาม, และรองรับการเซ็นจริงด้วยไฟล์ `.pfx`/`.p12`

| ช่วงบรรทัด | ส่วนประกอบ / เมธอด | โค้ดทำอะไรอย่างละเอียด |
|---|---|---|
| **L30–L44** | Imports & ค่าพิกัดคงที่ | ลอง `import pyhanko` (สำหรับเซ็นด้วย `.pfx`) และกำหนดพิกัดอ้างอิงบนกระดาษ A4 (`595.28 x 841.89 pt`): <br>• `DEFAULT_APPROVED_BY_RECT = (246, 132, 136, 46)` (ซ้าย: ใต้ `Approved by:` เหนือชื่อผู้อนุมัติ) <br>• `DEFAULT_PERFORMED_BY_RECT = (404, 132, 136, 46)` (ขวา: ใต้ `Performed by:` เหนือชื่อผู้ปฏิบัติงาน) |
| **L56–L165** | `add_certificate_signature_areas()` | **ฟังก์ชันหลักวาง 2 กรอบบนหน้าแรก:** <br>• เปิดไฟล์ PDF และตั้งหัวไฟล์เป็น `%PDF-1.7` (เพื่อให้ Adobe Acrobat รองรับการล็อกฟิลด์สมบูรณ์) <br>• เลือกหน้าเป้าหมาย (`page_number=0` = หน้าแรกเสมอ) และคำนวณสัดส่วน `sx, sy` เผื่อขนาดหน้ากระดาษคลาดเคลื่อนเล็กน้อย <br>• เรียก `_attach_acroform_sig()` วางช่อง **`Performed_by`** (`lock_document=False` — เซ็นแล้วไม่ล็อก เพื่อให้ผู้อนุมัติเซ็นต่อได้) <br>• เรียก `_attach_acroform_sig()` วางช่อง **`Approved_by`** (`lock_document=True` — เซ็นแล้วล็อกไฟล์อ่านได้อย่างเดียวทันที!) |
| **L167–L230** | `add_signature_area()` | ฟังก์ชันวางช่องลายเซ็นแบบช่องเดียว (เก็บไว้เพื่อความเข้ากันได้กับโค้ดเก่า) |
| **L232–L297** | `sign_with_certificate()` | ลงนามดิจิทัลจริงด้วยไฟล์ `.pfx`/`.p12` ผ่านไลบรารี `pyHanko`: โหลดใบรับรองด้วย `SimpleSigner.load_pkcs12`, ตั้งสิทธิ์ `MDPPerm.NO_CHANGES` เมื่อ `lock_document=True` (ล็อกเอกสารห้ามแก้ไข), แล้วเซ็นแบบ incremental update ลงไฟล์ผลลัพธ์ |
| **L299–L315** | `_calc_position()` | คำนวณพิกัดมุมซ้ายล่าง `(x, y)` จากชื่อตำแหน่ง (`bottom-right`, `center` ฯลฯ) สำหรับโหมดกรอบเดี่ยว |
| **L318–L401** | `_build_widget_appearance_xobject()` | **สร้างหน้าตากรอบลายเซ็นแบบ Form XObject (`/AP /N`):** เขียนคำสั่งวาด PDF (พื้นหลังสีฟ้าอ่อน, กรอบเส้นประ, ข้อความ `Approved by / Read-Only Lock after signing` และ `Performed by / Digital Signature`) ใส่ไว้ในตัว Widget โดยตรง <br>**ข้อดี:** ก่อนเซ็นจะเห็นกรอบชัดเจน แต่พอคลิกเซ็นใน Adobe Acrobat โปรแกรมจะแทนที่ `/AP /N` ด้วยลายเซ็นจริง ไม่มีกรอบเก่าซ้อนด้านหลัง! |
| **L403–L478** | `_attach_acroform_sig()` | สร้างอ็อบเจกต์ Widget ลายเซ็นตามสเปก PDF (`/Type /Annot`, `/Subtype /Widget`, `/FT /Sig`, `/T`, `/TU`, `/Rect`, `/F 4`, `/AP`): <br>• ถ้า `lock_document=True` จะแนบดิกชันนารี **`/Lock << /Type /SigFieldLock /Action /All /P 1 >>`** ซึ่งเป็นมาตรฐานที่ Adobe Acrobat ใช้ตั้งค่า *Mark as read-only: All fields* + *Lock document after signing* <br>• ผูกฟิลด์เข้ากับ `/Annots` ของหน้าแรก และลงทะเบียนเข้า `/AcroForm /Fields` ของเอกสาร |

---

### 4.8 `cert_pipeline/pipeline_engine.py` (389 บรรทัด) — ผู้จัดการใหญ่เชื่อมทุกแผนกเข้าด้วยกัน

**หน้าที่:** เป็นศูนย์กลาง (Orchestrator) ที่เรียกใช้ทุกคลาสตามลำดับ สามารถเรียกใช้งานได้ทั้งจาก GUI และจากการเขียนสคริปต์ Python โดยตรง

| ช่วงบรรทัด | ฟังก์ชัน / เมธอด | โค้ดทำอะไรอย่างละเอียด |
|---|---|---|
| **L24–L55** | `resolve_background_paths(cert_type)` | ค้นหาไฟล์พื้นหลังในโฟลเดอร์ `materials/`: ถ้าเลือก `"cipm"` ใช้ `cover_CIPM.pdf`, ถ้าเลือก `"iso17025"` ใช้ `cover_Main.pdf`, และใช้ `BG_body.pdf` เป็นพื้นหลังเนื้อหาเสมอ |
| **L63–L79** | `CertificatePipelineEngine.__init__` | สร้างลูกน้อง (Object) ของทุกแผนกเก็บไว้ในตัว: `self.settings`, `self.reader`, `self.populator`, `self.exporter`, `self.composer`, `self.signer` และตัวแปรจำสถานะไฟล์ล่าสุด (`self.working_excel_path`, `self.final_pdf_path`) |
| **L84–L94** | `get/set/reset_default_pdf_sheets()` | ตัวกลางเรียกใช้ `self.settings` เพื่ออ่าน/บันทึก/รีเซ็ตค่า Default Sheet |
| **L99–L114** | `inspect_mea(mea_path)` | อ่าน `.mea` ล่วงหน้าเพื่อเช็กจำนวน Volt และหาว่าตรงกับ `template1/2/3` ตัวไหน |
| **L119–L211** | `run_phase1_populate_and_review()` | **ขั้นตอนที่ 1 (`.mea` ➔ Excel Save As):** <br>1. อ่าน `.mea` ด้วย `self.reader.read_file()` <br>2. พิมพ์ Log สรุปทุกบล็อก บอกชัดๆ ว่า Volt ไหนวัดซ้ำ และบล็อกไหนชนะเพราะ SD ต่ำสุด <br>3. เลือก `template1/2/3.xls` อัตโนมัติ (ถ้าไม่ได้ระบุ template เอง) <br>4. กำหนดชื่อไฟล์ Save As ที่ปลอดภัย <br>5. สั่ง `self.populator.populate()` คัดลอกลง `data1..3` และเซฟเป็นไฟล์ใหม่ <br>6. ถ้า `auto_open=True` สั่งเปิดไฟล์ Excel ขึ้นมาบนจอให้ตรวจทาน |
| **L216–L347** | `run_phase2_export_and_sign()` | **ขั้นตอนที่ 2 (Excel ➔ PDF ➔ BG ➔ ช่องลายเซ็น):** <br>1. เลือกรายชื่อชีท: ถ้าไม่ได้ส่งมา ใช้ค่า Default (`Cert-1, Cert-2` หรือค่าที่ผู้ใช้ตั้งไว้) ถ้า `use_all_sheets=True` เอาทุกชีท <br>2. หาไฟล์พื้นหลังหน้าปก/เนื้อหาจาก `materials/` <br>3. แปลงชื่อ/เลขชีทให้เห็นใน Log แล้วสั่ง `self.exporter.export_sheets()` ส่งออกเป็น PDF ทีละชีท <br>4. ถ้ามีมากกว่า 1 ชีท สั่ง `self.composer.combine()` รวมเป็นไฟล์เดียว (`*_RawMerged.pdf`) <br>5. สั่ง `self.composer.add_certificate_backgrounds()` ใส่หน้าปกที่หน้า 1 และ `BG_body` ที่หน้า 2+ (`*_WithBG.pdf`) <br>6. สั่ง `self.signer.add_certificate_signature_areas(..., page_number=0)` วางกรอบ `Performed_by` และ `Approved_by (Read-Only Lock)` บนหน้าแรก (`*_ReadyToSign.pdf`) <br>7. ถ้ามีไฟล์ `.pfx` แนบมา สั่งเซ็นช่อง `Approved_by` พร้อมล็อก Read-Only; ถ้าไม่มี ก็สำเนาเป็น `*_Signed.pdf` พร้อมเปิดเซ็นต่อใน Adobe Acrobat Pro |
| **L352–L389** | `run_full_pipeline()` | รันรวดเดียวจบ: เรียก `run_phase1_populate_and_review(auto_open=False)` แล้วส่งไฟล์ Excel ที่ได้ไปต่อเข้า `run_phase2_export_and_sign()` ทันที |

---

### 4.9 `cert_pipeline/app_gui.py` (831 บรรทัด) — หน้าต่างโปรแกรมกราฟิก (GUI)

**หน้าที่:** สร้างหน้าต่างโปรแกรมด้วยไลบรารี `CustomTkinter` (หน้าตาทันสมัยกว่า Tkinter ธรรมดา) รับค่าจากผู้ใช้ และส่งงานไปให้ `CertificatePipelineEngine` ทำเบื้องหลัง

| ช่วงบรรทัด | เมธอด | โค้ดทำอะไรอย่างละเอียด |
|---|---|---|
| **L32–L46** | `__init__()` | ตั้งธีมสี (`System`/`blue`), ชื่อหน้าต่าง, ขนาดหน้าต่าง `960x880`, สร้าง `self.engine`, สั่งวาด UI (`_build_ui`) และพรีวิวไฟล์ `.mea` เริ่มต้น |
| **L48–L347** | `_build_ui()` | วาดส่วนประกอบบนหน้าจอทั้งหมด แบ่งเป็น 5 กล่อง (Card) ภายใน `CTkScrollableFrame`: <br>• **Section 1 (L76–L141):** ช่องเลือก `.mea` + แถบพรีวิวจำนวน Volt & เทมเพลต, Checkbox เลือก Template อัตโนมัติ, ช่องเลือกไฟล์ Excel <br>• **Section 2 (L146–L185):** Radio Button เลือกรูปแบบหน้าปก (`ISO/IEC 17025` vs `CIPM MRA`) <br>• **Section 3 (L190–L270):** ช่องกรอก Sheet (โหลดค่า Default จาก `config_manager` อัตโนมัติ) + ปุ่ม `📋 เลือก Sheet` + ปุ่ม `💾 ตั้งเป็น Default` + ปุ่ม `↺ คืนค่าเริ่มต้น`, ช่องเลือก `.pfx`, ช่องรหัสผ่าน, ช่อง `% Fit` <br>• **Section 4 (L275–L327):** ปุ่มทำงานอิสระ 3 ปุ่ม (ปุ่มที่ 1 กรอก Excel, ปุ่มที่ 2 แปลง PDF ทันที, ปุ่มที่ 3 คลิกเดียวจบ) <br>• **Section 5 (L332–L347):** กล่อง Live Log แสดงความคืบหน้าและปุ่มเปิดโฟลเดอร์ผลลัพธ์ |
| **L349–L373** | `_create_file_row()` | ฟังก์ชันช่วยลดโค้ดซ้ำ: สร้างแถว `[ป้ายชื่อ] [ช่องพิมพ์พาธ] [ปุ่ม Browse...]` พร้อมผูก event เมื่อเปลี่ยนค่า |
| **L375–L380** | `log(text)` | เติมข้อความลงกล่อง Live Log แบบ Thread-Safe ด้วย `self.after(0, append)` เพื่อให้ Thread เบื้องหลังส่งข้อความมาแสดงบนจอได้ไม่ค้าง |
| **L385–L419** | `_refresh_mea_preview()` | ทันทีที่ผู้ใช้เลือกไฟล์ `.mea` จะแอบอ่านไฟล์มาสรุปให้ดูเลยว่าพบกี่บล็อก กี่ Volt มีวัดซ้ำไหม และจะเลือก `template1/2/3.xls` ตัวไหน |
| **L424–L471** | การจัดการ Default Sheet | `_format_default_sheets_hint()` แสดงข้อความค่า Default ปัจจุบัน, `_get_sheets_selection()` อ่านช่องกรอกชีท, `_on_save_default_sheets()` บันทึกค่า Default ลง JSON, `_on_reset_default_sheets()` คืนค่าเป็น `Cert-1, Cert-2` |
| **L473–L556** | `_on_pick_sheets_dialog()` | เปิดหน้าต่างย่อย (`CTkToplevel`) ดึงรายชื่อชีทจาก Excel มาแสดงเป็น Checkbox (รองรับแม้ผู้ใช้พิมพ์เลข `1,2` หรือ `7,8` ไว้ก่อน) พร้อมตัวเลือก "บันทึกชุด Sheet นี้เป็นค่า Default ของฉันด้วย" |
| **L561–L610** | `_prompt_save_as_excel()` | เปิดหน้าต่าง **Save As** ให้ผู้ใช้ตั้งชื่อและเลือกที่เก็บไฟล์ Excel ใหม่ พร้อมเรียก `assert_safe_output_path()` บล็อกทันทีถ้าผู้ใช้เผลอเลือกเซฟทับในโฟลเดอร์ `template/` |
| **L615–L672** | `_on_click_step1()` | เมื่อกดปุ่ม 1: ถาม Save As ➔ ปิดปุ่มชั่วคราว ➔ แตก `threading.Thread` เรียก `engine.run_phase1_populate_and_review()` ➔ เสร็จแล้วอัปเดตช่องไฟล์ Excel บนจอให้ชี้ไฟล์ใหม่ที่เพิ่งสร้าง |
| **L677–L723** | `_on_click_step2()` | เมื่อกดปุ่ม 2: อ่านไฟล์ Excel, ชนิดหน้าปก, รายชื่อ/เลขชีท, `.pfx`, `% Fit` ➔ แตก Thread เรียก `engine.run_phase2_export_and_sign()` ➔ เสร็จแล้วถามว่าจะเปิดดู PDF เลยไหม |
| **L728–L793** | `_on_click_full()` | เมื่อกดปุ่ม 3: ถาม Save As ➔ แตก Thread เรียก `engine.run_full_pipeline()` ทำครบทุกขั้นรวดเดียว |
| **L795–L821** | `_on_step2_success()` / `_open_output_folder()` / `_open_file()` | แสดงกล่องแจ้งเตือนสำเร็จ และสั่งเปิดไฟล์ PDF หรือเปิดโฟลเดอร์ใน Finder / Explorer |
| **L824–L827** | `launch()` | สร้าง `CertificateApp()` แล้วเข้าลูป `app.mainloop()` เพื่อรอรับการคลิกจากผู้ใช้ |

---

## 5. Cheat Sheet: ถ้าอยากแก้เอง ต้องเปิดไฟล์ไหน บรรทัดไหน?

| สิ่งที่อยากปรับแต่ง | ไฟล์ที่ต้องเปิด | ตำแหน่งบรรทัด |
|---|---|---|
| เปลี่ยนค่า Default Sheet มาตรฐาน (ตอนกดคืนค่าเริ่มต้น) | `cert_pipeline/config_manager.py` | L12 (`FACTORY_DEFAULT_PDF_SHEETS`) |
| เปลี่ยนเกณฑ์เลือก SD (`ratio_sd` / `rx_sd` / `calculated_sd`) | `cert_pipeline/mea_reader.py` | L228 (`sd_criterion`) |
| เปลี่ยนเลขบรรทัดที่อ่านค่า Volt หรือ SD จากไฟล์ `.mea` | `cert_pipeline/mea_reader.py` | L28–L35 (`MeaBlock.__init__`) |
| เปลี่ยนรูปแบบชื่อไฟล์ template (`template1`, `template2`, `template3`) | `cert_pipeline/excel_populator.py` | L54 (`resolve_template_path`) |
| เปลี่ยนชื่อชีทเป้าหมาย (`data1`, `data2`, `data3`) | `cert_pipeline/excel_populator.py` | L127 (`resolve_target_data_sheets`) |
| ปรับวิธีแปลงชื่อ/เลขลำดับชีทตอน Export PDF | `cert_pipeline/excel_exporter.py` | L207–L268 (`_resolve_sheet_names`) |
| เปลี่ยนไฟล์ BG หน้าปก (`cover_Main.pdf`, `cover_CIPM.pdf`, `BG_body.pdf`) | `cert_pipeline/pipeline_engine.py` | L36–L43 (`resolve_background_paths`) |
| ขยับตำแหน่งหรือขนาดกรอบลายเซ็น `Approved by` / `Performed by` | `cert_pipeline/pdf_signer.py` | L43–L44 (`DEFAULT_APPROVED_BY_RECT`, `DEFAULT_PERFORMED_BY_RECT`) |
| เปลี่ยนข้อความหรือสีของกรอบลายเซ็น | `cert_pipeline/pdf_signer.py` | L128–L156 และ L327–L330 |
| เปลี่ยนข้อความบนปุ่มหรือขนาดหน้าต่างโปรแกรม | `cert_pipeline/app_gui.py` | L39–L40 และ L48–L347 |
