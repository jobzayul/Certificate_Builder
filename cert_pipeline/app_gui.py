"""
cert_pipeline.app_gui
โปรแกรมหน้าต่างกราฟิก (GUI) สไตล์โมเดิร์นด้วย CustomTkinter
คุณสมบัติ:
1. วิเคราะห์ไฟล์ .mea ตรวจจับค่า Volt ซ้ำ และคัดเลือกบล็อกที่ Standard Deviation น้อยที่สุดอัตโนมัติ
2. เลือกเทมเพลตอัตโนมัติจากโฟลเดอร์ template/ (template1, template2, template3) ตามจำนวนค่า Volt
3. คัดลอกค่าจาก .mea ลงชีท data1, data2, data3 และให้ Save As เป็นไฟล์ใหม่เสมอ (ไม่เซฟทับ template)
4. ตั้งค่า Sheet Default สำหรับแปลง PDF เป็น Cert-1, Cert-2 และให้ผู้ใช้ตั้งค่า Default ของตัวเองได้
5. แยกพื้นหลังหน้าปก (ISO/IEC 17025 หรือ CIPM) และเนื้อหา (BG_body.pdf) อัตโนมัติจาก materials/
6. ปุ่มทำงานอิสระต่อกัน: แปลง Excel ที่มีอยู่เป็น PDF ได้ทันที หรือทำครบวงจรในคลิกเดียว
"""

import os
import threading
import subprocess
import platform
from typing import Optional, List

import customtkinter as ctk
from tkinter import filedialog, messagebox

from .config_manager import normalize_sheet_list, FACTORY_DEFAULT_PDF_SHEETS
from .excel_populator import assert_safe_output_path, resolve_template_path
from .pipeline_engine import CertificatePipelineEngine


class CertificateApp(ctk.CTk):
    """
    หน้าต่างโปรแกรม Automate Certificate Engine
    """

    def __init__(self):
        super().__init__()

        ctk.set_appearance_mode("System")  # "Dark", "Light", "System"
        ctk.set_default_color_theme("blue")

        self.title("⚡ Automate HK - ระบบสร้างและลงนามใบรับรองอัตโนมัติ")
        self.geometry("960x880")
        self.minsize(840, 740)

        self.engine = CertificatePipelineEngine()

        self._build_ui()
        # แสดงตัวอย่างการวิเคราะห์ไฟล์ .mea เริ่มต้น (ถ้ามี)
        self._refresh_mea_preview()

    def _build_ui(self):
        # 1. Header Title
        header_frame = ctk.CTkFrame(self, corner_radius=10, fg_color=("gray90", "gray16"))
        header_frame.pack(fill="x", padx=16, pady=(14, 8))

        title_lbl = ctk.CTkLabel(
            header_frame,
            text="⚡ Certificate & Digital Signature Automation Engine",
            font=ctk.CTkFont(size=18, weight="bold"),
        )
        title_lbl.pack(anchor="w", padx=16, pady=(10, 2))

        sub_lbl = ctk.CTkLabel(
            header_frame,
            text="ดึงผลการวัด .mea (เลือก SD ต่ำสุด) ➔ เลือก template1/2/3 อัตโนมัติ (Save As) ➔ แปลง PDF ➔ ใส่ BG ➔ ลงนามดิจิทัล",
            font=ctk.CTkFont(size=12),
            text_color="gray",
        )
        sub_lbl.pack(anchor="w", padx=16, pady=(0, 10))

        # 2. Main Scrollable Container
        main_scroll = ctk.CTkScrollableFrame(self, corner_radius=8)
        main_scroll.pack(fill="both", expand=True, padx=16, pady=6)

        # =====================================================================
        # Section 1: File Selections (Inputs & Auto Template)
        # =====================================================================
        input_card = ctk.CTkFrame(main_scroll, corner_radius=8)
        input_card.pack(fill="x", padx=6, pady=6)

        card1_lbl = ctk.CTkLabel(
            input_card,
            text="📁 1. ไฟล์เอกสารและเทมเพลต (Files & Template)",
            font=ctk.CTkFont(size=14, weight="bold"),
        )
        card1_lbl.pack(anchor="w", padx=12, pady=(10, 6))

        # 1.1 ไฟล์ .mea
        self.entry_mea = self._create_file_row(
            input_card,
            "1. ไฟล์ผลการวัด (.mea):",
            "เลือกไฟล์ .mea (ระบบจะตรวจสอบ Volt ซ้ำและเลือก SD ต่ำสุดอัตโนมัติ)...",
            [("MEA Measurement", "*.mea"), ("All Files", "*.*")],
            on_change=self._refresh_mea_preview,
        )
        default_mea = os.path.abspath("Cert/data1.mea")
        if os.path.exists(default_mea):
            self.entry_mea.insert(0, default_mea)

        # แถบแสดงผลการวิเคราะห์ไฟล์ .mea แบบเรียลไทม์
        self.lbl_mea_preview = ctk.CTkLabel(
            input_card,
            text="ยังไม่ได้เลือกไฟล์ .mea",
            font=ctk.CTkFont(size=11),
            text_color=("gray30", "gray70"),
            anchor="w",
        )
        self.lbl_mea_preview.pack(fill="x", padx=(196, 12), pady=(0, 6))

        # 1.2 ตัวเลือก Auto-select template1/2/3 จากโฟลเดอร์ template/
        auto_tpl_row = ctk.CTkFrame(input_card, fg_color="transparent")
        auto_tpl_row.pack(fill="x", padx=12, pady=(2, 4))

        self.var_auto_template = ctk.BooleanVar(value=True)
        self.chk_auto_template = ctk.CTkCheckBox(
            auto_tpl_row,
            text="เลือก Template อัตโนมัติจากโฟลเดอร์ template/ (template1, template2, template3 ตามจำนวนค่า Volt)",
            variable=self.var_auto_template,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=self._on_toggle_auto_template,
        )
        self.chk_auto_template.pack(side="left")

        # 1.3 ไฟล์ Excel (สำหรับแปลง PDF ขั้นตอนที่ 2 หรือกำหนด Template เองเมื่อปิด Auto)
        self.entry_excel = self._create_file_row(
            input_card,
            "2. ไฟล์ Excel (.xlsx / .xls):",
            "ไฟล์ Excel ผลลัพธ์ (Save As) หรือเลือกไฟล์ Excel เพื่อแปลง PDF ทันที...",
            [("Excel Files", "*.xls *.xlsx")],
        )

        tpl_hint = ctk.CTkLabel(
            input_card,
            text="💡 เมื่อกดขั้นตอนที่ 1 โปรแกรมจะให้เลือก Save As เป็นไฟล์ใหม่เสมอ (ไม่เซฟทับไฟล์ในโฟลเดอร์ template/)",
            font=ctk.CTkFont(size=11),
            text_color=("gray30", "gray70"),
        )
        tpl_hint.pack(anchor="w", padx=12, pady=(0, 10))

        # =====================================================================
        # Section 2: Certificate Standards (Radio Buttons for Cover BG)
        # =====================================================================
        cert_type_card = ctk.CTkFrame(main_scroll, corner_radius=8)
        cert_type_card.pack(fill="x", padx=6, pady=6)

        card2_lbl = ctk.CTkLabel(
            cert_type_card,
            text="📜 2. รูปแบบใบรับรองและหน้าปก (Certificate Format)",
            font=ctk.CTkFont(size=14, weight="bold"),
        )
        card2_lbl.pack(anchor="w", padx=12, pady=(10, 4))

        rb_hint = ctk.CTkLabel(
            cert_type_card,
            text="เลือกลักษณะหน้าปก ระบบจะใส่พื้นหลังหน้าปกและเนื้อหา (BG_body) จากโฟลเดอร์ materials/ ให้อัตโนมัติ",
            font=ctk.CTkFont(size=11),
            text_color="gray",
        )
        rb_hint.pack(anchor="w", padx=12, pady=(0, 6))

        self.var_cert_type = ctk.StringVar(value="iso17025")

        rb_frame = ctk.CTkFrame(cert_type_card, fg_color="transparent")
        rb_frame.pack(fill="x", padx=12, pady=(4, 10))

        self.rb_iso = ctk.CTkRadioButton(
            rb_frame,
            text="ISO/IEC 17025 (หน้าปก cover_Main.pdf)",
            variable=self.var_cert_type,
            value="iso17025",
            font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.rb_iso.pack(side="left", padx=(0, 30))

        self.rb_cipm = ctk.CTkRadioButton(
            rb_frame,
            text="CIPM MRA (หน้าปก cover_CIPM.pdf)",
            variable=self.var_cert_type,
            value="cipm",
            font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.rb_cipm.pack(side="left")

        # =====================================================================
        # Section 3: Advanced Options (Sheets + User Default, Digital Cert, % Fit)
        # =====================================================================
        opt_card = ctk.CTkFrame(main_scroll, corner_radius=8)
        opt_card.pack(fill="x", padx=6, pady=6)

        card3_lbl = ctk.CTkLabel(
            opt_card,
            text="⚙️ 3. ตัวเลือกเพิ่มเติมและการตั้งค่า Default Sheet (Options)",
            font=ctk.CTkFont(size=14, weight="bold"),
        )
        card3_lbl.pack(anchor="w", padx=12, pady=(10, 6))

        # 3.1 Sheet Name + ปุ่มเลือก Sheet + ตั้งเป็น Default + คืนค่า Default
        sheet_row = ctk.CTkFrame(opt_card, fg_color="transparent")
        sheet_row.pack(fill="x", padx=12, pady=3)
        ctk.CTkLabel(
            sheet_row, text="Sheet ที่จะแปลง PDF:", width=180, anchor="w", font=ctk.CTkFont(size=12)
        ).pack(side="left")

        self.entry_sheets = ctk.CTkEntry(
            sheet_row,
            placeholder_text="ระบุชื่อหรือลำดับคั่นด้วยจุลภาค เช่น Cert-1, Cert-2 หรือ 7, 8 (เว้นว่าง = ทุก Sheet)",
        )
        self.entry_sheets.insert(0, self.engine.settings.get_default_pdf_sheets_str())
        self.entry_sheets.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.btn_pick_sheets = ctk.CTkButton(
            sheet_row,
            text="📋 เลือก Sheet",
            width=96,
            fg_color="#475569",
            hover_color="#334155",
            command=self._on_pick_sheets_dialog,
        )
        self.btn_pick_sheets.pack(side="left", padx=(0, 4))

        self.btn_save_default_sheets = ctk.CTkButton(
            sheet_row,
            text="💾 ตั้งเป็น Default",
            width=118,
            fg_color="#0D9488",
            hover_color="#0F766E",
            command=self._on_save_default_sheets,
        )
        self.btn_save_default_sheets.pack(side="left", padx=(0, 4))

        self.btn_reset_default_sheets = ctk.CTkButton(
            sheet_row,
            text="↺ คืนค่าเริ่มต้น",
            width=102,
            fg_color="gray45",
            hover_color="gray35",
            command=self._on_reset_default_sheets,
        )
        self.btn_reset_default_sheets.pack(side="left")

        self.lbl_default_sheets_hint = ctk.CTkLabel(
            opt_card,
            text=self._format_default_sheets_hint(),
            font=ctk.CTkFont(size=11),
            text_color=("gray30", "gray70"),
            anchor="w",
        )
        self.lbl_default_sheets_hint.pack(fill="x", padx=(196, 12), pady=(0, 6))

        # 3.2 ไฟล์ Certificate .pfx / .p12 (Optional)
        self.entry_pfx = self._create_file_row(
            opt_card,
            "ไฟล์ Digital ID (.pfx/.p12):",
            "เลือกไฟล์ Certificate ที่ได้จาก Adobe (ถ้าต้องการเซ็นจริง)...",
            [("PKCS#12 Cert", "*.pfx *.p12")],
        )

        # 3.3 รหัสผ่าน Certificate & % Fit
        pwd_fit_row = ctk.CTkFrame(opt_card, fg_color="transparent")
        pwd_fit_row.pack(fill="x", padx=12, pady=(4, 10))

        ctk.CTkLabel(pwd_fit_row, text="รหัสผ่าน Certificate:", font=ctk.CTkFont(size=12)).pack(
            side="left", padx=(0, 6)
        )
        self.entry_pwd = ctk.CTkEntry(pwd_fit_row, width=160, show="*", placeholder_text="Password...")
        self.entry_pwd.pack(side="left", padx=(0, 24))

        ctk.CTkLabel(pwd_fit_row, text="สัดส่วน BG (% Fit):", font=ctk.CTkFont(size=12)).pack(
            side="left", padx=(0, 6)
        )
        self.entry_fit = ctk.CTkEntry(pwd_fit_row, width=70)
        self.entry_fit.insert(0, "100")
        self.entry_fit.pack(side="left")

        # =====================================================================
        # Section 4: Action Buttons (Independent - No forced steps!)
        # =====================================================================
        action_card = ctk.CTkFrame(main_scroll, corner_radius=8)
        action_card.pack(fill="x", padx=6, pady=8)

        card4_lbl = ctk.CTkLabel(
            action_card,
            text="🚀 4. สั่งการประมวลผล (เลือกทำขั้นตอนใดก็ได้ตามต้องการ)",
            font=ctk.CTkFont(size=14, weight="bold"),
        )
        card4_lbl.pack(anchor="w", padx=12, pady=(10, 4))

        btn_hint = ctk.CTkLabel(
            action_card,
            text="💡 ปุ่มทั้งหมดเป็นอิสระต่อกัน: หากคุณมีไฟล์ Excel อยู่แล้ว สามารถกด 'ปุ่มที่ 2' เพื่อแปลงเป็น PDF และลงนามได้ทันที!",
            font=ctk.CTkFont(size=11),
            text_color=("gray20", "gray70"),
        )
        btn_hint.pack(anchor="w", padx=12, pady=(0, 8))

        self.btn_step1 = ctk.CTkButton(
            action_card,
            text="📝 1. ดึงข้อมูล .mea (SD ต่ำสุด) ➔ ใส่ชีท data1..3 & Save As Excel",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=40,
            fg_color="#0284C7",
            hover_color="#0369A1",
            command=self._on_click_step1,
        )
        self.btn_step1.pack(fill="x", padx=12, pady=4)

        self.btn_step2 = ctk.CTkButton(
            action_card,
            text="📄 2. แปลง Excel ➔ PDF + ใส่ BG หน้าปก/เนื้อหา + ลงนามดิจิทัล",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=42,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            command=self._on_click_step2,
        )
        self.btn_step2.pack(fill="x", padx=12, pady=4)

        self.btn_full = ctk.CTkButton(
            action_card,
            text="⚡ ทำทั้งหมดในคลิกเดียว (.mea ➔ เลือก Template & Save As ➔ PDF ➔ ลงนามเสร็จสิ้น)",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=38,
            fg_color="#059669",
            hover_color="#047857",
            command=self._on_click_full,
        )
        self.btn_full.pack(fill="x", padx=12, pady=(4, 12))

        # =====================================================================
        # Section 5: Live Log Output
        # =====================================================================
        log_card = ctk.CTkFrame(main_scroll, corner_radius=8)
        log_card.pack(fill="both", expand=True, padx=6, pady=6)

        log_head = ctk.CTkFrame(log_card, fg_color="transparent")
        log_head.pack(fill="x", padx=12, pady=(8, 4))
        ctk.CTkLabel(
            log_head, text="📜 บันทึกการทำงาน (Live Log):", font=ctk.CTkFont(size=13, weight="bold")
        ).pack(side="left")

        self.btn_open_folder = ctk.CTkButton(
            log_head, text="📂 เปิดโฟลเดอร์ผลลัพธ์", width=140, height=28, command=self._open_output_folder
        )
        self.btn_open_folder.pack(side="right")

        self.txt_log = ctk.CTkTextbox(log_card, height=180, font=ctk.CTkFont(family="Courier", size=11))
        self.txt_log.pack(fill="both", expand=True, padx=12, pady=(0, 10))
        self.log(
            f"พร้อมใช้งาน (System Ready)... Default PDF Sheets = {self.engine.settings.get_default_pdf_sheets_str()}"
        )

    def _create_file_row(self, parent, label_text, placeholder, file_types, on_change=None):
        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.pack(fill="x", padx=12, pady=4)

        lbl = ctk.CTkLabel(frame, text=label_text, width=180, anchor="w", font=ctk.CTkFont(size=12))
        lbl.pack(side="left")

        entry = ctk.CTkEntry(frame, placeholder_text=placeholder)
        entry.pack(side="left", fill="x", expand=True, padx=(0, 8))

        def browse():
            f = filedialog.askopenfilename(filetypes=file_types)
            if f:
                entry.delete(0, "end")
                entry.insert(0, f)
                if on_change:
                    on_change()

        if on_change:
            entry.bind("<FocusOut>", lambda _e: on_change())
            entry.bind("<Return>", lambda _e: on_change())

        btn = ctk.CTkButton(frame, text="Browse...", width=80, command=browse)
        btn.pack(side="right")
        return entry

    def log(self, text: str):
        """แสดงข้อความลงในช่อง Live Log แบบ Thread-Safe"""
        def append():
            self.txt_log.insert("end", text + "\n")
            self.txt_log.see("end")
        self.after(0, append)

    # =========================================================================
    # Helpers: MEA preview & Default PDF Sheets Management
    # =========================================================================
    def _refresh_mea_preview(self):
        mea_file = self.entry_mea.get().strip()
        if not mea_file or not os.path.exists(mea_file):
            self.lbl_mea_preview.configure(
                text="กรุณาเลือกไฟล์ .mea เพื่อตรวจสอบจำนวนค่า Volt และเลือกเทมเพลตอัตโนมัติ",
                text_color=("gray30", "gray70"),
            )
            return

        try:
            report = self.engine.reader.read_file(mea_file)
            volts_str = ", ".join(f"{v:g}V" for v in report.selected_voltages)
            dup_count = sum(1 for r in report.selection_summary if r["is_duplicate"] and r["is_selected"])
            dup_note = f" | พบวัดซ้ำ {dup_count} ค่า (เลือก SD ต่ำสุด)" if dup_count else ""

            try:
                tpl_path = resolve_template_path(report.unique_volt_count, template_dir=self.engine.template_dir)
                tpl_label = os.path.basename(tpl_path)
                self.lbl_mea_preview.configure(
                    text=(
                        f"✅ พบ {report.run_count} บล็อก ({report.unique_volt_count} ค่า Volt: {volts_str}{dup_note}) "
                        f"➔ เลือก {tpl_label} (data1..data{report.unique_volt_count})"
                    ),
                    text_color=("#047857", "#34D399"),
                )
            except Exception as tpl_err:
                self.lbl_mea_preview.configure(
                    text=f"⚠️ พบ {report.unique_volt_count} ค่า Volt ({volts_str}) แต่: {tpl_err}",
                    text_color=("#B45309", "#FBBF24"),
                )
        except Exception as e:
            self.lbl_mea_preview.configure(
                text=f"⚠️ ไม่สามารถอ่านไฟล์ .mea: {e}",
                text_color=("#B91C1C", "#F87171"),
            )

    def _on_toggle_auto_template(self):
        self._refresh_mea_preview()

    def _format_default_sheets_hint(self) -> str:
        current_default = self.engine.settings.get_default_pdf_sheets_str()
        factory_str = ", ".join(FACTORY_DEFAULT_PDF_SHEETS)
        return (
            f"ค่า Default ปัจจุบัน: {current_default} "
            f"(ค่าเริ่มต้นระบบ: {factory_str} | แก้ไขแล้วกด 'ตั้งเป็น Default' เพื่อจำค่าของตัวเอง)"
        )

    def _get_sheets_selection(self):
        """
        คืนค่า (sheets_list, use_all_sheets)
        - ถ้าระบุรายชื่อชีท -> (list_of_sheets, False)
        - ถ้าเว้นว่าง -> (None, True) เพื่อแปลงทุก Sheet ตามคำอธิบายในช่องกรอก
        """
        raw = self.entry_sheets.get().strip()
        if not raw:
            return None, True
        return normalize_sheet_list(raw), False

    def _on_save_default_sheets(self):
        raw = self.entry_sheets.get().strip()
        if not raw:
            messagebox.showwarning(
                "แจ้งเตือน",
                "กรุณาระบุชื่อ Sheet อย่างน้อย 1 ชีท (เช่น Cert-1, Cert-2) ก่อนกดตั้งเป็น Default",
            )
            return
        try:
            saved = self.engine.set_default_pdf_sheets(raw)
            formatted = ", ".join(saved)
            self.entry_sheets.delete(0, "end")
            self.entry_sheets.insert(0, formatted)
            self.lbl_default_sheets_hint.configure(text=self._format_default_sheets_hint())
            self.log(f"💾 บันทึกค่า Default PDF Sheets ของผู้ใช้เรียบร้อย: {formatted}")
            messagebox.showinfo(
                "บันทึก Default สำเร็จ",
                f"ตั้งค่า Sheet Default สำหรับแปลง PDF เรียบร้อยแล้ว:\n\n{formatted}",
            )
        except Exception as e:
            messagebox.showerror("ข้อผิดพลาด", str(e))

    def _on_reset_default_sheets(self):
        reset_vals = self.engine.reset_default_pdf_sheets()
        formatted = ", ".join(reset_vals)
        self.entry_sheets.delete(0, "end")
        self.entry_sheets.insert(0, formatted)
        self.lbl_default_sheets_hint.configure(text=self._format_default_sheets_hint())
        self.log(f"↺ คืนค่า Default PDF Sheets กลับเป็นมาตรฐาน: {formatted}")

    def _on_pick_sheets_dialog(self):
        """เปิดหน้าต่างเลือก Sheet แบบ Checkbox จากไฟล์ Excel ปัจจุบัน (หรือ Template อัตโนมัติ)"""
        target_excel = self.entry_excel.get().strip()
        if not target_excel or not os.path.exists(target_excel):
            # ลองดึงจาก template อัตโนมัติตามไฟล์ .mea
            mea_file = self.entry_mea.get().strip()
            if mea_file and os.path.exists(mea_file):
                try:
                    _, target_excel = self.engine.inspect_mea(mea_file)
                except Exception:
                    target_excel = ""

        if not target_excel or not os.path.exists(target_excel):
            # Fallback ไปอ่านรายชื่อชีทจาก template1.xls
            try:
                target_excel = resolve_template_path(1, template_dir=self.engine.template_dir)
            except Exception:
                messagebox.showwarning(
                    "ไม่พบไฟล์ Excel",
                    "กรุณาเลือกไฟล์ Excel หรือไฟล์ .mea ก่อนเพื่อโหลดรายชื่อ Sheet",
                )
                return

        sheet_names = self.engine.exporter.get_sheet_names(target_excel)
        raw_selected = normalize_sheet_list(self.entry_sheets.get())
        if not raw_selected:
            raw_selected = self.engine.get_default_pdf_sheets()
        try:
            current_selected = set(self.engine.exporter._resolve_sheet_names(raw_selected, sheet_names))
        except ValueError:
            current_selected = set(raw_selected)

        dialog = ctk.CTkToplevel(self)
        dialog.title("เลือก Sheet ที่จะแปลงเป็น PDF")
        dialog.geometry("420x460")
        dialog.transient(self)
        dialog.grab_set()

        ctk.CTkLabel(
            dialog,
            text=f"📋 รายชื่อ Sheet จากไฟล์:\n{os.path.basename(target_excel)}",
            font=ctk.CTkFont(size=13, weight="bold"),
            justify="left",
        ).pack(anchor="w", padx=16, pady=(14, 8))

        scroll = ctk.CTkScrollableFrame(dialog, height=250)
        scroll.pack(fill="both", expand=True, padx=16, pady=4)

        vars_map: List[tuple] = []
        for s_name in sheet_names:
            var = ctk.BooleanVar(value=(s_name in current_selected))
            chk = ctk.CTkCheckBox(scroll, text=s_name, variable=var, font=ctk.CTkFont(size=12))
            chk.pack(anchor="w", padx=8, pady=4)
            vars_map.append((s_name, var))

        save_as_default_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            dialog,
            text="บันทึกชุด Sheet นี้เป็นค่า Default ของฉันด้วย",
            variable=save_as_default_var,
            font=ctk.CTkFont(size=12, weight="bold"),
        ).pack(anchor="w", padx=16, pady=(8, 6))

        btn_row = ctk.CTkFrame(dialog, fg_color="transparent")
        btn_row.pack(fill="x", padx=16, pady=(4, 14))

        def apply_selection():
            chosen = [name for name, var in vars_map if var.get()]
            if not chosen:
                messagebox.showwarning("แจ้งเตือน", "กรุณาเลือกอย่างน้อย 1 Sheet", parent=dialog)
                return
            formatted = ", ".join(chosen)
            self.entry_sheets.delete(0, "end")
            self.entry_sheets.insert(0, formatted)
            if save_as_default_var.get():
                self.engine.set_default_pdf_sheets(chosen)
                self.lbl_default_sheets_hint.configure(text=self._format_default_sheets_hint())
                self.log(f"💾 ตั้งค่า Default PDF Sheets เป็น: {formatted}")
            dialog.destroy()

        ctk.CTkButton(btn_row, text="ตกลง", width=120, command=apply_selection).pack(side="right", padx=(6, 0))
        ctk.CTkButton(
            btn_row, text="ยกเลิก", width=100, fg_color="gray45", hover_color="gray35", command=dialog.destroy
        ).pack(side="right")

    # =========================================================================
    # Helper: ถามตำแหน่ง Save As สำหรับไฟล์ Excel ใหม่ (ป้องกันการเซฟทับ Template)
    # =========================================================================
    def _prompt_save_as_excel(self, mea_file: str) -> Optional[tuple]:
        """
        วิเคราะห์ .mea, เลือก template (อัตโนมัติหรือตามที่ระบุ), และเปิดหน้าต่าง Save As
        Returns:
            (template_path_or_None, chosen_template_path, save_as_path) หรือ None ถ้าผู้ใช้กดยกเลิก
        """
        auto_mode = self.var_auto_template.get()
        report = self.engine.reader.read_file(mea_file)

        if auto_mode:
            chosen_template = resolve_template_path(
                report.unique_volt_count, template_dir=self.engine.template_dir
            )
            template_arg = None  # ให้ engine เลือกอัตโนมัติ
        else:
            manual_tpl = self.entry_excel.get().strip()
            if not manual_tpl or not os.path.exists(manual_tpl):
                messagebox.showerror("ข้อผิดพลาด", f"ไม่พบไฟล์เทมเพลต Excel:\n{manual_tpl}")
                return None
            chosen_template = os.path.abspath(manual_tpl)
            template_arg = chosen_template

        suggested = self.engine.populator.suggest_output_path(report, chosen_template)
        tpl_ext = os.path.splitext(chosen_template)[1].lower() or ".xls"

        if tpl_ext == ".xls":
            filetypes = [("Excel 97-2003 Workbook (*.xls)", "*.xls"), ("Excel Workbook (*.xlsx)", "*.xlsx")]
        else:
            filetypes = [("Excel Workbook (*.xlsx)", "*.xlsx"), ("Excel 97-2003 Workbook (*.xls)", "*.xls")]

        save_as_path = filedialog.asksaveasfilename(
            title=f"บันทึกไฟล์ Excel ใหม่ (Save As) - ใช้ {os.path.basename(chosen_template)}",
            initialdir=os.path.dirname(suggested),
            initialfile=os.path.basename(suggested),
            defaultextension=tpl_ext,
            filetypes=filetypes,
        )
        if not save_as_path:
            return None

        # ตรวจสอบความปลอดภัย: ห้ามเซฟทับ Template หรือเซฟลงในโฟลเดอร์ template/
        try:
            assert_safe_output_path(
                chosen_template, save_as_path, template_dir=self.engine.template_dir
            )
        except ValueError as err:
            messagebox.showerror("ห้ามเซฟทับ Template", str(err))
            return None

        return template_arg, chosen_template, os.path.abspath(save_as_path)

    # =========================================================================
    # Action 1: กรอกลง Excel (เลือก template1/2/3 อัตโนมัติ + Save As)
    # =========================================================================
    def _on_click_step1(self):
        mea_file = self.entry_mea.get().strip()
        if not mea_file or not os.path.exists(mea_file):
            messagebox.showerror("ข้อผิดพลาด", f"ไม่พบไฟล์ผลการวัด .mea:\n{mea_file}")
            return

        try:
            prompt_res = self._prompt_save_as_excel(mea_file)
        except Exception as e:
            messagebox.showerror("ข้อผิดพลาด", str(e))
            return

        if not prompt_res:
            return

        template_arg, _chosen_template, save_as_path = prompt_res
        self.btn_step1.configure(state="disabled", text="⏳ กำลังวิเคราะห์ .mea และบันทึก Excel (Save As)...")

        def worker():
            try:
                self.log("\n" + "=" * 60)
                self.log("🏁 เริ่มคำสั่ง: ดึงผลการวัด .mea (เลือก SD ต่ำสุด) ➔ Save As Excel")
                self.log("=" * 60)

                work_excel = self.engine.run_phase1_populate_and_review(
                    mea_path=mea_file,
                    template_path=template_arg,
                    output_path=save_as_path,
                    auto_open=True,
                    log_callback=self.log,
                )

                def update_ui():
                    self.entry_excel.delete(0, "end")
                    self.entry_excel.insert(0, work_excel)
                    self.btn_step1.configure(
                        state="normal",
                        text="📝 1. ดึงข้อมูล .mea (SD ต่ำสุด) ➔ ใส่ชีท data1..3 & Save As Excel",
                    )
                    messagebox.showinfo(
                        "บันทึกไฟล์ Excel สำเร็จ (Save As)",
                        f"คัดลอกข้อมูลจาก .mea ลงชีท data และบันทึกไฟล์ใหม่เรียบร้อยแล้ว!\n"
                        f"(ไม่ได้เซฟทับไฟล์ Template)\n\nไฟล์: {os.path.basename(work_excel)}",
                    )

                self.after(0, update_ui)
            except Exception as e:
                self.log(f"❌ เกิดข้อผิดพลาด: {e}")
                self.after(0, lambda err=str(e): messagebox.showerror("Error", err))
                self.after(
                    0,
                    lambda: self.btn_step1.configure(
                        state="normal",
                        text="📝 1. ดึงข้อมูล .mea (SD ต่ำสุด) ➔ ใส่ชีท data1..3 & Save As Excel",
                    ),
                )

        threading.Thread(target=worker, daemon=True).start()

    # =========================================================================
    # Action 2: แปลง Excel เป็น PDF + ใส่ BG + ลงนามดิจิทัล (กดได้ทันที!)
    # =========================================================================
    def _on_click_step2(self):
        excel_file = self.entry_excel.get().strip()
        if not excel_file or not os.path.exists(excel_file):
            messagebox.showerror("ข้อผิดพลาด", f"กรุณาเลือกไฟล์ Excel ที่มีอยู่จริง:\n{excel_file}")
            return

        cert_type = self.var_cert_type.get()
        sheets, use_all_sheets = self._get_sheets_selection()
        pfx_file = self.entry_pfx.get().strip()
        pfx_pwd = self.entry_pwd.get().strip()
        try:
            fit_pct = float(self.entry_fit.get().strip() or "100")
        except ValueError:
            fit_pct = 100.0

        self.btn_step2.configure(state="disabled", text="⏳ กำลังแปลง PDF และลงนาม...")

        def worker():
            try:
                self.log("\n" + "=" * 60)
                self.log(f"🏁 เริ่มคำสั่ง: แปลง Excel ➔ PDF (มาตรฐาน {cert_type.upper()})")
                self.log("=" * 60)

                final_pdf = self.engine.run_phase2_export_and_sign(
                    excel_path=excel_file,
                    sheets=sheets,
                    use_all_sheets=use_all_sheets,
                    cert_type=cert_type,
                    fit_percent=fit_pct,
                    pfx_path=pfx_file if os.path.exists(pfx_file) else None,
                    pfx_password=pfx_pwd or None,
                    log_callback=self.log,
                )

                self.after(0, lambda: self._on_step2_success(final_pdf))
            except Exception as e:
                self.log(f"❌ เกิดข้อผิดพลาด: {e}")
                self.after(0, lambda err=str(e): messagebox.showerror("Error", err))
                self.after(
                    0,
                    lambda: self.btn_step2.configure(
                        state="normal",
                        text="📄 2. แปลง Excel ➔ PDF + ใส่ BG หน้าปก/เนื้อหา + ลงนามดิจิทัล",
                    ),
                )

        threading.Thread(target=worker, daemon=True).start()

    # =========================================================================
    # Action 3: รันรวดเดียวจบ (Full Pipeline)
    # =========================================================================
    def _on_click_full(self):
        mea_file = self.entry_mea.get().strip()
        if not mea_file or not os.path.exists(mea_file):
            messagebox.showerror("ข้อผิดพลาด", f"ไม่พบไฟล์ผลการวัด .mea:\n{mea_file}")
            return

        try:
            prompt_res = self._prompt_save_as_excel(mea_file)
        except Exception as e:
            messagebox.showerror("ข้อผิดพลาด", str(e))
            return

        if not prompt_res:
            return

        template_arg, _chosen_template, save_as_path = prompt_res
        cert_type = self.var_cert_type.get()
        sheets, use_all_sheets = self._get_sheets_selection()
        pfx_file = self.entry_pfx.get().strip()
        pfx_pwd = self.entry_pwd.get().strip()
        try:
            fit_pct = float(self.entry_fit.get().strip() or "100")
        except ValueError:
            fit_pct = 100.0

        self.btn_full.configure(state="disabled", text="⏳ กำลังรันทั้งหมดในขั้นตอนเดียว...")

        def worker():
            try:
                self.log("\n" + "=" * 60)
                self.log("🏁 เริ่มคำสั่ง: ทำงานครบวงจร (.mea ➔ Save As Excel ➔ PDF ➔ ลงนาม)")
                self.log("=" * 60)

                final_pdf = self.engine.run_full_pipeline(
                    mea_path=mea_file,
                    template_path=template_arg,
                    output_excel_path=save_as_path,
                    sheets=sheets,
                    use_all_sheets=use_all_sheets,
                    cert_type=cert_type,
                    fit_percent=fit_pct,
                    pfx_path=pfx_file if os.path.exists(pfx_file) else None,
                    pfx_password=pfx_pwd or None,
                    log_callback=self.log,
                )

                def on_done():
                    if self.engine.working_excel_path:
                        self.entry_excel.delete(0, "end")
                        self.entry_excel.insert(0, self.engine.working_excel_path)
                    self._on_step2_success(final_pdf)

                self.after(0, on_done)
            except Exception as e:
                self.log(f"❌ เกิดข้อผิดพลาด: {e}")
                self.after(0, lambda err=str(e): messagebox.showerror("Error", err))
            finally:
                self.after(
                    0,
                    lambda: self.btn_full.configure(
                        state="normal",
                        text="⚡ ทำทั้งหมดในคลิกเดียว (.mea ➔ เลือก Template & Save As ➔ PDF ➔ ลงนามเสร็จสิ้น)",
                    ),
                )

        threading.Thread(target=worker, daemon=True).start()

    def _on_step2_success(self, final_pdf: str):
        self.btn_step2.configure(
            state="normal",
            text="📄 2. แปลง Excel ➔ PDF + ใส่ BG หน้าปก/เนื้อหา + ลงนามดิจิทัล",
        )
        ans = messagebox.askyesno(
            "สำเร็จสมบูรณ์ 🎉",
            f"สร้างและลงนามใบรับรองเสร็จเรียบร้อยแล้ว!\n\nไฟล์: {os.path.basename(final_pdf)}\n\nต้องการเปิดดูไฟล์ PDF ตอนนี้เลยหรือไม่?",
        )
        if ans:
            self._open_file(final_pdf)

    def _open_output_folder(self):
        target = self.engine.final_pdf_path or self.engine.working_excel_path or os.path.abspath("Cert")
        folder = os.path.dirname(target) if os.path.isfile(target) else target
        self._open_file(folder)

    def _open_file(self, path: str):
        if not os.path.exists(path):
            return
        os_name = platform.system()
        if os_name == "Windows":
            os.startfile(path)
        elif os_name == "Darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])


def launch():
    """ฟังก์ชันเปิดโปรแกรม GUI"""
    app = CertificateApp()
    app.mainloop()


if __name__ == "__main__":
    launch()
