"""
cert_pipeline.pipeline_engine
ตัวควบคุมการทำงานทั้งกระบวนการ (Orchestrator)
รองรับ:
1. การอ่านไฟล์ .mea ตรวจสอบค่า Volt ที่วัดซ้ำ และคัดเลือกบล็อกที่ Standard Deviation น้อยที่สุด
2. การเลือกเทมเพลตอัตโนมัติจากโฟลเดอร์ template/ (template1, template2, template3) ตามจำนวนค่า Volt ที่วัด
3. การคัดลอกข้อมูลจาก .mea ลงในชีท data1, data2, data3 และ Save As เป็นไฟล์ใหม่เสมอ (ไม่เซฟทับ template)
4. การตั้งค่า Default Sheet สำหรับแปลง PDF เป็น ["Cert-1", "Cert-2"] และให้ผู้ใช้ตั้งค่า Default ของตัวเองได้
5. การทำงานแบบอิสระและการทำงานรวดเดียวจบ (Full Pipeline)
"""

import os
import shutil
from typing import Optional, List, Dict, Any, Callable, Tuple, Union

from .config_manager import UserSettingsManager, normalize_sheet_list
from .mea_reader import MeaDataReader, MeasurementReport
from .excel_populator import ExcelPopulator, resolve_template_path, resolve_template_dir
from .excel_exporter import ExcelToPdfExporter
from .pdf_composer import PDFComposer
from .pdf_signer import DigitalSignatureManager


def resolve_background_paths(cert_type: str = "iso17025", materials_dir: Optional[str] = None) -> Tuple[str, str]:
    """
    ค้นหาพาธไฟล์พื้นหลังหน้าปกและเนื้อหาอัตโนมัติจากโฟลเดอร์ materials/
    - cert_type = 'iso17025' -> cover_Main.pdf
    - cert_type = 'cipm'      -> cover_CIPM.pdf
    - body                   -> BG_body.pdf
    """
    if materials_dir is None:
        curr = os.path.dirname(os.path.abspath(__file__))
        proj_root = os.path.dirname(curr)
        materials_dir = os.path.join(proj_root, "materials")

    cert_type = cert_type.lower().strip()
    if "cipm" in cert_type:
        cover_name = "cover_CIPM.pdf"
    else:
        cover_name = "cover_Main.pdf"

    cover_path = os.path.join(materials_dir, cover_name)
    body_path = os.path.join(materials_dir, "BG_body.pdf")

    if not os.path.exists(cover_path):
        alt = os.path.abspath(f"materials/{cover_name}")
        if os.path.exists(alt):
            cover_path = alt

    if not os.path.exists(body_path):
        alt_body = os.path.abspath("materials/BG_body.pdf")
        if os.path.exists(alt_body):
            body_path = alt_body

    return cover_path, body_path


class CertificatePipelineEngine:
    """
    คลาสศูนย์กลางควบคุมกระบวนการสร้างและลงนามใบรับรอง
    """

    def __init__(
        self,
        mapping_config: Optional[Dict[str, Any]] = None,
        template_dir: Optional[str] = None,
        settings_path: Optional[str] = None,
    ):
        self.settings = UserSettingsManager(settings_path=settings_path)
        self.template_dir = resolve_template_dir(template_dir)
        self.reader = MeaDataReader()
        self.populator = ExcelPopulator(mapping_config=mapping_config, template_dir=self.template_dir)
        self.exporter = ExcelToPdfExporter()
        self.composer = PDFComposer()
        self.signer = DigitalSignatureManager()

        self.current_report: Optional[MeasurementReport] = None
        self.working_excel_path: Optional[str] = None
        self.final_pdf_path: Optional[str] = None

    # -------------------------------------------------------------------------
    # การจัดการค่า Default Sheet สำหรับแปลง PDF
    # -------------------------------------------------------------------------
    def get_default_pdf_sheets(self) -> List[str]:
        """คืนค่ารายชื่อ Sheet Default สำหรับแปลง PDF (ค่ามาตรฐาน: ['Cert-1', 'Cert-2'])"""
        return self.settings.get_default_pdf_sheets()

    def set_default_pdf_sheets(self, sheets: Union[str, List[str]]) -> List[str]:
        """บันทึกค่า Default Sheet สำหรับแปลง PDF ตามที่ผู้ใช้กำหนด"""
        return self.settings.set_default_pdf_sheets(sheets)

    def reset_default_pdf_sheets(self) -> List[str]:
        """คืนค่า Default Sheet กลับเป็น ['Cert-1', 'Cert-2']"""
        return self.settings.reset_default_pdf_sheets()

    # -------------------------------------------------------------------------
    # วิเคราะห์ไฟล์ .mea และเลือกเทมเพลตล่วงหน้า
    # -------------------------------------------------------------------------
    def inspect_mea(
        self,
        mea_path: str,
        sd_criterion: str = "ratio_sd",
        template_dir: Optional[str] = None,
    ) -> Tuple[MeasurementReport, str]:
        """
        อ่านไฟล์ .mea, คัดกรอง Volt ซ้ำโดยเลือก SD ต่ำสุด,
        และค้นหาเทมเพลต (template1/2/3) ที่ตรงกับจำนวนค่า Volt ที่วัด
        """
        report = self.reader.read_file(mea_path, sd_criterion=sd_criterion)
        tpl_path = resolve_template_path(
            report.unique_volt_count,
            template_dir=template_dir or self.template_dir,
        )
        return report, tpl_path

    # -------------------------------------------------------------------------
    # ขั้นตอนที่ 1: .mea -> คัดเลือก SD ต่ำสุด -> เลือก template1/2/3 -> data1..3 -> Save As
    # -------------------------------------------------------------------------
    def run_phase1_populate_and_review(
        self,
        mea_path: str,
        template_path: Optional[str] = None,
        output_path: Optional[str] = None,
        output_dir: Optional[str] = None,
        template_dir: Optional[str] = None,
        sd_criterion: str = "ratio_sd",
        auto_open: bool = True,
        log_callback: Optional[Callable[[str], None]] = None,
    ) -> str:
        """
        ขั้นตอนที่ 1:
        1. อ่านไฟล์ .mea และตรวจสอบการวัด Volt ซ้ำ
        2. เลือกเฉพาะข้อมูลที่มี Standard Deviation น้อยที่สุดสำหรับแต่ละค่า Volt
        3. เลือกเทมเพลตอัตโนมัติ (template1, template2, template3) จากจำนวนค่า Volt ที่วัด (หากไม่ระบุ template_path)
        4. คัดลอกค่าจาก .mea ไปวางลงชีท data1, data2, data3 และ Save As เป็นไฟล์ใหม่ (ไม่เซฟทับ template)
        5. เปิดไฟล์ Excel ให้ตรวจทาน
        """
        def log(msg: str):
            if log_callback:
                log_callback(msg)
            print(msg)

        log("🚀 เริ่มต้นขั้นตอนที่ 1: วิเคราะห์ไฟล์ .mea, คัดเลือกค่า SD ต่ำสุด และกรอกลง Template Excel...")

        if not os.path.exists(mea_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์ผลการวัด: {mea_path}")

        # 1. อ่านไฟล์ .mea และคัดกรองบล็อกที่ SD น้อยที่สุด
        log(f"📖 กำลังอ่านไฟล์ผลการวัด: {os.path.basename(mea_path)}")
        self.current_report = self.reader.read_file(mea_path, sd_criterion=sd_criterion)
        report = self.current_report

        log(f"   • ตรวจพบเครื่องมือ: {report.instrument or 'N/A'}")
        log(f"   • วันที่/เวลา: {report.timestamp_str or 'N/A'}")
        log(f"   • จำนวนบล็อกทั้งหมดในไฟล์: {report.run_count} บล็อก")
        log(
            f"   • จำนวนค่า Volt ที่ไม่ซ้ำกัน: {report.unique_volt_count} ค่า "
            f"({', '.join(f'{v:g} V' for v in report.selected_voltages)})"
        )

        # แสดงรายละเอียดการตรวจจับ Volt ซ้ำและการเลือก SD น้อยที่สุด
        log("🔎 ผลการตรวจสอบค่า Volt ซ้ำและคัดเลือก Standard Deviation น้อยที่สุด:")
        for rec in report.selection_summary:
            mark = "⭐ [เลือก]" if rec["is_selected"] else "   [ข้าม ]"
            dup = f"วัดซ้ำ {rec['duplicate_count']} ครั้ง" if rec["is_duplicate"] else "วัดครั้งเดียว"
            log(
                f"   {mark} Block {rec['block_index']:2d} ({rec['voltage']:g} V) | "
                f"{dup} | SD Ratio={rec['ratio_sd']:.6g}, SD Rx={rec['rx_sd']:.6g} ➔ {rec['reason']}"
            )

        # 2. เลือกเทมเพลตอัตโนมัติ (template1/2/3) ถ้าไม่ได้ระบุมา
        effective_tdir = template_dir or self.template_dir
        if template_path:
            chosen_template = os.path.abspath(template_path)
            if not os.path.exists(chosen_template):
                raise FileNotFoundError(f"❌ ไม่พบไฟล์เทมเพลต: {chosen_template}")
            log(f"📑 ใช้ไฟล์เทมเพลตที่ผู้ใช้ระบุ: {os.path.basename(chosen_template)}")
        else:
            chosen_template = resolve_template_path(report.unique_volt_count, template_dir=effective_tdir)
            log(
                f"📑 เลือกเทมเพลตอัตโนมัติตามจำนวน Volt ({report.unique_volt_count} ค่า): "
                f"{os.path.basename(chosen_template)}"
            )

        # 3. กำหนดพาธ Save As (ไม่เซฟทับ template เด็ดขาด)
        if output_path:
            target_excel = os.path.abspath(output_path)
        else:
            target_excel = self.populator.suggest_output_path(
                report=report,
                template_path=chosen_template,
                output_dir=output_dir,
            )

        log("📝 กำลังคัดลอกข้อมูลจาก .mea ลงชีท data1..dataN และบันทึกแบบ Save As...")
        self.working_excel_path = self.populator.populate(
            report=report,
            template_path=chosen_template,
            output_path=target_excel,
            template_dir=effective_tdir,
            log_callback=log,
        )
        log(f"✅ บันทึกไฟล์ใหม่ (Save As) เรียบร้อย (ไม่ได้เซฟทับ Template):\n   👉 {self.working_excel_path}")

        # 4. เปิดไฟล์ Excel ขึ้นมาบนหน้าจอ
        if auto_open:
            log("🖥️  เปิดไฟล์ Excel ขึ้นมาบนหน้าจอเพื่อตรวจทาน...")
            self.populator.open_in_excel(self.working_excel_path)
            log("💡 คุณสามารถตรวจเช็คตัวเลขใน Excel หรือกดแปลงเป็น PDF ได้ทันที")

        return self.working_excel_path

    # -------------------------------------------------------------------------
    # ขั้นตอนที่ 2: Excel -> PDF (ใช้ Default Sheet = Cert-1, Cert-2 หรือค่าของผู้ใช้) -> BG -> Sign
    # -------------------------------------------------------------------------
    def run_phase2_export_and_sign(
        self,
        excel_path: Optional[str] = None,
        sheets: Optional[Union[List[str], str]] = None,
        use_all_sheets: bool = False,
        cert_type: str = "iso17025",
        fit_percent: float = 100.0,
        pfx_path: Optional[str] = None,
        pfx_password: Optional[str] = None,
        output_pdf_path: Optional[str] = None,
        signer_title: str = "Authorized Signature",
        signer_name: Optional[str] = None,
        log_callback: Optional[Callable[[str], None]] = None,
    ) -> str:
        """
        ขั้นตอนที่ 2 (สามารถเรียกใช้งานเดี่ยวๆ ได้ทันที):
        1. นำไฟล์ Excel มาแปลง Sheet เป็น PDF (ค่า Default คือ Cert-1, Cert-2 หรือค่าที่ผู้ใช้ตั้งไว้)
        2. ใส่พื้นหลังแยกหน้าปก (ISO/IEC 17025 หรือ CIPM) และเนื้อหา (BG_body) อัตโนมัติ
        3. รวมไฟล์ PDF เข้าด้วยกัน
        4. วางกรอบพื้นที่ลงนามดิจิทัล
        5. ลงนามด้วย Certificate PKCS#12 (.pfx / .p12)
        """
        def log(msg: str):
            if log_callback:
                log_callback(msg)
            print(msg)

        target_excel = excel_path or self.working_excel_path
        if not target_excel or not os.path.exists(target_excel):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์ Excel ที่จะนำมาประมวลผล: {target_excel}")

        # กำหนดรายชื่อ Sheet ที่จะ Export (ใช้ Default ของผู้ใช้เมื่อไม่ระบุ)
        if use_all_sheets:
            effective_sheets: Optional[List[str]] = None
        elif sheets is None:
            effective_sheets = self.get_default_pdf_sheets()
        else:
            parsed = normalize_sheet_list(sheets)
            effective_sheets = parsed if parsed else self.get_default_pdf_sheets()

        log("\n🚀 เริ่มต้นแปลงไฟล์ Excel ➔ PDF พร้อมใส่พื้นหลังและลงนาม...")
        work_dir = os.path.dirname(os.path.abspath(target_excel))
        base_name = os.path.splitext(os.path.basename(target_excel))[0]

        # หาไฟล์พื้นหลังหน้าปกและเนื้อหาอัตโนมัติจาก materials/
        cover_bg, body_bg = resolve_background_paths(cert_type)
        log(f"🎨 เลือกพื้นหลังอัตโนมัติสำหรับรูปแบบ: {cert_type.upper()}")
        log(f"   • หน้าปก: {os.path.basename(cover_bg)}")
        log(f"   • เนื้อหา: {os.path.basename(body_bg)}")

        # Export sheets เป็น PDF (แสดงชื่อชีทจริงที่แปลงแล้วให้เห็นใน log กรณีผู้ใช้กรอกเป็นเลขลำดับ เช่น 1,2)
        all_sheet_names = self.exporter.get_sheet_names(target_excel)
        resolved_preview = (
            all_sheet_names
            if effective_sheets is None
            else self.exporter._resolve_sheet_names(effective_sheets, all_sheet_names)
        )
        if effective_sheets is not None and resolved_preview != effective_sheets:
            log(f"📄 กำลังสั่ง Excel Export Sheet: {effective_sheets} ➔ {resolved_preview}...")
        else:
            log(f"📄 กำลังสั่ง Excel Export Sheet: {resolved_preview}...")
        exported_pdfs = self.exporter.export_sheets(
            excel_path=target_excel,
            sheets=effective_sheets,
            output_dir=work_dir,
            combine_into_one=False,
        )

        if not exported_pdfs:
            raise RuntimeError("❌ ไม่สามารถแปลง Sheet ใน Excel เป็น PDF ได้")

        log(f"   • ได้ไฟล์ PDF ทั้งหมด {len(exported_pdfs)} ไฟล์")

        # รวม PDF เข้าเป็นเล่มเดียว (ถ้ามีหลาย Sheet)
        if len(exported_pdfs) > 1:
            raw_merged_pdf = os.path.join(work_dir, f"{base_name}_RawMerged.pdf")
            log("📚 รวม Sheet ทั้งหมดเข้าเป็นเอกสารเดียว...")
            self.composer.combine(exported_pdfs, output_path=raw_merged_pdf, add_bookmarks=True)
            doc_for_bg = raw_merged_pdf
        else:
            doc_for_bg = exported_pdfs[0]

        # ใส่พื้นหลังแยกหน้าปก (หน้า 1) และเนื้อหา (หน้า 2+)
        log(f"🎨 กำลังใส่พื้นหลัง (หน้าแรก = หน้าปก, หน้า 2+ = เนื้อหา, Fit: {fit_percent}%)...")
        bg_applied_pdf = os.path.join(work_dir, f"{base_name}_WithBG.pdf")
        self.composer.add_certificate_backgrounds(
            input_path=doc_for_bg,
            cover_bg_path=cover_bg,
            body_bg_path=body_bg,
            output_path=bg_applied_pdf,
            fit_percent=fit_percent,
            fit_mode="contain",
            align="center",
            over=False,
        )

        # วางกรอบพื้นที่ลงนามดิจิทัล 2 ช่องบนหน้าแรก (หน้าปก) เสมอ:
        # 1) Performed_by (ช่อง Performed by / Person in charge)
        # 2) Approved_by  (ช่อง Approved by / Authorized Signatory + ตั้งค่าล็อกอ่านได้อย่างเดียวเมื่อลงนามแล้ว)
        log("✍️  วางกรอบพื้นที่ลงนามดิจิทัล 2 ช่องบนหน้าแรก (Performed by & Approved by [Read-Only Lock])...")
        ready_to_sign_pdf = os.path.join(work_dir, f"{base_name}_ReadyToSign.pdf")
        self.signer.add_certificate_signature_areas(
            input_path=bg_applied_pdf,
            output_path=ready_to_sign_pdf,
            page_number=0,
            approved_field_name="Approved_by",
            performed_field_name="Performed_by",
            lock_on_approve=True,
        )

        # ลงนามด้วย Certificate PKCS#12 (.pfx/.p12)
        if output_pdf_path is None:
            output_pdf_path = os.path.join(work_dir, f"{base_name}_Signed.pdf")

        if pfx_path and os.path.exists(pfx_path):
            log(f"🔏 กำลังลงนามดิจิทัลช่อง Approved_by (Read-Only Lock) ด้วย Certificate: {os.path.basename(pfx_path)}...")
            self.signer.sign_with_certificate(
                input_path=ready_to_sign_pdf,
                output_path=output_pdf_path,
                pfx_path=pfx_path,
                pfx_password=pfx_password,
                field_name="Approved_by",
                lock_document=True,
            )
            log("🏆 ลงนามดิจิทัลด้วย Certificate สำเร็จพร้อมล็อกไฟล์แบบอ่านได้อย่างเดียว (Valid in Adobe Acrobat)!")
        else:
            shutil.copy2(ready_to_sign_pdf, output_pdf_path)
            log("💡 สร้างเอกสารพร้อมช่องลงนาม 2 ช่องบนหน้าปกเรียบร้อย (Approved_by ตั้งค่าล็อก Read-Only หลังลงนามแล้ว)")

        self.final_pdf_path = output_pdf_path
        log(f"\n🎉 บันทึกไฟล์ผลลัพธ์สำเร็จ:\n   👉 {self.final_pdf_path}\n")
        return self.final_pdf_path

    # -------------------------------------------------------------------------
    # ทำงานรวดเดียวจบ (Full Pipeline)
    # -------------------------------------------------------------------------
    def run_full_pipeline(
        self,
        mea_path: str,
        template_path: Optional[str] = None,
        output_excel_path: Optional[str] = None,
        sheets: Optional[Union[List[str], str]] = None,
        use_all_sheets: bool = False,
        cert_type: str = "iso17025",
        fit_percent: float = 100.0,
        pfx_path: Optional[str] = None,
        pfx_password: Optional[str] = None,
        output_pdf_path: Optional[str] = None,
        sd_criterion: str = "ratio_sd",
        log_callback: Optional[Callable[[str], None]] = None,
    ) -> str:
        """
        ทำงานครบวงจรรวดเดียว (.mea -> เลือก template1/2/3 + Save As -> PDF -> BG -> Sign)
        """
        work_excel = self.run_phase1_populate_and_review(
            mea_path=mea_path,
            template_path=template_path,
            output_path=output_excel_path,
            sd_criterion=sd_criterion,
            auto_open=False,
            log_callback=log_callback,
        )

        return self.run_phase2_export_and_sign(
            excel_path=work_excel,
            sheets=sheets,
            use_all_sheets=use_all_sheets,
            cert_type=cert_type,
            fit_percent=fit_percent,
            pfx_path=pfx_path,
            pfx_password=pfx_password,
            output_pdf_path=output_pdf_path,
            log_callback=log_callback,
        )
