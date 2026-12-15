"""
cert_pipeline.excel_populator
คลาสสำหรับคัดลอกข้อมูลผลการวัดจากไฟล์ .mea ลงในชีท data1, data2, data3 ของ Excel Template
- เลือกเทมเพลตอัตโนมัติจากโฟลเดอร์ template/ (template1, template2, template3) ตามจำนวนค่า Volt ที่วัด
- รองรับการ Save As ไปยังไฟล์ใหม่เสมอ และป้องกันการเซฟทับไฟล์ template ต้นฉบับ
- รองรับทั้งไฟล์ .xls และ .xlsx พร้อมคงสูตรคำนวณและการจัดหน้าเดิมไว้ครบถ้วน
"""

import os
import sys
import shutil
import tempfile
import platform
import subprocess
from typing import Dict, Any, Optional, List, Tuple, Callable

import openpyxl

from .mea_reader import MeasurementReport, MeaBlock


def resolve_template_dir(template_dir: Optional[str] = None) -> str:
    """ค้นหาพาธโฟลเดอร์ template/ ที่ root ของโปรเจกต์"""
    if template_dir:
        return os.path.abspath(template_dir)

    curr = os.path.dirname(os.path.abspath(__file__))
    proj_root = os.path.dirname(curr)
    candidate = os.path.join(proj_root, "template")
    if os.path.isdir(candidate):
        return candidate

    alt = os.path.abspath("template")
    if os.path.isdir(alt):
        return alt

    return candidate


def resolve_template_path(volt_count: int, template_dir: Optional[str] = None) -> str:
    """
    เลือกไฟล์ template จากโฟลเดอร์ template/ ตามจำนวนค่า Volt ที่ทำการวัด
    - 1 ค่า Volt -> template1.xls (หรือ .xlsx)
    - 2 ค่า Volt -> template2.xls (หรือ .xlsx)
    - 3 ค่า Volt -> template3.xls (หรือ .xlsx)
    """
    if volt_count < 1:
        raise ValueError("❌ ไม่พบข้อมูลค่า Volt ที่วัดในไฟล์ .mea")

    t_dir = resolve_template_dir(template_dir)
    if not os.path.isdir(t_dir):
        raise FileNotFoundError(f"❌ ไม่พบโฟลเดอร์ template: {t_dir}")

    for ext in (".xls", ".xlsx"):
        candidate = os.path.join(t_dir, f"template{volt_count}{ext}")
        if os.path.exists(candidate):
            return os.path.abspath(candidate)

    available = sorted(
        f for f in os.listdir(t_dir)
        if f.lower().startswith("template") and f.lower().endswith((".xls", ".xlsx"))
    )
    raise FileNotFoundError(
        f"❌ ไม่พบไฟล์ template{volt_count}.xls/.xlsx ในโฟลเดอร์ {t_dir} "
        f"(ตรวจพบ {volt_count} ค่า Volt ที่ไม่ซ้ำกัน; เทมเพลตที่มี: {available})"
    )


def _norm_path(path: str) -> str:
    return os.path.normcase(os.path.realpath(os.path.abspath(path)))


def is_path_inside_dir(path: str, directory: str) -> bool:
    """ตรวจสอบว่า path อยู่ภายในโฟลเดอร์ directory หรือไม่"""
    try:
        common = os.path.commonpath([_norm_path(path), _norm_path(directory)])
        return common == _norm_path(directory)
    except ValueError:
        return False


def assert_safe_output_path(
    template_path: str,
    output_path: str,
    template_dir: Optional[str] = None,
) -> None:
    """
    ป้องกันการเซฟทับไฟล์ template ต้นฉบับ หรือเซฟทับไฟล์ใดๆ ในโฟลเดอร์ template/
    """
    norm_tpl = _norm_path(template_path)
    norm_out = _norm_path(output_path)

    if norm_out == norm_tpl:
        raise ValueError(
            f"❌ ห้ามเซฟทับไฟล์ Template ต้นฉบับ กรุณา Save As เป็นชื่อหรือตำแหน่งอื่น:\n{output_path}"
        )

    t_dir = resolve_template_dir(template_dir)
    if os.path.isdir(t_dir) and is_path_inside_dir(output_path, t_dir):
        raise ValueError(
            f"❌ ห้ามบันทึกไฟล์ผลลัพธ์ไว้ในโฟลเดอร์ template/ เพื่อป้องกันการเซฟทับต้นฉบับ:\n{output_path}"
        )


def resolve_target_data_sheets(
    ordered_blocks: List[MeaBlock],
    available_sheets: List[str],
    sheet_mapping: Optional[Dict[float, str]] = None,
) -> List[Tuple[str, MeaBlock]]:
    """
    จับคู่ MeaBlock ที่คัดเลือกแล้ว (เรียงตาม Volt น้อย -> มาก) เข้ากับชีทเป้าหมายในเทมเพลต:
    1. ถ้าระบุ sheet_mapping เอง -> ใช้ตามที่ระบุ
    2. มาตรฐานใหม่ (template1/2/3): ใช้ชีท data1, data2, data3 ตามลำดับ
    3. Fallback สำหรับเทมเพลตรุ่นเก่า: จับคู่ data{volt}V (เช่น data20V, data50V) หรือชีท data
    """
    lower_map = {s.lower().replace(" ", ""): s for s in available_sheets}
    assignments: List[Tuple[str, MeaBlock]] = []

    for idx, block in enumerate(ordered_blocks, start=1):
        target_name: Optional[str] = None

        # 1. Explicit mapping
        if sheet_mapping and block.voltage in sheet_mapping:
            cand = sheet_mapping[block.voltage]
            if cand in available_sheets:
                target_name = cand

        # 2. มาตรฐานใหม่: data1, data2, data3
        if target_name is None:
            key = f"data{idx}"
            if key in lower_map:
                target_name = lower_map[key]

        # 3. Fallback: data20V / data_20V / 20V
        if target_name is None:
            volt = block.voltage
            volt_int = int(volt) if float(volt).is_integer() else volt
            for pat in (f"data{volt_int}v", f"data_{volt_int}v", f"{volt_int}v", f"data{volt}v"):
                if pat in lower_map:
                    target_name = lower_map[pat]
                    break

        # 4. Fallback กรณีมีค่าเดียวและมีชีท 'data'
        if target_name is None and len(ordered_blocks) == 1 and "data" in lower_map:
            target_name = lower_map["data"]

        if target_name is None:
            raise ValueError(
                f"❌ ไม่พบชีทปลายทางสำหรับข้อมูลชุดที่ {idx} (Volt {block.voltage:g} V) "
                f"คาดหวังชีท 'data{idx}' แต่ชีทที่มีในไฟล์คือ: {available_sheets}"
            )

        assignments.append((target_name, block))

    return assignments


class ExcelPopulator:
    """
    คลาสสำหรับนำข้อมูลผลการวัดจาก .mea ที่ผ่านการคัดเลือก SD ต่ำสุดแล้ว
    ไปวางลงในชีท data1, data2, data3 ของ Excel Template และ Save As เป็นไฟล์ใหม่
    """

    def __init__(
        self,
        mapping_config: Optional[Dict[str, Any]] = None,
        template_dir: Optional[str] = None,
    ):
        self.mapping = mapping_config or {}
        self.template_dir = resolve_template_dir(template_dir)
        self.last_template_used: Optional[str] = None
        self.last_sheet_assignments: List[Tuple[str, MeaBlock]] = []

    def select_template_for_report(
        self,
        report: MeasurementReport,
        template_dir: Optional[str] = None,
    ) -> str:
        """เลือกเทมเพลต template1/2/3 อัตโนมัติตามจำนวนค่า Volt ที่ไม่ซ้ำกันใน report"""
        volt_count = report.unique_volt_count
        return resolve_template_path(volt_count, template_dir=template_dir or self.template_dir)

    def suggest_output_path(
        self,
        report: MeasurementReport,
        template_path: str,
        output_dir: Optional[str] = None,
    ) -> str:
        """สร้างชื่อไฟล์ Save As เริ่มต้นที่ปลอดภัย (ไม่ซ้ำและไม่อยู่ในโฟลเดอร์ template/)"""
        t_dir = self.template_dir
        tpl_ext = os.path.splitext(template_path)[1] or ".xls"
        tpl_stem = os.path.splitext(os.path.basename(template_path))[0]

        mea_dir = os.path.dirname(os.path.abspath(report.file_path)) if report.file_path else os.getcwd()
        mea_stem = os.path.splitext(os.path.basename(report.file_path))[0] if report.file_path else "measurement"

        if output_dir is None:
            # หลีกเลี่ยงโฟลเดอร์ template/ เสมอ
            if os.path.isdir(t_dir) and is_path_inside_dir(mea_dir, t_dir):
                output_dir = os.path.abspath("Cert")
            else:
                output_dir = mea_dir

        output_dir = os.path.abspath(output_dir)
        if os.path.isdir(t_dir) and is_path_inside_dir(output_dir, t_dir):
            output_dir = os.path.abspath("Cert")

        return os.path.join(output_dir, f"{mea_stem}_{tpl_stem}{tpl_ext}")

    def populate(
        self,
        report: MeasurementReport,
        template_path: Optional[str] = None,
        output_path: Optional[str] = None,
        template_dir: Optional[str] = None,
        sheet_mapping: Optional[Dict[float, str]] = None,
        log_callback: Optional[Callable[[str], None]] = None,
    ) -> str:
        """
        คัดลอกบล็อกผลการวัดที่คัดเลือกแล้ว (SD ต่ำสุดต่อ Volt) ลงในชีท data1, data2, data3
        ของเทมเพลต และบันทึกแบบ Save As ไปยัง output_path (ไม่เซฟทับ template)

        Args:
            report: ข้อมูลที่สกัดได้จาก .mea (มี selected_blocks พร้อมแล้ว)
            template_path: พาธไฟล์เทมเพลต (หากเป็น None จะเลือก template1/2/3 อัตโนมัติตามจำนวน Volt)
            output_path: พาธไฟล์ผลลัพธ์สำหรับ Save As (ต้องไม่ใช่ไฟล์ template)
            template_dir: โฟลเดอร์เก็บ template1/2/3 (optional)
            sheet_mapping: กำหนดชีทเป้าหมายเอง {voltage: sheet_name} (optional)
            log_callback: ฟังก์ชันแสดง log (optional)

        Returns:
            พาธไฟล์ Excel ผลลัพธ์ที่บันทึกเสร็จสิ้น
        """
        def log(msg: str):
            if log_callback:
                log_callback(msg)
            print(msg)

        ordered_blocks = report.ordered_selected_blocks
        if not ordered_blocks:
            raise ValueError("❌ ไม่พบบล็อกผลการวัดที่ใช้งานได้ในไฟล์ .mea")

        # 1. เลือก Template อัตโนมัติถ้าไม่ได้ระบุมา
        effective_tdir = template_dir or self.template_dir
        if not template_path:
            template_path = self.select_template_for_report(report, template_dir=effective_tdir)
            log(
                f"📑 เลือกเทมเพลตอัตโนมัติ: {os.path.basename(template_path)} "
                f"(ตรวจพบ {report.unique_volt_count} ค่า Volt: "
                f"{', '.join(f'{v:g}V' for v in report.selected_voltages)})"
            )
        else:
            template_path = os.path.abspath(template_path)
            if not os.path.exists(template_path):
                raise FileNotFoundError(f"❌ ไม่พบไฟล์เทมเพลต: {template_path}")

        self.last_template_used = template_path

        # 2. กำหนด output_path และตรวจสอบว่าไม่เซฟทับ template
        if not output_path:
            output_path = self.suggest_output_path(report, template_path)
        output_path = os.path.abspath(output_path)

        assert_safe_output_path(template_path, output_path, template_dir=effective_tdir)
        os.makedirs(os.path.dirname(output_path), exist_ok=True)

        # 3. ดำเนินการ copy ค่าจาก .mea ลงชีท data1..dataN แล้ว Save As
        tpl_ext = os.path.splitext(template_path)[1].lower()
        out_ext = os.path.splitext(output_path)[1].lower()

        if self._can_use_xlwings():
            self._populate_with_xlwings(
                template_path=template_path,
                output_path=output_path,
                ordered_blocks=ordered_blocks,
                sheet_mapping=sheet_mapping,
                log=log,
            )
        elif platform.system() == "Windows" and self._can_use_win32com():
            self._populate_with_win32com(
                template_path=template_path,
                output_path=output_path,
                ordered_blocks=ordered_blocks,
                sheet_mapping=sheet_mapping,
                log=log,
            )
        elif tpl_ext == ".xlsx" and out_ext == ".xlsx":
            self._populate_with_openpyxl(
                template_path=template_path,
                output_path=output_path,
                ordered_blocks=ordered_blocks,
                sheet_mapping=sheet_mapping,
                log=log,
            )
        else:
            raise RuntimeError(
                "❌ ไม่สามารถเปิดแก้ไขไฟล์เทมเพลต .xls ได้ เนื่องจากไม่พบ xlwings หรือ Microsoft Excel\n"
                "กรุณาติดตั้ง xlwings (pip install xlwings) และ Microsoft Excel บนเครื่อง"
            )

        return output_path

    @staticmethod
    def _can_use_xlwings() -> bool:
        try:
            import xlwings  # noqa: F401
            return True
        except ImportError:
            return False

    @staticmethod
    def _can_use_win32com() -> bool:
        try:
            import win32com.client  # noqa: F401
            return True
        except ImportError:
            return False

    def _populate_with_xlwings(
        self,
        template_path: str,
        output_path: str,
        ordered_blocks: List[MeaBlock],
        sheet_mapping: Optional[Dict[float, str]],
        log: Callable[[str], None],
    ) -> None:
        """
        คัดลอก template ไปยังไฟล์ปลายทาง (Save As) โดยไม่แตะต้องไฟล์ต้นฉบับ
        แล้วเปิดไฟล์ใหม่ผ่าน xlwings / Microsoft Excel เพื่อวางข้อมูลลงชีท data1, data2, data3
        """
        import xlwings as xw

        tpl_ext = os.path.splitext(template_path)[1].lower()
        out_ext = os.path.splitext(output_path)[1].lower()
        same_ext = tpl_ext == out_ext

        temp_copy_path: Optional[str] = None
        if same_ext:
            # คัดลอก template -> output_path ล่วงหน้า (Save As) เพื่อไม่แก้ไข template ต้นฉบับ
            if os.path.exists(output_path):
                os.remove(output_path)
            shutil.copy2(template_path, output_path)
            work_path = output_path
        else:
            # กรณีแปลงนามสกุล (เช่น .xls -> .xlsx): คัดลอกเป็นไฟล์ชั่วคราวก่อนแล้ว SaveAs เป็นนามสกุลปลายทาง
            fd, temp_copy_path = tempfile.mkstemp(suffix=tpl_ext, dir=os.path.dirname(output_path))
            os.close(fd)
            shutil.copy2(template_path, temp_copy_path)
            work_path = temp_copy_path

        app = None
        wb = None
        try:
            if sys.platform == "darwin":
                # บน macOS ใช้ AppleScript open POSIX file เพื่อหลีกเลี่ยงปัญหา Sandbox Permissions
                escaped_path = work_path.replace("\\", "\\\\").replace('"', '\\"')
                subprocess.run(
                    ["osascript", "-e", f'tell application "Microsoft Excel" to open POSIX file "{escaped_path}"'],
                    check=True,
                    capture_output=True,
                    text=True,
                )
                wb = self._find_open_xlwings_book(xw, work_path)
            else:
                app = xw.App(visible=False)
                app.display_alerts = False
                wb = app.books.open(work_path, update_links=False)

            available_sheets = [s.name for s in wb.sheets]
            assignments = resolve_target_data_sheets(ordered_blocks, available_sheets, sheet_mapping)
            self.last_sheet_assignments = assignments

            for target_sheet_name, block in assignments:
                ws = wb.sheets[target_sheet_name]
                matrix = block.to_excel_matrix()
                # ล้างข้อมูลเก่าในชีท data ก่อนวางข้อมูลใหม่ (ไม่ลบชีท สูตรใน Mean/Cert ยังคงเดิม)
                ws.clear_contents()
                ws.range("A1").value = matrix
                log(
                    f"   ✅ [Volt {block.voltage:g} V | Block {block.block_index} | SD={block.get_sd_value():.6g}] "
                    f"➔ คัดลอกลงชีท '{target_sheet_name}' ({len(matrix)} แถว)"
                )

            if same_ext:
                wb.save()
            else:
                if os.path.exists(output_path):
                    os.remove(output_path)
                wb.save(output_path)

            wb.close()
            wb = None
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass
            if app is not None:
                try:
                    app.quit()
                except Exception:
                    pass
            if temp_copy_path and os.path.exists(temp_copy_path):
                try:
                    os.remove(temp_copy_path)
                except OSError:
                    pass

    @staticmethod
    def _find_open_xlwings_book(xw_module, target_path: str):
        norm_target = _norm_path(target_path)
        base_target = os.path.basename(target_path)
        for book in xw_module.books:
            try:
                if _norm_path(book.fullname) == norm_target:
                    return book
            except Exception:
                pass
        return xw_module.books[base_target]

    def _populate_with_win32com(
        self,
        template_path: str,
        output_path: str,
        ordered_blocks: List[MeaBlock],
        sheet_mapping: Optional[Dict[float, str]],
        log: Callable[[str], None],
    ) -> None:
        """กรอกข้อมูลลงชีท data1..dataN ผ่าน win32com (Windows) โดยเปิด template แบบ ReadOnly แล้ว SaveAs"""
        import win32com.client

        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = None
        try:
            wb = excel.Workbooks.Open(template_path, UpdateLinks=0, ReadOnly=True)
            available_sheets = [wb.Sheets(i).Name for i in range(1, wb.Sheets.Count + 1)]
            assignments = resolve_target_data_sheets(ordered_blocks, available_sheets, sheet_mapping)
            self.last_sheet_assignments = assignments

            for target_sheet_name, block in assignments:
                ws = wb.Sheets(target_sheet_name)
                ws.UsedRange.ClearContents()
                matrix = block.to_excel_matrix()
                num_rows = len(matrix)
                num_cols = len(matrix[0]) if num_rows else 1
                ws.Range(ws.Cells(1, 1), ws.Cells(num_rows, num_cols)).Value = matrix
                log(
                    f"   ✅ [Volt {block.voltage:g} V | Block {block.block_index} | SD={block.get_sd_value():.6g}] "
                    f"➔ คัดลอกลงชีท '{target_sheet_name}' ({num_rows} แถว)"
                )

            out_ext = os.path.splitext(output_path)[1].lower()
            file_format = 56 if out_ext == ".xls" else 51  # 56=xlExcel8 (.xls), 51=xlOpenXMLWorkbook (.xlsx)
            if os.path.exists(output_path):
                os.remove(output_path)
            wb.SaveAs(output_path, FileFormat=file_format)
        finally:
            if wb is not None:
                wb.Close(SaveChanges=False)
            excel.Quit()

    def _populate_with_openpyxl(
        self,
        template_path: str,
        output_path: str,
        ordered_blocks: List[MeaBlock],
        sheet_mapping: Optional[Dict[float, str]],
        log: Callable[[str], None],
    ) -> None:
        """Fallback สำหรับไฟล์ .xlsx ด้วย openpyxl (ไม่เซฟทับ template)"""
        wb = openpyxl.load_workbook(template_path)
        available_sheets = list(wb.sheetnames)
        assignments = resolve_target_data_sheets(ordered_blocks, available_sheets, sheet_mapping)
        self.last_sheet_assignments = assignments

        for target_sheet_name, block in assignments:
            ws = wb[target_sheet_name]
            # ล้างค่าเดิมในชีท data
            for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
                for cell in row:
                    cell.value = None

            matrix = block.to_excel_matrix()
            for r_idx, row_vals in enumerate(matrix, start=1):
                for c_idx, val in enumerate(row_vals, start=1):
                    ws.cell(row=r_idx, column=c_idx, value=val if val != "" else None)

            log(
                f"   ✅ [Volt {block.voltage:g} V | Block {block.block_index} | SD={block.get_sd_value():.6g}] "
                f"➔ คัดลอกลงชีท '{target_sheet_name}' ({len(matrix)} แถว)"
            )

        wb.save(output_path)
        wb.close()

    @staticmethod
    def open_in_excel(file_path: str):
        """
        เปิดไฟล์ Excel ขึ้นมาบนหน้าจอของผู้ใช้โดยอัตโนมัติ
        เพื่อให้ผู้ใช้สามารถตรวจสอบความถูกต้องและกดบันทึก (Ctrl+S) ได้ทันที
        """
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์ที่จะเปิด: {file_path}")

        current_os = platform.system()
        try:
            if current_os == "Darwin":  # macOS
                subprocess.Popen(["open", file_path])
            elif current_os == "Windows":  # Windows
                os.startfile(file_path)
            else:  # Linux
                subprocess.Popen(["xdg-open", file_path])
            print(f"🖥️  เปิดไฟล์ Excel ให้ตรวจสอบบนหน้าจอเรียบร้อย: {file_path}")
        except Exception as e:
            print(f"⚠️ ไม่สามารถสั่งเปิด Excel อัตโนมัติได้: {e}")
            print(f"   กรุณาเปิดไฟล์ด้วยตนเองที่: {file_path}")
