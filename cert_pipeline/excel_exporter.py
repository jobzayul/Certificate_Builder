"""
cert_pipeline.excel_exporter
คลาสสำหรับแปลงและส่งออก Sheet ในไฟล์ Excel (.xls / .xlsx) เป็นไฟล์ PDF
รองรับทั้ง macOS (Microsoft Excel ผ่าน xlwings + Sandbox staging), Windows (win32com / xlwings)
และ LibreOffice โดยไม่สร้างหน้าเปล่าหลอกเมื่อเกิดข้อผิดพลาด
"""

import os
import sys
import uuid
import shutil
import struct
import tempfile
import platform
import subprocess
from typing import List, Union, Optional

import openpyxl
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.colors import HexColor


class ExcelToPdfExporter:
    """
    คลาสสำหรับสั่ง Microsoft Excel หรือระบบที่เกี่ยวข้อง
    เพื่อ Export Sheet ที่ต้องการออกมาเป็นไฟล์ PDF
    """

    def __init__(self):
        self.os_type = platform.system()

    def export_sheets(
        self,
        excel_path: str,
        sheets: Optional[Union[List[Union[str, int]], str, int]] = None,
        output_dir: Optional[str] = None,
        combine_into_one: bool = False,
    ) -> List[str]:
        """
        แปลง Sheet ใน Excel ออกมาเป็น PDF (อาจได้ 1 ถึงหลายไฟล์)

        Args:
            excel_path: พาธไฟล์ Excel (.xls หรือ .xlsx)
            sheets: Sheet ที่ต้องการ เช่น ["Cert-1", "Cert-2"] หรือ [1, 2] หรือ None (ทุก sheet)
            output_dir: โฟลเดอร์ปลายทางสำหรับเก็บ PDF
            combine_into_one: รวมทุก sheet ที่เลือกเป็นไฟล์ PDF เดียวกันเลยหรือไม่ (default: False)

        Returns:
            List ของพาธไฟล์ PDF ที่สร้างขึ้น
        """
        if not os.path.exists(excel_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์ Excel: {excel_path}")

        excel_path = os.path.abspath(excel_path)
        if output_dir is None:
            output_dir = os.path.dirname(excel_path)
        output_dir = os.path.abspath(output_dir)
        os.makedirs(output_dir, exist_ok=True)

        # อ่านรายชื่อ sheet ทั้งหมด (รองรับทั้ง .xls และ .xlsx)
        all_sheets = self.get_sheet_names(excel_path)
        target_sheets = self._resolve_sheet_names(sheets, all_sheets)

        generated_pdfs: List[str] = []
        last_error: Optional[str] = None

        if self.os_type == "Windows":
            generated_pdfs, last_error = self._export_windows(
                excel_path, target_sheets, output_dir, combine_into_one
            )
        elif self.os_type == "Darwin":
            generated_pdfs, last_error = self._export_mac(
                excel_path, target_sheets, output_dir, combine_into_one
            )
        else:
            generated_pdfs = self._export_libreoffice_fallback(
                excel_path, target_sheets, output_dir
            )

        # Fallback: ใช้ LibreOffice ถ้า MS Excel ไม่สามารถส่งออกได้
        if not generated_pdfs:
            generated_pdfs = self._export_libreoffice_fallback(
                excel_path, target_sheets, output_dir
            )

        # Fallback ขั้นสุดท้ายเฉพาะ .xlsx ที่อ่านเนื้อหาจริงได้ (ห้ามสร้างหน้าว่างเปล่าสำหรับ .xls)
        if not generated_pdfs and excel_path.lower().endswith(".xlsx"):
            generated_pdfs = self._export_fallback_reportlab_xlsx(
                excel_path, target_sheets, output_dir
            )

        if not generated_pdfs:
            detail = f"\nรายละเอียด: {last_error}" if last_error else ""
            raise RuntimeError(
                f"❌ ไม่สามารถส่งออก Sheet {target_sheets} จากไฟล์ '{os.path.basename(excel_path)}' เป็น PDF ได้{detail}\n"
                "กรุณาตรวจสอบว่า Microsoft Excel เปิดใช้งานได้ปกติและไม่มีหน้าต่างแจ้งเตือนค้างอยู่"
            )

        return generated_pdfs

    def get_sheet_names(self, excel_path: str) -> List[str]:
        """อ่านรายชื่อ Sheet ทั้งหมดในไฟล์ (รองรับทั้ง .xlsx และ .xls)"""
        if excel_path.lower().endswith(".xls"):
            xls_names = self._read_xls_sheet_names(excel_path)
            if xls_names:
                return xls_names

        try:
            wb = openpyxl.load_workbook(excel_path, read_only=True)
            names = list(wb.sheetnames)
            wb.close()
            if names:
                return names
        except Exception:
            pass

        xls_names = self._read_xls_sheet_names(excel_path)
        return xls_names if xls_names else ["Sheet1"]

    @staticmethod
    def _read_xls_sheet_names(excel_path: str) -> List[str]:
        """อ่านรายชื่อ Sheet จากไฟล์ Excel .xls (OLE2/BIFF8) โดยไม่ต้องพึ่ง xlrd หรือเปิด Excel"""
        try:
            with open(excel_path, "rb") as f:
                data = f.read()

            if len(data) < 512 or data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
                return []

            sec_size = 1 << struct.unpack_from("<H", data, 30)[0]
            dir_start = struct.unpack_from("<i", data, 48)[0]
            difat = list(struct.unpack_from("<109i", data, 76))
            first_difat = struct.unpack_from("<i", data, 68)[0]

            seen_difat = set()
            cur_difat = first_difat
            entries_per_sec = sec_size // 4
            while cur_difat >= 0 and cur_difat not in seen_difat:
                seen_difat.add(cur_difat)
                off = (cur_difat + 1) * sec_size
                if off + sec_size > len(data):
                    break
                vals = struct.unpack_from(f"<{entries_per_sec}i", data, off)
                difat.extend(vals[:-1])
                cur_difat = vals[-1]

            fat: List[int] = []
            for s in difat:
                if s < 0:
                    continue
                off = (s + 1) * sec_size
                if off + sec_size <= len(data):
                    fat.extend(struct.unpack_from(f"<{entries_per_sec}i", data, off))

            def read_stream(start_sec: int) -> bytes:
                out = bytearray()
                s = start_sec
                seen = set()
                while s >= 0 and s not in seen:
                    seen.add(s)
                    off = (s + 1) * sec_size
                    if off + sec_size > len(data):
                        break
                    out.extend(data[off : off + sec_size])
                    s = fat[s] if s < len(fat) else -2
                return bytes(out)

            dir_bytes = read_stream(dir_start)
            wb_stream = None
            for i in range(0, len(dir_bytes), 128):
                entry = dir_bytes[i : i + 128]
                if len(entry) < 128:
                    break
                name_len = struct.unpack_from("<H", entry, 64)[0]
                if name_len < 2 or name_len > 64:
                    continue
                name = entry[: name_len - 2].decode("utf-16le", errors="ignore")
                if name.lower() in ("workbook", "book"):
                    start = struct.unpack_from("<i", entry, 116)[0]
                    size = struct.unpack_from("<I", entry, 120)[0]
                    wb_stream = read_stream(start)[:size]
                    break

            if not wb_stream:
                return []

            sheets: List[str] = []
            pos = 0
            while pos + 4 <= len(wb_stream):
                rec_id, rec_len = struct.unpack_from("<HH", wb_stream, pos)
                rec = wb_stream[pos + 4 : pos + 4 + rec_len]
                pos += 4 + rec_len
                if rec_id == 0x0085 and len(rec) >= 8:  # BOUNDSHEET
                    cch = rec[6]
                    flags = rec[7]
                    if flags & 1:
                        sname = rec[8 : 8 + cch * 2].decode("utf-16le", errors="ignore")
                    else:
                        sname = rec[8 : 8 + cch].decode("latin-1", errors="ignore")
                    if sname:
                        sheets.append(sname)
            return sheets
        except Exception:
            return []

    def _resolve_sheet_names(self, sheets, all_sheets: List[str]) -> List[str]:
        """
        แปลงอินพุต sheets (ชื่อชีท หรือลำดับตัวเลขเริ่มจาก 1) เป็น list ของชื่อ sheet จริง
        รองรับทั้ง:
          - None                  -> ทุก sheet
          - "Cert-1, Cert-2"      -> ["Cert-1", "Cert-2"]
          - "1, 2" หรือ ["1","2"] -> [all_sheets[0], all_sheets[1]] (ลำดับที่ 1 และ 2)
          - [1, 2] หรือ [7, 8]    -> ชีทลำดับที่ระบุ (1-indexed)
          - ผสมกัน เช่น ["Cert-1", "8"] หรือ [7, "Cert-2"]
        """
        if sheets is None:
            return all_sheets
        if isinstance(sheets, int):
            sheets = [sheets]
        elif isinstance(sheets, str):
            # รองรับกรณีส่งข้อความคั่นด้วยจุลภาคมาโดยตรง เช่น "1,2" หรือ "Cert-1, Cert-2"
            sheets = [part.strip() for part in sheets.split(",") if part.strip()]
            if not sheets:
                return all_sheets

        lower_lookup = {s.lower(): s for s in all_sheets}
        selected: List[str] = []
        not_found: List[str] = []

        def add_unique(name: str):
            if name not in selected:
                selected.append(name)

        for s in sheets:
            if isinstance(s, int):
                if 1 <= s <= len(all_sheets):
                    add_unique(all_sheets[s - 1])
                else:
                    not_found.append(str(s))
            elif isinstance(s, str):
                s_clean = s.strip()
                if not s_clean:
                    continue
                # 1) ตรวจชื่อตรงเป๊ะก่อน (เผื่อมีชีทที่ตั้งชื่อเป็นตัวเลขจริงๆ เช่น ชื่อชีท "1")
                if s_clean in all_sheets:
                    add_unique(s_clean)
                # 2) ตรวจชื่อแบบไม่สนตัวพิมพ์เล็ก-ใหญ่ (เช่น "cert-1" -> "Cert-1")
                elif s_clean.lower() in lower_lookup:
                    add_unique(lower_lookup[s_clean.lower()])
                # 3) ถ้าเป็นตัวเลขลำดับชีท เช่น "1", "2", "7", "8" (1-indexed)
                elif s_clean.isdigit():
                    idx = int(s_clean)
                    if 1 <= idx <= len(all_sheets):
                        add_unique(all_sheets[idx - 1])
                    else:
                        not_found.append(s_clean)
                else:
                    not_found.append(s_clean)

        if not selected:
            numbered_sheets = ", ".join(f"{i}:{name}" for i, name in enumerate(all_sheets, start=1))
            raise ValueError(
                f"❌ ไม่พบ Sheet ที่ระบุ: {not_found or list(sheets)}\n"
                f"ชีทที่มีในไฟล์นี้คือ (ลำดับ:ชื่อ): {numbered_sheets}"
            )

        return selected

    # =========================================================================
    # Windows Export (win32com / xlwings)
    # =========================================================================
    def _export_windows(
        self, excel_path: str, sheets: List[str], output_dir: str, combine_into_one: bool
    ):
        """ส่งออก PDF บน Windows ด้วย win32com (เปิด ReadOnly เพื่อไม่ชนไฟล์ที่ผู้ใช้เปิดอยู่)"""
        results: List[str] = []
        last_err: Optional[str] = None
        base_name = os.path.splitext(os.path.basename(excel_path))[0]

        try:
            import win32com.client
        except ImportError:
            return self._export_windows_xlwings(excel_path, sheets, output_dir, combine_into_one)

        excel = None
        wb = None
        try:
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False

            wb = excel.Workbooks.Open(excel_path, UpdateLinks=0, ReadOnly=True)

            if combine_into_one:
                pdf_path = os.path.join(output_dir, f"{base_name}_combined.pdf")
                wb.Sheets(sheets[0]).Select()
                for s in sheets[1:]:
                    wb.Sheets(s).Select(Replace=False)
                wb.ExportAsFixedFormat(0, pdf_path)
                if os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
                    results.append(pdf_path)
            else:
                for s_name in sheets:
                    pdf_path = os.path.join(output_dir, f"{base_name}_{s_name}.pdf")
                    ws = wb.Sheets(s_name)
                    ws.Select()
                    ws.ExportAsFixedFormat(0, pdf_path)
                    if os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
                        results.append(pdf_path)
        except Exception as e:
            last_err = f"win32com export error: {e}"
            print(f"⚠️ {last_err}")
        finally:
            if wb:
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
            if excel:
                try:
                    excel.Quit()
                except Exception:
                    pass

        return results, last_err

    def _export_windows_xlwings(
        self, excel_path: str, sheets: List[str], output_dir: str, combine_into_one: bool
    ):
        """Fallback บน Windows ด้วย xlwings"""
        results: List[str] = []
        last_err: Optional[str] = None
        base_name = os.path.splitext(os.path.basename(excel_path))[0]
        app = None
        wb = None
        try:
            import xlwings as xw

            app = xw.App(visible=False)
            app.display_alerts = False
            wb = app.books.open(excel_path, update_links=False, read_only=True)

            if combine_into_one:
                pdf_path = os.path.join(output_dir, f"{base_name}_combined.pdf")
                wb.to_pdf(pdf_path, include=sheets)
                if os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
                    results.append(pdf_path)
            else:
                for s_name in sheets:
                    pdf_path = os.path.join(output_dir, f"{base_name}_{s_name}.pdf")
                    wb.sheets[s_name].to_pdf(pdf_path)
                    if os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
                        results.append(pdf_path)
        except Exception as e:
            last_err = f"xlwings Windows export error: {e}"
            print(f"⚠️ {last_err}")
        finally:
            if wb:
                try:
                    wb.close()
                except Exception:
                    pass
            if app:
                try:
                    app.quit()
                except Exception:
                    pass
        return results, last_err

    # =========================================================================
    # macOS Export (xlwings + Microsoft Office Group Container staging)
    # =========================================================================
    @staticmethod
    def _get_mac_excel_staging_root() -> str:
        """
        เลือกโฟลเดอร์ชั่วคราวที่ Microsoft Excel บน macOS มีสิทธิ์อ่าน/เขียนอยู่แล้วภายใต้ App Sandbox
        เพื่อป้องกันหน้าต่าง Grant File Access ค้างเมื่อสั่ง Export PDF
        """
        candidates = [
            os.path.expanduser("~/Library/Group Containers/UBF8T346G9.Office"),
            os.path.expanduser("~/Library/Containers/com.microsoft.Excel/Data/tmp"),
            os.path.expanduser("~/Library/Containers/com.microsoft.Excel/Data/Documents"),
        ]
        for path in candidates:
            if os.path.isdir(path) and os.access(path, os.W_OK):
                return path
        return tempfile.gettempdir()

    def _export_mac(
        self, excel_path: str, sheets: List[str], output_dir: str, combine_into_one: bool
    ):
        """
        ส่งออก PDF บน macOS ด้วย Microsoft Excel ผ่าน xlwings:
        1. คัดลอกไฟล์ Excel ไปยังโฟลเดอร์ชั่วคราวใน Microsoft Office Group Container ด้วยชื่อเฉพาะ (ไม่ชนไฟล์ที่เปิดอยู่)
        2. เปิดไฟล์ชั่วคราวใน Excel ด้วย osascript POSIX file
        3. สั่ง Export เฉพาะ Sheet ที่ต้องการด้วย xlwings to_pdf() ลงในโฟลเดอร์ชั่วคราว (ไม่ติด Sandbox prompt)
        4. คัดลอกไฟล์ PDF ผลลัพธ์กลับมายัง output_dir และปิดเฉพาะไฟล์ชั่วคราวนั้น
        """
        results: List[str] = []
        last_err: Optional[str] = None
        base_name = os.path.splitext(os.path.basename(excel_path))[0]
        ext = os.path.splitext(excel_path)[1] or ".xls"

        staging_root = self._get_mac_excel_staging_root()
        work_tmp = tempfile.mkdtemp(prefix="cert_pdf_", dir=staging_root)
        uniq_name = f"exp_{uuid.uuid4().hex[:10]}{ext}"
        staged_excel = os.path.join(work_tmp, uniq_name)
        shutil.copy2(excel_path, staged_excel)

        wb = None
        try:
            import xlwings as xw

            escaped_path = staged_excel.replace("\\", "\\\\").replace('"', '\\"')
            open_res = subprocess.run(
                [
                    "osascript",
                    "-e",
                    f'tell application "Microsoft Excel" to open POSIX file "{escaped_path}"',
                ],
                capture_output=True,
                text=True,
                timeout=60,
            )
            if open_res.returncode != 0:
                raise RuntimeError(f"ไม่สามารถเปิดไฟล์ใน Microsoft Excel ได้: {open_res.stderr.strip()}")

            wb = xw.books[uniq_name]

            if combine_into_one:
                tmp_pdf = os.path.join(work_tmp, "combined.pdf")
                wb.to_pdf(tmp_pdf, include=sheets)
                if os.path.exists(tmp_pdf) and os.path.getsize(tmp_pdf) > 0:
                    final_pdf = os.path.join(output_dir, f"{base_name}_combined.pdf")
                    shutil.copy2(tmp_pdf, final_pdf)
                    results.append(final_pdf)
            else:
                wb_sheet_names = [s.name for s in wb.sheets]
                for idx, s_name in enumerate(sheets, start=1):
                    if s_name not in wb_sheet_names:
                        print(f"⚠️ ไม่พบ Sheet '{s_name}' ในไฟล์ Excel (Sheet ที่มี: {wb_sheet_names})")
                        continue
                    tmp_pdf = os.path.join(work_tmp, f"sheet_{idx}.pdf")
                    wb.sheets[s_name].to_pdf(tmp_pdf)
                    if os.path.exists(tmp_pdf) and os.path.getsize(tmp_pdf) > 0:
                        safe_sheet = s_name.replace("/", "_").replace("\\", "_")
                        final_pdf = os.path.join(output_dir, f"{base_name}_{safe_sheet}.pdf")
                        shutil.copy2(tmp_pdf, final_pdf)
                        results.append(final_pdf)
                    else:
                        last_err = f"Excel ไม่ได้สร้างไฟล์ PDF สำหรับ Sheet '{s_name}'"

            wb.close()
            wb = None
        except Exception as e:
            last_err = f"macOS Excel export error: {e}"
            print(f"⚠️ {last_err}")
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass
            shutil.rmtree(work_tmp, ignore_errors=True)

        return results, last_err

    # =========================================================================
    # LibreOffice Fallback
    # =========================================================================
    def _export_libreoffice_fallback(
        self, excel_path: str, sheets: List[str], output_dir: str
    ) -> List[str]:
        """สำรองด้วย LibreOffice กรณีเครื่องไม่มี MS Excel"""
        soffice = "soffice"
        if platform.system() == "Darwin":
            soffice = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
        elif platform.system() == "Windows":
            soffice = r"C:\Program Files\LibreOffice\program\soffice.exe"

        pdf_path = os.path.join(output_dir, os.path.splitext(os.path.basename(excel_path))[0] + ".pdf")
        if os.path.exists(soffice) or platform.system() == "Linux":
            try:
                cmd = [soffice, "--headless", "--convert-to", "pdf", "--outdir", output_dir, excel_path]
                subprocess.run(cmd, capture_output=True, timeout=60)
                if os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
                    return [pdf_path]
            except Exception:
                pass
        return []

    def _export_fallback_reportlab_xlsx(
        self, excel_path: str, sheets: List[str], output_dir: str
    ) -> List[str]:
        """
        ระบบสำรองสำหรับไฟล์ .xlsx เท่านั้น (เมื่อไม่มีทั้ง Excel และ LibreOffice)
        จะไม่สร้างหน้าเปล่าหลอกกรณีอ่านไฟล์ไม่ได้
        """
        results: List[str] = []
        base_name = os.path.splitext(os.path.basename(excel_path))[0]

        try:
            wb = openpyxl.load_workbook(excel_path, data_only=True)
        except Exception:
            return []

        target_names = [s for s in sheets if s in wb.sheetnames]
        if not target_names:
            wb.close()
            return []

        for s_name in target_names:
            ws = wb[s_name]
            rows_text = []
            for row in ws.iter_rows(values_only=True):
                if any(cell is not None for cell in row):
                    row_str = "    ".join(str(cell) for cell in row if cell is not None).strip()
                    if row_str:
                        rows_text.append(row_str)

            if not rows_text:
                continue

            pdf_path = os.path.join(output_dir, f"{base_name}_{s_name}.pdf")
            c = canvas.Canvas(pdf_path, pagesize=A4)
            c.setFillColor(HexColor("#0F172A"))
            y = 750
            for row_str in rows_text:
                c.setFont("Helvetica", 9)
                c.drawString(60, y, row_str[:110])
                y -= 16
                if y < 80:
                    c.showPage()
                    y = 760
            c.save()
            if os.path.exists(pdf_path):
                results.append(pdf_path)

        wb.close()
        return results
