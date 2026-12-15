"""
cert_pipeline.mea_reader
คลาสสำหรับอ่านไฟล์ผลการวัด .mea (MI 6000C Software Measurement Report)
รองรับการแบ่งบล็อกผลการวัด (108 บรรทัด/บล็อก), ตรวจสอบค่า Volt ที่วัดซ้ำ,
และคัดเลือกเฉพาะบล็อกที่มีค่า Standard Deviation น้อยที่สุดสำหรับแต่ละ Volt
"""

import os
import statistics
from dataclasses import dataclass, field
from typing import Dict, List, Any, Optional, Tuple


class MeaBlock:
    """คลาสเก็บข้อมูลของ 1 Block การวัด (ปกติ 108 บรรทัด)"""

    def __init__(self, block_index: int, raw_lines: List[str]):
        self.block_index = block_index
        self.raw_lines = raw_lines

        # สกัดข้อมูลพื้นฐานจากตำแหน่งบรรทัดมาตรฐานของ MI 6000C (.mea)
        self.instrument = self._get_line(12)
        self.timestamp = self._get_line(14)
        self.temperature = self._get_line(15)
        self.humidity = self._get_line(17)

        # ค่า Voltage อยู่ที่บรรทัดที่ 23 (1-indexed)
        self.voltage = self._parse_float(self._get_line(23), default=0.0)

        # ค่าทางสถิติที่เครื่องวัดคำนวณไว้
        self.ratio_mean = self._parse_float(self._get_line(96))
        self.ratio_sd = self._parse_float(self._get_line(97))   # SD Ratio (บรรทัด 97)
        self.rx_mean = self._parse_float(self._get_line(98))
        self.rx_sd = self._parse_float(self._get_line(100))      # SD Rx (บรรทัด 100)

        # คำนวณ Standard Deviation จากจุดวัดจริง 10 จุดหลัก (บรรทัด 84-93, 1-indexed)
        self.calculated_sd = self._calculate_stdev_from_data()

    def _get_line(self, line_num: int) -> str:
        """ดึงข้อความของบรรทัดที่ระบุ (1-indexed)"""
        idx = line_num - 1
        if 0 <= idx < len(self.raw_lines):
            return self.raw_lines[idx].strip()
        return ""

    @staticmethod
    def _parse_float(val_str: str, default: float = 0.0) -> float:
        try:
            return float(val_str.strip())
        except (ValueError, AttributeError):
            return default

    def _calculate_stdev_from_data(self) -> float:
        """คำนวณ STDEV ของค่า Rx (คอลัมน์ที่ 2) จากจุดวัดจริง (บรรทัด 84-93)"""
        try:
            readings = []
            for line in self.raw_lines[83:93]:
                parts = line.strip().split(";")
                if len(parts) >= 2:
                    readings.append(float(parts[1].strip()))
            if len(readings) > 1:
                return statistics.stdev(readings)
        except Exception:
            pass
        return 0.0

    def get_sd_value(self, sd_criterion: str = "ratio_sd") -> float:
        """
        ดึงค่า Standard Deviation ตามเกณฑ์ที่เลือก
        หากค่าหลักเป็น 0 หรือไม่พบ จะ fallback ไปใช้ค่าอื่นที่มีอยู่
        """
        if sd_criterion == "rx_sd":
            order = (self.rx_sd, self.calculated_sd, self.ratio_sd)
        elif sd_criterion == "calculated_sd":
            order = (self.calculated_sd, self.ratio_sd, self.rx_sd)
        else:  # "ratio_sd" (default)
            order = (self.ratio_sd, self.calculated_sd, self.rx_sd)

        for val in order:
            if val > 0:
                return val
        return order[0]

    def to_excel_matrix(self) -> List[List[Any]]:
        """
        แปลงข้อมูลทั้งบล็อก (108 บรรทัด) ให้อยู่ในรูป Matrix 2 มิติสี่เหลี่ยมมุมฉาก
        ให้ตรงกับรูปแบบที่ Excel Template (ชีท data1, data2, data3) ใช้อ้างอิงสูตร:
        - บรรทัดที่มี ';' -> แยกคอลัมน์ A, B, C... (เช่น จุดวัดบรรทัด 83-94)
        - บรรทัดที่ขึ้นต้นด้วยช่องว่าง/แท็บ (เช่น ' 20 ', ' 10000.01947 ') -> คอลัมน์ A ว่าง, คอลัมน์ B มีค่าตัวเลข
        - บรรทัดทั่วไป -> คอลัมน์ A มีค่า (แปลงเป็นตัวเลขถ้าเป็นตัวเลข)
        - เติม '' ให้ทุกแถวมีความกว้างเท่ากันเพื่อรองรับ xlwings / Excel range assignment
        """
        matrix: List[List[Any]] = []
        for raw_line in self.raw_lines:
            line_str = raw_line.rstrip("\r\n")

            if ";" in line_str:
                parts = line_str.split(";")
                row = [self._clean_cell_value(p.strip()) for p in parts]
                matrix.append(row)
            elif line_str.startswith(" ") or line_str.startswith("\t"):
                clean = line_str.strip()
                val = self._clean_cell_value(clean)
                matrix.append(["", val])
            else:
                clean = line_str.strip()
                matrix.append([self._clean_cell_value(clean)] if clean else [""])

        max_cols = max((len(row) for row in matrix), default=1)
        return [row + [""] * (max_cols - len(row)) for row in matrix]

    @staticmethod
    def _clean_cell_value(val: str) -> Any:
        """แปลงข้อความเป็น int/float ถ้าเป็นตัวเลข เพื่อให้สูตรคำนวณใน Excel ทำงานได้"""
        if not val:
            return ""
        try:
            if "." in val or "e" in val.lower():
                return float(val)
            return int(val)
        except ValueError:
            return val


@dataclass
class MeasurementReport:
    """โครงสร้างข้อมูลที่สกัดได้จากไฟล์ .mea"""
    file_path: str
    instrument: str = ""
    timestamp_str: str = ""
    temperature: str = ""
    humidity: str = ""
    run_count: int = 0
    runs_data: Dict[int, List[List[str]]] = field(default_factory=dict)
    raw_header_lines: List[str] = field(default_factory=list)
    blocks: List[MeaBlock] = field(default_factory=list)
    selected_blocks: Dict[float, MeaBlock] = field(default_factory=dict)
    selection_summary: List[Dict[str, Any]] = field(default_factory=list)
    sd_criterion: str = "ratio_sd"

    @property
    def unique_volt_count(self) -> int:
        """จำนวนค่า Volt ที่ไม่ซ้ำกันซึ่งตรวจพบในไฟล์ .mea"""
        return len(self.selected_blocks)

    @property
    def selected_voltages(self) -> List[float]:
        """รายการค่า Volt ที่ผ่านการคัดเลือก เรียงจากน้อยไปมาก"""
        return sorted(self.selected_blocks.keys())

    @property
    def ordered_selected_blocks(self) -> List[MeaBlock]:
        """รายการ MeaBlock ที่ผ่านการคัดเลือก เรียงตามค่า Volt จากน้อยไปมาก"""
        return [self.selected_blocks[v] for v in self.selected_voltages]


def select_best_blocks_by_volt(
    blocks: List[MeaBlock], sd_criterion: str = "ratio_sd"
) -> Tuple[Dict[float, MeaBlock], List[Dict[str, Any]]]:
    """
    ตรวจสอบว่ามีรอบการวัด Volt ซ้ำกันหรือไม่ และคัดเลือกเฉพาะบล็อกที่มี
    Standard Deviation น้อยที่สุดสำหรับแต่ละค่า Volt

    Args:
        blocks: รายการ MeaBlock ทั้งหมดในไฟล์ .mea
        sd_criterion: เกณฑ์ SD ที่ใช้เปรียบเทียบ:
                      - 'ratio_sd'      = บรรทัด 97 (Ratio SD จากเครื่องวัด) [default]
                      - 'rx_sd'         = บรรทัด 100 (Rx SD จากเครื่องวัด)
                      - 'calculated_sd' = ค่าคำนวณ STDEV จาก 10 จุดวัดหลัก

    Returns:
        (selected_dict, summary_records)
        - selected_dict: Dict {voltage: best_block} (เรียงคีย์ตามค่า Volt น้อย -> มาก)
        - summary_records: รายละเอียดผลการตรวจสอบแต่ละบล็อก
    """
    groups: Dict[float, List[MeaBlock]] = {}
    for blk in blocks:
        groups.setdefault(blk.voltage, []).append(blk)

    selected: Dict[float, MeaBlock] = {}
    summary: List[Dict[str, Any]] = []

    for volt in sorted(groups.keys()):
        group = groups[volt]
        is_duplicate = len(group) > 1

        best_block = min(group, key=lambda b: b.get_sd_value(sd_criterion))
        selected[volt] = best_block

        for b in group:
            chosen = b.block_index == best_block.block_index
            sd_val = b.get_sd_value(sd_criterion)
            summary.append({
                "block_index": b.block_index,
                "voltage": b.voltage,
                "timestamp": b.timestamp,
                "ratio_sd": b.ratio_sd,
                "rx_sd": b.rx_sd,
                "calculated_sd": b.calculated_sd,
                "sd_used": sd_val,
                "is_duplicate": is_duplicate,
                "duplicate_count": len(group),
                "is_selected": chosen,
                "reason": (
                    f"เลือกใช้ (SD ต่ำสุด = {sd_val:.6g})"
                    if chosen
                    else f"ข้าม (SD สูงกว่า Block {best_block.block_index}: {sd_val:.6g} > {best_block.get_sd_value(sd_criterion):.6g})"
                ) if is_duplicate else f"วัดครั้งเดียว (SD = {sd_val:.6g})",
            })

    return selected, summary


class MeaDataReader:
    """
    คลาสสำหรับอ่านและสกัดข้อมูลจากไฟล์ .mea
    รองรับ:
    1. การดึง Metadata และตารางผลการวัด
    2. การแบ่งบล็อก 108 บรรทัด (MeaBlock)
    3. การตรวจสอบ Volt ซ้ำ และคัดเลือกบล็อกที่มี Standard Deviation น้อยที่สุด
    """

    def __init__(
        self,
        block_size: int = 108,
        start_line: int = 85,
        end_line: int = 95,
        sd_criterion: str = "ratio_sd",
        encodings: Optional[List[str]] = None,
    ):
        """
        Args:
            block_size: จำนวนบรรทัดต่อ 1 บล็อกข้อมูลผลการวัด (default: 108)
            start_line: บรรทัดเริ่มต้นของตารางข้อมูลในแต่ละบล็อก (default: 85, 1-indexed)
            end_line: บรรทัดสิ้นสุดของตารางข้อมูลในแต่ละบล็อก (default: 95, 1-indexed)
            sd_criterion: เกณฑ์เปรียบเทียบ SD เมื่อมี Volt ซ้ำ ('ratio_sd', 'rx_sd', 'calculated_sd')
            encodings: รายการ encoding ที่จะลองอ่านไฟล์
        """
        self.block_size = block_size
        self.start_line = start_line
        self.end_line = end_line
        self.sd_criterion = sd_criterion
        self.encodings = encodings or ["utf-8", "cp874", "tis-620", "latin-1"]

    def read_file(self, file_path: str, sd_criterion: Optional[str] = None) -> MeasurementReport:
        """
        อ่านไฟล์ .mea และสกัดข้อมูลทั้งหมด รวมถึงคัดกรองบล็อกที่ SD น้อยที่สุดต่อ Volt

        Args:
            file_path: พาธของไฟล์ .mea
            sd_criterion: เกณฑ์เปรียบเทียบ SD (ถ้าไม่ระบุจะใช้ค่าเริ่มต้นของ reader)

        Returns:
            MeasurementReport
        """
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์ .mea: {file_path}")

        criterion = sd_criterion or self.sd_criterion
        lines = self._read_all_lines(file_path)
        report = MeasurementReport(
            file_path=os.path.abspath(file_path),
            sd_criterion=criterion,
        )

        # 1. สกัด Metadata จากช่วงต้นของไฟล์
        self._extract_header_metadata(lines, report)

        # 2. แบ่งบล็อกข้อมูลและสกัดข้อมูลตารางผลการวัด
        self._extract_blocks(lines, report)

        # 3. ตรวจสอบ Volt ซ้ำ และเลือกเฉพาะบล็อกที่มี SD น้อยที่สุด
        selected, summary = select_best_blocks_by_volt(report.blocks, sd_criterion=criterion)
        report.selected_blocks = selected
        report.selection_summary = summary

        # เติม metadata จากบล็อกแรกกรณีหัวไฟล์ยังว่าง
        if report.blocks:
            first = report.blocks[0]
            if not report.instrument and first.instrument:
                report.instrument = first.instrument
            if not report.timestamp_str and first.timestamp:
                report.timestamp_str = first.timestamp
            if not report.temperature and first.temperature:
                report.temperature = first.temperature
            if not report.humidity and first.humidity:
                report.humidity = first.humidity

        return report

    def _read_all_lines(self, file_path: str) -> List[str]:
        """พยายามเปิดอ่านไฟล์ด้วยหลาย encoding เพื่อป้องกันปัญหาภาษาไทย/อักขระพิเศษ"""
        for enc in self.encodings:
            try:
                with open(file_path, "r", encoding=enc) as f:
                    return f.readlines()
            except (UnicodeDecodeError, UnicodeError):
                continue

        with open(file_path, "r", encoding="utf-8", errors="replace") as f:
            return f.readlines()

    def _extract_header_metadata(self, lines: List[str], report: MeasurementReport):
        """ดึงข้อมูลหัวเอกสาร เช่น ชื่อเครื่องมือ วันที่ อุณหภูมิ ความชื้น"""
        report.raw_header_lines = [l.strip() for l in lines[:50]]

        for raw_line in lines[:35]:
            line = raw_line.strip()
            if "Fluke" in line or "6000" in line:
                report.instrument = line
            if "/" in line and ":" in line and ("AM" in line or "PM" in line or len(line) >= 10):
                report.timestamp_str = line

        for line in lines[10:30]:
            clean = line.strip()
            if clean:
                try:
                    val = float(clean)
                    if 15.0 <= val <= 35.0 and not report.temperature:
                        report.temperature = clean
                    elif 30.0 <= val <= 80.0 and not report.humidity:
                        report.humidity = clean
                except ValueError:
                    pass

    def _extract_blocks(self, lines: List[str], report: MeasurementReport):
        """แบ่งอ่านบล็อกข้อมูลทีละ block_size บรรทัด"""
        total_lines = len(lines)
        run_count = 0
        idx = 0

        while idx < total_lines:
            block_lines = lines[idx : idx + self.block_size]
            if not block_lines or not any(l.strip() for l in block_lines):
                break

            run_count += 1
            block_obj = MeaBlock(block_index=run_count, raw_lines=block_lines)
            report.blocks.append(block_obj)

            # เก็บ runs_data เพื่อความเข้ากันได้กับโค้ดเดิม
            if len(block_lines) >= self.start_line:
                target_lines = block_lines[self.start_line - 1 : self.end_line]
                data_rows = []
                for line in target_lines:
                    parts = line.strip().split(";")
                    if parts and parts[-1] == "":
                        parts.pop()
                    if any(p.strip() for p in parts):
                        data_rows.append([p.strip() for p in parts])
                if data_rows:
                    report.runs_data[run_count] = data_rows

            idx += self.block_size

        report.run_count = run_count
