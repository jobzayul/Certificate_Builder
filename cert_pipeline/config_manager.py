"""
cert_pipeline.config_manager
จัดการค่าตั้งต้น (User Settings) ของโปรแกรม cert_pipeline
- ค่า Default ของ Sheet ที่จะแปลงเป็น PDF: ["Cert-1", "Cert-2"]
- รองรับให้ผู้ใช้บันทึกค่า Default ของตนเอง และคืนค่าเริ่มต้นได้
"""

import json
import os
from typing import Any, Dict, List, Optional, Union

FACTORY_DEFAULT_PDF_SHEETS: List[str] = ["Cert-1", "Cert-2"]


def _default_settings_path() -> str:
    """พาธไฟล์บันทึกการตั้งค่าของผู้ใช้ภายในโฟลเดอร์ cert_pipeline"""
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "user_settings.json")


def normalize_sheet_list(sheets: Optional[Union[str, List[str]]]) -> List[str]:
    """แปลงอินพุตชื่อ Sheet (str คั่นด้วยจุลภาค หรือ list) เป็น list ที่สะอาดและไม่ซ้ำ"""
    if sheets is None:
        return []
    if isinstance(sheets, str):
        raw_items = sheets.split(",")
    else:
        raw_items = [str(s) for s in sheets]

    cleaned: List[str] = []
    for item in raw_items:
        name = item.strip()
        if name and name not in cleaned:
            cleaned.append(name)
    return cleaned


class UserSettingsManager:
    """
    คลาสจัดการการอ่าน/บันทึกการตั้งค่าของผู้ใช้ (เก็บเป็น JSON)
    """

    def __init__(self, settings_path: Optional[str] = None):
        self.settings_path = os.path.abspath(settings_path or _default_settings_path())

    def load(self) -> Dict[str, Any]:
        """โหลดการตั้งค่าจากไฟล์ JSON (หากยังไม่มีหรืออ่านไม่ได้จะคืนค่ามาตรฐาน)"""
        defaults: Dict[str, Any] = {
            "default_pdf_sheets": list(FACTORY_DEFAULT_PDF_SHEETS),
        }
        if not os.path.exists(self.settings_path):
            return defaults

        try:
            with open(self.settings_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                merged = dict(defaults)
                merged.update(data)
                # ตรวจสอบความถูกต้องของ default_pdf_sheets
                sheets = normalize_sheet_list(merged.get("default_pdf_sheets"))
                merged["default_pdf_sheets"] = sheets if sheets else list(FACTORY_DEFAULT_PDF_SHEETS)
                return merged
        except Exception:
            pass
        return defaults

    def save(self, data: Dict[str, Any]) -> None:
        """บันทึกการตั้งค่าลงไฟล์ JSON"""
        os.makedirs(os.path.dirname(self.settings_path), exist_ok=True)
        with open(self.settings_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

    def get_default_pdf_sheets(self) -> List[str]:
        """คืนค่ารายชื่อ Sheet เริ่มต้นสำหรับแปลง PDF (Default: ['Cert-1', 'Cert-2'])"""
        data = self.load()
        sheets = normalize_sheet_list(data.get("default_pdf_sheets"))
        return sheets if sheets else list(FACTORY_DEFAULT_PDF_SHEETS)

    def get_default_pdf_sheets_str(self) -> str:
        """คืนค่ารายชื่อ Sheet เริ่มต้นในรูปข้อความคั่นด้วย ', '"""
        return ", ".join(self.get_default_pdf_sheets())

    def set_default_pdf_sheets(self, sheets: Union[str, List[str]]) -> List[str]:
        """บันทึกค่า Default ของ Sheet ที่จะแปลง PDF ตามที่ผู้ใช้กำหนด"""
        cleaned = normalize_sheet_list(sheets)
        if not cleaned:
            raise ValueError("กรุณาระบุชื่อ Sheet อย่างน้อย 1 ชีทก่อนบันทึกเป็นค่า Default")
        data = self.load()
        data["default_pdf_sheets"] = cleaned
        self.save(data)
        return cleaned

    def reset_default_pdf_sheets(self) -> List[str]:
        """คืนค่า Default ของ Sheet กลับเป็นมาตรฐาน ['Cert-1', 'Cert-2']"""
        data = self.load()
        data["default_pdf_sheets"] = list(FACTORY_DEFAULT_PDF_SHEETS)
        self.save(data)
        return list(FACTORY_DEFAULT_PDF_SHEETS)
