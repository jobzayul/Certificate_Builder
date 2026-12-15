"""
cert_pipeline.pdf_signer
คลาสสำหรับสร้างพื้นที่ลงนามดิจิทัล (Digital Signature Area) บนหน้าปก (หน้าแรก)
- รองรับการวาง 2 กรอบลายเซ็นตรงช่อง Approved by (ด้านซ้าย) และ Performed by (ด้านขวา) บนหน้าแรกเสมอ
- กรอบลายเซ็นช่อง Approved by ตั้งค่า /Lock (/Type /SigFieldLock, /Action /All, /P 1)
  เพื่อให้เมื่อลงนามใน Adobe Acrobat แล้ว ไฟล์จะถูกล็อกเป็นแบบอ่านได้อย่างเดียว (Read-Only) อัตโนมัติ
- วาดกรอบผ่าน Widget Normal Appearance (/AP /N) เพื่อไม่ให้กรอบเดิมซ้อนหลังลายเซ็นจริงเมื่อเซ็นแล้ว
- รองรับการลงนามดิจิทัลด้วย Digital Certificate (.pfx / .p12) ผ่าน pyHanko
"""

import os
import io
from typing import Optional, Tuple, Dict, List, Any

import pypdf
from pypdf import PdfReader, PdfWriter
from pypdf.generic import (
    DictionaryObject,
    NameObject,
    ArrayObject,
    NumberObject,
    FloatObject,
    TextStringObject,
    DecodedStreamObject,
)
from reportlab.pdfgen import canvas
from reportlab.lib.colors import HexColor

# สำหรับการลงนามดิจิทัลด้วย Certificate
try:
    from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
    from pyhanko.sign import signers, fields as pyhanko_fields
    PYHANKO_AVAILABLE = True
except ImportError:
    PYHANKO_AVAILABLE = False


# พิกัดมาตรฐานบนหน้าปกขนาด A4 (595.28 x 841.89 pt)
# อยู่ใต้หัวข้อ "Approved by:" / "Authorized Signatory" และ "Performed by:" / "Person in charge"
# และอยู่เหนือชื่อผู้ลงนาม "(Name Surname)" พอดี ทั้งใน cover_Main.pdf และ cover_CIPM.pdf
A4_REF_WIDTH = 595.28
A4_REF_HEIGHT = 841.89
DEFAULT_APPROVED_BY_RECT = (246.0, 132.0, 136.0, 46.0)   # (x, y, width, height) -> x2=382, y2=178
DEFAULT_PERFORMED_BY_RECT = (404.0, 132.0, 136.0, 46.0)  # (x, y, width, height) -> x2=540, y2=178


class DigitalSignatureManager:
    """
    คลาสสำหรับจัดการลายเซ็นดิจิทัล:
    1. สร้างกรอบพื้นที่ลงนามดิจิทัล 2 ช่องบนหน้าปก (หน้าแรก):
       - Performed_by (ตรงช่อง Performed by / Person in charge)
       - Approved_by  (ตรงช่อง Approved by / Authorized Signatory + ล็อกไฟล์อ่านได้อย่างเดียวเมื่อลงนามแล้ว)
    2. ลงนามจริงด้วย Digital Certificate (.pfx / .p12) ผ่าน pyHanko
    """

    def add_certificate_signature_areas(
        self,
        input_path: str,
        output_path: Optional[str] = None,
        page_number: int = 0,
        approved_rect: Optional[Tuple[float, float, float, float]] = None,
        performed_rect: Optional[Tuple[float, float, float, float]] = None,
        approved_field_name: str = "Approved_by",
        performed_field_name: str = "Performed_by",
        lock_on_approve: bool = True,
    ) -> Tuple[str, Dict[str, Tuple[float, float, float, float]]]:
        """
        วางกรอบลายเซ็นดิจิทัล 2 ช่องบนหน้าแรก (หน้าปก) ตรงช่อง Approved by และ Performed by
        โดยช่อง Approved by จะถูกตั้งค่าให้ล็อกเอกสารเป็นแบบอ่านได้อย่างเดียว (Read-Only)
        ทันทีเมื่อมีการลงนาม

        Args:
            input_path: พาธไฟล์ PDF ต้นทาง
            output_path: พาธไฟล์ PDF ปลายทาง
            page_number: หน้าที่วางกรอบลายเซ็น (default: 0 = หน้าแรก/หน้าปกเสมอ)
            approved_rect: พิกัด (x, y, w, h) ของช่อง Approved by (ถ้าไม่ระบุจะคำนวณตรงช่องมาตรฐาน)
            performed_rect: พิกัด (x, y, w, h) ของช่อง Performed by (ถ้าไม่ระบุจะคำนวณตรงช่องมาตรฐาน)
            approved_field_name: ชื่อฟิลด์ช่อง Approved by (default: "Approved_by")
            performed_field_name: ชื่อฟิลด์ช่อง Performed by (default: "Performed_by")
            lock_on_approve: ล็อกเอกสารเป็นแบบอ่านได้อย่างเดียวเมื่อลงนามช่อง Approved by (default: True)

        Returns:
            (output_path, {"Approved_by": (x, y, w, h), "Performed_by": (x, y, w, h)})
        """
        if not os.path.exists(input_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์ต้นทาง: {input_path}")

        if output_path is None:
            base, ext = os.path.splitext(input_path)
            output_path = f"{base}_sig_area{ext}"

        writer = PdfWriter(clone_from=input_path)
        # ใช้ PDF 1.7 เพื่อรองรับ SigFieldLock (/Lock + /P 1) ใน Adobe Acrobat อย่างสมบูรณ์
        writer.pdf_header = "%PDF-1.7"

        total_pages = len(writer.pages)
        target_idx = total_pages + page_number if page_number < 0 else page_number
        if target_idx < 0 or target_idx >= total_pages:
            target_idx = 0

        target_page = writer.pages[target_idx]
        pw = float(target_page.mediabox.width)
        ph = float(target_page.mediabox.height)

        sx = pw / A4_REF_WIDTH
        sy = ph / A4_REF_HEIGHT

        if approved_rect is not None:
            ax, ay, aw, ah = approved_rect
        else:
            ax = DEFAULT_APPROVED_BY_RECT[0] * sx
            ay = DEFAULT_APPROVED_BY_RECT[1] * sy
            aw = DEFAULT_APPROVED_BY_RECT[2] * sx
            ah = DEFAULT_APPROVED_BY_RECT[3] * sy

        if performed_rect is not None:
            px, py, pw_box, ph_box = performed_rect
        else:
            px = DEFAULT_PERFORMED_BY_RECT[0] * sx
            py = DEFAULT_PERFORMED_BY_RECT[1] * sy
            pw_box = DEFAULT_PERFORMED_BY_RECT[2] * sx
            ph_box = DEFAULT_PERFORMED_BY_RECT[3] * sy

        # 1. กรอบช่อง Performed by (ไม่ล็อกเอกสาร เพื่อให้ผู้ตรวจ/ผู้อนุมัติเซ็นต่อได้)
        self._attach_acroform_sig(
            writer=writer,
            page=target_page,
            field_name=performed_field_name,
            x1=px,
            y1=py,
            x2=px + pw_box,
            y2=py + ph_box,
            label="Performed by",
            subtitle="Digital Signature",
            tooltip="Performed by — Click to sign",
            lock_document=False,
        )

        # 2. กรอบช่อง Approved by (ตั้งค่า Lock document as Read-Only เมื่อลงนามแล้ว)
        self._attach_acroform_sig(
            writer=writer,
            page=target_page,
            field_name=approved_field_name,
            x1=ax,
            y1=ay,
            x2=ax + aw,
            y2=ay + ah,
            label="Approved by",
            subtitle="Read-Only Lock after signing" if lock_on_approve else "Digital Signature",
            tooltip=(
                "Approved by — Document will be locked as Read-Only after signing"
                if lock_on_approve
                else "Approved by — Click to sign"
            ),
            lock_document=lock_on_approve,
        )

        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        with open(output_path, "wb") as f_out:
            writer.write(f_out)

        return output_path, {
            approved_field_name: (ax, ay, aw, ah),
            performed_field_name: (px, py, pw_box, ph_box),
        }

    def add_signature_area(
        self,
        input_path: str,
        output_path: Optional[str] = None,
        page_number: int = 0,
        position: str = "bottom-right",
        rect: Optional[Tuple[float, float, float, float]] = None,
        field_name: str = "Sig1",
        signer_title: str = "Authorized Signature",
        signer_name: Optional[str] = None,
        date_text: str = "Date: ...................................",
        box_width: float = 136.0,
        box_height: float = 46.0,
        margin_x: float = 40.0,
        margin_y: float = 45.0,
        lock_document: bool = False,
    ) -> Tuple[str, Tuple[float, float, float, float]]:
        """
        สร้างช่องลงนามดิจิทัลเดี่ยว (คงไว้เพื่อความเข้ากันได้กับโค้ดเดิม)
        """
        if not os.path.exists(input_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์ต้นทาง: {input_path}")

        if output_path is None:
            base, ext = os.path.splitext(input_path)
            output_path = f"{base}_sig_area{ext}"

        writer = PdfWriter(clone_from=input_path)
        writer.pdf_header = "%PDF-1.7"
        total_pages = len(writer.pages)
        target_idx = total_pages + page_number if page_number < 0 else page_number
        if target_idx < 0 or target_idx >= total_pages:
            target_idx = 0

        target_page = writer.pages[target_idx]
        pw = float(target_page.mediabox.width)
        ph = float(target_page.mediabox.height)

        if rect is not None:
            x, y, w, h = rect
        else:
            x, y = self._calc_position(position, pw, ph, box_width, box_height, margin_x, margin_y)
            w, h = box_width, box_height

        subtitle = signer_name or ("Read-Only Lock after signing" if lock_document else "Digital Signature")
        self._attach_acroform_sig(
            writer=writer,
            page=target_page,
            field_name=field_name,
            x1=x,
            y1=y,
            x2=x + w,
            y2=y + h,
            label=signer_title,
            subtitle=subtitle,
            tooltip=signer_title,
            lock_document=lock_document,
        )

        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        with open(output_path, "wb") as f_out:
            writer.write(f_out)

        return output_path, (x, y, w, h)

    def sign_with_certificate(
        self,
        input_path: str,
        output_path: str,
        pfx_path: str,
        pfx_password: Optional[str] = None,
        field_name: str = "Approved_by",
        reason: str = "Certified Calibration Report",
        location: str = "Thailand",
        lock_document: bool = True,
    ) -> str:
        """
        ลงนามดิจิทัลจริงด้วยไฟล์ Certificate PKCS#12 (.pfx / .p12 ที่ได้จาก Adobe Acrobat)
        หาก lock_document=True จะตั้งค่าสิทธิ์ DocMDP = NO_CHANGES (อ่านได้อย่างเดียว)

        Args:
            input_path: ไฟล์ PDF ที่มีช่อง Signature Field
            output_path: ไฟล์ PDF ที่ลงนามแล้ว
            pfx_path: พาธไฟล์ .pfx หรือ .p12
            pfx_password: รหัสผ่านของ Certificate
            field_name: ชื่อฟิลด์ลายเซ็น (default: "Approved_by")
            reason: เหตุผลในการลงนาม
            location: สถานที่
            lock_document: ล็อกไฟล์เป็นแบบอ่านได้อย่างเดียวหลังลงนาม (default: True)
        """
        if not PYHANKO_AVAILABLE:
            raise RuntimeError("❌ ไม่พบไลบรารี pyHanko กรุณาติดตั้ง: pip install pyhanko")

        if not os.path.exists(input_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์ PDF: {input_path}")
        if not os.path.exists(pfx_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์ Certificate (.pfx/.p12): {pfx_path}")

        passphrase = pfx_password.encode("utf-8") if pfx_password else None

        signer = signers.SimpleSigner.load_pkcs12(
            pfx_file=pfx_path,
            passphrase=passphrase,
        )

        mdp_perm = (
            pyhanko_fields.MDPPerm.NO_CHANGES
            if lock_document
            else pyhanko_fields.MDPPerm.FILL_FORMS
        )

        meta = signers.PdfSignatureMetadata(
            field_name=field_name,
            reason=reason,
            location=location,
            docmdp_permissions=mdp_perm,
        )

        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)

        with open(input_path, "rb") as inf:
            w = IncrementalPdfFileWriter(inf)
            with open(output_path, "wb") as outf:
                signers.sign_pdf(
                    w,
                    signature_meta=meta,
                    signer=signer,
                    output=outf,
                )

        return output_path

    def _calc_position(
        self, pos: str, pw: float, ph: float, bw: float, bh: float, mx: float, my: float
    ) -> Tuple[float, float]:
        pos = pos.lower().replace("_", "-")
        if pos == "bottom-right":
            return pw - bw - mx, my
        if pos == "bottom-left":
            return mx, my
        if pos == "bottom-center":
            return (pw - bw) / 2.0, my
        if pos == "top-right":
            return pw - bw - mx, ph - bh - my
        if pos == "top-left":
            return mx, ph - bh - my
        if pos == "center":
            return (pw - bw) / 2.0, (ph - bh) / 2.0
        return pw - bw - mx, my

    @staticmethod
    def _build_widget_appearance_xobject(
        writer: PdfWriter,
        w: float,
        h: float,
        label: str,
        subtitle: str,
        lock_document: bool,
    ):
        """
        สร้าง Normal Appearance Stream (/AP /N) แบบ PDF Form XObject สำหรับ Widget ช่องลายเซ็น
        ข้อดี: ก่อนลงนามจะแสดงกรอบสวยชัดเจน และเมื่อผู้ใช้ลงนามใน Adobe Acrobat แล้ว
        Adobe จะแทนที่ /AP /N ด้วยลายเซ็นจริงโดยไม่มีกรอบ/ข้อความเก่าซ้อนอยู่ด้านหลัง
        """
        border_rgb = "0.11 0.31 0.85" if lock_document else "0.15 0.39 0.92"
        bg_rgb = "0.96 0.98 1.00" if lock_document else "0.97 0.98 0.99"
        title_rgb = "0.11 0.31 0.85" if lock_document else "0.12 0.25 0.69"
        sub_rgb = "0.39 0.45 0.55"

        def esc(s: str) -> str:
            return s.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

        # ใช้ฟอนต์มาตรฐาน Helvetica ใน Form XObject เพื่อให้เปิดได้เหมือนกันทุก PDF viewer
        # คำนวณกึ่งกลางคร่าวๆ สำหรับฟอนต์ Helvetica
        title_size = 7.5
        sub_size = 6.2
        title_w = len(label) * title_size * 0.52
        sub_w = len(subtitle) * sub_size * 0.48
        tx = max(6.0, (w - title_w) / 2.0)
        sx = max(6.0, (w - sub_w) / 2.0)
        ty = h * 0.58
        sy = h * 0.24

        stream_ops = (
            "q\n"
            f"{bg_rgb} rg\n"
            f"0.5 0.5 {w - 1.0:.2f} {h - 1.0:.2f} re f\n"
            f"{border_rgb} RG\n"
            "0.8 w\n"
            "[3 2] 0 d\n"
            f"0.5 0.5 {w - 1.0:.2f} {h - 1.0:.2f} re S\n"
            "[] 0 d\n"
            "BT\n"
            f"/F1 {title_size:.1f} Tf\n"
            f"{title_rgb} rg\n"
            f"{tx:.2f} {ty:.2f} Td\n"
            f"({esc(label)}) Tj\n"
            "ET\n"
            "BT\n"
            f"/F2 {sub_size:.1f} Tf\n"
            f"{sub_rgb} rg\n"
            f"{sx:.2f} {sy:.2f} Td\n"
            f"({esc(subtitle)}) Tj\n"
            "ET\n"
            "Q\n"
        ).encode("latin-1", errors="replace")

        f1 = DictionaryObject({
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica-Bold"),
        })
        f2 = DictionaryObject({
            NameObject("/Type"): NameObject("/Font"),
            NameObject("/Subtype"): NameObject("/Type1"),
            NameObject("/BaseFont"): NameObject("/Helvetica"),
        })
        resources = DictionaryObject({
            NameObject("/Font"): DictionaryObject({
                NameObject("/F1"): f1,
                NameObject("/F2"): f2,
            })
        })

        ap_stream = DecodedStreamObject()
        ap_stream.set_data(stream_ops)
        ap_stream[NameObject("/Type")] = NameObject("/XObject")
        ap_stream[NameObject("/Subtype")] = NameObject("/Form")
        ap_stream[NameObject("/FormType")] = NumberObject(1)
        ap_stream[NameObject("/BBox")] = ArrayObject([
            FloatObject(0), FloatObject(0), FloatObject(w), FloatObject(h)
        ])
        ap_stream[NameObject("/Resources")] = resources

        return writer._add_object(ap_stream)

    def _attach_acroform_sig(
        self,
        writer: PdfWriter,
        page: pypdf.PageObject,
        field_name: str,
        x1: float,
        y1: float,
        x2: float,
        y2: float,
        label: str = "Digital Signature",
        subtitle: str = "Click to sign",
        tooltip: Optional[str] = None,
        lock_document: bool = False,
    ):
        w = max(10.0, x2 - x1)
        h = max(10.0, y2 - y1)
        ap_ref = self._build_widget_appearance_xobject(
            writer=writer,
            w=w,
            h=h,
            label=label,
            subtitle=subtitle,
            lock_document=lock_document,
        )

        sig_dict: Dict[Any, Any] = {
            NameObject("/Type"): NameObject("/Annot"),
            NameObject("/Subtype"): NameObject("/Widget"),
            NameObject("/FT"): NameObject("/Sig"),
            NameObject("/T"): TextStringObject(field_name),
            NameObject("/TU"): TextStringObject(tooltip or label),
            NameObject("/Rect"): ArrayObject([
                FloatObject(x1), FloatObject(y1),
                FloatObject(x2), FloatObject(y2),
            ]),
            NameObject("/F"): NumberObject(4),  # Print flag
            NameObject("/P"): page.indirect_reference,
            NameObject("/AP"): DictionaryObject({
                NameObject("/N"): ap_ref,
            }),
        }

        # ตั้งค่า SigFieldLock สำหรับช่อง Approved by:
        # เมื่อลงนามแล้วจะล็อกฟิลด์ทั้งหมด (/Action /All) และตั้ง DocMDP /P 1 (อ่านได้อย่างเดียว ห้ามแก้ไข)
        if lock_document:
            lock_dict = DictionaryObject({
                NameObject("/Type"): NameObject("/SigFieldLock"),
                NameObject("/Action"): NameObject("/All"),
                NameObject("/P"): NumberObject(1),
            })
            sig_dict[NameObject("/Lock")] = writer._add_object(lock_dict)

        sig_field = DictionaryObject(sig_dict)
        sig_ref = writer._add_object(sig_field)

        if "/Annots" in page:
            annots = page["/Annots"].get_object()
            annots.append(sig_ref)
        else:
            page[NameObject("/Annots")] = ArrayObject([sig_ref])

        catalog = writer._root_object
        if "/AcroForm" in catalog:
            acro_form = catalog["/AcroForm"].get_object()
        else:
            acro_form = DictionaryObject({
                NameObject("/Fields"): ArrayObject(),
                NameObject("/SigFlags"): NumberObject(3),
            })
            catalog[NameObject("/AcroForm")] = writer._add_object(acro_form)

        if "/Fields" in acro_form:
            acro_form["/Fields"].get_object().append(sig_ref)
        else:
            acro_form[NameObject("/Fields")] = ArrayObject([sig_ref])
        acro_form[NameObject("/SigFlags")] = NumberObject(3)
