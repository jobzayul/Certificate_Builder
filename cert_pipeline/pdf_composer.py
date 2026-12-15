"""
cert_pipeline.pdf_composer
คลาสสำหรับใส่พื้นหลัง/หัวกระดาษ (Background) ปรับ % fit และรวมไฟล์ PDF (Combine)
รองรับการแยกพื้นหลังหน้าปก (Cover: ISO/IEC 17025 หรือ CIPM) และพื้นหลังเนื้อหา (Body: BG_body.pdf)
"""

import os
from typing import List, Union, Optional, Tuple

import pypdf
from pypdf import PdfReader, PdfWriter, Transformation


class PDFComposer:
    """
    คลาสสำหรับตกแต่งและจัดเรียงไฟล์ PDF
    - ใส่พื้นหลัง / ลายน้ำ พร้อมปรับขนาด % fit และจัดตำแหน่ง
    - รองรับการแยกพื้นหลังหน้าปก (Cover) และเนื้อหา (Body) แตกต่างกัน
    - รวมไฟล์ PDF หลายไฟล์เป็นเล่มเดียวพร้อมสารบัญ
    """

    def add_certificate_backgrounds(
        self,
        input_path: str,
        cover_bg_path: str,
        body_bg_path: Optional[str] = None,
        output_path: Optional[str] = None,
        fit_percent: float = 100.0,
        fit_mode: str = "contain",
        align: str = "center",
        over: bool = False,
    ) -> str:
        """
        ใส่พื้นหลังให้กับเอกสารใบรับรอง:
        - หน้าที่ 1 (หน้าปก): ใส่ cover_bg_path (ISO/IEC 17025 หรือ CIPM)
        - หน้าที่ 2 เป็นต้นไป (เนื้อหา): ใส่ body_bg_path (BG_body.pdf)

        Args:
            input_path: ไฟล์ PDF ต้นทาง
            cover_bg_path: ไฟล์ PDF พื้นหลังหน้าปก
            body_bg_path: ไฟล์ PDF พื้นหลังเนื้อหา (ถ้าไม่ระบุ จะใส่เฉพาะหน้าแรก)
            output_path: ไฟล์ PDF ผลลัพธ์
            fit_percent: เปอร์เซ็นต์ขนาด (default: 100.0)
            fit_mode: 'contain', 'cover', 'fill', 'original'
            align: 'center', 'top-left', 'bottom-right' ฯลฯ
            over: False = วางใต้เนื้อหาเดิม (Background), True = วางทับเนื้อหาเดิม (Watermark)
        """
        if not os.path.exists(input_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์ต้นทาง: {input_path}")
        if not os.path.exists(cover_bg_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์พื้นหลังหน้าปก: {cover_bg_path}")

        if output_path is None:
            base, ext = os.path.splitext(input_path)
            output_path = f"{base}_with_cert_bg{ext}"

        writer = PdfWriter(clone_from=input_path)
        total_pages = len(writer.pages)

        # โหลดหน้าปก
        cover_reader = PdfReader(cover_bg_path)
        cover_page = cover_reader.pages[0]

        # โหลดเนื้อหา (ถ้ามี)
        body_page = None
        if body_bg_path and os.path.exists(body_bg_path):
            body_reader = PdfReader(body_bg_path)
            body_page = body_reader.pages[0]

        ratio = fit_percent / 100.0

        for idx in range(total_pages):
            target_page = writer.pages[idx]
            tw = float(target_page.mediabox.width)
            th = float(target_page.mediabox.height)

            # หน้าแรก = หน้าปก, หน้าถัดไป = เนื้อหา
            if idx == 0:
                bg_p = cover_page
            else:
                bg_p = body_page if body_page is not None else cover_page

            bw = float(bg_p.mediabox.width)
            bh = float(bg_p.mediabox.height)
            bg_orig_x = float(bg_p.mediabox.left)
            bg_orig_y = float(bg_p.mediabox.bottom)

            if fit_mode == "contain":
                base_scale = min(tw / bw, th / bh)
                sx = sy = base_scale * ratio
            elif fit_mode == "cover":
                base_scale = max(tw / bw, th / bh)
                sx = sy = base_scale * ratio
            elif fit_mode == "fill":
                sx = (tw / bw) * ratio
                sy = (th / bh) * ratio
            else:
                sx = sy = 1.0 * ratio

            sw = bw * sx
            sh = bh * sy

            tx, ty = self._calculate_alignment(align, tw, th, sw, sh)

            trans = (
                Transformation()
                .translate(-bg_orig_x, -bg_orig_y)
                .scale(sx, sy)
                .translate(tx, ty)
            )
            target_page.merge_transformed_page(bg_p, ctm=trans, over=over)

        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        with open(output_path, "wb") as f_out:
            writer.write(f_out)

        return output_path

    def add_background(
        self,
        input_path: str,
        bg_pdf_path: str,
        output_path: Optional[str] = None,
        fit_percent: float = 100.0,
        fit_mode: str = "contain",
        align: str = "center",
        pages: Optional[Union[str, List[int]]] = None,
        over: bool = False,
    ) -> str:
        """
        นำไฟล์ PDF พื้นหลังมาใส่ให้กับไฟล์ PDF เป้าหมาย ปรับ % fit ได้อิสระ (สำหรับใส่ BG แบบเดียวกันทุกหน้า)
        """
        if not os.path.exists(input_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์ต้นทาง: {input_path}")
        if not os.path.exists(bg_pdf_path):
            raise FileNotFoundError(f"❌ ไม่พบไฟล์พื้นหลัง: {bg_pdf_path}")

        if output_path is None:
            base, ext = os.path.splitext(input_path)
            output_path = f"{base}_bg{ext}"

        reader_bg = PdfReader(bg_pdf_path)
        bg_page = reader_bg.pages[0]

        writer = PdfWriter(clone_from=input_path)
        target_indices = self._parse_target_pages(pages, len(writer.pages))

        bw = float(bg_page.mediabox.width)
        bh = float(bg_page.mediabox.height)
        bg_orig_x = float(bg_page.mediabox.left)
        bg_orig_y = float(bg_page.mediabox.bottom)

        ratio = fit_percent / 100.0

        for idx in target_indices:
            page = writer.pages[idx]
            tw = float(page.mediabox.width)
            th = float(page.mediabox.height)

            if fit_mode == "contain":
                base_scale = min(tw / bw, th / bh)
                sx = sy = base_scale * ratio
            elif fit_mode == "cover":
                base_scale = max(tw / bw, th / bh)
                sx = sy = base_scale * ratio
            elif fit_mode == "fill":
                sx = (tw / bw) * ratio
                sy = (th / bh) * ratio
            else:
                sx = sy = 1.0 * ratio

            sw = bw * sx
            sh = bh * sy

            tx, ty = self._calculate_alignment(align, tw, th, sw, sh)

            trans = (
                Transformation()
                .translate(-bg_orig_x, -bg_orig_y)
                .scale(sx, sy)
                .translate(tx, ty)
            )
            page.merge_transformed_page(bg_page, ctm=trans, over=over)

        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        with open(output_path, "wb") as f_out:
            writer.write(f_out)

        return output_path

    def combine(
        self,
        pdf_paths: List[str],
        output_path: str,
        add_bookmarks: bool = True,
    ) -> str:
        """รวมไฟล์ PDF หลายไฟล์เข้าเป็นไฟล์เดียว"""
        valid_paths = [p for p in pdf_paths if os.path.exists(p)]
        if not valid_paths:
            raise ValueError("❌ ไม่มีไฟล์ PDF ที่มีอยู่จริงเพื่อรวม")

        writer = PdfWriter()
        total_pages = 0

        for path in valid_paths:
            reader = PdfReader(path)
            start_page = total_pages
            added = 0
            for page in reader.pages:
                writer.add_page(page)
                total_pages += 1
                added += 1

            if add_bookmarks and added > 0:
                title = os.path.splitext(os.path.basename(path))[0]
                writer.add_outline_item(title, start_page)

        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        with open(output_path, "wb") as f_out:
            writer.write(f_out)

        return output_path

    def _calculate_alignment(
        self, align: str, tw: float, th: float, sw: float, sh: float
    ) -> Tuple[float, float]:
        align = align.lower().replace("_", "-")
        if "left" in align:
            tx = 0.0
        elif "right" in align:
            tx = tw - sw
        else:
            tx = (tw - sw) / 2.0

        if "top" in align:
            ty = th - sh
        elif "bottom" in align:
            ty = 0.0
        else:
            ty = (th - sh) / 2.0
        return tx, ty

    def _parse_target_pages(self, pages, total_pages: int) -> List[int]:
        if pages is None:
            return list(range(total_pages))
        if isinstance(pages, list):
            return [p for p in pages if 0 <= p < total_pages]
        if isinstance(pages, int):
            return [pages - 1] if 1 <= pages <= total_pages else []
        pages_str = str(pages).strip().lower()
        if pages_str in ("all", ""):
            return list(range(total_pages))
        res = set()
        for part in pages_str.split(","):
            part = part.strip()
            if "-" in part:
                s, e = part.split("-")
                for p in range(int(s), int(e) + 1):
                    if 1 <= p <= total_pages:
                        res.add(p - 1)
            elif part.isdigit():
                p = int(part)
                if 1 <= p <= total_pages:
                    res.add(p - 1)
        return sorted(list(res))
