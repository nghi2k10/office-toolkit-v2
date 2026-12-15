"""
Word Auto-Formatter & Inspector (Chuẩn hóa định dạng tài liệu Word)
===================================================================
Tự động kiểm tra và chuẩn hóa file .docx theo tiêu chuẩn luận văn / báo cáo:
1. Kiểm tra & sửa định dạng Word:
   - Khổ giấy A4, căn lề đóng gáy.
   - Đồng bộ font Times New Roman, cỡ chữ 13.
   - Giãn dòng, căn đều hai bên (Justify).
   - Xóa các dòng Enter thừa.
   - Căn giữa hình ảnh, tự động thu nhỏ tránh tràn lề.
   - Tự động gán Heading 1/2/3 để tạo Mục lục tự động (TOC).
2. Tự động phân chia 3 Section độc lập & đánh số trang:
   - Section 1 (Trang bìa): Không đánh số trang.
   - Section 2 (Phần mở đầu): Đánh số La Mã (i, ii... hoặc I, II...).
   - Section 3 (Từ Chương 1): Đánh số Ả Rập (1, 2, 3...) bắt đầu lại từ 1.
3. Tối ưu bảng biểu:
   - Tự động thu nhỏ font chữ với bảng nhiều cột.
   - Tự động điều chỉnh độ rộng bảng/cột tránh vỡ chữ hoặc tràn lề.
   - Tự động lặp lại dòng tiêu đề khi bảng chuyển sang trang mới.
"""

from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor


# =============================================================================
# Configuration & Report Models
# =============================================================================


@dataclass
class FormatConfig:
    # 1. Khổ giấy & lề trang (mặc định: chuẩn Nghị định 30/2020/NĐ-CP ngành Giáo dục)
    # NĐ 30/2020/NĐ-CP: Trên 20-25mm, Dưới 20-25mm, Trái 30-35mm, Phải 15-20mm
    page_width_cm: float = 21.0
    page_height_cm: float = 29.7
    margin_top_cm: float = 2.0
    margin_bottom_cm: float = 2.0
    margin_left_cm: float = 3.0    # 30 mm (lề trái đóng gáy theo NĐ 30)
    margin_right_cm: float = 1.5   # 15 mm (lề phải theo NĐ 30)
    gutter_cm: float = 0.0

    # 2. Font & đoạn văn (Times New Roman Unicode, cỡ 13-14pt, cách đoạn >= 6pt)
    font_name: str = "Times New Roman"
    body_font_size_pt: float = 13.0
    line_spacing: float = 1.3      # NĐ 30: tối thiểu 1.0, tối đa 1.5
    space_before_pt: float = 0.0
    space_after_pt: float = 6.0    # NĐ 30: cách đoạn tối thiểu 6pt
    first_line_indent_cm: float = 1.0  # NĐ 30: thụt đầu dòng 1.0 cm hoặc 1.27 cm
    justify_body: bool = True
    preserve_cover_layout: bool = True

    # 3. Xóa dòng trống thừa
    remove_empty_paragraphs: bool = True

    # 4. Hình ảnh
    center_and_fit_images: bool = True
    format_captions: bool = True

    # 5. Heading & Mục lục tự động
    auto_assign_headings: bool = True
    insert_auto_toc: bool = True
    h1_size_pt: float = 14.0
    h2_size_pt: float = 13.0
    h3_size_pt: float = 13.0

    # 6. Phân chia 3 Section & Đánh số trang
    # NĐ 30/2020/NĐ-CP: số trang cỡ 13-14pt, đứng, canh giữa lề trên (Header), không đánh trang 1
    setup_sections_and_page_numbers: bool = True
    roman_format: str = "lowerRoman"   # "lowerRoman" (i, ii) hoặc "upperRoman" (I, II)
    page_number_location: str = "header"  # "header" (chuẩn NĐ 30) hoặc "footer"
    page_number_align: str = "center"  # "center" hoặc "right"
    page_number_size_pt: float = 13.0
    front_matter_keywords: List[str] = field(
        default_factory=lambda: [
            "LỜI CAM ĐOAN",
            "LỜI CẢM ƠN",
            "TÓM TẮT",
            "ABSTRACT",
            "LỜI NÓI ĐẦU",
            "LỜI MỞ ĐẦU",
            "MỤC LỤC",
            "DANH MỤC",
        ]
    )
    main_body_keywords: List[str] = field(
        default_factory=lambda: [
            "CHƯƠNG 1",
            "CHƯƠNG I",
            "CHAPTER 1",
            "PHẦN 1",
            "PHẦN I",
        ]
    )

    # 7. Tối ưu bảng biểu
    optimize_tables: bool = True
    table_header_bold: bool = True
    table_repeat_header: bool = True
    table_prevent_row_split: bool = True


def get_preset_config(preset_name: str = "nd30_giaoduc") -> FormatConfig:
    """
    Trả về bộ thông số chuẩn theo quy định:
    - 'nd30_giaoduc': Chuẩn văn bản Chính phủ & ngành Giáo dục (Nghị định 30/2020/NĐ-CP)
      Lề: Trên 2.0, Dưới 2.0, Trái 3.0, Phải 1.5 cm | TNR 13pt | Giãn dòng 1.3 |
      Thụt đầu dòng 1.0 cm | Số trang 13pt canh giữa lề trên (Header).
    - 'luan_van_bgddt': Chuẩn Luận văn / Đề án Bộ Giáo dục & Đào tạo
      Lề: Trên 2.5, Dưới 2.5, Trái 3.5, Phải 2.0 cm | TNR 13pt | Giãn dòng 1.3 |
      Thụt đầu dòng 1.27 cm | Số trang 13pt canh giữa lề dưới (Footer).
    """
    if preset_name == "luan_van_bgddt":
        return FormatConfig(
            margin_top_cm=2.5,
            margin_bottom_cm=2.5,
            margin_left_cm=3.5,
            margin_right_cm=2.0,
            body_font_size_pt=13.0,
            line_spacing=1.3,
            space_after_pt=6.0,
            first_line_indent_cm=1.27,
            page_number_location="footer",
            page_number_align="center",
            page_number_size_pt=13.0,
        )
    # Mặc định: nd30_giaoduc (Nghị định 30/2020/NĐ-CP)
    return FormatConfig()


@dataclass
class InspectionReport:
    file_path: str
    total_paragraphs: int = 0
    total_tables: int = 0
    total_images: int = 0
    total_sections: int = 0
    issues: List[str] = field(default_factory=list)
    detected_headings: Dict[str, int] = field(
        default_factory=lambda: {"Heading 1": 0, "Heading 2": 0, "Heading 3": 0}
    )
    detected_front_matter_idx: Optional[int] = None
    detected_main_body_idx: Optional[int] = None

    def summary_text(self) -> str:
        lines = [
            f"=== BÁO CÁO KIỂM TRA ĐỊNH DẠNG ===",
            f"Tệp: {self.file_path}",
            f"Thống kê: {self.total_paragraphs} đoạn văn | {self.total_tables} bảng | "
            f"{self.total_images} hình ảnh | {self.total_sections} section",
            f"Heading phát hiện: H1={self.detected_headings['Heading 1']}, "
            f"H2={self.detected_headings['Heading 2']}, H3={self.detected_headings['Heading 3']}",
            "",
        ]
        if not self.issues:
            lines.append("✓ Không phát hiện lỗi định dạng nào.")
        else:
            lines.append(f"Phát hiện {len(self.issues)} vấn đề cần chuẩn hóa:")
            for i, issue in enumerate(self.issues, 1):
                lines.append(f"  {i}. {issue}")
        return "\n".join(lines)


@dataclass
class FormatResult:
    input_path: str
    output_path: str
    empty_paragraphs_removed: int = 0
    images_centered: int = 0
    images_resized: int = 0
    headings_assigned: Dict[str, int] = field(
        default_factory=lambda: {"Heading 1": 0, "Heading 2": 0, "Heading 3": 0}
    )
    toc_inserted: bool = False
    sections_created: int = 1
    tables_optimized: int = 0
    notes: List[str] = field(default_factory=list)

    def summary_text(self) -> str:
        lines = [
            "=== KẾT QUẢ CHUẨN HÓA ĐỊNH DẠNG WORD ===",
            f"Đầu vào : {self.input_path}",
            f"Đầu ra  : {self.output_path}",
            "",
            f"• Xóa dòng Enter thừa     : {self.empty_paragraphs_removed} đoạn",
            f"• Căn giữa hình ảnh       : {self.images_centered} hình (thu nhỏ tránh tràn lề: {self.images_resized})",
            f"• Gán Heading tự động     : H1={self.headings_assigned['Heading 1']}, "
            f"H2={self.headings_assigned['Heading 2']}, H3={self.headings_assigned['Heading 3']}",
            f"• Chèn Mục lục tự động    : {'Có (cập nhật khi mở Word)' if self.toc_inserted else 'Không / đã có sẵn'}",
            f"• Số Section sau chia     : {self.sections_created} section",
            f"• Bảng biểu đã tối ưu     : {self.tables_optimized} bảng",
        ]
        if self.notes:
            lines.append("")
            lines.append("Ghi chú:")
            for note in self.notes:
                lines.append(f"  - {note}")
        return "\n".join(lines)


# =============================================================================
# Regex Patterns for Vietnamese & English Academic Documents
# =============================================================================

FRONT_BACK_MATTER_H1 = [
    "LỜI CAM ĐOAN",
    "LỜI CẢM ƠN",
    "TÓM TẮT",
    "ABSTRACT",
    "LỜI NÓI ĐẦU",
    "LỜI MỞ ĐẦU",
    "MỞ ĐẦU",
    "MỤC LỤC",
    "DANH MỤC HÌNH VẼ",
    "DANH MỤC HÌNH ẢNH",
    "DANH MỤC CÁC HÌNH",
    "DANH MỤC BẢNG BIỂU",
    "DANH MỤC CÁC BẢNG",
    "DANH MỤC TỪ VIẾT TẮT",
    "DANH MỤC KÝ HIỆU",
    "DANH MỤC CHỮ VIẾT TẮT",
    "KẾT LUẬN",
    "KẾT LUẬN VÀ KIẾN NGHỊ",
    "KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN",
    "TÀI LIỆU THAM KHẢO",
    "REFERENCES",
    "PHỤ LỤC",
    "APPENDIX",
]

RE_H1_CHAPTER = re.compile(
    r"^(CHƯƠNG|Chương|CHAPTER|Chapter|PHẦN|Phần|PART|Part)\s+(\d+|[IVXLCDM]+)\b.*",
    re.UNICODE,
)
RE_H3_NUM = re.compile(r"^\d+\.\d+\.\d+\.?\s+\S+", re.UNICODE)
RE_H2_NUM = re.compile(r"^\d+\.\d+\.?\s+\S+", re.UNICODE)
RE_CAPTION = re.compile(
    r"^(Hình|HÌNH|Figure|Fig\.|Ảnh|Sơ đồ|Biểu đồ|Bảng|BẢNG|Table)\s+\d+[\.\d]*\s*[:\.\-–]?",
    re.UNICODE,
)


# =============================================================================
# XML Helper Functions
# =============================================================================


def _set_rfonts(rPr: OxmlElement, font_name: str) -> None:
    """Đặt đồng bộ font cho cả ascii, hAnsi, cs, eastAsia và xóa theme font."""
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if qn(attr) in rFonts.attrib:
            del rFonts.attrib[qn(attr)]
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)


def _set_run_font(run, font_name: str, size_pt: Optional[float] = None,
                  bold: Optional[bool] = None, italic: Optional[bool] = None,
                  color_rgb: Optional[Tuple[int, int, int]] = None) -> None:
    """Áp dụng font cho một run mà không phá hủy cấu trúc XML."""
    rPr = run._r.get_or_add_rPr()
    _set_rfonts(rPr, font_name)
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color_rgb is not None:
        run.font.color.rgb = RGBColor(*color_rgb)


def _set_style_font(style, font_name: str, size_pt: float,
                    bold: Optional[bool] = None, italic: Optional[bool] = None,
                    color_rgb: Optional[Tuple[int, int, int]] = None) -> None:
    """Cấu hình font cho một Word Style."""
    style.font.name = font_name
    style.font.size = Pt(size_pt)
    if bold is not None:
        style.font.bold = bold
    if italic is not None:
        style.font.italic = italic
    if color_rgb is not None:
        style.font.color.rgb = RGBColor(*color_rgb)
    rPr = style.element.get_or_add_rPr()
    _set_rfonts(rPr, font_name)


def _set_outline_level(paragraph, level: int) -> None:
    """Đặt w:outlineLvl (0=H1, 1=H2, 2=H3) để Word nhận diện mục lục tự động."""
    pPr = paragraph._p.get_or_add_pPr()
    existing = pPr.find(qn("w:outlineLvl"))
    if existing is not None:
        pPr.remove(existing)
    outline = OxmlElement("w:outlineLvl")
    outline.set(qn("w:val"), str(level))
    pPr.append(outline)


def _has_drawing_or_image(p_elm) -> bool:
    return bool(
        p_elm.findall(f".//{qn('w:drawing')}")
        or p_elm.findall(f".//{qn('w:pict')}")
        or p_elm.findall(f".//{qn('w:object')}")
    )


def _has_special_content(p_elm) -> bool:
    """Kiểm tra đoạn có chứa hình, công thức toán, ngắt trang/section, field hay không."""
    if _has_drawing_or_image(p_elm):
        return True
    if p_elm.findall(f".//{qn('w:sectPr')}"):
        return True
    if p_elm.findall(f".//{qn('w:br')}"):
        return True
    if p_elm.findall(f".//{qn('w:fldChar')}") or p_elm.findall(f".//{qn('w:fldSimple')}"):
        return True
    # Công thức toán OMML
    for child in p_elm.iter():
        if child.tag.endswith("}oMath") or child.tag.endswith("}oMathPara"):
            return True
    return False


def _is_list_paragraph(paragraph) -> bool:
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is not None and pPr.find(qn("w:numPr")) is not None:
        return True
    style_name = (paragraph.style.name or "").lower() if paragraph.style else ""
    if "list" in style_name or "bullet" in style_name:
        return True
    text = paragraph.text.lstrip()
    if text.startswith(("- ", "• ", "+ ", "* ", "– ", "— ")):
        return True
    return False


def _detect_heading_level(text: str) -> Optional[int]:
    """Nhận diện cấp độ Heading (1, 2, hoặc 3) từ văn bản."""
    clean = " ".join(text.strip().split())
    if not clean or len(clean) > 160:
        return None
    # Không gán heading cho câu dài kết thúc bằng dấu chấm (trừ tên chương)
    upper = clean.upper()

    # Heading 1: Chương / Phần
    if RE_H1_CHAPTER.match(clean):
        return 1

    # Heading 1: Các mục chuẩn mở đầu / kết thúc
    for kw in FRONT_BACK_MATTER_H1:
        if upper == kw or upper.startswith(kw + ":") or upper.startswith(kw + " "):
            if len(clean) <= 70:
                return 1

    # Heading 3: 1.1.1 ...
    if RE_H3_NUM.match(clean):
        if not clean.endswith(".") or len(clean) < 90:
            return 3

    # Heading 2: 1.1 ...
    if RE_H2_NUM.match(clean):
        if not clean.endswith(".") or len(clean) < 90:
            return 2

    return None


def _find_section_boundaries(
    paragraphs, cfg: FormatConfig
) -> Tuple[Optional[int], Optional[int]]:
    """
    Tìm vị trí bắt đầu của:
    - Section 2 (Phần mở đầu: Lời cảm ơn, Mục lục, Danh mục...)
    - Section 3 (Từ Chương 1 trở đi)
    Trả về (front_idx, main_idx) tính theo chỉ số trong danh sách paragraphs.
    """
    front_idx: Optional[int] = None
    main_idx: Optional[int] = None

    front_kws = [k.upper() for k in cfg.front_matter_keywords]
    main_kws = [k.upper() for k in cfg.main_body_keywords]

    for idx, p in enumerate(paragraphs):
        clean = " ".join(p.text.strip().split())
        if not clean or len(clean) > 140:
            continue
        upper = clean.upper()

        if main_idx is None:
            for kw in main_kws:
                if upper == kw or upper.startswith(kw + " ") or upper.startswith(kw + ":") or upper.startswith(kw + "."):
                    main_idx = idx
                    break

        if front_idx is None and idx > 0 and (main_idx is None or idx < main_idx):
            for kw in front_kws:
                if upper == kw or upper.startswith(kw + " ") or upper.startswith(kw + ":"):
                    front_idx = idx
                    break

    return front_idx, main_idx


def _apply_section_page_setup(section, cfg: FormatConfig) -> None:
    """Chuẩn hóa khổ giấy A4 và lề đóng gáy cho một section."""
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Cm(cfg.page_width_cm)
    section.page_height = Cm(cfg.page_height_cm)
    section.top_margin = Cm(cfg.margin_top_cm)
    section.bottom_margin = Cm(cfg.margin_bottom_cm)
    section.left_margin = Cm(cfg.margin_left_cm)
    section.right_margin = Cm(cfg.margin_right_cm)
    section.gutter = Cm(cfg.gutter_cm)
    section.header_distance = Cm(1.25)
    section.footer_distance = Cm(1.25)


def _clear_header_footer(hf) -> None:
    """Xóa toàn bộ nội dung hiện có trong header hoặc footer."""
    for p in list(hf.paragraphs):
        p_elm = p._element
        # Giữ lại đoạn đầu tiên (Word yêu cầu tối thiểu 1 đoạn trong header/footer)
        if p is hf.paragraphs[0]:
            for child in list(p_elm):
                if child.tag != qn("w:pPr"):
                    p_elm.remove(child)
        else:
            p_elm.getparent().remove(p_elm)
    for tbl in list(hf.tables):
        tbl._element.getparent().remove(tbl._element)


def _add_page_number(
    section,
    fmt: str,
    start: int,
    font_name: str,
    size_pt: float,
    align: str = "center",
    location: str = "header",
) -> None:
    """
    Thêm số trang động (Word PAGE field) vào Header (lề trên - chuẩn NĐ 30)
    hoặc Footer (lề dưới) của section, đồng thời cấu hình w:pgNumType.
    """
    section.different_first_page_header_footer = False
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False

    _clear_header_footer(section.header)
    _clear_header_footer(section.footer)

    target_hf = section.header if location == "header" else section.footer
    target_p = (
        target_hf.paragraphs[0]
        if target_hf.paragraphs
        else target_hf.add_paragraph()
    )
    target_p.alignment = (
        WD_ALIGN_PARAGRAPH.RIGHT if align == "right" else WD_ALIGN_PARAGRAPH.CENTER
    )
    target_p.paragraph_format.space_before = Pt(0)
    target_p.paragraph_format.space_after = Pt(0)
    target_p.paragraph_format.first_line_indent = Cm(0)

    # Tạo Word PAGE field chuẩn OOXML (kiểu chữ đứng, Times New Roman)
    run = target_p.add_run()
    _set_run_font(run, font_name, size_pt=size_pt, italic=False, color_rgb=(0, 0, 0))

    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")

    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = " PAGE "

    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")

    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")

    run._r.append(fld_begin)
    run._r.append(instr_text)
    run._r.append(fld_sep)
    run._r.append(fld_end)

    # Đặt w:pgNumType trên sectPr của section
    sectPr = section._sectPr
    existing_pg = sectPr.find(qn("w:pgNumType"))
    if existing_pg is not None:
        sectPr.remove(existing_pg)
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:fmt"), fmt)
    pgNumType.set(qn("w:start"), str(start))
    sectPr.append(pgNumType)


def _set_section_start_next_page(section) -> None:
    sectPr = section._sectPr
    existing = sectPr.find(qn("w:type"))
    if existing is not None:
        sectPr.remove(existing)
    sec_type = OxmlElement("w:type")
    sec_type.set(qn("w:val"), "nextPage")
    sectPr.append(sec_type)


def _insert_section_break_before(target_p_elm, base_sectPr: OxmlElement) -> None:
    """
    Chèn ngắt section (Next Page) ngay trước phần tử target_p_elm.
    Trong OOXML, w:sectPr đặt trong w:pPr của đoạn ngay TRƯỚC target_p_elm
    sẽ kết thúc section cũ và bắt đầu section mới tại target_p_elm.
    """
    body = target_p_elm.getparent()
    prev_elm = target_p_elm.getprevious()

    # Nếu trước đó là một đoạn văn chưa có sectPr, gắn trực tiếp vào đoạn đó
    if prev_elm is not None and prev_elm.tag == qn("w:p"):
        pPr = prev_elm.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            prev_elm.insert(0, pPr)
        # Xóa ngắt trang thủ công (w:br type="page") thừa để tránh tạo trang trắng
        for br in prev_elm.findall(f".//{qn('w:br')}"):
            if br.get(qn("w:type")) == "page":
                br.getparent().remove(br)
        if pPr.find(qn("w:sectPr")) is None:
            pPr.append(copy.deepcopy(base_sectPr))
            return

    # Nếu phần tử trước là bảng hoặc không có, tạo một đoạn trống chứa sectPr
    new_p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    pPr.append(copy.deepcopy(base_sectPr))
    new_p.append(pPr)
    body.insert(body.index(target_p_elm), new_p)


def _insert_toc_after(doc: Document, heading_paragraph, cfg: FormatConfig) -> bool:
    """Chèn trường Mục lục tự động (TOC) ngay sau tiêu đề 'MỤC LỤC' nếu chưa có."""
    # Kiểm tra tài liệu đã có trường TOC hay chưa
    for instr in doc.element.body.findall(f".//{qn('w:instrText')}"):
        if instr.text and "TOC" in instr.text.upper():
            return False

    p_elm = OxmlElement("w:p")
    r_elm = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    _set_rfonts(rPr, cfg.font_name)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(cfg.body_font_size_pt * 2)))
    rPr.append(sz)
    r_elm.append(rPr)

    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = ' TOC \\o "1-3" \\h \\z \\u '
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    placeholder = OxmlElement("w:t")
    placeholder.text = "[Nhấn chuột phải -> Update Field để cập nhật Mục lục tự động trong Word]"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")

    r_elm.append(fld_begin)
    r_elm.append(instr_text)
    r_elm.append(fld_sep)
    r_elm.append(placeholder)
    r_elm.append(fld_end)
    p_elm.append(r_elm)

    heading_paragraph._p.addnext(p_elm)

    # Bật tự động cập nhật trường khi mở Word
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        uf = OxmlElement("w:updateFields")
        uf.set(qn("w:val"), "true")
        settings.append(uf)
    return True


def _set_cell_margins(cell, top: int = 60, bottom: int = 60,
                      left: int = 100, right: int = 100) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn("w:tcMar"))
    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = tcMar.find(qn(f"w:{side}"))
        if node is None:
            node = OxmlElement(f"w:{side}")
            tcMar.append(node)
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")


def _ensure_table_borders(table) -> None:
    """Đảm bảo bảng có viền gọn gàng nếu chưa thiết lập viền."""
    tblPr = table._tbl.tblPr
    if tblPr.find(qn("w:tblBorders")) is None:
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '  <w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            '  <w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            '  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            '  <w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            '  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            '  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
            "</w:tblBorders>"
        )
        tblPr.append(borders)


def _optimize_single_table(table, printable_width_cm: float, cfg: FormatConfig) -> None:
    """Tối ưu một bảng: cỡ chữ theo số cột, độ rộng không tràn lề, lặp tiêu đề."""
    if not table.rows:
        return

    # Đếm số cột thực tế từ tblGrid hoặc số ô lớn nhất
    tblGrid = table._tbl.find(qn("w:tblGrid"))
    grid_cols = tblGrid.findall(qn("w:gridCol")) if tblGrid is not None else []
    num_cols = max(len(grid_cols), max(len(r.cells) for r in table.rows))
    if num_cols == 0:
        return

    # 1. Tự động thu nhỏ font chữ đối với bảng có nhiều cột
    if num_cols <= 4:
        table_font_pt = min(cfg.body_font_size_pt, 12.0)
    elif num_cols <= 6:
        table_font_pt = 11.0
    elif num_cols <= 8:
        table_font_pt = 10.0
    else:
        table_font_pt = 9.0

    # 2. Căn giữa bảng & đặt tổng chiều rộng bằng 100% vùng in (đơn vị twips: 1 cm ≈ 566.93 twips)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    total_twips = int(printable_width_cm * 566.93)

    tblPr = table._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(total_twips))
    tblW.set(qn("w:type"), "dxa")

    tblLayout = tblPr.find(qn("w:tblLayout"))
    if tblLayout is None:
        tblLayout = OxmlElement("w:tblLayout")
        tblPr.append(tblLayout)
    tblLayout.set(qn("w:type"), "autofit")

    _ensure_table_borders(table)

    # Ước lượng tỷ lệ chiều rộng cột dựa trên độ dài nội dung để tránh vỡ chữ
    col_weights = [6.0] * num_cols
    for row in table.rows:
        for c_idx, cell in enumerate(row.cells):
            if c_idx < num_cols:
                txt_len = len(" ".join(cell.text.split()))
                # Giới hạn trọng số để 1 cột dài không ép các cột khác quá hẹp
                col_weights[c_idx] = max(col_weights[c_idx], min(float(txt_len) + 4.0, 45.0))

    weight_sum = sum(col_weights)
    min_col_twips = max(450, int(total_twips / (num_cols * 2.2)))
    raw_widths = [max(min_col_twips, int(total_twips * (w / weight_sum))) for w in col_weights]
    # Chuẩn hóa lại để tổng đúng bằng total_twips
    scale = total_twips / sum(raw_widths)
    col_widths = [int(w * scale) for w in raw_widths]
    col_widths[-1] += total_twips - sum(col_widths)

    # Cập nhật tblGrid
    if tblGrid is not None:
        for gc in list(tblGrid):
            tblGrid.remove(gc)
    else:
        tblGrid = OxmlElement("w:tblGrid")
        tblPr.addnext(tblGrid)
    for w_twip in col_widths:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w_twip))
        tblGrid.append(gc)

    # 3. Định dạng từng dòng & ô
    for r_idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()

        # Lặp lại dòng tiêu đề khi bảng chuyển sang trang mới
        if r_idx == 0 and cfg.table_repeat_header:
            if trPr.find(qn("w:tblHeader")) is None:
                trPr.append(OxmlElement("w:tblHeader"))

        # Không cắt ngang một dòng bảng qua hai trang
        if cfg.table_prevent_row_split:
            if trPr.find(qn("w:cantSplit")) is None:
                trPr.append(OxmlElement("w:cantSplit"))

        seen_tcs = set()
        for c_idx, cell in enumerate(row.cells):
            if id(cell._tc) in seen_tcs:
                continue
            seen_tcs.add(id(cell._tc))

            _set_cell_margins(cell, top=60, bottom=60, left=85, right=85)

            # Cập nhật độ rộng ô (nếu không phải ô gộp ngang gridSpan > 1)
            tcPr = cell._tc.get_or_add_tcPr()
            grid_span_elm = tcPr.find(qn("w:gridSpan"))
            span = int(grid_span_elm.get(qn("w:val"), "1")) if grid_span_elm is not None else 1
            if c_idx + span <= len(col_widths):
                cell_twips = sum(col_widths[c_idx : c_idx + span])
                tcW = tcPr.find(qn("w:tcW"))
                if tcW is None:
                    tcW = OxmlElement("w:tcW")
                    tcPr.append(tcW)
                tcW.set(qn("w:w"), str(cell_twips))
                tcW.set(qn("w:type"), "dxa")

            for p in cell.paragraphs:
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(2)
                p.paragraph_format.first_line_indent = Cm(0)
                if r_idx == 0:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in p.runs:
                    _set_run_font(
                        run,
                        cfg.font_name,
                        size_pt=table_font_pt,
                        bold=True if (r_idx == 0 and cfg.table_header_bold) else None,
                    )


# =============================================================================
# 1. Inspect Document (Kiểm tra định dạng)
# =============================================================================


def inspect_document(docx_path: str | Path, cfg: Optional[FormatConfig] = None) -> InspectionReport:
    """Quét và báo cáo các lỗi định dạng hiện có trong file Word (không sửa file)."""
    cfg = cfg or FormatConfig()
    path = Path(docx_path)
    doc = Document(str(path))
    report = InspectionReport(
        file_path=str(path),
        total_paragraphs=len(doc.paragraphs),
        total_tables=len(doc.tables),
        total_sections=len(doc.sections),
    )

    # Kiểm tra khổ giấy & lề
    for idx, sec in enumerate(doc.sections, 1):
        w_cm = round(sec.page_width.cm, 1) if sec.page_width else 0
        h_cm = round(sec.page_height.cm, 1) if sec.page_height else 0
        if abs(w_cm - cfg.page_width_cm) > 0.3 or abs(h_cm - cfg.page_height_cm) > 0.3:
            report.issues.append(
                f"Section {idx}: Khổ giấy chưa chuẩn A4 ({w_cm}×{h_cm} cm, chuẩn {cfg.page_width_cm}×{cfg.page_height_cm} cm)."
            )
        lm = round(sec.left_margin.cm, 1) if sec.left_margin else 0
        rm = round(sec.right_margin.cm, 1) if sec.right_margin else 0
        tm = round(sec.top_margin.cm, 1) if sec.top_margin else 0
        bm = round(sec.bottom_margin.cm, 1) if sec.bottom_margin else 0
        if (
            abs(lm - cfg.margin_left_cm) > 0.2
            or abs(rm - cfg.margin_right_cm) > 0.2
            or abs(tm - cfg.margin_top_cm) > 0.2
            or abs(bm - cfg.margin_bottom_cm) > 0.2
        ):
            report.issues.append(
                f"Section {idx}: Lề trang ({tm}/{bm}/{lm}/{rm} cm) chưa đúng chuẩn đóng gáy "
                f"({cfg.margin_top_cm}/{cfg.margin_bottom_cm}/{cfg.margin_left_cm}/{cfg.margin_right_cm} cm)."
            )

    # Kiểm tra phân chia 3 Section
    front_idx, main_idx = _find_section_boundaries(doc.paragraphs, cfg)
    report.detected_front_matter_idx = front_idx
    report.detected_main_body_idx = main_idx
    if len(doc.sections) < 3 and (front_idx is not None or main_idx is not None):
        report.issues.append(
            f"Tài liệu hiện có {len(doc.sections)} section (cần tách 3 section độc lập: Trang bìa / Phần mở đầu / Chương 1+)."
        )

    # Kiểm tra đoạn văn, font, dòng trống, ảnh, heading
    wrong_font_runs = 0
    wrong_size_runs = 0
    empty_para_count = 0
    unjustified_count = 0
    oversized_images = 0
    uncentered_images = 0
    unstyled_headings = 0

    printable_w_emu = int(
        Cm(cfg.page_width_cm - cfg.margin_left_cm - cfg.margin_right_cm - cfg.gutter_cm)
    )

    for idx, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        if not text:
            if not _has_special_content(p._p):
                empty_para_count += 1
        else:
            lvl = _detect_heading_level(text)
            if lvl is not None:
                key = f"Heading {lvl}"
                report.detected_headings[key] += 1
                if (p.style.name if p.style else "") != key:
                    unstyled_headings += 1
            elif (front_idx is None or idx >= front_idx) and not _is_list_paragraph(p):
                if p.alignment != WD_ALIGN_PARAGRAPH.JUSTIFY and not RE_CAPTION.match(text):
                    unjustified_count += 1

            for run in p.runs:
                if not run.text.strip():
                    continue
                fname = run.font.name
                if fname and fname.lower() != cfg.font_name.lower():
                    wrong_font_runs += 1
                if lvl is None and (front_idx is None or idx >= front_idx):
                    if run.font.size and abs(run.font.size.pt - cfg.body_font_size_pt) > 0.5:
                        wrong_size_runs += 1

        # Kiểm tra hình ảnh
        if _has_drawing_or_image(p._p):
            drawings = p._p.findall(f".//{qn('w:drawing')}")
            report.total_images += max(1, len(drawings))
            if p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                uncentered_images += 1
            for extent in p._p.findall(f".//{qn('wp:extent')}"):
                cx = int(extent.get("cx", "0"))
                if cx > printable_w_emu:
                    oversized_images += 1

    if wrong_font_runs > 0:
        report.issues.append(f"Có {wrong_font_runs} đoạn/run chưa dùng font {cfg.font_name}.")
    if wrong_size_runs > 0:
        report.issues.append(f"Có {wrong_size_runs} đoạn/run nội dung chưa đúng cỡ chữ {cfg.body_font_size_pt:g}pt.")
    if unjustified_count > 0:
        report.issues.append(f"Có {unjustified_count} đoạn nội dung chưa căn đều hai bên (Justify).")
    if empty_para_count > 0:
        report.issues.append(f"Có {empty_para_count} dòng Enter trống thừa cần xóa.")
    if uncentered_images > 0:
        report.issues.append(f"Có {uncentered_images} hình ảnh chưa được căn giữa.")
    if oversized_images > 0:
        report.issues.append(f"Có {oversized_images} hình ảnh vượt quá lề trang (tràn lề).")
    if unstyled_headings > 0:
        report.issues.append(f"Có {unstyled_headings} tiêu đề chương/mục chưa được gán style Heading 1/2/3.")

    # Kiểm tra bảng biểu
    tables_missing_repeat = 0
    wide_tables = 0
    for tbl in doc.tables:
        if not tbl.rows:
            continue
        trPr = tbl.rows[0]._tr.find(qn("w:trPr"))
        if trPr is None or trPr.find(qn("w:tblHeader")) is None:
            tables_missing_repeat += 1
        num_cols = max(len(r.cells) for r in tbl.rows)
        if num_cols >= 5:
            wide_tables += 1

    if tables_missing_repeat > 0:
        report.issues.append(
            f"Có {tables_missing_repeat}/{len(doc.tables)} bảng chưa bật lặp lại dòng tiêu đề khi sang trang."
        )
    if wide_tables > 0:
        report.issues.append(
            f"Có {wide_tables} bảng nhiều cột (≥5 cột) cần tối ưu cỡ chữ và độ rộng cột."
        )

    return report


# =============================================================================
# 2. Format Document (Tự động sửa & chuẩn hóa toàn diện)
# =============================================================================


def format_document(
    input_path: str | Path,
    output_path: Optional[str | Path] = None,
    cfg: Optional[FormatConfig] = None,
) -> FormatResult:
    """Thực hiện chuẩn hóa toàn diện file .docx và lưu ra tệp đầu ra."""
    cfg = cfg or FormatConfig()
    in_path = Path(input_path)
    if output_path is None:
        out_path = in_path.with_name(f"{in_path.stem}_chuan_hoa{in_path.suffix}")
    else:
        out_path = Path(output_path)

    doc = Document(str(in_path))
    result = FormatResult(input_path=str(in_path), output_path=str(out_path))

    # -------------------------------------------------------------------------
    # Bước 1: Chuẩn hóa Style nền (Normal, Heading 1/2/3)
    # -------------------------------------------------------------------------
    if "Normal" in doc.styles:
        normal_style = doc.styles["Normal"]
        _set_style_font(normal_style, cfg.font_name, cfg.body_font_size_pt, color_rgb=(0, 0, 0))
        normal_style.paragraph_format.line_spacing = cfg.line_spacing
        normal_style.paragraph_format.space_before = Pt(cfg.space_before_pt)
        normal_style.paragraph_format.space_after = Pt(cfg.space_after_pt)

    heading_specs = {
        "Heading 1": (cfg.h1_size_pt, True, False, 12, 6, WD_ALIGN_PARAGRAPH.CENTER),
        "Heading 2": (cfg.h2_size_pt, True, False, 10, 6, WD_ALIGN_PARAGRAPH.LEFT),
        "Heading 3": (cfg.h3_size_pt, True, True, 6, 4, WD_ALIGN_PARAGRAPH.LEFT),
    }
    for h_name, (h_size, h_bold, h_italic, sb, sa, h_align) in heading_specs.items():
        if h_name in doc.styles:
            h_style = doc.styles[h_name]
            _set_style_font(
                h_style, cfg.font_name, h_size, bold=h_bold, italic=h_italic, color_rgb=(0, 0, 0)
            )
            h_style.paragraph_format.space_before = Pt(sb)
            h_style.paragraph_format.space_after = Pt(sa)
            h_style.paragraph_format.line_spacing = cfg.line_spacing
            h_style.paragraph_format.keep_with_next = True
            h_style.paragraph_format.first_line_indent = Cm(0)
            h_style.paragraph_format.alignment = h_align

    # -------------------------------------------------------------------------
    # Bước 2: Tìm ranh giới Trang bìa / Phần mở đầu / Chương 1
    # -------------------------------------------------------------------------
    front_idx, main_idx = _find_section_boundaries(doc.paragraphs, cfg)
    front_p_elm = doc.paragraphs[front_idx]._p if front_idx is not None else None
    main_p_elm = doc.paragraphs[main_idx]._p if main_idx is not None else None

    cover_end_idx = (
        front_idx
        if front_idx is not None
        else (main_idx if main_idx is not None else 0)
    )

    # -------------------------------------------------------------------------
    # Bước 3: Định dạng từng đoạn văn, gán Heading, căn giữa & thu nhỏ hình ảnh
    # -------------------------------------------------------------------------
    printable_w_cm = cfg.page_width_cm - cfg.margin_left_cm - cfg.margin_right_cm - cfg.gutter_cm
    printable_h_cm = cfg.page_height_cm - cfg.margin_top_cm - cfg.margin_bottom_cm
    max_img_w_emu = int(Cm(printable_w_cm) * 0.98)
    max_img_h_emu = int(Cm(printable_h_cm) * 0.82)

    muc_luc_paragraph = None
    prev_was_image = False

    for idx, p in enumerate(doc.paragraphs):
        is_cover = cfg.preserve_cover_layout and (cover_end_idx > 0 and idx < cover_end_idx)
        text = p.text.strip()

        # 3a. Xử lý hình ảnh trong đoạn
        if cfg.center_and_fit_images and _has_drawing_or_image(p._p):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.right_indent = Cm(0)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(4)
            result.images_centered += 1

            # Kiểm tra & thu nhỏ kích thước ảnh nếu tràn lề
            for drawing in p._p.findall(f".//{qn('w:drawing')}"):
                for container in (
                    drawing.findall(qn("wp:inline")) + drawing.findall(qn("wp:anchor"))
                ):
                    extent = container.find(qn("wp:extent"))
                    if extent is None:
                        continue
                    cx = int(extent.get("cx", "0"))
                    cy = int(extent.get("cy", "0"))
                    if cx > 0 and cy > 0 and (cx > max_img_w_emu or cy > max_img_h_emu):
                        scale = min(max_img_w_emu / cx, max_img_h_emu / cy)
                        new_cx = int(cx * scale)
                        new_cy = int(cy * scale)
                        extent.set("cx", str(new_cx))
                        extent.set("cy", str(new_cy))
                        # Đồng bộ a:xfrm/a:ext bên trong để Word render đúng kích thước mới
                        for a_ext in container.findall(f".//{qn('a:xfrm')}/{qn('a:ext')}"):
                            a_ext.set("cx", str(new_cx))
                            a_ext.set("cy", str(new_cy))
                        result.images_resized += 1

            prev_was_image = True
            if not text:
                continue

        # 3b. Trang bìa: đồng bộ font Times New Roman, giữ bố cục căn giữa & cỡ chữ bìa
        if is_cover:
            for run in p.runs:
                _set_run_font(run, cfg.font_name)
            prev_was_image = False
            continue

        # 3c. Nhận diện & gán Heading 1/2/3
        heading_level = _detect_heading_level(text) if cfg.auto_assign_headings else None
        if heading_level is not None:
            style_name = f"Heading {heading_level}"
            if style_name in doc.styles:
                p.style = doc.styles[style_name]
            _set_outline_level(p, heading_level - 1)
            h_size, h_bold, h_italic, sb, sa, h_align = heading_specs[style_name]
            p.alignment = h_align
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(sb)
            p.paragraph_format.space_after = Pt(sa)
            p.paragraph_format.line_spacing = cfg.line_spacing
            p.paragraph_format.keep_with_next = True

            for run in p.runs:
                _set_run_font(
                    run,
                    cfg.font_name,
                    size_pt=h_size,
                    bold=h_bold,
                    italic=h_italic,
                    color_rgb=(0, 0, 0),
                )
            result.headings_assigned[style_name] += 1

            if " ".join(text.upper().split()) == "MỤC LỤC":
                muc_luc_paragraph = p
            prev_was_image = False
            continue

        # 3d. Chú thích hình ảnh / bảng biểu
        if cfg.format_captions and text and (RE_CAPTION.match(text) or prev_was_image and len(text) < 120):
            if RE_CAPTION.match(text):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(6)
                p.paragraph_format.line_spacing = 1.15
                for run in p.runs:
                    _set_run_font(
                        run,
                        cfg.font_name,
                        size_pt=cfg.body_font_size_pt - 1,
                        italic=True,
                        color_rgb=(0, 0, 0),
                    )
                prev_was_image = False
                continue

        # 3e. Đoạn nội dung thường
        prev_was_image = False
        if text:
            p.paragraph_format.line_spacing = cfg.line_spacing
            p.paragraph_format.space_before = Pt(cfg.space_before_pt)
            p.paragraph_format.space_after = Pt(cfg.space_after_pt)

            if cfg.justify_body and p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

            if not _is_list_paragraph(p) and p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                p.paragraph_format.first_line_indent = Cm(cfg.first_line_indent_cm)

            for run in p.runs:
                _set_run_font(run, cfg.font_name, size_pt=cfg.body_font_size_pt)

    # -------------------------------------------------------------------------
    # Bước 4: Xóa các dòng Enter thừa
    # -------------------------------------------------------------------------
    if cfg.remove_empty_paragraphs:
        consecutive_cover_empty = 0
        # Lấy danh sách hiện tại để duyệt an toàn
        all_ps = list(doc.paragraphs)
        for idx, p in enumerate(all_ps):
            p_elm = p._p
            if p_elm is front_p_elm or p_elm is main_p_elm:
                continue
            is_cover = cfg.preserve_cover_layout and (cover_end_idx > 0 and idx < cover_end_idx)
            if not p.text.strip() and not _has_special_content(p_elm):
                if is_cover:
                    # Trên trang bìa giữ tối đa 1 dòng trống liên tiếp để không phá bố cục bìa
                    consecutive_cover_empty += 1
                    if consecutive_cover_empty <= 1:
                        continue
                parent = p_elm.getparent()
                if parent is not None:
                    parent.remove(p_elm)
                    result.empty_paragraphs_removed += 1
            else:
                consecutive_cover_empty = 0

    # -------------------------------------------------------------------------
    # Bước 5: Chèn Mục lục tự động (nếu có tiêu đề MỤC LỤC)
    # -------------------------------------------------------------------------
    if cfg.insert_auto_toc and muc_luc_paragraph is not None:
        result.toc_inserted = _insert_toc_after(doc, muc_luc_paragraph, cfg)

    # -------------------------------------------------------------------------
    # Bước 6: Phân chia 3 Section độc lập & Đánh số trang
    # -------------------------------------------------------------------------
    if cfg.setup_sections_and_page_numbers:
        # Dọn các w:sectPr cũ nằm rải rác trong đoạn văn để dựng lại 3 section sạch
        for old_sect in list(doc.element.body.findall(f".//{qn('w:pPr')}/{qn('w:sectPr')}")):
            old_sect.getparent().remove(old_sect)

        # Tạo bản mẫu sectPr sạch dựa trên sectPr cuối tài liệu
        body_sectPr = doc.sections[-1]._sectPr
        template_sectPr = OxmlElement("w:sectPr")
        for tag in ("w:pgSz", "w:pgMar", "w:cols", "w:docGrid"):
            child = body_sectPr.find(qn(tag))
            if child is not None:
                template_sectPr.append(copy.deepcopy(child))

        has_front = front_p_elm is not None and front_p_elm.getparent() is doc.element.body
        has_main = main_p_elm is not None and main_p_elm.getparent() is doc.element.body

        if has_front:
            _insert_section_break_before(front_p_elm, template_sectPr)
        if has_main:
            _insert_section_break_before(main_p_elm, template_sectPr)

        # Áp dụng khổ giấy A4 + lề đóng gáy cho tất cả section
        sections = doc.sections
        result.sections_created = len(sections)
        for sec in sections:
            _apply_section_page_setup(sec, cfg)

        if has_front and has_main and len(sections) >= 3:
            # Section 0: Trang bìa — Không đánh số trang
            sections[0].header.is_linked_to_previous = False
            sections[0].footer.is_linked_to_previous = False
            _clear_header_footer(sections[0].header)
            _clear_header_footer(sections[0].footer)

            # Section 1: Phần mở đầu — Số La Mã (i, ii hoặc I, II)
            _set_section_start_next_page(sections[1])
            _add_page_number(
                sections[1],
                fmt=cfg.roman_format,
                start=1,
                font_name=cfg.font_name,
                size_pt=cfg.page_number_size_pt,
                align=cfg.page_number_align,
                location=cfg.page_number_location,
            )

            # Section 2: Từ Chương 1 — Số Ả Rập (1, 2, 3...) bắt đầu lại từ 1
            _set_section_start_next_page(sections[2])
            _add_page_number(
                sections[2],
                fmt="decimal",
                start=1,
                font_name=cfg.font_name,
                size_pt=cfg.page_number_size_pt,
                align=cfg.page_number_align,
                location=cfg.page_number_location,
            )
            loc_label = "Lề trên (Header)" if cfg.page_number_location == "header" else "Lề dưới (Footer)"
            result.notes.append(
                f"Đã tách 3 Section độc lập (số trang ở {loc_label}, cỡ {cfg.page_number_size_pt:g}pt): "
                f"Trang bìa (không số), Phần mở đầu ({cfg.roman_format}), "
                "và Chương 1 trở đi (1, 2, 3... bắt đầu từ 1)."
            )
        elif has_main and len(sections) >= 2:
            sections[0].header.is_linked_to_previous = False
            sections[0].footer.is_linked_to_previous = False
            _clear_header_footer(sections[0].header)
            _clear_header_footer(sections[0].footer)
            _set_section_start_next_page(sections[1])
            _add_page_number(
                sections[1],
                fmt="decimal",
                start=1,
                font_name=cfg.font_name,
                size_pt=cfg.page_number_size_pt,
                align=cfg.page_number_align,
                location=cfg.page_number_location,
            )
            result.notes.append(
                "Không tìm thấy mục Phần mở đầu (Lời cảm ơn/Mục lục); đã tách 2 Section: "
                "Trang bìa (không số) và Từ Chương 1 (đánh số 1, 2, 3...)."
            )
        else:
            result.notes.append(
                "Chưa nhận diện đủ mốc 'Phần mở đầu' và 'Chương 1' để tách đủ 3 Section; "
                "đã chuẩn hóa khổ giấy A4 và lề đóng gáy."
            )
    else:
        for sec in doc.sections:
            _apply_section_page_setup(sec, cfg)
        result.sections_created = len(doc.sections)

    # -------------------------------------------------------------------------
    # Bước 7: Tối ưu bảng biểu
    # -------------------------------------------------------------------------
    if cfg.optimize_tables:
        for table in doc.tables:
            _optimize_single_table(table, printable_w_cm, cfg)
            result.tables_optimized += 1

    # Lưu tệp kết quả
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return result
