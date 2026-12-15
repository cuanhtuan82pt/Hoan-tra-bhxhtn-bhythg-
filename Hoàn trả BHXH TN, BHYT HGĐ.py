import io
import zipfile
import subprocess
import tempfile
import os
import pandas as pd
import streamlit as st
import streamlit as st
import docx
from docx import Document
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from num2words import num2words
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side

st.set_page_config(page_title="Hệ thống Xuất Hồ Sơ Hoàn Trả BHXH/BHYT", page_icon="📄", layout="wide")


CAU_HINH_DON_VI = {
    "Bảo hiểm xã hội cơ sở Lâm Thao": {
        "cap_tren": "BẢO HIỂM XÃ HỘI TỈNH PHÚ THỌ",
        "ten_don_vi": "BẢO HIỂM XÃ HỘI CƠ SỞ LÂM THAO",
        "ten_ngan": "BHXH cơ sở Lâm Thao",
        "kinh_gui": "Kính gửi: Phó Giám đốc BHXH Cơ sở Lâm Thao.",
        "dia_danh_phieu": "Lâm Thao",
        "dia_danh_bieu": "Lâm Thao",
        "chuc_danh_ky": "KT. GIÁM ĐỐC\nPHÓ GIÁM ĐỐC"
    },
    "Bảo hiểm xã hội cơ sở Phù Ninh": {
        "cap_tren": "BẢO HIỂM XÃ HỘI TỈNH PHÚ THỌ",
        "ten_don_vi": "BẢO HIỂM XÃ HỘI CƠ SỞ PHÙ NINH",
        "ten_ngan": "BHXH cơ sở Phù Ninh",
        "kinh_gui": "Kính gửi: Phó Giám đốc BHXH Cơ sở Phù Ninh.",
        "dia_danh_phieu": "Phù Ninh",
        "dia_danh_bieu": "Phù Ninh",
        "chuc_danh_ky": "KT. GIÁM ĐỐC\nPHÓ GIÁM ĐỐC"
    },
    "Bảo hiểm xã hội tỉnh Phú Thọ": {
        "cap_tren": "BẢO HIỂM XÃ HỘI VIỆT NAM",
        "ten_don_vi": "BẢO HIỂM XÃ HỘI TỈNH PHÚ THỌ",
        "ten_ngan": "BHXH tỉnh Phú Thọ",
        "kinh_gui": "Kính gửi: Phó Giám đốc BHXH tỉnh Phú Thọ.",
        "dia_danh_phieu": "Phú Thọ",
        "dia_danh_bieu": "Phú Thọ",
        "chuc_danh_ky": "KT. GIÁM ĐỐC\nPHÓ GIÁM ĐỐC"
    
    }
}

def doc_tien_bang_chu(so_tien):
    return num2words(so_tien, lang='vi').capitalize() + " đồng"

def xoa_vien_bang(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)

def ke_vien_bang(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:left w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:bottom w:val="single" w:sz="6" w:space="0" w:color="auto"/>
            <w:right w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:insideH w:val="single" w:sz="6" w:space="0" w:color="000000"/>
            <w:insideV w:val="single" w:sz="6" w:space="0" w:color="000000"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)

def can_le_o(cell, top=0, bottom=0, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def them_chu(p, text, bold=False, italic=False, size=13):
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.name = 'Times New Roman'
    r.font.size = Pt(size)
    r._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    return r
    
def tao_phieu_trinh_bytes(du_lieu):
    doc = Document()

    # Thu gọn giãn dòng mặc định toàn bộ phiếu trình để gói gọn trong 1 trang A4
    style = doc.styles['Normal']
    style.paragraph_format.line_spacing = 1.05
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(2)

    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Mm(10)
    section.bottom_margin = Mm(10)
    section.left_margin = Mm(20)
    section.right_margin = Mm(15)

    dv = du_lieu["don_vi"]
    so_tien_int = int(du_lieu["so_tien_hoan"])
    tien_so = f"{so_tien_int:,}".replace(",", ".")
    tien_chu = doc_tien_bang_chu(so_tien_int)

    header_table = doc.add_table(rows=1, cols=2)
    header_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    header_table.autofit = False
    xoa_vien_bang(header_table)

    header_table.columns[0].width = Mm(75)
    header_table.columns[1].width = Mm(95)

    c_left = header_table.cell(0, 0)
    can_le_o(c_left, left=10, right=10)
    p = c_left.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(0)
    if dv["cap_tren"]:
        them_chu(p, dv["cap_tren"], size=11.5)
        p = c_left.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)

    them_chu(p, dv["ten_don_vi"], bold=True, size=11.5)

    p = c_left.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    them_chu(p, "—————————", bold=True, size=10)

    c_right = header_table.cell(0, 1)
    can_le_o(c_right, left=10, right=10)
    p = c_right.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(0)
    them_chu(p, "CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM", bold=True, size=11.5)

    p = c_right.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(0)
    them_chu(p, "Độc lập - Tự do - Hạnh phúc", bold=True, size=12.5)

    p = c_right.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    them_chu(p, "———————————————", bold=True, size=10)

    p = c_right.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_after = Pt(0)
    them_chu(p, f"{dv['dia_danh_phieu']}, ngày {du_lieu['ngay']} tháng {du_lieu['thang']} năm {du_lieu['nam']}", italic=True, size=13)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(4)
    p_title.paragraph_format.space_after = Pt(2)
    them_chu(p_title, "PHIẾU TRÌNH GIẢI QUYẾT CÔNG VIỆC", bold=True, size=14)

    p_kg = doc.add_paragraph()

    p_kg.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_kg.paragraph_format.space_after = Pt(8)
    them_chu(p_kg, dv["kinh_gui"], bold=True, size=13)

    p_vd = doc.add_paragraph()
    p_vd.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_vd.paragraph_format.first_line_indent = Mm(10)
    p_vd.paragraph_format.space_after = Pt(8)
    them_chu(p_vd, "Vấn đề trình: ", bold=True, size=13)
    if du_lieu["loai_ho_so"] == "BHYT":
        them_chu(p_vd, f"Thực hiện hoàn trả tiền BHYT HGĐ {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']}.", size=13)
    else:
        them_chu(p_vd, f"Thực hiện hoàn trả tiền BHXH tự nguyện cho {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']}.", size=13)
    main_table = doc.add_table(rows=2, cols=2)
    main_table.style = 'Table Grid'
    main_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    main_table.autofit = False
    main_table.columns[0].width = Mm(105)
    main_table.columns[1].width = Mm(70)
    cell_1 = main_table.cell(0, 0)
    can_le_o(cell_1, top=80, bottom=80, left=130, right=130)
    p1 = cell_1.paragraphs[0]
    them_chu(p1, "1. Tóm tắt nội dung.", bold=True, size=13)

    p2 = cell_1.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p2.paragraph_format.first_line_indent = Mm(8)
    p2.paragraph_format.space_before = Pt(2)
    them_chu(p2, "Căn cứ vào hồ sơ tiếp nhận số: ", size=13)
    them_chu(p2, f"{du_lieu['so_ho_so']} ", bold=True, size=13)

    if du_lieu["loai_ho_so"] == "BHYT":
        them_chu(p2, f"{du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']}, tham gia tại mã ({du_lieu['ma_diem_thu']}) về việc hoàn trả tiền BHYT HGĐ.", size=13)
        p3 = cell_1.add_paragraph()
        p3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p3.paragraph_format.first_line_indent = Mm(8)
        them_chu(p3, f"Sau khi đối chiếu hồ sơ tiếp nhận với dữ liệu quản lý trên phần mềm TST, {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']} hạn thẻ từ ngày {du_lieu['tu_thoi_gian']} đến ngày {du_lieu['den_thoi_gian']} trùng thời gian tham gia BHYT đối tượng khác tháng {du_lieu['thang_trung']}, số tháng hoàn trả là {du_lieu['so_thang_hoan_word']} tháng với số tiền là: {tien_so} đồng (Bằng chữ: ", size=13)
        them_chu(p3, tien_chu, italic=True, size=13)
        them_chu(p3, ").", size=13)
    else:
        them_chu(p2, f"{du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']}, tham gia tại mã ({du_lieu['ma_diem_thu']}) về việc hoàn trả tiền BHXH tự nguyện.", size=13)
        p3 = cell_1.add_paragraph()
        p3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p3.paragraph_format.first_line_indent = Mm(8)
        them_chu(p3, f"Sau khi đối chiếu hồ sơ tiếp nhận với dữ liệu quản lý trên phần mềm TST, {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']} tham gia BHXH tự nguyện từ tháng {du_lieu['tu_thoi_gian']} đến tháng {du_lieu['den_thoi_gian']} {du_lieu['phuong_thuc_dong']} trùng thời gian tham gia {du_lieu['doi_tuong_trung']} từ tháng {du_lieu['thang_trung']}, số tháng hoàn trả là {du_lieu['so_thang_hoan_word']} tháng với số tiền là: {tien_so} đồng (Bằng chữ: ", size=13)
        them_chu(p3, tien_chu, italic=True, size=13)
        them_chu(p3, ").", size=13)

    cell_2 = main_table.cell(1, 0)
    can_le_o(cell_2, top=80, bottom=80, left=130, right=130)
    p4 = cell_2.paragraphs[0]
    them_chu(p4, "2. Đề xuất của Chuyên viên", bold=True, size=13)

    p5 = cell_2.add_paragraph()
    p5.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p5.paragraph_format.first_line_indent = Mm(8)
    p5.paragraph_format.space_before = Pt(2)
    if du_lieu["loai_ho_so"] == "BHYT":
        them_chu(p5, f"Căn cứ quy định tại Điểm 6.1 Khoản 6 Điều 10, điểm 3.3 Khoản 3 Điều 43 văn bản hợp nhất 922/VBHN-BHXH ngày 05/04/2023 của Bảo hiểm xã hội Việt Nam ban hành Quy trình thu BHXH, BHYT, BHTN, BHTNLĐ-BNN; Thực hiện Công văn số 582/BHXH-QLTST ngày 08/05/2023 của BHXH tỉnh Phú Thọ về việc thực hiện hoàn trả và thu hồi kinh phí chi thù lao cho TCHTPTĐT; bộ phận quản lý Thu và phát triển người tham gia xác định {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']} đủ điều kiện hoàn trả tiền đóng BHYT hộ gia đình với số tiền là: {tien_so} đồng (Bằng chữ: ", size=13)
        them_chu(p5, tien_chu, italic=True, size=13)
        them_chu(p5, ").", size=13)
        p6 = cell_2.add_paragraph()
        p6.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p6.paragraph_format.first_line_indent = Mm(8)
        p6.paragraph_format.space_before = Pt(2)
        them_chu(p6, "Kính trình Ông Phó Giám đốc phê duyệt hoàn trả tiền đóng BHYT hộ gia đình cho người tham gia theo quy định./.", italic=True, size=13)
    else:
        them_chu(p5, f"Căn cứ quy định tại Điểm e Khoản 2 Điều 2 Quyết định 366/QĐ-BHXH ngày 29/04/2026 của Bảo hiểm xã hội Việt Nam ban hành Quy trình thu BHXH, BHYT, BHTN, BHTNLĐ-BNN, quản lý sổ BHXH, thẻ BHYT; bộ phận quản lý Thu và phát triển người tham gia xác định {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']} đủ điều kiện hoàn trả tiền đóng BHXH tự nguyện với số tiền là: {tien_so} đồng (Bằng chữ: ", size=13)
        them_chu(p5, tien_chu, italic=True, size=13)
        them_chu(p5, ").", size=13)
        p6 = cell_2.add_paragraph()
        p6.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p6.paragraph_format.first_line_indent = Mm(8)
        p6.paragraph_format.space_before = Pt(2)
        them_chu(p6, "Kính trình Ông Phó Giám đốc phê duyệt hoàn trả tiền đóng BHXH tự nguyện cho người tham gia theo quy định./.", italic=True, size=13)

    p_cv = cell_2.add_paragraph()
    p_cv.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cv.paragraph_format.space_before = Pt(4)
    p_cv.paragraph_format.space_after = Pt(55)
    them_chu(p_cv, "Chuyên viên", bold=True, size=13)

    p_ten_cv = cell_2.add_paragraph()
    p_ten_cv.alignment = WD_ALIGN_PARAGRAPH.CENTER
    them_chu(p_ten_cv, du_lieu["nguoi_lap"], bold=True, size=13)

    cell_yk = main_table.cell(0, 1).merge(main_table.cell(1, 1))
    can_le_o(cell_yk, top=80, bottom=80, left=110, right=110)

    p_yk = cell_yk.paragraphs[0]
    p_yk.alignment = WD_ALIGN_PARAGRAPH.CENTER
    them_chu(p_yk, "3. Ý kiến của Phó Giám đốc", bold=True, size=13)

    for _ in range(8):
        cell_yk.add_paragraph()

    p_ky = cell_yk.add_paragraph()
    p_ky.alignment = WD_ALIGN_PARAGRAPH.CENTER
    them_chu(p_ky, du_lieu["pho_giam_doc"], bold=True, size=13)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()

def tao_mau_d11a_ht_bytes(du_lieu):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "D11a-HT"
    dv = du_lieu["don_vi"]

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    # Thiết lập lề trang cân đối giữa tờ A4 giống Mẫu C16-TS
    ws.page_margins.left = 0.55
    ws.page_margins.right = 0.55
    ws.page_margins.top = 0.65
    ws.page_margins.bottom = 0.65

    f_11 = Font(name="Times New Roman", size=11)
    f_11_b = Font(name="Times New Roman", size=11, bold=True)
    f_11_i = Font(name="Times New Roman", size=11, italic=True)
    f_10_b = Font(name="Times New Roman", size=10, bold=True)
    f_10_i = Font(name="Times New Roman", size=10, italic=True)
    f_14_b = Font(name="Times New Roman", size=14, bold=True)
    f_12_i = Font(name="Times New Roman", size=12, italic=True)

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_r = Alignment(horizontal="right", vertical="center", wrap_text=True)

    # Căn giữa khối tên cơ quan bên trái giống Mẫu C16-TS
    if dv["cap_tren"]:
        ws.merge_cells("A1:E1")
        ws["A1"] = dv["cap_tren"]
        ws["A1"].font = f_11
        ws["A1"].alignment = align_c
        ws.merge_cells("A2:E2")
        ws["A2"] = dv["ten_don_vi"]
        ws["A2"].font = f_11_b
        ws["A2"].alignment = align_c
    else:
        ws.merge_cells("A1:E1")
        ws["A1"] = dv["ten_don_vi"]
        ws["A1"].font = f_11_b
        ws["A1"].alignment = align_c

    ws.merge_cells("K1:O1")
    ws["K1"] = "Mẫu D11a-HT"
    ws["K1"].font = f_10_b
    ws["K1"].alignment = align_c

    ws.merge_cells("K2:O2")
    ws["K2"] = "(Ban hành kèm theo QĐ số 490/QĐ-BHXH\nngày 28/3/2023 của BHXH Việt Nam)"
    ws["K2"].font = f_10_i
    ws["K2"].alignment = align_c
    ws.row_dimensions[1].height = 20
    ws.row_dimensions[2].height = 30

    ws.merge_cells("A3:O3")
    ws["A3"] = "BẢNG CHI TIẾT SỐ TIỀN THÙ LAO ĐÃ CHI PHẢI THU HỒI"
    ws["A3"].font = f_14_b
    ws["A3"].alignment = align_c
    ws.row_dimensions[3].height = 28

    ws.merge_cells("A4:O4")
    ws["A4"] = f"Tháng {du_lieu['tu_thang_bao_cao']} đến tháng {du_lieu['den_thang_bao_cao']}"
    ws["A4"].font = f_12_i
    ws["A4"].alignment = align_c
    ws.row_dimensions[4].height = 22

    # Hàng đệm tạo khoảng thoáng trước bảng
    ws.row_dimensions[5].height = 10

    headers_row6 = [
        ("A", "STT"), ("B", "Mã điểm thu"), ("C", "Họ và tên nhân viên thu"),
        ("D", "Mã số nhân viên thu"), ("E", "Họ và tên người tham gia"),
        ("F", "Mã số BHXH"), ("G", "Mức đóng"), ("H", "Số tháng giảm"),
        ("I", "Số tiền hoàn trả NTG"), ("J", "Tỷ lệ % thù lao phải thu hồi"),
        ("K", "Số tiền thù lao phải thu hồi"), ("L", "Ghi chú"),
        ("M", "Đợt phát sinh"), ("N", "Đợt phát sinh giảm"), ("O", "Đã hoàn trả")
    ]
    ws.row_dimensions[6].height = 48
    for col, text in headers_row6:
        ws[f"{col}6"] = text
        ws[f"{col}6"].font = f_11_b
        ws[f"{col}6"].alignment = align_c

    headers_row7 = [
        ("A", "A"), ("B", "B"), ("C", "C"), ("D", "D"), ("E", "E"),
        ("F", "F"), ("G", "1"), ("H", "2"), ("I", "3"), ("J", "4"),
        ("K", "5"), ("L", "6"), ("M", "7"), ("N", "8"), ("O", "9")
    ]
    ws.row_dimensions[7].height = 22
    for col, text in headers_row7:
        ws[f"{col}7"] = text
        ws[f"{col}7"].font = f_11_b
        ws[f"{col}7"].alignment = align_c

    ws.row_dimensions[8].height = 26
    ws["A8"] = "I"
    ws["A8"].font = f_11_b
    ws["A8"].alignment = align_c
    ws.merge_cells("B8:O8")
    ws["B8"] = "BHYT Hộ gia đình" if du_lieu["loai_ho_so"] == "BHYT" else "BHXH Tự Nguyện"
    ws["B8"].font = f_11_b
    ws["B8"].alignment = align_l

    ws.row_dimensions[9].height = 32
    ws["A9"] = 1
    ws["B9"] = du_lieu["ma_diem_thu"]
    ws["E9"] = du_lieu["ho_ten"]
    ws["F9"] = du_lieu["ma_so_bhxh"]
    ws["G9"] = du_lieu["muc_dong"]
    ws["H9"] = du_lieu["so_thang_giam_d11"]
    ws["I9"] = du_lieu["so_tien_hoan"]
    ws["J9"] = du_lieu["ty_le_thu_lao"] / 100.0
    ws["K9"] = "=ROUND(I9*J9, 0)"
    ws["M9"] = du_lieu["dot_phat_sinh"]
    ws["N9"] = du_lieu["dot_giam"]

    for col in ["A", "B", "F", "H", "M", "N"]:
        ws[f"{col}9"].alignment = align_c
        ws[f"{col}9"].font = f_11
    ws["E9"].alignment = align_l
    ws["E9"].font = f_11
    for col in ["G", "I", "K"]:
        ws[f"{col}9"].number_format = "#,##0"
        ws[f"{col}9"].alignment = align_r
        ws[f"{col}9"].font = f_11
    ws["J9"].number_format = "0.0%" if du_lieu["loai_ho_so"] == "BHYT" else "0%"
    ws["J9"].alignment = align_r
    ws["J9"].font = f_11

    ws.row_dimensions[10].height = 28
    ws.merge_cells("A10:F10")
    ws["A10"] = "Tổng cộng:"
    ws["A10"].font = f_11_b
    ws["A10"].alignment = align_c
    ws["I10"] = "=SUM(I9:I9)"
    ws["I10"].font = f_11_b
    ws["I10"].alignment = align_r
    ws["I10"].number_format = "#,##0"
    ws["K10"] = "=SUM(K9:K9)"
    ws["K10"].font = f_11_b
    ws["K10"].alignment = align_r
    ws["K10"].number_format = "#,##0"

    cols_active = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O"]
    for r in range(6, 11):
        for c in cols_active:
            ws[f"{c}{r}"].border = border_all

    # Hàng đệm tạo khoảng cách thoáng giữa bảng và ngày tháng ký duyệt
    ws.row_dimensions[11].height = 14

    ws.merge_cells("K12:O12")
    ws["K12"] = f"{dv['dia_danh_bieu']}, ngày {du_lieu['ngay']} tháng {du_lieu['thang']} năm {du_lieu['nam']}"
    ws["K12"].font = f_11_i
    ws["K12"].alignment = align_c
    ws.row_dimensions[12].height = 22

    ws.merge_cells("B13:E13")
    ws["B13"] = "NGƯỜI LẬP BIỂU"
    ws["B13"].font = f_11_b
    ws["B13"].alignment = align_c

    ws.merge_cells("K13:O14")
    ws["K13"] = dv["chuc_danh_ky"]
    ws["K13"].font = f_11_b
    ws["K13"].alignment = align_c

    ws.merge_cells("B19:E19")
    ws["B19"] = du_lieu["nguoi_lap"]
    ws["B19"].font = f_11_b
    ws["B19"].alignment = align_c

    ws.merge_cells("K19:O19")
    ws["K19"] = du_lieu["pho_giam_doc"]
    ws["K19"].font = f_11_b
    ws["K19"].alignment = align_c

    col_widths = {"A": 5, "B": 11, "C": 14, "D": 12, "E": 20, "F": 15, "G": 12, "H": 10, "I": 13, "J": 12, "K": 13, "L": 10, "M": 16, "N": 16, "O": 9}
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()

    main_table = doc.add_table(rows=2, cols=2)
    main_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    main_table.autofit = False
    ke_vien_bang(main_table)

    main_table.columns[0].width = Mm(108)
    main_table.columns[1].width = Mm(62)

    cell_yk = main_table.cell(0, 1).merge(main_table.cell(1, 1))

    cell_1 = main_table.cell(0, 0)
    can_le_o(cell_1, top=100, bottom=100, left=130, right=130)

    p1 = cell_1.paragraphs[0]
    them_chu(p1, "1. Tóm tắt nội dung.", bold=True, size=13)

    p2 = cell_1.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p2.paragraph_format.first_line_indent = Mm(8)
    them_chu(p2, "Căn cứ vào hồ sơ tiếp nhận số: ", size=13)
    them_chu(p2, f"{du_lieu['so_ho_so']}", bold=True, size=13)

    if du_lieu["loai_ho_so"] == "BHYT":
        them_chu(p2, f" {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']}. tham gia tại mã ({du_lieu['ma_diem_thu']}) về việc hoàn trả tiền BHYT HGĐ.", size=13)
        p3 = cell_1.add_paragraph()
        p3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p3.paragraph_format.first_line_indent = Mm(8)
        them_chu(p3, f"Sau khi đối chiếu hồ sơ tiếp nhận với dữ liệu quản lý trên phần mềm TST, {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']} hạn thẻ từ ngày {du_lieu['tu_thoi_gian']} đến ngày {du_lieu['den_thoi_gian']} trùng thời gian tham gia BHYT đối tượng khác tháng {du_lieu['thang_trung']}, số tháng hoàn trả là {du_lieu['so_thang_hoan_word']} tháng với số tiền là: {tien_so} đồng (Bằng chữ: ", size=13)
        them_chu(p3, tien_chu, italic=True, size=13)
        them_chu(p3, ").", size=13)
    else:
        them_chu(p2, f" {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']}. tham gia tại mã ({du_lieu['ma_diem_thu']}) về việc hoàn trả tiền BHXH tự nguyện.", size=13)
        p3 = cell_1.add_paragraph()
        p3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p3.paragraph_format.first_line_indent = Mm(8)
        them_chu(p3, f"Sau khi đối chiếu hồ sơ tiếp nhận với dữ liệu quản lý trên phần mềm TST, {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']} tham gia BHXH tự nguyện từ tháng {du_lieu['tu_thoi_gian']} đến tháng {du_lieu['den_thoi_gian']} ({du_lieu['phuong_thuc_dong']}) trùng thời gian tham gia BHXH của {du_lieu['doi_tuong_trung']} từ tháng {du_lieu['thang_trung']}, số tháng hoàn trả là {du_lieu['so_thang_hoan_word']} tháng với số tiền là {tien_so} đồng (Bằng chữ: ", size=13)
        them_chu(p3, tien_chu, italic=True, size=13)
        them_chu(p3, ").", size=13)

    cell_2 = main_table.cell(1, 0)
    can_le_o(cell_2, top=100, bottom=100, left=130, right=130)

    p4 = cell_2.paragraphs[0]
    them_chu(p4, "2. Đề xuất của Chuyên viên", bold=True, size=13)

    p5 = cell_2.add_paragraph()
    p5.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p5.paragraph_format.first_line_indent = Mm(8)

    if du_lieu["loai_ho_so"] == "BHYT":
        them_chu(p5, f"Căn cứ quy định tại Điểm 6.1 Khoản 6 Điều 10, điểm 3.3 Khoản 3 Điều 43 văn bản hợp nhất 922/VBHN-BHXH ngày 05/04/2023 của Bảo hiểm xã hội Việt Nam ban hành Quy trình thu BHXH, BHYT, BHTN, BHTNLĐ-BNN; Thực hiện Công văn số 582/BHXH-QLTST ngày 08/05/2023 của BHXH tỉnh Phú Thọ về việc thực hiện hoàn trả và thu hồi kinh phí chi thù lao cho TCHTPTĐT; bộ phận quản lý Thu và phát triển người tham gia xác định {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']} đủ điều kiện hoàn trả tiền đóng BHYT hộ gia đình với số tiền là: {tien_so} đồng (Bằng chữ: ", size=13)
        them_chu(p5, tien_chu, italic=True, size=13)
        them_chu(p5, ").", size=13)

        p6 = cell_2.add_paragraph()
        p6.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p6.paragraph_format.first_line_indent = Mm(8)
        p6.paragraph_format.space_before = Pt(4)
        them_chu(p6, "Kính trình Ông Phó Giám đốc phê duyệt hoàn trả tiền đóng BHYT hộ gia đình cho người tham gia theo quy định./.", italic=True, size=13)
    else:
        them_chu(p5, "Căn cứ quy định tại Điểm e Khoản 2 Điều 2 Quyết định 366/QĐ-BHXH ngày 29/04/2026 của Bảo hiểm xã hội Việt Nam ban hành Quy trình thu BHXH, BHYT, BHTN, BHTNLĐ-BNN; Thực hiện Công văn số 582/BHXH-QLTST ngày 08/05/2023 của BHXH tỉnh Phú Thọ về việc thực hiện hoàn trả và thu hồi kinh phí chi thù lao cho TCHTPTNTG “Trường hợp người tham gia BHXH tự nguyện đã đóng theo phương thức đóng 03 tháng hoặc 06 tháng hoặc 12 tháng một lần hoặc đóng một lần cho nhiều năm về sau ... sẽ được hoàn trả một phần số tiền đã đóng trước đó”, kính đề nghị Ông Phó Giám đốc phê duyệt:", size=13)

        p6 = cell_2.add_paragraph()
        p6.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p6.paragraph_format.first_line_indent = Mm(8)
        p6.paragraph_format.space_before = Pt(4)
        them_chu(p6, f"Quyết định hoàn trả tiền BHXH tự nguyện cho {du_lieu['danh_xung']} {du_lieu['ho_ten']}, mã số BHXH {du_lieu['ma_so_bhxh']} với số tiền là: {tien_so} đồng (Bằng chữ: ", size=13)
        them_chu(p6, tien_chu, italic=True, size=13)
        them_chu(p6, ")", size=13)

    p_cv = cell_2.add_paragraph()
    p_cv.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cv.paragraph_format.space_before = Pt(2)
    p_cv.paragraph_format.space_after = Pt(55)
    them_chu(p_cv, "Chuyên viên", bold=True, size=13)

    p_ten_cv = cell_2.add_paragraph()
    p_ten_cv.alignment = WD_ALIGN_PARAGRAPH.CENTER
    them_chu(p_ten_cv, du_lieu["nguoi_lap"], bold=True, size=13)

    can_le_o(cell_yk, top=100, bottom=100, left=110, right=110)

    p_yk = cell_yk.paragraphs[0]
    p_yk.alignment = WD_ALIGN_PARAGRAPH.CENTER
    them_chu(p_yk, "3. Ý kiến của Phó Giám đốc", bold=True, size=13)

    for _ in range(8):
        cell_yk.add_paragraph()

    p_ky = cell_yk.add_paragraph()
    p_ky.alignment = WD_ALIGN_PARAGRAPH.CENTER
    them_chu(p_ky, du_lieu["pho_giam_doc"], bold=True, size=13)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()
def tao_mau_d11a_ht_bytes(du_lieu):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "D11a-HT"
    dv = du_lieu["don_vi"]

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    f_11 = Font(name="Times New Roman", size=11)
    f_11_b = Font(name="Times New Roman", size=11, bold=True)
    f_11_i = Font(name="Times New Roman", size=11, italic=True)
    f_10_i = Font(name="Times New Roman", size=10, italic=True)
    f_13_b = Font(name="Times New Roman", size=13, bold=True)
    f_12_i = Font(name="Times New Roman", size=12, italic=True)

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_r = Alignment(horizontal="right", vertical="center", wrap_text=True)

    if dv["cap_tren"]:
        ws["A1"] = dv["cap_tren"]
        ws["A1"].font = f_11
        ws["A2"] = dv["ten_don_vi"]
        ws["A2"].font = f_11_b
    else:
        ws["A1"] = dv["ten_don_vi"]
        ws["A1"].font = f_11_b

    ws.merge_cells("J1:N1")
    ws["J1"] = "Mẫu D11a-HT"
    ws["J1"].font = f_11_b
    ws["J1"].alignment = align_c

    ws.merge_cells("I2:O2")
    ws["I2"] = "(Ban hành kèm theo QĐ số 490/QĐ-BHXH\nngày 28/3/2023 của BHXH Việt Nam)"
    ws["I2"].font = f_10_i
    ws["I2"].alignment = align_c
    ws.row_dimensions[2].height = 35

    ws.merge_cells("A3:O3")
    ws["A3"] = "BẢNG CHI TIẾT SỐ TIỀN THÙ LAO ĐÃ CHI PHẢI THU HỒI"
    ws["A3"].font = f_13_b
    ws["A3"].alignment = align_c
    ws.row_dimensions[3].height = 24

    ws.merge_cells("A4:O4")
    ws["A4"] = f"Tháng {du_lieu['tu_thang_bao_cao']} đến tháng {du_lieu['den_thang_bao_cao']}"
    ws["A4"].font = f_12_i
    ws["A4"].alignment = align_c
    ws.row_dimensions[4].height = 22

    headers_row5 = [
        ("A", "STT"), ("B", "Mã điểm thu"), ("C", "Họ và tên nhân viên thu"),
        ("D", "Mã số nhân viên thu"), ("E", "Họ và tên người tham gia"),
        ("F", "Mã số BHXH"), ("G", "Mức đóng"), ("H", "Số tháng giảm"),
        ("I", "Số tiền hoàn trả NTG"), ("J", "Tỷ lệ % thù lao phải thu hồi"),
        ("K", "Số tiền thù lao phải thu hồi"), ("L", "Ghi chú"),
        ("M", "Đợt phát sinh"), ("N", "Đợt phát sinh giảm"), ("O", "Đã hoàn trả")
    ]
    ws.row_dimensions[5].height = 52
    for col, text in headers_row5:
        ws[f"{col}5"] = text
        ws[f"{col}5"].font = f_11_b
        ws[f"{col}5"].alignment = align_c

    headers_row6 = [
        ("A", "A"), ("B", "B"), ("C", "C"), ("D", "D"), ("E", "E"),
        ("F", "F"), ("G", "1"), ("H", "2"), ("I", "3"), ("J", "4"),
        ("K", "5"), ("L", "6"), ("M", "7"), ("N", "8"), ("O", "9")
    ]
    for col, text in headers_row6:
        ws[f"{col}6"] = text
        ws[f"{col}6"].font = f_11_b
        ws[f"{col}6"].alignment = align_c

    ws["A7"] = "I"
    ws["A7"].font = f_11_b
    ws["A7"].alignment = align_c
    ws["B7"] = "BHYT Hộ gia đình" if du_lieu["loai_ho_so"] == "BHYT" else "BHXH Tự Nguyện"
    ws["B7"].font = f_11_b

    ws["A8"] = 1
    ws["B8"] = du_lieu["ma_diem_thu"]
    ws["E8"] = du_lieu["ho_ten"]
    ws["F8"] = du_lieu["ma_so_bhxh"]
    ws["G8"] = du_lieu["muc_dong"]
    ws["H8"] = du_lieu["so_thang_giam_d11"]
    ws["I8"] = du_lieu["so_tien_hoan"]
    ws["J8"] = du_lieu["ty_le_thu_lao"] / 100.0
    ws["K8"] = "=ROUND(I8*J8, 0)"
    ws["M8"] = du_lieu["dot_phat_sinh"]
    ws["N8"] = du_lieu["dot_giam"]

    for col in ["A", "B", "F", "H", "M", "N"]:
        ws[f"{col}8"].alignment = align_c
        ws[f"{col}8"].font = f_11
    ws["E8"].alignment = align_l
    ws["E8"].font = f_11
    for col in ["G", "I", "K"]:
        ws[f"{col}8"].number_format = "#,##0"
        ws[f"{col}8"].alignment = align_r
        ws[f"{col}8"].font = f_11
    ws["J8"].number_format = "0.0%" if du_lieu["loai_ho_so"] == "BHYT" else "0%"
    ws["J8"].alignment = align_r
    ws["J8"].font = f_11

    ws.merge_cells("A9:F9")
    ws["A9"] = "Tổng cộng"
    ws["A9"].font = f_11_b
    ws["A9"].alignment = align_c
    ws["I9"] = "=SUM(I8:I8)"
    ws["I9"].font = f_11_b
    ws["I9"].number_format = "#,##0"
    ws["K9"] = "=SUM(K8:K8)"
    ws["K9"].font = f_11_b
    ws["K9"].number_format = "#,##0"

    cols_active = ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O"]
    for r in range(5, 10):
        for c in cols_active:
            ws[f"{c}{r}"].border = border_all

    ws.merge_cells("J10:O10")
    ws["J10"] = f"{dv['dia_danh_bieu']}, ngày {du_lieu['ngay']} tháng {du_lieu['thang']} năm {du_lieu['nam']}"
    ws["J10"].font = f_11_i
    ws["J10"].alignment = align_c

    ws.merge_cells("B11:E11")
    ws["B11"] = "NGƯỜI LẬP BIỂU"
    ws["B11"].font = f_11_b
    ws["B11"].alignment = align_c

    ws.merge_cells("J11:O12")
    ws["J11"] = dv["chuc_danh_ky"]
    ws["J11"].font = f_11_b
    ws["J11"].alignment = align_c

    ws.merge_cells("B17:E17")
    ws["B17"] = du_lieu["nguoi_lap"]
    ws["B17"].font = f_11_b
    ws["B17"].alignment = align_c

    ws.merge_cells("J17:O17")
    ws["J17"] = du_lieu["pho_giam_doc"]
    ws["J17"].font = f_11_b
    ws["J17"].alignment = align_c

    col_widths = {"A": 5, "B": 11, "C": 14, "D": 12, "E": 20, "F": 15, "G": 12, "H": 10, "I": 13, "J": 12, "K": 13, "L": 10, "M": 16, "N": 16, "O": 9}
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()
def tao_mau_c16_ts_bytes(du_lieu):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "C16-TS"
    dv = du_lieu["don_vi"]

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    f_11 = Font(name="Times New Roman", size=11)
    f_11_b = Font(name="Times New Roman", size=11, bold=True)
    f_11_i = Font(name="Times New Roman", size=11, italic=True)
    f_10_b = Font(name="Times New Roman", size=10, bold=True)
    f_10_i = Font(name="Times New Roman", size=10, italic=True)
    f_14_b = Font(name="Times New Roman", size=14, bold=True)

    thin = Side(border_style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_r = Alignment(horizontal="right", vertical="center", wrap_text=True)

    if dv["cap_tren"]:
        ws.merge_cells("A1:D1")
        ws["A1"] = dv["cap_tren"]
        ws["A1"].font = f_11
        ws["A1"].alignment = align_c
        ws.merge_cells("A2:D2")
        ws["A2"] = dv["ten_don_vi"]
        ws["A2"].font = f_11_b
        ws["A2"].alignment = align_c
    else:
        ws.merge_cells("A1:D1")
        ws["A1"] = dv["ten_don_vi"]
        ws["A1"].font = f_11_b
        ws["A1"].alignment = align_c

    ws.merge_cells("G1:H1")
    ws["G1"] = "Mẫu C16-TS"
    ws["G1"].font = f_10_b
    ws["G1"].alignment = align_c

    ws.merge_cells("G2:H2")
    ws["G2"] = "(Ban hành kèm theo Quyết định số: 366/QĐ-BHXH\nngày 29/4/2026 của BHXH Việt Nam)"
    ws["G2"].font = f_10_i
    ws["G2"].alignment = align_c
    ws.row_dimensions[2].height = 30

    ws.merge_cells("A3:H3")
    ws["A3"] = "DANH SÁCH HOÀN TRẢ TIỀN THU BHXH, BHYT, BHTN"
    ws["A3"].font = f_14_b
    ws["A3"].alignment = align_c
    ws.row_dimensions[3].height = 28

    headers_c16 = [
        ("A", "STT"), ("B", "Họ và tên"), ("C", "Mã số"),
        ("D", "Cơ quan BHXH nơi tham gia"), ("E", "Mức đóng"),
        ("F", "Số tháng hoàn trả"), ("G", "Số tiền hoàn trả"), ("H", "Ghi chú")
    ]
    ws.row_dimensions[5].height = 34
    for col, text in headers_c16:
        ws[f"{col}5"] = text
        ws[f"{col}5"].font = f_11_b
        ws[f"{col}5"].alignment = align_c

    ws.row_dimensions[6].height = 46
    ws["A6"] = 1
    ws["B6"] = du_lieu["ho_ten"]
    ws["C6"] = du_lieu["ma_so_bhxh"]
    ws["D6"] = f"{dv['ten_ngan']} -\nMã đơn vị: {du_lieu['ma_diem_thu']}"
    ws["E6"] = du_lieu["muc_dong"]
    ws["F6"] = du_lieu["so_thang_hoan_so"]
    ws["G6"] = du_lieu["so_tien_hoan"]
    ws["H6"] = f"Người thụ hưởng: {du_lieu['nguoi_thu_huong']}, Số TK: {du_lieu['so_tai_khoan']} mở tại Ngân hàng {du_lieu['ten_ngan_hang']}"

    for col in ["A", "C", "D", "F"]:
        ws[f"{col}6"].alignment = align_c
        ws[f"{col}6"].font = f_11
    ws["B6"].alignment = align_l
    ws["B6"].font = f_11
    ws["H6"].alignment = align_c
    ws["H6"].font = f_11
    for col in ["E", "G"]:
        ws[f"{col}6"].number_format = "#,##0"
        ws[f"{col}6"].alignment = align_r
        ws[f"{col}6"].font = f_11

    ws.row_dimensions[7].height = 24
    ws.merge_cells("A7:D7")
    ws["A7"] = "Tổng cộng:"
    ws["A7"].font = f_11_b
    ws["A7"].alignment = align_c

    ws["E7"] = "=SUM(E6:E6)"
    ws["E7"].font = f_11_b
    ws["E7"].number_format = "#,##0"
    ws["E7"].alignment = align_r

    ws["G7"] = "=SUM(G6:G6)"
    ws["G7"].font = f_11_b
    ws["G7"].number_format = "#,##0"
    ws["G7"].alignment = align_r

    for r in range(5, 8):
        for c in ["A", "B", "C", "D", "E", "F", "G", "H"]:
            ws[f"{c}{r}"].border = border_all

    ws.merge_cells("F9:H9")
    ws["F9"] = f"{dv['dia_danh_bieu']}, ngày {du_lieu['ngay']} tháng {du_lieu['thang']} năm {du_lieu['nam']}"
    ws["F9"].font = f_11_i
    ws["F9"].alignment = align_c

    ws.merge_cells("B10:D10")
    ws["B10"] = "NGƯỜI LẬP BIỂU"
    ws["B10"].font = f_11_b
    ws["B10"].alignment = align_c

    ws.merge_cells("F10:H11")
    ws["F10"] = dv["chuc_danh_ky"]
    ws["F10"].font = f_11_b
    ws["F10"].alignment = align_c

    ws.merge_cells("B16:D16")
    ws["B16"] = du_lieu["nguoi_lap"]
    ws["B16"].font = f_11_b
    ws["B16"].alignment = align_c

    ws.merge_cells("F16:H16")
    ws["F16"] = du_lieu["pho_giam_doc"]
    ws["F16"].font = f_11_b
    ws["F16"].alignment = align_c

    col_widths_c16 = {"A": 6, "B": 22, "C": 16, "D": 26, "E": 14, "F": 13, "G": 16, "H": 42}
    for col, width in col_widths_c16.items():
        ws.column_dimensions[col].width = width

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()

st.title("📄 HỆ THỐNG TẠO HỒ SƠ HOÀN TRẢ BHXH / BHYT")
def chuyen_sang_pdf(file_bytes, duoi_file):
    with tempfile.TemporaryDirectory() as tmpdir:
        input_path = os.path.join(tmpdir, f"input.{duoi_file}")
        with open(input_path, "wb") as f:
            f.write(file_bytes)
        subprocess.run(
            ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", tmpdir, input_path],
            check=True
        )
        pdf_path = os.path.join(tmpdir, "input.pdf")
        with open(pdf_path, "rb") as f:
            return f.read()
            
col_dv, col_loai = st.columns(2)
with col_dv:
    don_vi_chon = st.selectbox("Chọn cơ quan Bảo hiểm xã hội:", options=list(CAU_HINH_DON_VI.keys()))
    thong_tin_dv = CAU_HINH_DON_VI[don_vi_chon]

with col_loai:
    loai_nghiep_vu = st.radio("Chọn loại hồ sơ hoàn trả:", ["Hoàn trả BHYT Hộ gia đình (HGĐ)", "Hoàn trả BHXH Tự nguyện"], horizontal=True)

st.caption(f"{thong_tin_dv['ten_ngan']} - Tự động xuất trọn bộ Phiếu trình (.docx), Mẫu D11a-HT (.xlsx) và Mẫu C16-TS (.xlsx)")
is_bhyt = "BHYT" in loai_nghiep_vu
st.subheader("📥 Import dữ liệu từ file Excel (Tùy chọn)")

# Tạo file Excel mẫu để người dùng tải về nhập liệu cho đúng cột
df_mau = pd.DataFrame([{
    "Ho_ten": "Nguyễn Chí Luận",
    "Danh_xung": "ông",
    "Ma_so_BHXH": "025081005289",
    "So_ho_so": "24192.G/2026/02506",
    "Ma_diem_thu": "BI0135F",
    "Tu_thoi_gian": "18/02/2026",
    "Den_thoi_gian": "17/02/2027",
    "Thang_trung": "9/2026",
    "So_thang_hoan": 5,
    "Muc_dong": 1010880,
    "So_tien_hoan": 421200,
    "So_thang_giam_D11": 7,
    "Ty_le_thu_lao": 9.8,
    "Dot_phat_sinh": "2026.02.000007",
    "Dot_giam": "2026.09.000015",
    "Nguoi_thu_huong": "Nguyễn Chí Luận",
    "So_tai_khoan": "105872087803",
    "Ten_ngan_hang": "Vietinbank"
}])

buf_mau = io.BytesIO()
df_mau.to_excel(buf_mau, index=False)
st.download_button(
    label="📥 Tải file Excel mẫu chuẩn để nhập liệu",
    data=buf_mau.getvalue(),
    file_name="Mau_Import_Hoan_Tra.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

uploaded_file = st.file_uploader("Chọn file Excel (.xlsx) đã nhập dữ liệu để tự động điền:", type=["xlsx"])

row_data = {}
if uploaded_file is not None:
    df_up = pd.read_excel(uploaded_file, dtype={"Ma_so_BHXH": str, "So_tai_khoan": str, "Dot_phat_sinh": str, "Dot_giam": str})
    
    # Tự động định dạng lại cột ngày tháng nếu Excel lưu dạng yyyy-mm-dd 00:00:00
    for col_ngay in ["Tu_thoi_gian", "Den_thoi_gian", "Thang_trung"]:
        if col_ngay in df_up.columns:
            df_up[col_ngay] = df_up[col_ngay].apply(
                lambda x: x.strftime("%d/%m/%Y") if hasattr(x, "strftime") else str(x).split(" ")[0]
            )
            
    if not df_up.empty:
        chon_nguoi = st.selectbox("Chọn người tham gia từ file vừa tải lên:", df_up["Ho_ten"].tolist())
        row_data = df_up[df_up["Ho_ten"] == chon_nguoi].iloc[0].to_dict()
        st.info(f"Đã nạp dữ liệu của **{chon_nguoi}** vào biểu mẫu bên dưới!")

with st.form("form_hoan_tra"):
    st.subheader("1. Thông tin chung & Người tham gia")
    c1, c2, c3, c4 = st.columns(4)
    ngay = c1.text_input("Ngày lập", value="03" if is_bhyt else "01")
    thang = c2.text_input("Tháng lập", value="12")
    nam = c3.text_input("Năm lập", value="2026")
    danh_xung = c4.selectbox("Danh xưng", ["ông", "bà"], index=0 if is_bhyt else 1)
    c5, c6, c7, c8 = st.columns(4)
    ho_ten = c5.text_input("Họ và tên người tham gia", value=str(row_data.get("Ho_ten", "Nguyễn Chí Luận" if is_bhyt else "Hà Thị Khánh")))
    ma_so_bhxh = c6.text_input("Mã số BHXH / CCCD", value=str(row_data.get("Ma_so_BHXH", "025081005289" if is_bhyt else "025176013531")))
    so_ho_so = c7.text_input("Số hồ sơ tiếp nhận", value=str(row_data.get("So_ho_so", "24192.G/2026/02506" if is_bhyt else "24054/2026/02506")))
    ma_diem_thu = c8.text_input("Mã điểm thu / Đơn vị", value=str(row_data.get("Ma_diem_thu", "BI0135F" if is_bhyt else "IS0059C")))
    st.subheader("2. Thời gian tham gia & Đối chiếu trùng")
    t1, t2, t3, t4 = st.columns(4)
    tu_thoi_gian = t1.text_input("Từ ngày / Từ tháng", value=str(row_data.get("Tu_thoi_gian", "18/02/2026" if is_bhyt else "7/2026")))
    den_thoi_gian = t2.text_input("Đến ngày / Đến tháng", value=str(row_data.get("Den_thoi_gian", "17/02/2027" if is_bhyt else "10/2026")))
    thang_trung = t3.text_input("Tháng bắt đầu trùng", value=str(row_data.get("Thang_trung", "9/2026" if is_bhyt else "11/2026")))
    so_thang_hoan_so = t4.number_input("Số tháng hoàn trả (C16-TS)", min_value=1, max_value=60, value=int(row_data.get("So_thang_hoan", 5 if is_bhyt else 8)))

    if not is_bhyt:
        b1, b2 = st.columns(2)
        ds_phuong_thuc = [
            "theo phương thức đóng hàng tháng",
            "theo phương thức đóng 03 tháng",
            "theo phương thức đóng 06 tháng",
            "theo phương thức đóng 12 tháng",
            "theo phương thức đóng một lần cho nhiều năm về sau (60 tháng)"
        ]
        # Tự động khớp nếu có cột Phuong_thuc_dong trong file Excel, mặc định chọn 12 tháng (index=3)
        pt_excel = str(row_data.get("Phuong_thuc_dong", ""))
        idx_mac_dinh = ds_phuong_thuc.index(pt_excel) if pt_excel in ds_phuong_thuc else 3

        phuong_thuc_dong = b1.selectbox(
            "Phương thức đóng",
            options=ds_phuong_thuc,
            index=idx_mac_dinh
        )
        doi_tuong_trung = b2.text_input("Đối tượng tham gia trùng", value="đối tượng tham gia BHXH bắt buộc")
    else:
        phuong_thuc_dong = ""
        doi_tuong_trung = ""
    st.subheader("3. Số tiền, Thù lao (D11a-HT) & Tài khoản nhận (C16-TS)")
    m1, m2, m3, m4 = st.columns(4)
    muc_dong = m1.number_input("Mức đóng (đồng)", min_value=0, step=1000, value=int(row_data.get("Muc_dong", 1010880 if is_bhyt else 2500000)))
    so_tien_hoan = m2.number_input("Số tiền hoàn trả (đồng)", min_value=0, step=1000, value=int(row_data.get("So_tien_hoan", 421200 if is_bhyt else 3872000)))
    so_thang_giam_d11 = m3.number_input("Số tháng giảm (D11a-HT)", min_value=1, max_value=60, value=int(row_data.get("So_thang_giam_D11", 7 if is_bhyt else 8)))
    ty_le_thu_lao = m4.number_input("Tỷ lệ % thù lao thu hồi", min_value=0.0, max_value=100.0, step=0.1, value=float(row_data.get("Ty_le_thu_lao", 9.8 if is_bhyt else 19.0)))

    d1, d2, d3, d4 = st.columns(4)
    tu_thang_bao_cao = d1.text_input("Từ tháng (D11a-HT)", value="7/2026" if is_bhyt else "11/2026")
    den_thang_bao_cao = d2.text_input("Đến tháng (D11a-HT)", value="12/2026")
    dot_phat_sinh = d3.text_input("Đợt phát sinh", value=str(row_data.get("Dot_phat_sinh", "2026.02.000007" if is_bhyt else "2026.07.000009")))
    dot_giam = d4.text_input("Đợt phát sinh giảm", value=str(row_data.get("Dot_giam", "2026.09.000015" if is_bhyt else "2026.11.000008")))

    st.subheader("4. Thông tin người thụ hưởng & Cán bộ ký duyệt")
    k1, k2, k3 = st.columns(3)
    nguoi_thu_huong = k1.text_input("Tên người thụ hưởng", value=str(row_data.get("Nguoi_thu_huong", ho_ten)))
    so_tai_khoan = k2.text_input("Số tài khoản ngân hàng", value=str(row_data.get("So_tai_khoan", "105872087803" if is_bhyt else "2343553094")))
    ten_ngan_hang = k3.text_input("Tên ngân hàng", value=str(row_data.get("Ten_ngan_hang", "Vietinbank" if is_bhyt else "techcombank chi nhánh vĩnh yên")))

    
    s1, s2 = st.columns(2)
    nguoi_lap = s1.text_input("Chuyên viên lập biểu", value="Cù Anh Tuấn")
    pho_giam_doc = s2.text_input("Phó Giám đốc / Lãnh đạo ký duyệt", value="Hoàng Trọng Lâm")

    submitted = st.form_submit_button("✅ TẠO TRỌN BỘ HỒ SƠ PDF & EXCEL", use_container_width=True)

if submitted:
    du_lieu = {
        "don_vi": thong_tin_dv,
        "loai_ho_so": "BHYT" if is_bhyt else "BHXHTN",
        "ngay": ngay,
        "thang": thang,
        "nam": nam,
        "danh_xung": danh_xung,
        "ho_ten": ho_ten.strip(),
        "ma_so_bhxh": ma_so_bhxh.strip(),
        "so_ho_so": so_ho_so.strip(),
        "ma_diem_thu": ma_diem_thu.strip(),
        "tu_thoi_gian": tu_thoi_gian.strip(),
        "den_thoi_gian": den_thoi_gian.strip(),
        "thang_trung": thang_trung.strip(),
        "so_thang_hoan_word": f"{int(so_thang_hoan_so):02d}",
        "so_thang_hoan_so": int(so_thang_hoan_so),
        "phuong_thuc_dong": phuong_thuc_dong.strip(),
        "doi_tuong_trung": doi_tuong_trung.strip(),
        "tu_thang_bao_cao": tu_thang_bao_cao.strip(),
        "den_thang_bao_cao": den_thang_bao_cao.strip(),
        "muc_dong": int(muc_dong),
        "so_thang_giam_d11": int(so_thang_giam_d11),
        "ty_le_thu_lao": float(ty_le_thu_lao),
        "dot_phat_sinh": dot_phat_sinh.strip(),
        "dot_giam": dot_giam.strip(),
        "nguoi_thu_huong": nguoi_thu_huong.strip() if nguoi_thu_huong.strip() else ho_ten.strip(),
        "so_tai_khoan": so_tai_khoan.strip(),
        "ten_ngan_hang": ten_ngan_hang.strip(),
        "so_tien_hoan": int(so_tien_hoan),
        "nguoi_lap": nguoi_lap.strip(),
        "pho_giam_doc": pho_giam_doc.strip()
    }

    word_bytes = tao_phieu_trinh_bytes(du_lieu)
    d11_bytes = tao_mau_d11a_ht_bytes(du_lieu)
    c16_bytes = tao_mau_c16_ts_bytes(du_lieu)

    word_pdf = chuyen_sang_pdf(word_bytes, "docx")
    d11_pdf = chuyen_sang_pdf(d11_bytes, "xlsx")
    c16_pdf = chuyen_sang_pdf(c16_bytes, "xlsx")

    prefix = "BHYT" if is_bhyt else "BHXHTN"
    ten_clean = du_lieu["ho_ten"]

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"Phieu_trinh_{prefix}_{ten_clean}.pdf", word_pdf)
        zf.writestr(f"D11a_HT_{prefix}_{ten_clean}.pdf", d11_pdf)
        zf.writestr(f"C16_TS_{prefix}_{ten_clean}.pdf", c16_pdf)
        zf.writestr(f"Phieu_trinh_{prefix}_{ten_clean}.docx", word_bytes)
        zf.writestr(f"D11a_HT_{prefix}_{ten_clean}.xlsx", d11_bytes)
        zf.writestr(f"C16_TS_{prefix}_{ten_clean}.xlsx", c16_bytes)
    zip_buf.seek(0)

    st.success(f"Đã tạo xong trọn bộ hồ sơ PDF & Word/Excel ({thong_tin_dv['ten_ngan']}) cho **{ten_clean}**!")

    col_dl1, col_dl2, col_dl3, col_dl4 = st.columns(4)
    col_dl1.download_button(
        label="📦 Tải tất cả (ZIP)",
        data=zip_buf.getvalue(),
        file_name=f"Ho_so_{prefix}_{ten_clean}.zip",
        mime="application/zip",
        use_container_width=True
    )
    col_dl2.download_button(
        label="📕 Phiếu trình (.pdf)",
        data=word_pdf,
        file_name=f"Phieu_trinh_{prefix}_{ten_clean}.pdf",
        mime="application/pdf",
        use_container_width=True
    )
    col_dl3.download_button(
        label="📕 Mẫu D11a-HT (.pdf)",
        data=d11_pdf,
        file_name=f"D11a_HT_{prefix}_{ten_clean}.pdf",
        mime="application/pdf",
        use_container_width=True
    )
    col_dl4.download_button(
        label="📕 Mẫu C16-TS (.pdf)",
        data=c16_pdf,
        file_name=f"C16_TS_{prefix}_{ten_clean}.pdf",
        mime="application/pdf",
        use_container_width=True
    )

   
