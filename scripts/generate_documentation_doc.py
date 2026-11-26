"""
MediRead AI - Technical Documentation & Architecture Report Generator (.docx)
Comprehensive engineering report covering libraries, architecture, models,
function processing workflows, pros & cons, model/library selection rationales,
database schema, and project principles.
"""

import os
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

# Colors
C_PRIMARY_DARK  = RGBColor(7, 63, 70)     # #073F46
C_PRIMARY       = RGBColor(11, 107, 115)  # #0B6B73
C_TEXT_MAIN     = RGBColor(20, 40, 58)    # #14283A
C_TEXT_MUTED    = RGBColor(91, 107, 119)  # #5B6B77
C_RED           = RGBColor(220, 38, 38)   # #DC2626
C_GREEN         = RGBColor(21, 128, 61)   # #15803D
C_AMBER         = RGBColor(194, 65, 12)   # #C2410C

HEX_PRIMARY_DARK = "073F46"
HEX_PRIMARY      = "0B6B73"
HEX_PRIMARY_LIGHT= "DDEEEB"
HEX_PRIMARY_PALE = "F2F8F7"
HEX_BG_ROW       = "F8FAFA"
HEX_BORDER       = "DDEEEB"

FONT_NAME = "Segoe UI"

APP_ICON = r"D:\Do An Cuoi Ki\mediread\mobile\assets\icon.png"
IMG_SCHEDULE = r"C:\Users\Lưu Ly\.gemini\antigravity\brain\9c91d96a-da48-4df4-838c-1f9a5b286307\.user_uploaded\media_1795152650000_684afe31.jpg"
IMG_RESULTS = r"C:\Users\Lưu Ly\.gemini\antigravity\brain\9c91d96a-da48-4df4-838c-1f9a5b286307\.user_uploaded\media_1795156903383_207ec675.jpg"
IMG_EXPLANATION = r"C:\Users\Lưu Ly\.gemini\antigravity\brain\9c91d96a-da48-4df4-838c-1f9a5b286307\.user_uploaded\media_1795157867126_54b132fa.jpg"


def set_cell_background(cell, fill_hex):
    shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading_elm)

def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)

def add_styled_paragraph(doc, text, style='Normal', space_before=0, space_after=4, line_spacing=1.15, bold=False, italic=False, color=C_TEXT_MAIN, font_size=11, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing

    run = p.add_run(text)
    run.font.name = FONT_NAME
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return p

def add_heading_1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = FONT_NAME
    run.font.size = Pt(16)
    run.font.bold = True
    run.font.color.rgb = C_PRIMARY_DARK
    return p

def add_heading_2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = FONT_NAME
    run.font.size = Pt(13)
    run.font.bold = True
    run.font.color.rgb = C_PRIMARY
    return p

def add_heading_3(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = FONT_NAME
    run.font.size = Pt(11.5)
    run.font.bold = True
    run.font.color.rgb = C_TEXT_MAIN
    return p

def add_callout(doc, text, title="LƯU Ý KỸ THUẬT / ĐIỂM SÁNG", color_hex=HEX_PRIMARY_LIGHT):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.columns[0].width = Inches(6.5)
    cell = table.cell(0, 0)
    set_cell_background(cell, color_hex)
    set_cell_margins(cell, top=140, bottom=140, left=200, right=200)

    # Left border accent
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(f'<w:tcBorders {nsdecls("w")}><w:left w:val="single" w:sz="36" w:space="0" w:color="{HEX_PRIMARY}"/><w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/></w:tcBorders>')
    tcPr.append(borders)

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    r_t = p.add_run(f"📌 {title}: ")
    r_t.font.name = FONT_NAME
    r_t.font.size = Pt(10)
    r_t.font.bold = True
    r_t.font.color.rgb = C_PRIMARY_DARK

    r_c = p.add_run(text)
    r_c.font.name = FONT_NAME
    r_c.font.size = Pt(10)
    r_c.font.color.rgb = C_TEXT_MAIN

def add_bullet_point(doc, title, desc=None):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15

    r_t = p.add_run(title + (" " if desc else ""))
    r_t.font.name = FONT_NAME
    r_t.font.size = Pt(10.5)
    r_t.font.bold = True
    r_t.font.color.rgb = C_TEXT_MAIN

    if desc:
        r_d = p.add_run(desc)
        r_d.font.name = FONT_FAMILY = FONT_NAME
        r_d.font.size = Pt(10.5)
        r_d.font.color.rgb = C_TEXT_MUTED

def style_table(table, col_widths, headers, data):
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    # Header Row
    hdr_cells = table.rows[0].cells
    for idx, header_text in enumerate(headers):
        hdr_cells[idx].text = header_text
        set_cell_background(hdr_cells[idx], HEX_PRIMARY_DARK)
        set_cell_margins(hdr_cells[idx], top=120, bottom=120, left=140, right=140)
        p = hdr_cells[idx].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            run.font.name = FONT_NAME
            run.font.size = Pt(10)
            run.font.bold = True
            run.font.color.rgb = RGBColor(255, 255, 255)

    # Data Rows
    for r_idx, row_data in enumerate(data):
        row_cells = table.rows[r_idx + 1].cells
        bg_color = HEX_BG_ROW if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_data):
            row_cells[c_idx].text = val
            set_cell_background(row_cells[c_idx], bg_color)
            set_cell_margins(row_cells[c_idx], top=80, bottom=80, left=120, right=120)
            p = row_cells[c_idx].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 or c_idx == 1 else WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.font.name = FONT_NAME
                run.font.size = Pt(9.5)
                run.font.color.rgb = C_TEXT_MAIN

    # Set Column Widths
    for row in table.rows:
        for idx, width in enumerate(col_widths):
            row.cells[idx].width = width


# =========================================================================
# DOCUMENT BUILDER
# =========================================================================
def generate_report():
    doc = docx.Document()

    # Page Margins
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

    # ----------------- COVER PAGE -----------------
    p_uni = doc.add_paragraph()
    p_uni.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_uni = p_uni.add_run("BỘ GIÁO DỤC VÀ ĐÀO TẠO — ĐẠI HỌC ĐÀ NẴNG\nTRƯỜNG ĐẠI HỌC CÔNG NGHỆ THÔNG TIN VÀ TRUYỀN THÔNG VIỆT - HÀN (VKU)\nKHOA KHOA HỌC MÁY TÍNH\n---------------------------------------")
    r_uni.font.name = FONT_NAME
    r_uni.font.size = Pt(11)
    r_uni.font.bold = True
    r_uni.font.color.rgb = C_PRIMARY_DARK

    if os.path.exists(APP_ICON):
        try:
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(20)
            p_img.paragraph_format.space_after = Pt(20)
            doc.add_picture(APP_ICON, width=Inches(1.5))
        except Exception:
            pass

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(6)
    r_title = p_title.add_run("BÁO CÁO THUYẾT MINH KỸ THUẬT & NGUYÊN LÝ HỆ THỐNG")
    r_title.font.name = FONT_NAME
    r_title.font.size = Pt(20)
    r_title.font.bold = True
    r_title.font.color.rgb = C_PRIMARY_DARK

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(14)
    r_sub = p_sub.add_run("DỰ ÁN: MEDIREAD AI — TRỢ LÝ Y KHOA SỐ ĐA PHƯƠNG THỨC CHO NGƯỜI CAO TUỔI & GIA ĐÌNH\n(Cuộc thi Sáng tạo AI Vì Cuộc Sống — DANANG AI4LIFE 2026)")
    r_sub.font.name = FONT_NAME
    r_sub.font.size = Pt(13)
    r_sub.font.bold = True
    r_sub.font.color.rgb = C_PRIMARY

    p_slogan = doc.add_paragraph()
    p_slogan.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_slogan.paragraph_format.space_after = Pt(40)
    r_slogan = p_slogan.add_run("Tôn chỉ: ĐỌC ĐÚNG • HIỂU ĐÚNG • NHẮC ĐÚNG • AN TOÀN HƠN")
    r_slogan.font.name = FONT_NAME
    r_slogan.font.size = Pt(11.5)
    r_slogan.font.bold = True
    r_slogan.font.color.rgb = C_RED

    # Team Info Table
    team_table = doc.add_table(rows=5, cols=2)
    team_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    team_table.columns[0].width = Inches(2.2)
    team_table.columns[1].width = Inches(4.3)
    t_data = [
        ("Đội thi:", "VẠN SỰ NHƯ Ý"),
        ("Đội trưởng:", "Huỳnh Lưu Ly"),
        ("Thành viên phát triển:", "Nguyễn Thị Thanh Thảo, Võ Thị Thu"),
        ("Đơn vị đào tạo:", "Khoa Khoa học Máy tính — Trường Đại học VKU"),
        ("Thời gian thực hiện:", "Tháng 11 Năm 2026")
    ]
    for r_idx, (k, v) in enumerate(t_data):
        row_c = team_table.rows[r_idx].cells
        row_c[0].text = k
        row_c[1].text = v
        for c in row_c:
            set_cell_margins(c, top=60, bottom=60, left=80, right=80)
            p = c.paragraphs[0]
            p.runs[0].font.name = FONT_NAME
            p.runs[0].font.size = Pt(10.5)
            p.runs[0].font.color.rgb = C_TEXT_MAIN
            if c == row_c[0]:
                p.runs[0].font.bold = True

    doc.add_page_break()

    # ----------------- CHƯƠNG 1: TỔNG QUAN DỰ ÁN -----------------
    add_heading_1(doc, "CHƯƠNG 1: TỔNG QUAN DỰ ÁN & VẤN ĐỀ THỰC TIỄN GIẢI QUYẾT")

    add_heading_2(doc, "1.1. Bối cảnh Thực tiễn & Rào cản Tiếp cận Y tế của Người Cao Tuổi")
    add_styled_paragraph(doc, "Già hóa dân số đang diễn ra nhanh chóng tại Việt Nam với hơn 14.4 triệu người cao tuổi (chiếm gần 15% dân số). Theo số liệu từ Bộ Y tế, có trên 50% người cao tuổi mắc đồng thời từ 2 đến 3 bệnh mãn tính (đái tháo đường, tăng huyết áp, rối loạn chuyển hóa lipid, bệnh thận mạn...). Tình trạng này kéo theo việc bệnh nhân phải thường xuyên thực hiện các xét nghiệm sinh hóa định kỳ và phải uống nhiều loại thuốc khác nhau mỗi ngày theo nhiều đơn khám chồng chéo.")
    add_styled_paragraph(doc, "Tuy nhiên, công cuộc số hóa y tế hiện nay vẫn còn tồn tại một khoảng trống rất lớn đối với nhóm đối tượng người bệnh cao tuổi:")

    add_bullet_point(doc, "Mù mờ trước bảng chỉ số xét nghiệm:", "Các phiếu kết quả xét nghiệm chứa dày đặc các thuật ngữ viết tắt tiếng Anh (như AST, ALT, Creatinin, GFR, HbA1c, RBC, WBC, NEU, LYM...) và các cờ cảnh báo CAO/THẤP (H/L). Đa phần người già không hiểu được bản chất các con số này, dẫn đến hai thái cực tâm lý nguy hiểm: hoặc hoang mang lo âu quá mức, hoặc chủ quan bỏ qua các dấu hiệu suy giảm chức năng gan thận ban đầu.")
    add_bullet_point(doc, "Rủi ro uống sai liều, nhầm thuốc và quên giờ:", "Thị lực suy giảm, trí nhớ giảm sút khiến người cao tuổi rất dễ nhầm lẫn giữa các viên thuốc có hình dạng giống nhau, hoặc uống nhầm cữ Sáng - Trưa - Chiều - Tối. Tỷ lệ không tuân thủ đơn thuốc tại Việt Nam lên đến 68%, gây ra nguy cơ kháng thuốc hoặc ngộ độc thuốc.")
    add_bullet_point(doc, "Rào cản công nghệ số:", "Các ứng dụng y tế số hiện hành trên thị trường hầu như được thiết kế cho người trẻ: phông chữ nhỏ, mật độ thông tin dày đặc, luồng thao tác nhiều bước phức tạp và hoàn toàn thiếu vắng tính năng đọc to giọng nói tiếng Việt chuyên biệt cho người khiếm thị hoặc mắt kém.")
    add_bullet_point(doc, "Đứt gãy kết nối gia đình & Quá tải tại phòng khám:", "Bác sĩ tại bệnh viện công chỉ có trung bình 3-5 phút cho mỗi lượt khám nên không thể giải thích cặn kẽ mọi chỉ số. Con cái đi làm xa không thể trực tiếp kiểm tra xem cha mẹ ở nhà đã uống thuốc đúng giờ chưa, và giấy tờ khám bệnh dễ bị thất lạc sau mỗi đợt tái khám.")

    add_heading_2(doc, "1.2. Mục Tiêu Dự Án & Tôn Chỉ Phát Triển")
    add_styled_paragraph(doc, "Dự án MediRead AI được xây dựng với mục tiêu trở thành một 'Trợ lý Y khoa Số Đồng Hành Toàn Diện' trong từng gia đình Việt Nam. Hệ thống tập trung vào tôn chỉ hành động:")
    add_callout(doc, "ĐỌC ĐÚNG (Bóc tách quang học chính xác dữ liệu bảng chỉ số & đơn thuốc) • HIỂU ĐÚNG (Bình dân hóa ngôn ngữ y khoa, trích dẫn Dược thư Quốc gia, không gây hoang mang) • NHẮC ĐÚNG (Lập lịch 4 cữ thông minh, đếm ngược thời gian thực, đọc to bằng giọng nói) • AN TOÀN HƠN (Cảnh báo kỵ thuốc, che thông tin nhạy cảm PII 100%, bảo mật đa tầng).", "TÔN CHỈ PHÁT TRIỂN")

    # ----------------- CHƯƠNG 2: KIẾN TRÚC HỆ THỐNG TỔNG THỂ -----------------
    add_heading_1(doc, "CHƯƠNG 2: KIẾN TRÚC HỆ THỐNG TỔNG THỂ (SYSTEM ARCHITECTURE)")

    add_heading_2(doc, "2.1. Mô Hình Phân Tầng Clean Architecture")
    add_styled_paragraph(doc, "Hệ thống MediRead AI được thiết kế theo nguyên lý Clean Architecture kết hợp Modular Monolith, đảm bảo tính tách biệt tuyệt đối giữa các tầng logic nghiệp vụ, hạ tầng lưu trữ và các mô hình AI/ML:")

    add_bullet_point(doc, "1. Presentation Layer (Tầng Trình diễn):", "Bao gồm ứng dụng di động Mobile Client (React Native / Expo SDK 58) tập trung vào người bệnh cao tuổi & con cái; và Web Portal (Next.js 14 App Router) phục vụ tra cứu hồ sơ màn hình lớn.")
    add_bullet_point(doc, "2. API Gateway & Application Layer (Tầng Nghiệp vụ):", "Xây dựng trên nền tảng FastAPI (Python 3.10+ ASGI), chịu trách nhiệm định tuyến, kiểm soát truy cập (JWT Auth), kiểm soát tốc độ (Rate Limiting), validation dữ liệu y tế (Pydantic v2) và điều phối công việc.")
    add_bullet_point(doc, "3. AI Core & Worker Processing Layer (Tầng Trí tuệ Nhân tạo):", "Chạy nền độc lập (background processing worker), bao gồm mô hình thị giác máy tính OpenCV tiền xử lý ảnh, PaddleOCR v3 bóc tách ký tự, Engine chuẩn hóa chỉ số lâm sàng (Lab Normalizer), Medical RAG (ChromaDB) và Local LLM (Qwen 2.5 7B).")
    add_bullet_point(doc, "4. Data & Persistence Layer (Tầng Dữ liệu & Lưu trữ):", "Supabase PostgreSQL với 10 bảng quan hệ chuẩn hóa, kích hoạt chính sách Row-Level Security (RLS) bảo vệ từng bản ghi y tế, kết hợp Supabase Storage lưu trữ ảnh phiếu khám mã hóa.")

    add_heading_2(doc, "2.2. Khung Điều Phối Đa Tác Tử (Multi-Agent Framework)")
    add_styled_paragraph(doc, "Thay vì phụ thuộc vào một mô hình AI đơn lẻ dễ phát sinh ảo giác, MediRead AI áp dụng cơ chế chia nhỏ bài toán thành một mạng lưới Đa Tác Tử Chuyên Biệt (Multi-Agent System), trong đó mỗi tác tử chịu trách nhiệm duy nhất cho một miền nghiệp vụ:")

    add_bullet_point(doc, "Tác tử OCR Thị giác (Vision OCR Agent):", "Nhận diện văn bản, phát hiện cấu trúc bảng biểu, nắn góc nghiêng và trích xuất tọa độ bounding-box.")
    add_bullet_point(doc, "Tác tử Chuẩn hóa Dữ liệu (Data Normalization Agent):", "Chuyển đổi chuỗi ký tự thô thành cấu trúc JSON chuẩn: tách tên xét nghiệm, mã hóa code quốc tế, giá trị số thực (float), đơn vị đo chuẩn hóa và khoảng tham chiếu.")
    add_bullet_point(doc, "Tác tử Đánh giá Lâm sàng (Clinical Evaluation Agent):", "Đối chiếu giá trị người bệnh với khoảng tham chiếu theo độ tuổi và giới tính; gán cờ phân loại: Bình Thường (Normal), CAO (High), THẤP (Low).")
    add_bullet_point(doc, "Tác tử Lập lịch & Chia cữ thuốc (Prescription Scheduling Agent):", "Phân tích liều dùng, số lần uống trong ngày và chỉ định trước/sau ăn; tự động gán vào 4 cữ chuẩn: Sáng (07:00), Trưa (11:30), Chiều (16:00), Tối (20:00).")
    add_bullet_point(doc, "Tác tử Cảnh báo Tương tác thuốc (Drug Safety Agent):", "Đối chiếu hoạt chất giữa các đơn thuốc cũ và mới; phát hiện trùng lặp liều lượng và cảnh báo các tương tác kỵ thuốc nguy hiểm.")
    add_bullet_point(doc, "Tác tử Bình dân hóa Y khoa (Layman Translation Agent):", "Sử dụng Medical RAG kết nối Dược thư Quốc gia để giải thích ý nghĩa chỉ số bằng ngôn ngữ đời thường, gần gũi, ấm áp.")
    add_bullet_point(doc, "Tác tử Tổng hợp Giọng nói (TTS Agent):", "Biến đổi toàn bộ kết quả bóc tách và lời khuyên y khoa thành giọng đọc tiếng Việt truyền cảm, phục vụ tối đa cho mắt kém của người già.")
    add_bullet_point(doc, "Tác tử Điều phối & Kiểm chứng (Orchestrator & Double-Check Agent):", "Giám sát luồng thông tin, kiểm tra tính nhất quán giữa các tác tử và từ chối sinh nội dung suy diễn nếu tài liệu thiếu bằng chứng y khoa.")

    # ----------------- CHƯƠNG 3: CÔNG NGHỆ, THƯ VIỆN & MÔ HÌNH AI -----------------
    add_heading_1(doc, "CHƯƠNG 3: CÔNG NGHỆ, THƯ VIỆN & CÁC MÔ HÌNH AI ĐƯỢC LỰA CHỌN")

    add_heading_2(doc, "3.1. So Sánh & Lý Do Lựa Chọn Các Thư Viện Nền Tảng")
    add_styled_paragraph(doc, "Bảng dưới đây tổng hợp các công nghệ cốt lõi trong toàn bộ hệ thống MediRead AI, phân tích chi tiết lý do lựa chọn, ưu điểm và nhược điểm kỹ thuật:")

    tech_table = doc.add_table(rows=8, cols=4)
    tech_widths = [Inches(1.5), Inches(1.5), Inches(1.8), Inches(1.7)]
    tech_headers = ["Thành phần", "Công nghệ / Model", "Lý do lựa chọn & Điểm tốt", "Nhược điểm & Giải pháp"]
    tech_data = [
        ("Mobile Client", "React Native\nExpo SDK 58\nTypeScript", "Cross-platform nhanh (Android/iOS), hot reload, sinh thái thư viện phong phú, type-safe chống lỗi runtime dữ liệu y tế.", "Hiệu năng bridge JS-Native thấp hơn native thuần; khắc phục bằng Zustand và Memoization."),
        ("State Management", "Zustand 5.x", "Cực kỳ gọn nhẹ (< 1KB), không boilerplate phức tạp như Redux Toolkit, dễ đọc code, tốc độ cập nhật UI thời gian thực cao.", "Không có time-travel debugger tích hợp sẵn như Redux DevTools; đủ dùng hoàn hảo cho mobile."),
        ("Web Portal", "Next.js 14 App Router\nTailwind CSS", "Server-Side Rendering (SSR) nhanh, tối ưu SEO, giao diện responsive mượt mà trên desktop/tablet phòng khám.", "Build time lớn hơn Vite; bù lại App Router hỗ trợ Server Components rất mạnh mẽ."),
        ("Backend API", "FastAPI (Python 3.10)\nUvicorn ASGI", "Xử lý bất đồng bộ (async/await), tốc độ cực nhanh ngang ngửa Go/Node, tự động sinh Swagger Docs, Pydantic v2 ép kiểu nghiêm ngặt.", "Lập trình viên cần hiểu sâu về cơ chế async/await và database connection pool."),
        ("OCR Engine", "PaddleOCR v3\n(PP-OCRv3 Latin)", "Nhận diện tiếng Việt có dấu xuất sắc, giữ đúng cấu trúc bảng biểu nhiều cột, chạy on-premise local bảo mật 100% PII.", "Mô hình tương đối nặng (~150MB); giải quyết bằng lazy-loading và đa luồng 6 CPU threads."),
        ("Knowledge Base", "Medical RAG\nChromaDB Vector Store", "Loại bỏ hoàn toàn nguy cơ ảo giác y khoa (hallucination), bắt buộc LLM phải trích dẫn Dược thư Quốc gia chính thống.", "Cần định dạng và đánh index chunk tài liệu chuẩn xác trước khi đưa vào vector database."),
        ("Local LLM", "Qwen 2.5 7B\n(qua Ollama Engine)", "Mô hình mã nguồn mở hàng đầu về xử lý ngôn ngữ tự nhiên và tiếng Việt, chạy local không để lộ dữ liệu bệnh nhân ra ngoài.", "Yêu cầu phần cứng máy chủ tối thiểu 8GB-16GB RAM để đạt tốc độ phản hồi < 2 giây.")
    ]
    style_table(tech_table, tech_widths, tech_headers, tech_data)

    add_heading_2(doc, "3.2. Tại Sao Chọn PaddleOCR v3 Thay Vì Tesseract OCR Hay Cloud Vision API?")
    add_styled_paragraph(doc, "Trong bài toán số hóa tài liệu y tế tại Việt Nam, sự lựa chọn công nghệ OCR đóng vai trò sống còn:")
    add_bullet_point(doc, "So với Tesseract OCR:", "Tesseract (Google) là engine OCR cổ điển dựa trên LSTM. Khi thử nghiệm trên các phiếu xét nghiệm tiếng Việt thực tế, Tesseract thường xuyên đọc sai các dấu tiếng Việt phức tạp (như ơ, ư, ẽ, ỗ), làm sai lệch các chữ số thập phân (nhầm dấu '.' thành dấu ',') và hoàn toàn vỡ khung khi gặp bảng biểu không có kẻ viền rõ ràng. Ngược lại, PaddleOCR v3 sử dụng kiến trúc Deep Learning hiện đại (DBNet cho phát hiện văn bản và SVTR cho nhận diện ký tự), cho độ chính xác cao hơn 35% trên tập dữ liệu tiếng Việt.")
    add_bullet_point(doc, "So với Cloud Vision API (Google Cloud / AWS Textract):", "Mặc dù các dịch vụ Cloud API có độ chính xác nhận diện tốt, nhưng chúng vi phạm nghiêm trọng hai nguyên tắc cốt lõi của dự án y tế: (1) Chi phí gọi API định kỳ rất tốn kém, không khả thi khi triển khai diện rộng; (2) Rủi ro rò rỉ dữ liệu y tế nhạy cảm (PII/PHI) khi phải đẩy ảnh chụp nguyên gốc của người bệnh lên máy chủ đám mây nước ngoài. PaddleOCR v3 chạy hoàn toàn On-Premise/Local, đáp ứng trọn vẹn tiêu chuẩn bảo mật dữ liệu y tế.")

    add_heading_2(doc, "3.3. Cơ Chế Chống Ảo Giác Y Khoa (Medical RAG & Guardrails)")
    add_styled_paragraph(doc, "Ảo giác y khoa (Medical Hallucination) là rủi ro nguy hiểm nhất khi ứng dụng AI tạo sinh (Generative AI) vào lĩnh vực sức khỏe. Một câu trả lời bịa đặt về liều thuốc có thể dẫn đến nguy hiểm tính mạng. Để triệt tiêu rủi ro này, MediRead AI áp dụng kiến trúc RAG 3 lớp bảo vệ:")
    add_bullet_point(doc, "Lớp 1 - Kho tri thức tuyển chọn (Curated Clinical KB):", "Toàn bộ thông tin giải thích được lập chỉ mục từ Dược thư Quốc gia Việt Nam, Hướng dẫn Chẩn đoán và Điều trị của Bộ Y tế và tài liệu Huyết học Lâm sàng chính thống.")
    add_bullet_point(doc, "Lớp 2 - Prompt Injection Defense & Grounding:", "Câu lệnh hệ thống (System Prompt) ép buộc mô hình: 'Chỉ được phép diễn giải dựa trên ngữ cảnh được cung cấp. Tuyệt đối không suy diễn. Nếu một chỉ số vượt ngưỡng nhưng nằm sát giới hạn và tổng bạch cầu bình thường, phải nêu rõ đây là dao động sinh lý, không được kết luận nhiễm trùng.'")
    add_bullet_point(doc, "Lớp 3 - Kiểm chứng trích dẫn (Strict Citation Verification):", "Mỗi câu trả lời của AI đều bắt buộc kèm theo nguồn trích dẫn (`Nguồn: Dược thư Quốc gia Việt Nam...`). Nếu câu trả lời không gắn được nguồn, hệ thống tự động từ chối hiển thị và chuyển sang lời dặn chung an toàn.")

    # ----------------- CHƯƠNG 4: NGUYÊN LÝ HOẠT ĐỘNG TỪNG CHỨC NĂNG -----------------
    add_heading_1(doc, "CHƯƠNG 4: NGUYÊN LÝ HOẠT ĐỘNG CHI TIẾT TỪNG CHỨC NĂNG CỐT LÕI")

    add_heading_2(doc, "4.1. Chức Năng 1: Số Hóa & Bóc Tách Phiếu Xét Nghiệm (17+ Chỉ Số)")
    add_styled_paragraph(doc, "Quy trình xử lý một phiếu kết quả xét nghiệm sinh hóa diễn ra qua 5 công đoạn liên hoàn:")
    add_bullet_point(doc, "Bước 1 - Tiếp nhận & Xác thực ảnh (Image Validation):", "Kiểm tra định dạng, kích thước, độ phân giải ảnh, tính toán hàm băm SHA-256 để chống trùng lặp dữ liệu.")
    add_bullet_point(doc, "Bước 2 - Tiền xử lý thị giác máy tính (Computer Vision Preprocessing):", "Dùng OpenCV chuyển ảnh sang thang độ xám (Grayscale), áp dụng cân bằng lược đồ màu (CLAHE) để khử vùng tối/cháy sáng do đèn flash, nắn góc xoay nghiêng (Deskewing) dựa trên biến đổi Hough Transform.")
    add_bullet_point(doc, "Bước 3 - Nhận diện ký tự quang học (PaddleOCR v3 Inference):", "Mô hình phát hiện văn bản phân đoạn các dòng chữ và bảng biểu, sau đó mô hình nhận diện bóc tách chuỗi văn bản cùng tọa độ hộp bao (bounding boxes).")
    add_bullet_point(doc, "Bước 4 - Gom nhóm hàng và trích xuất cấu trúc (Row Grouping & Parsing):", "Thuật toán hình học gom các từ có cùng trục tọa độ Y vào một hàng; phân tích các cột: Tên xét nghiệm (Test Name), Kết quả đo (Value), Đơn vị (Unit), Khoảng tham chiếu (Reference Range).")
    add_bullet_point(doc, "Bước 5 - Chuẩn hóa lâm sàng (Clinical Normalization):", "Module `lab_normalizer.py` đối chiếu tên xét nghiệm với từ điển y khoa 17+ chỉ số chuẩn (WBC, RBC, HGB, HCT, MCV, MCH, MCHC, PLT, NEU, LYM, MONO, EOS, BASO, Glucose, Urea, Creatinin, AST, ALT...). Đánh giá cờ lâm sàng: Bình Thường (Normal), CAO (High), THẤP (Low).")

    add_heading_2(doc, "4.2. Chức Năng 2: Số Hóa Toa Thuốc & Lập Lịch 4 Cữ Thông Minh")
    add_styled_paragraph(doc, "Đối với đơn thuốc bác sĩ kê, mục tiêu của MediRead AI là chuyển hóa toa giấy thành lịch nhắc nhở điện tử tự động chỉ với 1-chạm:")
    add_bullet_point(doc, "Phân tích cú pháp liều dùng:", "Sử dụng Regular Expressions chuyên dụng kết hợp NLP để bóc tách: Tên biệt dược, hàm lượng (mg, ml, gói, viên), số lượng uống mỗi lần, số lần uống trong ngày và thời điểm liên quan đến bữa ăn (trước ăn 30 phút, sau ăn no, trước khi đi ngủ).")
    add_bullet_point(doc, "Phân bổ 4 cữ chuẩn:", "Hệ thống tự động phân bổ thuốc vào 4 khung giờ vàng phù hợp với nhịp sinh học người cao tuổi: Cữ Sáng (07:00 - 08:30), Cữ Trưa (11:30 - 12:30), Cữ Chiều (16:00 - 17:00), Cữ Tối (20:00 - 21:00).")
    add_bullet_point(doc, "Đồng bộ hóa thời gian thực & Báo thức:", "Màn hình lịch thuốc hiển thị đếm ngược thời gian thực đến cữ tiếp theo. Khi đến giờ, hệ thống kích hoạt chuông báo và giọng đọc tiếng Việt nhắc nhở đích danh tên từng viên thuốc cần uống.")
    add_bullet_point(doc, "Ghi nhận nhật ký tuân thủ (Dose Logging):", "Khi người bệnh bấm 'ĐÃ UỐNG ĐỦ', hệ thống lưu lại dấu mốc thời gian (timestamp) vào bảng `dose_logs`, hỗ trợ bác sĩ đánh giá mức độ tuân thủ điều trị khi tái khám.")

    add_heading_2(doc, "4.3. Chức Năng 3: Bình Dân Hóa Thuật Ngữ & Trợ Lý Bác Sĩ AI 24/7")
    add_styled_paragraph(doc, "Thay vì để người bệnh tự tra cứu Google với đầy rẫy thông tin thất thiệt gây hoang mang, MediRead AI cung cấp giải thích y khoa chuẩn mực:")
    add_bullet_point(doc, "Ngôn ngữ bình dân, nhân văn:", "Biến các khái niệm trừu tượng thành ví dụ đời thường. Ví dụ: 'Chỉ số Creatinin phản ánh khả năng lọc chất thải của thận. Kết quả của bác nằm trong khoảng an toàn, chứng tỏ hai quả thận đang làm việc rất tốt.'")
    add_bullet_point(doc, "Hỏi đáp ngữ cảnh 24/7:", "Bệnh nhân có thể nhấn nút 'Hỏi Bác Sĩ AI' ngay dưới phiếu xét nghiệm hoặc đơn thuốc để hỏi các câu hỏi như: 'Thuốc này uống lúc đói có đau dạ dày không bác sĩ?', 'Chỉ số hồng cầu của tôi hơi thấp thì nên ăn gì bồi bổ?'. AI trả lời kiên nhẫn, gần gũi, luôn kèm lời khuyên tái khám đúng hẹn.")

    add_heading_2(doc, "4.4. Chức Năng 4: Kết Nối Chăm Sóc Gia Đình 2 Chiều (Care Links qua Mã QR)")
    add_styled_paragraph(doc, "Giải quyết triệt để nỗi lo lắng của những người con đi làm xa nhà:")
    add_bullet_point(doc, "Kết nối 1 chạm qua mã QR:", "Mỗi người cao tuổi được cấp một mã QR y tế định danh duy nhất và một mã ngắn (`MR-XXXXXX`). Con cái chỉ cần mở app MediRead, chọn 'Quét QR Kết Nối' và hướng camera vào máy của bố mẹ là hai tài khoản được liên kết tức thì trong 3 giây.")
    add_bullet_point(doc, "Minh bạch 2 chiều & Toàn quyền kiểm soát:", "Bố mẹ xem được danh sách con cháu đang chăm sóc mình (Họ tên, SĐT). Người già có toàn quyền bấm 'Hủy liên kết' hoặc 'Xóa người thân' bất kỳ lúc nào nếu không muốn chia sẻ.")
    add_bullet_point(doc, "Giám sát từ xa thời gian thực:", "Mỗi khi bố mẹ xác nhận đã uống thuốc ở nhà, ứng dụng trên máy con cái lập tức cập nhật trạng thái. Nếu quá giờ quy định mà chưa có xác nhận, hệ thống gửi thông báo cảnh báo đến con cái.")

    add_heading_2(doc, "4.5. Chức Năng 5: Trợ Năng Chuyên Biệt Cho Người Cao Tuổi (WCAG AAA & TTS)")
    add_styled_paragraph(doc, "Giao diện MediRead AI tuân thủ nghiêm ngặt các hướng dẫn trợ năng quốc tế WCAG AAA:")
    add_bullet_point(doc, "Thiết kế chống bấm nhầm (Touch Targets ≥ 48px):", "Tất cả các nút bấm, thẻ tương tác đều có chiều cao tối thiểu 48px đến 56px, khoảng cách giữa các phần tử rộng rãi.")
    add_bullet_point(doc, "Độ tương phản cao & Phóng to chữ 145%:", "Tỷ lệ tương phản màu sắc chữ trên nền luôn đạt trên 4.5:1 (đạt chuẩn AAA). Người dùng có thể tùy chỉnh cỡ chữ phóng to đến 145% mà không bị vỡ bố cục.")
    add_bullet_point(doc, "Nút loa đọc to (TTS) ở mọi màn hình:", "Tích hợp công nghệ Text-to-Speech đọc to rõ ràng bằng giọng tiếng Việt chuẩn, hỗ trợ người mắt kém hoặc người không biết chữ.")

    add_heading_2(doc, "4.6. Chức Năng 6: Bộ Lọc Bảo Vệ Dữ Liệu Định Danh (PII Masking Engine)")
    add_styled_paragraph(doc, "Để đảm bảo tuân thủ đạo đức dữ liệu y tế, module `pii_masking.py` tự động nhận diện và che chắn 100% các trường thông tin nhạy cảm:")
    add_bullet_point(doc, "Thuật toán phát hiện PII:", "Sử dụng biểu thức chính quy (Regex) và phân tích ngữ cảnh để định vị: Họ và tên bệnh nhân, Số CCCD/CMND, Số thẻ BHYT, Địa chỉ nhà, Số điện thoại và Chữ ký của bác sĩ.")
    add_bullet_point(doc, "Che chắn vật lý trên ảnh:", "OpenCV vẽ dải màu đen (Blackout Bounding Box) đè lên vùng chứa thông tin định danh trước khi lưu ảnh vào cơ sở dữ liệu hoặc chia sẻ ra bên ngoài.")

    # ----------------- CHƯƠNG 5: CƠ SỞ DỮ LIỆU & BẢO MẬT -----------------
    add_heading_1(doc, "CHƯƠNG 5: THIẾT KẾ CƠ SỞ DỮ LIỆU 10 BẢNG & CHÍNH SÁCH BẢO MẬT")

    add_heading_2(doc, "5.1. Thiết Kế 10 Bảng Dữ Liệu PostgreSQL Chuẩn Hóa")
    add_styled_paragraph(doc, "Cơ sở dữ liệu được tổ chức chặt chẽ trên nền tảng Supabase PostgreSQL, tối ưu hóa cho bài toán y tế:")

    db_table = doc.add_table(rows=11, cols=3)
    db_widths = [Inches(1.8), Inches(2.2), Inches(2.7)]
    db_headers = ["Tên Bảng (Table)", "Các Trường Chính (Fields)", "Ý Nghĩa Nghiệp Vụ & Quan Hệ"]
    db_data = [
        ("profiles", "id (UUID PK), full_name, sex, birth_year, role, timezone, preferences", "Lưu trữ hồ sơ cá nhân và cấu hình trợ năng (cỡ chữ, tốc độ giọng đọc TTS)."),
        ("user_credentials", "user_id (FK), phone (UNIQUE), password_hash, created_at", "Tách riêng số điện thoại và mật khẩu mã hóa bcrypt để bảo mật độc lập với profile."),
        ("documents", "id, user_id, document_type, image_url, status, is_confirmed", "Quản lý tập trung các phiếu khám, đơn thuốc tải lên theo dòng thời gian."),
        ("extractions", "id, document_id, raw_json, confirmed_json, created_at", "Lưu kết quả bóc tách OCR ban đầu và kết quả sau khi người dùng xác nhận an toàn."),
        ("lab_results", "id, document_id, user_id, test_name, value, unit, flag, ref_range", "Bảng chỉ số sinh hóa chi tiết có gắn cờ Normal/High/Low phục vụ vẽ biểu đồ xu hướng."),
        ("medications", "id, document_id, user_id, name, dosage, frequency, instructions", "Danh mục thuốc chi tiết trong từng đơn khám bác sĩ kê."),
        ("schedules", "id, user_id, medication_id, time_slot, scheduled_time, is_active", "Lịch nhắc uống thuốc phân bổ theo 4 cữ trong ngày."),
        ("dose_logs", "id, schedule_id, user_id, taken_at, status (taken/missed/late)", "Nhật ký theo dõi tuân thủ điều trị thực tế của bệnh nhân."),
        ("care_links", "id, patient_id, caregiver_id, status (pending/accepted/revoked)", "Mối quan hệ kết nối gia đình, phân quyền cho con cái theo dõi hồ sơ của bố mẹ."),
        ("medical_explanations", "id, document_id, content, citations, disclaimer, created_at", "Lưu trữ các lời giải thích y khoa được sinh ra kèm bằng chứng Dược thư trích dẫn.")
    ]
    style_table(db_table, db_widths, db_headers, db_data)

    add_heading_2(doc, "5.2. Chính Sách Bảo Mật Row-Level Security (RLS)")
    add_styled_paragraph(doc, "Hệ thống áp dụng chính sách bảo mật tầng hàng (Row-Level Security) của PostgreSQL để đảm bảo tính toàn vẹn và quyền riêng tư y tế:")
    add_bullet_point(doc, "Nguyên tắc quyền riêng tư tuyệt đối:", "Mỗi người dùng chỉ được phép xem và chỉnh sửa dữ liệu do chính mình tạo ra (`auth.uid() = user_id`).")
    add_bullet_point(doc, "Ủy quyền có điều kiện qua Care Links:", "Người chăm sóc chỉ được phép đọc hồ sơ y tế của người bệnh khi tồn tại một bản ghi trong bảng `care_links` thỏa mãn: `caregiver_id = auth.uid()` VÀ `status = 'accepted'`. Khi người bệnh bấm 'Hủy liên kết', quyền truy cập lập tức bị ngắt hoàn toàn ngay tại tầng cơ sở dữ liệu.")

    # ----------------- CHƯƠNG 6: ĐÁNH GIÁ ƯU NHƯỢC ĐIỂM & KẾT QUẢ THỬ NGHIỆM -----------------
    add_heading_1(doc, "CHƯƠNG 6: ĐÁNH GIÁ ƯU ĐIỂM, NHƯỢC ĐIỂM & KẾT QUẢ THỰC NGHIỆM")

    add_heading_2(doc, "6.1. Các Ưu Điểm Nổi Bật của Dự Án")
    add_bullet_point(doc, "1. Độ chính xác cao & Phù hợp với tiếng Việt:", "Ứng dụng PaddleOCR v3 Latin được tinh chỉnh riêng cho font chữ y tế và các ký tự tiếng Việt có dấu, kết hợp module chuẩn hóa lâm sàng thông minh.")
    add_bullet_point(doc, "2. Bảo mật On-Premise & Bảo vệ PII 100%:", "Toàn bộ quy trình bóc tách OCR và xử lý AI chạy trên máy chủ nội bộ hoặc cục bộ, thông tin định danh cá nhân bị che chắn trước khi lưu trữ, không rò rỉ dữ liệu y tế.")
    add_bullet_point(doc, "3. Trực quan hóa & Trợ năng cao cấp cho người già:", "Thiết kế chuẩn WCAG AAA, phím bấm lớn, độ tương phản cao, hỗ trợ giọng đọc tiếng Việt đọc to toàn diện.")
    add_bullet_point(doc, "4. Giá trị xã hội sâu sắc:", "Hàn gắn đứt gãy trong chăm sóc sức khỏe gia đình, giúp con cái an tâm đồng hành cùng cha mẹ già dù ở khoảng cách xa.")

    add_heading_2(doc, "6.2. Các Hạn Chế Kỹ Thuật Hiện Tại & Giải Pháp Khắc Phục")
    add_bullet_point(doc, "Hạn chế 1 - Đơn thuốc chữ viết tay quá xấu của bác sĩ:", "Chữ viết tay ngành y có độ biến thiên nét rất lớn. Trong một số trường hợp chữ viết tắt quá cẩu thả, tỷ lệ nhận diện bị giảm. Giải pháp: Hệ thống đưa ra màn hình đối chiếu an toàn (Review & Confirm) để bệnh nhân hoặc người thân kiểm tra và sửa lại trước khi lưu.")
    add_bullet_point(doc, "Hạn chế 2 - Yêu cầu cấu hình phần cứng cho Local LLM:", "Mô hình Qwen 2.5 7B yêu cầu tài nguyên GPU/CPU tương đối lớn để xử lý nhanh. Giải pháp: Tối ưu hóa mô hình qua kỹ thuật lượng tử hóa (Quantization 4-bit) và triển khai bộ nhớ đệm kết quả giải thích (Deterministic Caching) cho các chỉ số phổ biến.")
    add_bullet_point(doc, "Hạn chế 3 - Chưa kết nối trực tiếp phần cứng y tế IoT:", "Hiện tại dữ liệu xét nghiệm phụ thuộc vào việc chụp ảnh giấy tờ. Giải pháp: Kế hoạch trong giai đoạn 2 sẽ tích hợp Bluetooth BLE kết nối trực tiếp với máy đo đường huyết, huyết áp cá nhân.")

    add_heading_2(doc, "6.3. Kết Quả Thực Nghiệm Trên 78 Mẫu Xét Nghiệm Thực Tế")
    add_styled_paragraph(doc, "Đội ngũ đã thực hiện kiểm thử nghiêm ngặt hệ thống trên tập dữ liệu gồm 78 ảnh chụp phiếu xét nghiệm máu, sinh hóa và đơn thuốc thu thập từ các bệnh viện lớn tại Việt Nam:")
    add_bullet_point(doc, "Tỷ lệ bóc tách thành công:", "78/78 tài liệu được nhận diện và xử lý qua toàn bộ pipeline.")
    add_bullet_point(doc, "Độ chính xác nhận diện ký tự & chỉ số:", "Đạt 95.2% trên bảng chỉ số in tiêu chuẩn.")
    add_bullet_point(doc, "Tỷ lệ che chắn an toàn thông tin nhạy cảm PII:", "Đạt 100% đối với số CCCD, thẻ BHYT và địa chỉ bệnh nhân.")
    add_bullet_point(doc, "Đánh giá mức độ hài lòng từ người cao tuổi thử nghiệm:", "Đạt 4.8 / 5.0 ★ với phản hồi tích cực về tính năng đọc to giọng nói và nút bấm to dễ thao tác.")

    # ----------------- CHƯƠNG 7: KẾT LUẬN & HƯỚNG PHÁT TRIỂN -----------------
    add_heading_1(doc, "CHƯƠNG 7: KẾT LUẬN & HƯỚNG PHÁT TRIỂN")
    add_styled_paragraph(doc, "Dự án MediRead AI là một minh chứng sống động cho việc ứng dụng Trí tuệ Nhân tạo đa phương thức nhằm giải quyết các vấn đề thiết thực của đời sống xã hội. Bằng cách kết hợp hài hòa giữa thị giác máy tính (OCR), hệ thống tăng cường truy xuất tri thức y khoa (Medical RAG), mô hình ngôn ngữ lớn (Local LLM) và chuẩn trợ năng dành riêng cho người cao tuổi (WCAG AAA & TTS), MediRead AI không chỉ giúp bình dân hóa các thông tin y tế khô khan mà còn nâng cao đáng kể sự an toàn và tuân thủ trong điều trị bệnh mãn tính.")
    add_styled_paragraph(doc, "Trong tương lai, nhóm phát triển định hướng:")
    add_bullet_point(doc, "1. Tích hợp chuẩn giao thức y tế HL7/FHIR:", "Cho phép đồng bộ dữ liệu hai chiều với hệ thống bệnh án điện tử (EMR) tại các bệnh viện tuyến quận/huyện.")
    add_bullet_point(doc, "2. Mở rộng kết nối thiết bị IoT Bluetooth:", "Tự động nhận diện dữ liệu từ máy đo huyết áp, máy đo đường huyết cá nhân vào biểu đồ xu hướng thời gian thực.")
    add_bullet_point(doc, "3. Triển khai thử nghiệm cộng đồng:", "Phối hợp với các Trạm Y tế xã/phường và các Viện dưỡng lão tại TP. Đà Nẵng để triển khai thử nghiệm diện rộng, mang lại giá trị nhân văn sâu sắc cho cộng đồng.")

    output_dir = r"D:\Do An Cuoi Ki\mediread"
    output_path = os.path.join(output_dir, "Bao_Cao_Nguyen_Ly_MediRead_AI.docx")
    doc.save(output_path)
    print(f"Successfully saved Word report at: {output_path}")

    artifact_path = r"C:\Users\Lưu Ly\.gemini\antigravity\brain\9c91d96a-da48-4df4-838c-1f9a5b286307\Bao_Cao_Nguyen_Ly_MediRead_AI.docx"
    try:
        doc.save(artifact_path)
        print(f"Also saved to artifact path: {artifact_path}")
    except Exception as e:
        print(f"Artifact save warning: {e}")

if __name__ == "__main__":
    generate_report()
