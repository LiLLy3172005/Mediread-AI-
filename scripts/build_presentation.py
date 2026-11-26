"""
MediRead AI - PowerPoint Presentation Generator (V2 - Exact Template Matching)
- Font: Quicksand
- Color Palette: Extracted from MediRead Mobile/Web frontend (#073F46, #0B6B73, #DDEEEB, #F8FAFA, #14283A, #5B6B77, etc.)
- Form & Layout: Form-identical to VKU / EduMate competition template slides.
"""

import os
import pptx
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ----------------- MEDIREAD FRONTEND COLOR PALETTE -----------------
# From mobile/theme/colors.ts & apps/web/tailwind.config.ts
C_PRIMARY_DARK  = RGBColor(7, 63, 70)     # #073F46 - Deep Teal / Dark Navy Teal
C_PRIMARY       = RGBColor(11, 107, 115)  # #0B6B73 - Medical Teal
C_PRIMARY_LIGHT = RGBColor(221, 238, 235) # #DDEEEB - Mint Container Fill
C_PRIMARY_PALE  = RGBColor(242, 248, 247) # #F2F8F7 - Pale Mint Card Surface
C_ACCENT        = RGBColor(21, 155, 145)  # #159B91 - Vibrant Teal Accent

C_BG            = RGBColor(248, 250, 250) # #F8FAFA - App Background Canvas
C_CARD          = RGBColor(255, 255, 255) # Pure White
C_BORDER        = RGBColor(221, 238, 235) # #DDEEEB - Card Borders
C_BORDER_DARK   = RGBColor(186, 218, 213) # #BADAD5
C_LINE          = RGBColor(228, 234, 232) # #E4EAE8 - Dividers

C_TEXT_MAIN     = RGBColor(20, 40, 58)    # #14283A - Dark Slate Navy
C_TEXT_MUTED    = RGBColor(91, 107, 119)  # #5B6B77 - Muted Slate
C_TEXT_SUBTLE   = RGBColor(140, 154, 158) # #8C9A9E - Subtle Slate
C_WHITE         = RGBColor(255, 255, 255)

# Clinical / Status
C_HIGH_TEXT     = RGBColor(220, 38, 38)   # #DC2626 - Alert Red
C_HIGH_BG       = RGBColor(254, 226, 226) # #FEE2E2 - Alert Light Red
C_LOW_TEXT      = RGBColor(29, 78, 216)   # #1D4ED8 - Low Blue
C_LOW_BG        = RGBColor(239, 246, 255) # #EFF6FF - Low Light Blue
C_NORMAL_TEXT   = RGBColor(21, 128, 61)   # #15803D - Success Green
C_NORMAL_BG     = RGBColor(220, 252, 231) # #DCFCE7 - Success Light Green
C_WARNING_TEXT  = RGBColor(194, 65, 12)   # #C2410C - Warning Amber
C_WARNING_BG    = RGBColor(253, 241, 220) # #FDF1DC - Warning Light Amber
C_GOLD          = RGBColor(245, 158, 11)  # #F59E0B - Gold/Yellow accent

# VKU Logo Colors
VKU_RED         = RGBColor(220, 38, 38)
VKU_YELLOW      = RGBColor(234, 179, 8)
VKU_BLUE        = RGBColor(30, 64, 175)

FONT_FAMILY     = "Quicksand"

# ----------------- ASSET PATHS -----------------
APP_ICON = r"D:\Do An Cuoi Ki\mediread\mobile\assets\icon.png"
IMG_SCHEDULE = r"C:\Users\Lưu Ly\.gemini\antigravity\brain\9c91d96a-da48-4df4-838c-1f9a5b286307\.user_uploaded\media_1795152650000_684afe31.jpg"
IMG_RESULTS = r"C:\Users\Lưu Ly\.gemini\antigravity\brain\9c91d96a-da48-4df4-838c-1f9a5b286307\.user_uploaded\media_1795156903383_207ec675.jpg"
IMG_EXPLANATION = r"C:\Users\Lưu Ly\.gemini\antigravity\brain\9c91d96a-da48-4df4-838c-1f9a5b286307\.user_uploaded\media_1795157867126_54b132fa.jpg"
IMG_PRESCRIPTION = r"C:\Users\Lưu Ly\.gemini\antigravity\brain\9c91d96a-da48-4df4-838c-1f9a5b286307\.user_uploaded\media_1795166107839_6910cd5a.jpg"


# ----------------- CORE HELPERS -----------------
def create_deck():
    prs = pptx.Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs

def set_slide_background(slide, color=C_BG):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = color
    bg.line.fill.background()
    return bg

def add_header(slide, title_text, category="DANANG AI4LIFE 2026"):
    # Left App Icon + Brand (Matching edumate placement)
    if os.path.exists(APP_ICON):
        try:
            slide.shapes.add_picture(APP_ICON, Inches(0.8), Inches(0.35), width=Inches(0.55), height=Inches(0.55))
        except Exception:
            pass

    tb_brand = slide.shapes.add_textbox(Inches(1.42), Inches(0.36), Inches(2.2), Inches(0.5))
    tf_b = tb_brand.text_frame
    tf_b.word_wrap = False
    tf_b.margin_left = tf_b.margin_top = tf_b.margin_right = tf_b.margin_bottom = 0
    p_b = tf_b.paragraphs[0]
    p_b.text = "mediread"
    p_b.font.name = FONT_FAMILY
    p_b.font.size = Pt(16)
    p_b.font.bold = True
    p_b.font.color.rgb = C_PRIMARY_DARK

    run_ai = p_b.add_run()
    run_ai.text = " AI"
    run_ai.font.name = FONT_FAMILY
    run_ai.font.bold = True
    run_ai.font.color.rgb = C_PRIMARY

    p_sub = tf_b.add_paragraph()
    p_sub.text = "READ • UNDERSTAND • REMIND"
    p_sub.font.name = FONT_FAMILY
    p_sub.font.size = Pt(6.5)
    p_sub.font.bold = True
    p_sub.font.color.rgb = C_TEXT_MUTED

    # Center Main Slide Title (Matching template typography: large, bold, uppercase, centered)
    tb_title = slide.shapes.add_textbox(Inches(3.8), Inches(0.3), Inches(5.733), Inches(0.7))
    tf_t = tb_title.text_frame
    tf_t.word_wrap = True
    tf_t.margin_left = tf_t.margin_top = tf_t.margin_right = tf_t.margin_bottom = 0
    p_t = tf_t.paragraphs[0]
    p_t.alignment = PP_ALIGN.CENTER
    p_t.text = title_text.upper()
    p_t.font.name = FONT_FAMILY
    p_t.font.size = Pt(24)
    p_t.font.bold = True
    p_t.font.color.rgb = C_PRIMARY_DARK

    # Right VKU Logo Badge (Stylized like template VKU logo)
    tb_vku = slide.shapes.add_textbox(Inches(11.2), Inches(0.28), Inches(1.35), Inches(0.7))
    tf_v = tb_vku.text_frame
    tf_v.word_wrap = False
    tf_v.margin_left = tf_v.margin_top = tf_v.margin_right = tf_v.margin_bottom = 0
    p_v = tf_v.paragraphs[0]
    p_v.alignment = PP_ALIGN.RIGHT

    r_v = p_v.add_run()
    r_v.text = "V"
    r_v.font.name = FONT_FAMILY
    r_v.font.size = Pt(22)
    r_v.font.bold = True
    r_v.font.color.rgb = VKU_RED

    r_k = p_v.add_run()
    r_k.text = "K"
    r_k.font.name = FONT_FAMILY
    r_k.font.size = Pt(22)
    r_k.font.bold = True
    r_k.font.color.rgb = VKU_YELLOW

    r_u = p_v.add_run()
    r_u.text = "U"
    r_u.font.name = FONT_FAMILY
    r_u.font.size = Pt(22)
    r_u.font.bold = True
    r_u.font.color.rgb = VKU_BLUE

    p_vs = tf_v.add_paragraph()
    p_vs.alignment = PP_ALIGN.RIGHT
    p_vs.text = "NHÂN BẢN • PHỤNG SỰ • KHAI PHÓNG"
    p_vs.font.name = FONT_FAMILY
    p_vs.font.size = Pt(5)
    p_vs.font.bold = True
    p_vs.font.color.rgb = C_TEXT_MUTED

def add_card(slide, left, top, width, height, bg_color=C_CARD, border_color=C_BORDER, border_width=1.2):
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    card.fill.solid()
    card.fill.fore_color.rgb = bg_color
    if border_color:
        card.line.color.rgb = border_color
        card.line.width = Pt(border_width)
    else:
        card.line.fill.background()
    return card

def add_pill(slide, left, top, width, height, text, bg_color, text_color, font_size=11, bold=True):
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    pill.fill.solid()
    pill.fill.fore_color.rgb = bg_color
    pill.line.fill.background()
    tf = pill.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.text = text
    p.font.name = FONT_FAMILY
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = text_color
    return pill

def add_bullet_item_with_icon(slide, left, top, width, height, icon_char, icon_color, icon_bg, title_text, desc_text=None, title_size=11, desc_size=9.5):
    # Circular icon badge
    badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, left, top + Inches(0.02), Inches(0.32), Inches(0.32))
    badge.fill.solid()
    badge.fill.fore_color.rgb = icon_bg
    badge.line.color.rgb = icon_color
    badge.line.width = Pt(1)
    tf_b = badge.text_frame
    tf_b.margin_left = tf_b.margin_top = tf_b.margin_right = tf_b.margin_bottom = 0
    pb = tf_b.paragraphs[0]
    pb.alignment = PP_ALIGN.CENTER
    pb.text = icon_char
    pb.font.name = FONT_FAMILY
    pb.font.size = Pt(9.5)
    pb.font.bold = True
    pb.font.color.rgb = icon_color

    # Text container
    tb = slide.shapes.add_textbox(left + Inches(0.42), top, width - Inches(0.42), height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

    p = tf.paragraphs[0]
    r_t = p.add_run()
    r_t.text = title_text + (" " if desc_text else "")
    r_t.font.name = FONT_FAMILY
    r_t.font.size = Pt(title_size)
    r_t.font.bold = True
    r_t.font.color.rgb = C_TEXT_MAIN

    if desc_text:
        r_d = p.add_run()
        r_d.text = desc_text
        r_d.font.name = FONT_FAMILY
        r_d.font.size = Pt(desc_size)
        r_d.font.bold = False
        r_d.font.color.rgb = C_TEXT_MUTED


# =========================================================================
# SLIDE 1: SLIDE BÌA (Cover Slide)
# =========================================================================
def build_slide_1(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)

    # Top header banner (Deep Navy Teal)
    banner = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.45), Inches(11.733), Inches(0.6))
    banner.fill.solid()
    banner.fill.fore_color.rgb = C_PRIMARY_DARK
    banner.line.fill.background()
    tf_ban = banner.text_frame
    p_ban = tf_ban.paragraphs[0]
    p_ban.alignment = PP_ALIGN.CENTER
    p_ban.text = "DANANG AI4LIFE 2026 • CUỘC THI SÁNG TẠO ỨNG DỤNG TRÍ TUỆ NHÂN TẠO VÌ CUỘC SỐNG"
    p_ban.font.name = FONT_FAMILY
    p_ban.font.size = Pt(11.5)
    p_ban.font.bold = True
    p_ban.font.color.rgb = C_WHITE

    # Main Center Card
    main_card = add_card(slide, Inches(0.8), Inches(1.25), Inches(11.733), Inches(4.35), bg_color=C_CARD, border_color=C_BORDER, border_width=1.5)

    # Icon
    if os.path.exists(APP_ICON):
        try:
            slide.shapes.add_picture(APP_ICON, Inches(1.3), Inches(1.65), width=Inches(1.85), height=Inches(1.85))
        except Exception:
            pass

    # Title & Slogan
    tb = slide.shapes.add_textbox(Inches(3.45), Inches(1.55), Inches(8.6), Inches(3.6))
    tf = tb.text_frame
    tf.word_wrap = True

    p1 = tf.paragraphs[0]
    p1.text = "MediRead AI"
    p1.font.name = FONT_FAMILY
    p1.font.size = Pt(42)
    p1.font.bold = True
    p1.font.color.rgb = C_PRIMARY_DARK

    p2 = tf.add_paragraph()
    p2.text = "Trợ lý AI Đa phương thức Đọc hiểu & Quản lý Thông tin Y tế cho Người Cao Tuổi"
    p2.font.name = FONT_FAMILY
    p2.font.size = Pt(17)
    p2.font.bold = True
    p2.font.color.rgb = C_PRIMARY
    p2.space_before = Pt(4)

    p3 = tf.add_paragraph()
    p3.text = "Tôn chỉ: ĐỌC ĐÚNG • HIỂU ĐÚNG • NHẮC ĐÚNG • AN TOÀN HƠN"
    p3.font.name = FONT_FAMILY
    p3.font.size = Pt(13)
    p3.font.bold = True
    p3.font.color.rgb = C_HIGH_TEXT
    p3.space_before = Pt(8)

    p4 = tf.add_paragraph()
    p4.text = "Hệ sinh thái kết hợp AI Camera OCR nhận diện phiếu xét nghiệm & toa thuốc, Medical RAG trích dẫn Dược thư Quốc gia, Giọng nói tiếng Việt tự nhiên và Quản lý kết nối gia đình qua mã QR."
    p4.font.name = FONT_FAMILY
    p4.font.size = Pt(11)
    p4.font.color.rgb = C_TEXT_MUTED
    p4.space_before = Pt(8)

    # 4 Pills on Cover (Using MediRead Frontend Palette)
    pills = [
        ("📷 Camera / PaddleOCR v3", C_PRIMARY_LIGHT, C_PRIMARY_DARK),
        ("🧠 Medical RAG + Local LLM", C_PRIMARY_PALE, C_PRIMARY),
        ("🔊 Trợ năng WCAG AAA & TTS", C_WARNING_BG, C_WARNING_TEXT),
        ("👨‍👩‍👧 Care Links & QR Gia đình", C_LOW_BG, C_LOW_TEXT)
    ]
    pill_w = Inches(2.7)
    for idx, (txt, bg, col) in enumerate(pills):
        px = Inches(0.8) + idx * (pill_w + Inches(0.31))
        add_pill(slide, px, Inches(4.75), pill_w, Inches(0.55), txt, bg, col, font_size=10.5, bold=True)

    # Bottom Team Information Bar
    team_card = add_card(slide, Inches(0.8), Inches(5.8), Inches(11.733), Inches(1.2), bg_color=C_PRIMARY_PALE, border_color=C_BORDER, border_width=1)
    tf_team = team_card.text_frame
    tf_team.word_wrap = True
    tf_team.margin_top = Inches(0.12)
    tf_team.margin_left = Inches(0.3)

    pt1 = tf_team.paragraphs[0]
    pt1.text = "ĐỘI THI: VẠN SỰ NHƯ Ý  |  TRƯỜNG ĐẠI HỌC CNTT & TRUYỀN THÔNG VIỆT - HÀN (VKU)"
    pt1.font.name = FONT_FAMILY
    pt1.font.size = Pt(13)
    pt1.font.bold = True
    pt1.font.color.rgb = C_PRIMARY_DARK

    pt2 = tf_team.add_paragraph()
    pt2.text = "• Đội trưởng: Huỳnh Lưu Ly    • Thành viên: Nguyễn Thị Thanh Thảo    • Thành viên: Võ Thị Thu"
    pt2.font.name = FONT_FAMILY
    pt2.font.size = Pt(11.5)
    pt2.font.bold = True
    pt2.font.color.rgb = C_TEXT_MAIN
    pt2.space_before = Pt(3)

    pt3 = tf_team.add_paragraph()
    pt3.text = "Khoa Khoa học Máy tính — Lĩnh vực: Trí tuệ Nhân tạo trong Y tế & Đời sống (AI in Healthcare)"
    pt3.font.name = FONT_FAMILY
    pt3.font.size = Pt(10)
    pt3.font.color.rgb = C_TEXT_MUTED
    pt3.space_before = Pt(2)


# =========================================================================
# SLIDE 2: VẤN ĐỀ THỰC TẾ (Exact Matching to Template Image 1)
# =========================================================================
def build_slide_2(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)
    add_header(slide, "VẤN ĐỀ THỰC TẾ")

    # Upper Banner Pill (Medical Teal background with Yellow 'Nhưng' like template)
    sub_ban = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.18), Inches(11.733), Inches(0.58))
    sub_ban.fill.solid()
    sub_ban.fill.fore_color.rgb = C_PRIMARY
    sub_ban.line.fill.background()
    tf_sb = sub_ban.text_frame
    p_sb = tf_sb.paragraphs[0]
    p_sb.alignment = PP_ALIGN.CENTER

    r1 = p_sb.add_run()
    r1.text = "Hồ sơ số hóa y tế đang có nhiều bước tiến   "
    r1.font.name = FONT_FAMILY
    r1.font.size = Pt(12)
    r1.font.bold = True
    r1.font.color.rgb = C_WHITE

    r2 = p_sb.add_run()
    r2.text = "Nhưng   "
    r2.font.name = FONT_FAMILY
    r2.font.size = Pt(14)
    r2.font.bold = True
    r2.font.color.rgb = C_GOLD

    r3 = p_sb.add_run()
    r3.text = "Người già vẫn còn bất lực khi đọc phiếu xét nghiệm và tuân thủ đơn thuốc"
    r3.font.name = FONT_FAMILY
    r3.font.size = Pt(12)
    r3.font.bold = True
    r3.font.color.rgb = C_WHITE

    # Left Card: Đối với Bệnh nhân cao tuổi (~14.4 triệu)
    card_l = add_card(slide, Inches(0.8), Inches(1.92), Inches(5.7), Inches(3.6), bg_color=C_CARD, border_color=C_BORDER_DARK, border_width=1.5)

    # Card Pill Header (matches template blue pill)
    add_pill(slide, Inches(1.05), Inches(2.08), Inches(3.6), Inches(0.42), "👴 Đối với bệnh nhân  |  ~14.4 triệu", C_PRIMARY_LIGHT, C_PRIMARY_DARK, font_size=11, bold=True)

    # Subtitle inside card (centered)
    tb_sub_l = slide.shapes.add_textbox(Inches(1.0), Inches(2.55), Inches(5.3), Inches(0.35))
    tf_sub_l = tb_sub_l.text_frame
    p_sl = tf_sub_l.paragraphs[0]
    p_sl.alignment = PP_ALIGN.CENTER
    p_sl.text = "Mù mờ trước thuật ngữ y khoa & nguy cơ uống sai thuốc"
    p_sl.font.name = FONT_FAMILY
    p_sl.font.size = Pt(11)
    p_sl.font.bold = True
    p_sl.font.color.rgb = C_PRIMARY_DARK

    # 3 Red (X) Bullet items on Left Card
    items_l = [
        ("Mù mờ chỉ số sinh hóa:", "Ký hiệu viết tắt (AST, ALT, Creatinin, HbA1c...) và cờ CAO/THẤP gây hoang mang lo âu hoặc chủ quan nguy hiểm.", Inches(2.95)),
        ("Uống nhầm liều & sai giờ:", "Thị lực giảm sút, hay quên, dễ nhầm cữ Sáng - Trưa - Chiều - Tối giữa nhiều toa thuốc uống cùng lúc.", Inches(3.72)),
        ("Rào cản công nghệ số:", "App bệnh viện hiện nay chữ quá nhỏ, thao tác rườm rà, hoàn toàn thiếu hỗ trợ đọc to bằng giọng nói tiếng Việt.", Inches(4.50))
    ]
    for title, desc, y_pos in items_l:
        add_bullet_item_with_icon(slide, Inches(1.0), y_pos, Inches(5.3), Inches(0.72), "✕", C_HIGH_TEXT, C_HIGH_BG, title, desc, title_size=10.5, desc_size=9.5)

    # Right Card: Đối với Người thân & Bác sĩ (~45 triệu)
    card_r = add_card(slide, Inches(6.833), Inches(1.92), Inches(5.7), Inches(3.6), bg_color=C_CARD, border_color=C_BORDER_DARK, border_width=1.5)

    # Card Pill Header (matches template purple pill)
    add_pill(slide, Inches(7.083), Inches(2.08), Inches(3.6), Inches(0.42), "👨‍⚕️ Đối với người thân  |  ~45 triệu", C_PRIMARY_PALE, C_PRIMARY, font_size=11, bold=True)

    # Subtitle inside card (centered)
    tb_sub_r = slide.shapes.add_textbox(Inches(7.033), Inches(2.55), Inches(5.3), Inches(0.35))
    tf_sub_r = tb_sub_r.text_frame
    p_sr = tf_sub_r.paragraphs[0]
    p_sr.alignment = PP_ALIGN.CENTER
    p_sr.text = "Quá tải tại bệnh viện & đứt gãy kết nối gia đình"
    p_sr.font.name = FONT_FAMILY
    p_sr.font.size = Pt(11)
    p_sr.font.bold = True
    p_sr.font.color.rgb = C_PRIMARY_DARK

    # 3 Red (X) Bullet items on Right Card
    items_r = [
        ("Bác sĩ chỉ có 3–5 phút tư vấn:", "Khối lượng khám quá tải khiến bác sĩ không thể dặn dò chi tiết; bệnh nhân về nhà quên đến 70% lời dặn sau 24h.", Inches(2.95)),
        ("Hồ sơ giấy tờ phân mảnh:", "Phiếu khám, toa thuốc rải rác dễ thất lạc, không thể theo dõi diễn biến đường huyết, chức năng gan thận qua các đợt khám.", Inches(3.72)),
        ("Con cái lo lắng khi ở xa:", "Đi làm xa không thể trực tiếp kiểm tra xem bố mẹ ở quê đã uống đúng cữ thuốc hay chưa, thiếu công cụ giám sát.", Inches(4.50))
    ]
    for title, desc, y_pos in items_r:
        add_bullet_item_with_icon(slide, Inches(7.033), y_pos, Inches(5.3), Inches(0.72), "✕", C_HIGH_TEXT, C_HIGH_BG, title, desc, title_size=10.5, desc_size=9.5)

    # Center Bridge Circle (Exactly like template circular bridge)
    bridge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(6.15), Inches(3.25), Inches(1.02), Inches(1.02))
    bridge.fill.solid()
    bridge.fill.fore_color.rgb = C_PRIMARY_LIGHT
    bridge.line.color.rgb = C_PRIMARY
    bridge.line.width = Pt(1.5)
    tf_br = bridge.text_frame
    p_br = tf_br.paragraphs[0]
    p_br.alignment = PP_ALIGN.CENTER
    p_br.text = "RỦI RO\nY TẾ"
    p_br.font.name = FONT_FAMILY
    p_br.font.size = Pt(9)
    p_br.font.bold = True
    p_br.font.color.rgb = C_HIGH_TEXT

    # Bottom Stat Container (Identical to template Image 1 bottom bar)
    add_pill(slide, Inches(5.65), Inches(5.64), Inches(2.0), Inches(0.35), "Tác động", C_PRIMARY_DARK, C_WHITE, font_size=11, bold=True)

    stat_card = add_card(slide, Inches(0.8), Inches(5.82), Inches(11.733), Inches(1.2), bg_color=C_CARD, border_color=C_BORDER_DARK, border_width=1.2)

    stats = [
        ("> 50%", "Người cao tuổi mắc từ 2-3 bệnh mãn tính đồng thời"),
        ("68%", "Bệnh nhân uống sai liều hoặc quên giờ uống thuốc"),
        ("82%", "Người già không hiểu cờ CAO/THẤP trên phiếu xét nghiệm"),
        ("75%", "Gia đình thiếu công cụ theo dõi sức khỏe bố mẹ từ xa")
    ]
    col_w = Inches(2.8)
    for idx, (num, desc) in enumerate(stats):
        col_x = Inches(0.9) + idx * (col_w + Inches(0.12))
        tb_s = slide.shapes.add_textbox(col_x, Inches(5.87), col_w, Inches(1.0))
        tf_s = tb_s.text_frame
        tf_s.word_wrap = True
        tf_s.margin_left = tf_s.margin_right = tf_s.margin_top = tf_s.margin_bottom = 0

        p_num = tf_s.paragraphs[0]
        p_num.alignment = PP_ALIGN.CENTER
        p_num.text = num
        p_num.font.name = FONT_FAMILY
        p_num.font.size = Pt(24)
        p_num.font.bold = True
        p_num.font.color.rgb = C_PRIMARY if idx % 2 == 0 else C_PRIMARY_DARK

        p_desc = tf_s.add_paragraph()
        p_desc.alignment = PP_ALIGN.CENTER
        p_desc.text = desc
        p_desc.font.name = FONT_FAMILY
        p_desc.font.size = Pt(9.5)
        p_desc.font.color.rgb = C_TEXT_MUTED

    # Footer source citation
    tb_src = slide.shapes.add_textbox(Inches(0.8), Inches(7.12), Inches(11.7), Inches(0.25))
    tf_src = tb_src.text_frame
    p_src = tf_src.paragraphs[0]
    p_src.text = "★ Nguồn: Niêm giám Thống kê Y tế Quốc gia & Khảo sát thực trạng tuân thủ điều trị của bệnh nhân cao tuổi tại Việt Nam."
    p_src.font.name = FONT_FAMILY
    p_src.font.size = Pt(8.5)
    p_src.font.color.rgb = C_TEXT_SUBTLE


# =========================================================================
# SLIDE 3: GIẢI PHÁP AI TOÀN DIỆN (Exact Matching to Template Image 2)
# =========================================================================
def build_slide_3(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)
    add_header(slide, "GIẢI PHÁP AI TOÀN DIỆN")

    # Top Left Intro Box (with book icon badge on left edge like template)
    intro = add_card(slide, Inches(0.8), Inches(1.2), Inches(6.8), Inches(1.15), bg_color=C_CARD, border_color=C_BORDER_DARK, border_width=1.2)
    tf_in = intro.text_frame
    tf_in.word_wrap = True
    tf_in.margin_left = Inches(0.65)
    tf_in.margin_right = Inches(0.2)
    tf_in.margin_top = Inches(0.12)
    p_in = tf_in.paragraphs[0]
    p_in.text = "MediRead AI là nền tảng trợ lý y tế ứng dụng AI, được phát triển dành riêng cho bối cảnh y tế và thể trạng người Việt Nam, giúp người cao tuổi dễ dàng tự đọc hiểu đơn thuốc và phiếu xét nghiệm, tự động hóa lịch uống thuốc 4 cữ và kết nối gia đình cùng chăm sóc."
    p_in.font.name = FONT_FAMILY
    p_in.font.size = Pt(10)
    p_in.font.color.rgb = C_TEXT_MAIN

    # Intro Left Icon Badge
    icon_badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.95), Inches(1.5), Inches(0.48), Inches(0.48))
    icon_badge.fill.solid()
    icon_badge.fill.fore_color.rgb = C_PRIMARY_LIGHT
    icon_badge.line.color.rgb = C_PRIMARY
    icon_badge.line.width = Pt(1)
    tf_ib = icon_badge.text_frame
    p_ib = tf_ib.paragraphs[0]
    p_ib.alignment = PP_ALIGN.CENTER
    p_ib.text = "📖"
    p_ib.font.name = FONT_FAMILY
    p_ib.font.size = Pt(12)

    # Top Right Logo Capsule Badge (Identical to template EduMate logo pill)
    logo_card = add_card(slide, Inches(7.8), Inches(1.2), Inches(4.733), Inches(1.15), bg_color=C_CARD, border_color=C_BORDER_DARK, border_width=1.5)
    tf_lg = logo_card.text_frame
    tf_lg.word_wrap = True
    tf_lg.margin_top = Inches(0.18)
    p_lg1 = tf_lg.paragraphs[0]
    p_lg1.alignment = PP_ALIGN.CENTER
    p_lg1.text = "mediread AI"
    p_lg1.font.name = FONT_FAMILY
    p_lg1.font.size = Pt(20)
    p_lg1.font.bold = True
    p_lg1.font.color.rgb = C_PRIMARY_DARK

    p_lg2 = tf_lg.add_paragraph()
    p_lg2.alignment = PP_ALIGN.CENTER
    p_lg2.text = "ĐỌC ĐÚNG • HIỂU ĐÚNG • NHẮC ĐÚNG • AN TOÀN HƠN"
    p_lg2.font.name = FONT_FAMILY
    p_lg2.font.size = Pt(9.5)
    p_lg2.font.bold = True
    p_lg2.font.color.rgb = C_PRIMARY

    # 3 Pillars below with dotted connecting lines
    pillars = [
        ("📅 Tối ưu hóa đọc hiểu y tế", C_PRIMARY_LIGHT, C_PRIMARY_DARK, [
            ("✓ Nâng cao khả năng tiếp cận qua OCR đa phương thức thông minh"),
            ("✓ Bóc tách tự động 17+ chỉ số xét nghiệm và đơn thuốc qua camera"),
            ("✓ Giảm tải áp lực giải thích và tư vấn lại cho bác sĩ tại phòng khám")
        ]),
        ("👤 Tuân thủ điều trị thông minh", C_PRIMARY_PALE, C_PRIMARY, [
            ("✓ Phân tích liều lượng và tự động lập lịch uống thuốc 4 cữ chuẩn"),
            ("✓ Báo thức thời gian thực, đếm ngược và thông báo giọng nói tiếng Việt"),
            ("✓ Cảnh báo tương tác thuốc và phát hiện trùng lặp hoạt chất giữa các đơn")
        ]),
        ("🌳 Quản lý hồ sơ có cấu trúc", C_WARNING_BG, C_WARNING_TEXT, [
            ("✓ Xây dựng hồ sơ y khoa có cấu trúc, lưu trữ dòng thời gian trọn đời"),
            ("✓ Kết hợp biểu đồ trực quan hóa xu hướng đường huyết, men gan, thận"),
            ("✓ Kết nối Care Link 2 chiều qua mã QR giúp con cái giám sát từ xa")
        ])
    ]

    col_w = Inches(3.75)
    for idx, (title, header_bg, accent_color, items) in enumerate(pillars):
        col_x = Inches(0.8) + idx * (col_w + Inches(0.24))

        p_card = add_card(slide, col_x, Inches(2.65), col_w, Inches(4.45), bg_color=C_CARD, border_color=accent_color, border_width=1.5)

        # Header Pill on Card
        add_pill(slide, col_x + Inches(0.15), Inches(2.8), col_w - Inches(0.3), Inches(0.58), title, header_bg, accent_color, font_size=11.5, bold=True)

        tb_col = slide.shapes.add_textbox(col_x + Inches(0.18), Inches(3.55), col_w - Inches(0.36), Inches(3.3))
        tf_c = tb_col.text_frame
        tf_c.word_wrap = True

        for item_text in items:
            p_it = tf_c.add_paragraph()
            p_it.space_before = Pt(12)
            p_it.space_after = Pt(4)
            r_it = p_it.add_run()
            r_it.text = item_text
            r_it.font.name = FONT_FAMILY
            r_it.font.size = Pt(10.5)
            r_it.font.color.rgb = C_TEXT_MAIN


# =========================================================================
# SLIDE 4: TÍNH NĂNG CHO NGƯỜI BỆNH (Exact Matching to Template Image 3)
# =========================================================================
def build_slide_4(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)
    add_header(slide, "TÍNH NĂNG CHO NGƯỜI BỆNH")

    # Left Card: Lộ Trình Uống Thuốc (matches Template Image 3 left card)
    card_l = add_card(slide, Inches(0.8), Inches(1.25), Inches(5.7), Inches(5.8), bg_color=C_CARD, border_color=C_BORDER_DARK, border_width=1.5)

    # Number 1 square badge
    add_pill(slide, Inches(1.0), Inches(1.42), Inches(0.48), Inches(0.48), "1", C_PRIMARY, C_WHITE, font_size=14, bold=True)

    tb_h1 = slide.shapes.add_textbox(Inches(1.58), Inches(1.38), Inches(4.7), Inches(0.65))
    tf_h1 = tb_h1.text_frame
    p_h1 = tf_h1.paragraphs[0]
    p_h1.text = "Lộ trình uống thuốc linh hoạt ✨"
    p_h1.font.name = FONT_FAMILY
    p_h1.font.size = Pt(13)
    p_h1.font.bold = True
    p_h1.font.color.rgb = C_PRIMARY_DARK

    p_sub1 = tf_h1.add_paragraph()
    p_sub1.text = "Lịch nhắc được tự động trích xuất theo TOA THUỐC, LIỀU LƯỢNG và BỮA ĂN, giúp người già tuân thủ điều trị an toàn tuyệt đối."
    p_sub1.font.name = FONT_FAMILY
    p_sub1.font.size = Pt(9.5)
    p_sub1.font.color.rgb = C_TEXT_MUTED

    # Real UI Screenshot of Schedule Screen
    if os.path.exists(IMG_SCHEDULE):
        try:
            slide.shapes.add_picture(IMG_SCHEDULE, Inches(1.5), Inches(2.2), width=Inches(4.3), height=Inches(3.8))
        except Exception:
            pass

    # Bottom Takeaway (matches template format)
    tb_b1 = slide.shapes.add_textbox(Inches(1.0), Inches(6.15), Inches(5.3), Inches(0.75))
    tf_b1 = tb_b1.text_frame
    tf_b1.word_wrap = True
    p_bt1 = tf_b1.paragraphs[0]
    p_bt1.alignment = PP_ALIGN.CENTER
    p_bt1.text = "Tuân thủ điều trị cá nhân hóa"
    p_bt1.font.name = FONT_FAMILY
    p_bt1.font.size = Pt(11)
    p_bt1.font.bold = True
    p_bt1.font.color.rgb = C_PRIMARY_DARK

    p_bd1 = tf_b1.add_paragraph()
    p_bd1.alignment = PP_ALIGN.CENTER
    p_bd1.text = "Nhắc nhở đúng giờ theo 4 cữ (Sáng - Trưa - Chiều - Tối) dựa trên đơn thuốc bác sĩ kê."
    p_bd1.font.name = FONT_FAMILY
    p_bd1.font.size = Pt(9.5)
    p_bd1.font.color.rgb = C_TEXT_MUTED

    # Right Card: AI Phản hồi & Giải thích (matches Template Image 3 right card)
    card_r = add_card(slide, Inches(6.833), Inches(1.25), Inches(5.7), Inches(5.8), bg_color=C_CARD, border_color=C_BORDER_DARK, border_width=1.5)

    # Number 2 square badge
    add_pill(slide, Inches(7.033), Inches(1.42), Inches(0.48), Inches(0.48), "2", C_PRIMARY_DARK, C_WHITE, font_size=14, bold=True)

    tb_h2 = slide.shapes.add_textbox(Inches(7.613), Inches(1.38), Inches(4.7), Inches(0.65))
    tf_h2 = tb_h2.text_frame
    p_h2 = tf_h2.paragraphs[0]
    p_h2.text = "Bình dân hóa kết quả xét nghiệm 📊"
    p_h2.font.name = FONT_FAMILY
    p_h2.font.size = Pt(13)
    p_h2.font.bold = True
    p_h2.font.color.rgb = C_PRIMARY_DARK

    p_sub2 = tf_h2.add_paragraph()
    p_sub2.text = "AI phân tích 17+ chỉ số máu và đưa ra LỜI GIẢI THÍCH ĐỜI THƯỜNG phù hợp với từng người bệnh cao tuổi."
    p_sub2.font.name = FONT_FAMILY
    p_sub2.font.size = Pt(9.5)
    p_sub2.font.color.rgb = C_TEXT_MUTED

    # Real UI Screenshot of Lab Results Screen
    if os.path.exists(IMG_RESULTS):
        try:
            slide.shapes.add_picture(IMG_RESULTS, Inches(7.533), Inches(2.2), width=Inches(4.3), height=Inches(3.8))
        except Exception:
            pass

    # Bottom Takeaway (matches template format)
    tb_b2 = slide.shapes.add_textbox(Inches(7.033), Inches(6.15), Inches(5.3), Inches(0.75))
    tf_b2 = tb_b2.text_frame
    tf_b2.word_wrap = True
    p_bt2 = tf_b2.paragraphs[0]
    p_bt2.alignment = PP_ALIGN.CENTER
    p_bt2.text = "Hỗ trợ theo dõi sức khỏe xuyên suốt"
    p_bt2.font.name = FONT_FAMILY
    p_bt2.font.size = Pt(11)
    p_bt2.font.bold = True
    p_bt2.font.color.rgb = C_PRIMARY_DARK

    p_bd2 = tf_b2.add_paragraph()
    p_bd2.alignment = PP_ALIGN.CENTER
    p_bd2.text = "Gắn cờ chỉ số Bình Thường / CAO / THẤP lâm sàng chuẩn xác và theo dõi xu hướng đa kỳ."
    p_bd2.font.name = FONT_FAMILY
    p_bd2.font.size = Pt(9.5)
    p_bd2.font.color.rgb = C_TEXT_MUTED


# =========================================================================
# SLIDE 5: TRỰC QUAN HÓA KIẾN THỨC (Exact Matching to Template Image 4)
# =========================================================================
def build_slide_5(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)
    add_header(slide, "TRỰC QUAN HÓA QUY TRÌNH SỐ HÓA")

    steps = [
        ("1", "Theo dõi từng bước OCR", "Quan sát tiến trình bóc tách tài liệu y khoa qua từng bước khử bóng và nhận diện ký tự.", [
            ("• Chụp ảnh phiếu khám hoặc đơn thuốc bác sĩ kê."),
            ("• OpenCV tiền xử lý: Khử bóng, nắn góc nghiêng, tăng tương phản."),
            ("• PaddleOCR v3 nhận diện bảng chỉ số & chữ in/viết tay.")
        ]),
        ("2", "Quan sát đối chiếu chuẩn", "Trực quan hóa sự so sánh dữ liệu với khoảng tham chiếu và che thông tin định danh.", [
            ("• Che PII 100%: Ẩn danh CCCD, BHYT, địa chỉ cá nhân."),
            ("• Đối chiếu ngưỡng y khoa chuẩn theo tuổi và giới tính."),
            ("• Màn hình đối chiếu an toàn giúp xác nhận số liệu.")
        ]),
        ("3", "Đối chiếu với nguồn Y khoa", "Liên kết từng chỉ số với Dược thư Quốc gia và phác đồ Bộ Y tế tương ứng.", [
            ("• Medical RAG trích dẫn nguồn sách Dược thư chính thống."),
            ("• Tự động tạo lịch uống thuốc 4 cữ trong ngày 1-chạm."),
            ("• Tích hợp giọng nói TTS tiếng Việt đọc to toàn bộ nội dung.")
        ])
    ]

    card_w = Inches(3.7)
    for idx, (num, title, sub, bullets) in enumerate(steps):
        card_x = Inches(0.8) + idx * (card_w + Inches(0.31))

        # Main Step Container
        add_card(slide, card_x, Inches(1.35), card_w, Inches(5.65), bg_color=C_CARD, border_color=C_BORDER_DARK, border_width=1.5)

        # Number circle badge (Identical to template blue circle 1, 2, 3)
        num_circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, card_x + Inches(0.2), Inches(1.55), Inches(0.52), Inches(0.52))
        num_circle.fill.solid()
        num_circle.fill.fore_color.rgb = C_PRIMARY
        num_circle.line.fill.background()
        tf_nc = num_circle.text_frame
        p_nc = tf_nc.paragraphs[0]
        p_nc.alignment = PP_ALIGN.CENTER
        p_nc.text = num
        p_nc.font.name = FONT_FAMILY
        p_nc.font.size = Pt(14)
        p_nc.font.bold = True
        p_nc.font.color.rgb = C_WHITE

        # Step Title & Subtitle
        tb_h = slide.shapes.add_textbox(card_x + Inches(0.82), Inches(1.5), card_w - Inches(0.95), Inches(0.75))
        tf_h = tb_h.text_frame
        p_h = tf_h.paragraphs[0]
        p_h.text = title
        p_h.font.name = FONT_FAMILY
        p_h.font.size = Pt(12)
        p_h.font.bold = True
        p_h.font.color.rgb = C_PRIMARY_DARK

        p_s = tf_h.add_paragraph()
        p_s.text = sub
        p_s.font.name = FONT_FAMILY
        p_s.font.size = Pt(9)
        p_s.font.color.rgb = C_TEXT_MUTED

        # Inner Card Showcase
        inner = add_card(slide, card_x + Inches(0.2), Inches(2.45), card_w - Inches(0.4), Inches(4.35), bg_color=C_PRIMARY_PALE, border_color=C_BORDER, border_width=1)
        tf_in = inner.text_frame
        tf_in.word_wrap = True
        tf_in.margin_left = tf_in.margin_right = Inches(0.18)
        tf_in.margin_top = Inches(0.2)

        for b in bullets:
            p_b = tf_in.add_paragraph()
            p_b.space_before = Pt(10)
            p_b.space_after = Pt(4)
            r_b = p_b.add_run()
            r_b.text = b
            r_b.font.name = FONT_FAMILY
            r_b.font.size = Pt(10)
            r_b.font.color.rgb = C_TEXT_MAIN

        # Arrow pointing to next step (for steps 1 & 2)
        if idx < 2:
            arr_x = card_x + card_w + Inches(0.04)
            arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, arr_x, Inches(3.9), Inches(0.23), Inches(0.35))
            arr.fill.solid()
            arr.fill.fore_color.rgb = C_PRIMARY
            arr.line.fill.background()


# =========================================================================
# SLIDE 6: KHÔNG GIAN CHĂM SÓC GIA ĐÌNH (Exact Matching to Template Image 5)
# =========================================================================
def build_slide_6(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)
    add_header(slide, "KHÔNG GIAN CHĂM SÓC GIA ĐÌNH 2 CHIỀU")

    # Central Application Container (Mockup like template)
    center_box = add_card(slide, Inches(3.8), Inches(1.35), Inches(5.733), Inches(4.3), bg_color=C_CARD, border_color=C_PRIMARY, border_width=2)
    tf_cb = center_box.text_frame
    tf_cb.word_wrap = True
    tf_cb.margin_left = tf_cb.margin_right = Inches(0.25)
    tf_cb.margin_top = Inches(0.2)

    pc1 = tf_cb.paragraphs[0]
    pc1.alignment = PP_ALIGN.CENTER
    pc1.text = "MÃ QR HỒ SƠ SỨC KHỎE ĐỊNH DANH"
    pc1.font.name = FONT_FAMILY
    pc1.font.size = Pt(13)
    pc1.font.bold = True
    pc1.font.color.rgb = C_PRIMARY_DARK

    pc2 = tf_cb.add_paragraph()
    pc2.alignment = PP_ALIGN.CENTER
    pc2.text = "Mã kết nối của bác: MR-B683AB • Quét mã để cùng theo dõi"
    pc2.font.name = FONT_FAMILY
    pc2.font.size = Pt(10)
    pc2.font.color.rgb = C_TEXT_MUTED
    pc2.space_before = Pt(4)

    # Mini UI Table in Center Card
    mini_card = add_card(slide, Inches(4.1), Inches(2.3), Inches(5.133), Inches(3.1), bg_color=C_PRIMARY_PALE, border_color=C_BORDER, border_width=1)
    tf_mc = mini_card.text_frame
    tf_mc.margin_left = Inches(0.2)
    tf_mc.margin_top = Inches(0.15)
    pm1 = tf_mc.paragraphs[0]
    pm1.text = "👥 Danh sách con cháu đang theo dõi:"
    pm1.font.name = FONT_FAMILY
    pm1.font.size = Pt(11)
    pm1.font.bold = True
    pm1.font.color.rgb = C_PRIMARY_DARK

    pm2 = tf_mc.add_paragraph()
    pm2.text = "• Nguyễn Thu Hà (Con gái) — 📞 0988 123 456\n   Trạng thái: ✓ Đang kết nối • Quyền xem: Phiếu khám & Lịch thuốc"
    pm2.font.name = FONT_FAMILY
    pm2.font.size = Pt(9.5)
    pm2.font.color.rgb = C_TEXT_MAIN
    pm2.space_before = Pt(6)

    pm3 = tf_mc.add_paragraph()
    pm3.text = "• Bùi Quang Khải (Con trai) — 📞 0913 425 689\n   Trạng thái: ✓ Đang kết nối • Quyền xem: Lịch nhắc thuốc"
    pm3.font.name = FONT_FAMILY
    pm3.font.size = Pt(9.5)
    pm3.font.color.rgb = C_TEXT_MAIN
    pm3.space_before = Pt(6)

    # Callout 1 (Left): Pill 1 + Box
    c1 = add_card(slide, Inches(0.8), Inches(1.6), Inches(2.7), Inches(3.8), bg_color=C_CARD, border_color=C_PRIMARY, border_width=1.5)
    add_pill(slide, Inches(0.95), Inches(1.8), Inches(2.4), Inches(0.45), "1  Liên kết mã QR 2 chiều", C_PRIMARY_LIGHT, C_PRIMARY_DARK, font_size=10.5, bold=True)
    tf_c1 = c1.text_frame
    tf_c1.word_wrap = True
    tf_c1.margin_left = tf_c1.margin_right = Inches(0.18)
    tf_c1.margin_top = Inches(0.8)
    p_c1 = tf_c1.paragraphs[0]
    p_c1.text = "Mỗi cụ có mã QR riêng và mã kết nối ngắn (MR-XXXXXX). Con cái chỉ cần mở app quét camera là liên kết thành công trong 3 giây. Người già cũng xem được danh sách con cháu đang chăm sóc mình."
    p_c1.font.name = FONT_FAMILY
    p_c1.font.size = Pt(10)
    p_c1.font.color.rgb = C_TEXT_MUTED

    # Callout 2 (Right): Pill 2 + Box
    c2 = add_card(slide, Inches(9.833), Inches(1.6), Inches(2.7), Inches(3.8), bg_color=C_CARD, border_color=C_PRIMARY, border_width=1.5)
    add_pill(slide, Inches(9.983), Inches(1.8), Inches(2.4), Inches(0.45), "2  Công cụ AI hỗ trợ", C_PRIMARY_LIGHT, C_PRIMARY_DARK, font_size=10.5, bold=True)
    tf_c2 = c2.text_frame
    tf_c2.word_wrap = True
    tf_c2.margin_left = tf_c2.margin_right = Inches(0.18)
    tf_c2.margin_top = Inches(0.8)
    p_c2 = tf_c2.paragraphs[0]
    p_c2.text = "Bệnh nhân và người thân có thể bấm 'Hỏi Bác sĩ AI' 24/7 để được giải đáp thắc mắc về liều dùng, tác dụng phụ và cách xử trí an toàn trực tiếp trên ngữ cảnh toa thuốc."
    p_c2.font.name = FONT_FAMILY
    p_c2.font.size = Pt(10)
    p_c2.font.color.rgb = C_TEXT_MUTED

    # Callout 3 (Bottom): Pill 3 + Box
    c3 = add_card(slide, Inches(3.8), Inches(5.8), Inches(5.733), Inches(1.2), bg_color=C_CARD, border_color=C_PRIMARY, border_width=1.5)
    add_pill(slide, Inches(4.0), Inches(5.95), Inches(2.4), Inches(0.42), "3  Giám sát thời gian thực", C_PRIMARY_LIGHT, C_PRIMARY_DARK, font_size=10.5, bold=True)
    tb_c3 = slide.shapes.add_textbox(Inches(6.5), Inches(5.85), Inches(2.9), Inches(1.0))
    tf_c3 = tb_c3.text_frame
    tf_c3.word_wrap = True
    p_c3 = tf_c3.paragraphs[0]
    p_c3.text = "Cập nhật tiến độ uống thuốc thời gian thực; tự động gửi thông báo đến máy con cái nếu phát hiện cữ thuốc bị bỏ lỡ."
    p_c3.font.name = FONT_FAMILY
    p_c3.font.size = Pt(9.5)
    p_c3.font.color.rgb = C_TEXT_MUTED


# =========================================================================
# SLIDE 7: TRỢ LÝ AI ĐỒNG HÀNH (Exact Matching to Template Image 6)
# =========================================================================
def build_slide_7(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)
    add_header(slide, "TRỢ LÝ AI ĐỒNG HÀNH")

    # Left Screen Mockup (matches Template Image 6 screen)
    screen_card = add_card(slide, Inches(0.8), Inches(1.25), Inches(6.8), Inches(5.8), bg_color=C_CARD, border_color=C_BORDER_DARK, border_width=1.5)

    if os.path.exists(IMG_EXPLANATION):
        try:
            slide.shapes.add_picture(IMG_EXPLANATION, Inches(1.8), Inches(1.4), width=Inches(4.8), height=Inches(5.4))
        except Exception:
            pass

    # Right Callouts (matches Template Image 6 callouts)
    # Callout 1 (Top right)
    add_card(slide, Inches(8.0), Inches(1.5), Inches(4.533), Inches(2.4), bg_color=C_CARD, border_color=C_PRIMARY, border_width=1.5)
    add_pill(slide, Inches(8.2), Inches(1.7), Inches(4.133), Inches(0.45), "🩺 AI Phân Tích & Giải Thích Từng Chỉ Số", C_PRIMARY_LIGHT, C_PRIMARY_DARK, font_size=11, bold=True)
    tb_co1 = slide.shapes.add_textbox(Inches(8.2), Inches(2.25), Inches(4.133), Inches(1.5))
    tf_co1 = tb_co1.text_frame
    tf_co1.word_wrap = True
    p_co1 = tf_co1.paragraphs[0]
    p_co1.text = "AI phân tích kết quả xét nghiệm hiện tại và giải thích từng bước bằng ngôn ngữ đời thường, giúp người bệnh cao tuổi hiểu rõ ý nghĩa chỉ số, nguyên nhân và mức độ an toàn."
    p_co1.font.name = FONT_FAMILY
    p_co1.font.size = Pt(11)
    p_co1.font.color.rgb = C_TEXT_MAIN

    # Callout 2 (Bottom right)
    add_card(slide, Inches(8.0), Inches(4.3), Inches(4.533), Inches(2.4), bg_color=C_CARD, border_color=C_PRIMARY, border_width=1.5)
    add_pill(slide, Inches(8.2), Inches(4.5), Inches(4.133), Inches(0.45), "💡 AI Đưa Ra Lời Khuyên & Cảnh Báo", C_PRIMARY_PALE, C_PRIMARY, font_size=11, bold=True)
    tb_co2 = slide.shapes.add_textbox(Inches(8.2), Inches(5.05), Inches(4.133), Inches(1.5))
    tf_co2 = tb_co2.text_frame
    tf_co2.word_wrap = True
    p_co2 = tf_co2.paragraphs[0]
    p_co2.text = "AI tự động sinh khuyến nghị dinh dưỡng, nhắc nhở tái khám và cảnh báo an toàn kỵ thuốc dựa trên chính nội dung đơn thuốc và bệnh sử của người bệnh."
    p_co2.font.name = FONT_FAMILY
    p_co2.font.size = Pt(11)
    p_co2.font.color.rgb = C_TEXT_MAIN


# =========================================================================
# SLIDE 8: CÔNG NGHỆ LÕI (Exact Matching to Template Image 7)
# =========================================================================
def build_slide_8(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)
    add_header(slide, "CÔNG NGHỆ LÕI")

    # Left Column: DỮ LIỆU ĐẦU VÀO (Matches Template Image 7 left block)
    card_in = add_card(slide, Inches(0.8), Inches(1.25), Inches(2.55), Inches(5.8), bg_color=C_CARD, border_color=C_PRIMARY, border_width=1.5)
    add_pill(slide, Inches(0.95), Inches(1.4), Inches(2.25), Inches(0.45), "DỮ LIỆU ĐẦU VÀO\n(CÁ NHÂN HÓA)", C_PRIMARY_LIGHT, C_PRIMARY_DARK, font_size=9.5, bold=True)

    tb_in = slide.shapes.add_textbox(Inches(0.95), Inches(2.05), Inches(2.25), Inches(4.8))
    tf_in = tb_in.text_frame
    tf_in.word_wrap = True

    add_bullet_item_with_icon(slide, Inches(0.95), Inches(2.1), Inches(2.25), Inches(1.1), "💬", C_PRIMARY, C_PRIMARY_LIGHT, "Tương tác:", "Yêu cầu của người bệnh / con cái, hoạt động uống thuốc.", title_size=10, desc_size=8.5)
    add_bullet_item_with_icon(slide, Inches(0.95), Inches(3.4), Inches(2.25), Inches(1.1), "📚", C_PRIMARY, C_PRIMARY_LIGHT, "Nguồn tin cậy:", "Dược thư Quốc gia Việt Nam, Hướng dẫn điều trị Bộ Y tế.", title_size=10, desc_size=8.5)
    add_bullet_item_with_icon(slide, Inches(0.95), Inches(4.7), Inches(2.25), Inches(1.1), "🛡️", C_PRIMARY, C_PRIMARY_LIGHT, "Cơ sở tri thức:", "Truy xuất theo ngữ cảnh, Che PII 100% trước khi xử lý.", title_size=10, desc_size=8.5)

    # Arrow 1 ->
    arr1 = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(3.42), Inches(4.0), Inches(0.24), Inches(0.35))
    arr1.fill.solid()
    arr1.fill.fore_color.rgb = C_PRIMARY
    arr1.line.fill.background()

    # Center Container: BỘ XỬ LÝ TRI THỨC (Deep Navy Teal background like Template Image 7)
    proc_box = add_card(slide, Inches(3.72), Inches(1.25), Inches(5.85), Inches(5.8), bg_color=C_PRIMARY_DARK, border_color=C_PRIMARY_DARK, border_width=1.5)
    add_pill(slide, Inches(3.95), Inches(1.4), Inches(5.39), Inches(0.45), "BỘ XỬ LÝ TRI THỨC (GRAPH RAG & ĐA TÁC TỬ)", C_PRIMARY, C_WHITE, font_size=10.5, bold=True)

    # Top 4 Agent Cards
    top_agents = [
        ("Tác tử phân tích\nhồ sơ xét nghiệm", C_PRIMARY_LIGHT, C_PRIMARY_DARK),
        ("Tác tử tạo lộ trình\nuống thuốc 4 cữ", C_PRIMARY_LIGHT, C_PRIMARY_DARK),
        ("Tác tử lập kế hoạch\nnhắc nhở đúng giờ", C_PRIMARY_LIGHT, C_PRIMARY_DARK),
        ("Tác tử cảnh báo\nkỵ & trùng thuốc", C_WARNING_BG, C_WARNING_TEXT)
    ]
    ag_w = Inches(1.25)
    for i, (name, bg, col) in enumerate(top_agents):
        ax = Inches(3.92) + i * (ag_w + Inches(0.12))
        add_card(slide, ax, Inches(2.05), ag_w, Inches(1.05), bg_color=bg, border_color=C_BORDER, border_width=1)
        tb_a = slide.shapes.add_textbox(ax, Inches(2.1), ag_w, Inches(0.95))
        tf_a = tb_a.text_frame
        tf_a.word_wrap = True
        p_a = tf_a.paragraphs[0]
        p_a.alignment = PP_ALIGN.CENTER
        p_a.text = name
        p_a.font.name = FONT_FAMILY
        p_a.font.size = Pt(8)
        p_a.font.bold = True
        p_a.font.color.rgb = col

    # Central Brain / Multi-Agent Orchestrator
    brain_card = add_card(slide, Inches(4.55), Inches(3.3), Inches(4.2), Inches(1.4), bg_color=C_WHITE, border_color=C_PRIMARY, border_width=2)
    tf_br = brain_card.text_frame
    tf_br.word_wrap = True
    tf_br.margin_top = Inches(0.15)
    p_br1 = tf_br.paragraphs[0]
    p_br1.alignment = PP_ALIGN.CENTER
    p_br1.text = "🧠 ĐIỀU PHỐI ĐA TÁC TỬ"
    p_br1.font.name = FONT_FAMILY
    p_br1.font.size = Pt(12)
    p_br1.font.bold = True
    p_br1.font.color.rgb = C_PRIMARY_DARK

    p_br2 = tf_br.add_paragraph()
    p_br2.alignment = PP_ALIGN.CENTER
    p_br2.text = "Medical RAG (ChromaDB) • Local LLM Qwen 2.5 7B\nKiểm chứng chéo chống ảo giác y khoa (Double-check)"
    p_br2.font.name = FONT_FAMILY
    p_br2.font.size = Pt(8.5)
    p_br2.font.color.rgb = C_TEXT_MAIN
    p_br2.space_before = Pt(3)

    # Bottom 4 Agent Cards
    bot_agents = [
        ("Tác tử bình dân hóa\nthuật ngữ y khoa", C_PRIMARY_PALE, C_PRIMARY),
        ("Tác tử giải thích\ny khoa đời thường", C_PRIMARY_PALE, C_PRIMARY),
        ("Tác tử đánh giá\ncờ chuẩn lâm sàng", C_PRIMARY_PALE, C_PRIMARY),
        ("Tác tử kiểm chứng\nnguồn Dược thư", C_PRIMARY_LIGHT, C_PRIMARY_DARK)
    ]
    for i, (name, bg, col) in enumerate(bot_agents):
        ax = Inches(3.92) + i * (ag_w + Inches(0.12))
        add_card(slide, ax, Inches(4.9), ag_w, Inches(1.05), bg_color=bg, border_color=C_BORDER, border_width=1)
        tb_a = slide.shapes.add_textbox(ax, Inches(4.95), ag_w, Inches(0.95))
        tf_a = tb_a.text_frame
        tf_a.word_wrap = True
        p_a = tf_a.paragraphs[0]
        p_a.alignment = PP_ALIGN.CENTER
        p_a.text = name
        p_a.font.name = FONT_FAMILY
        p_a.font.size = Pt(8)
        p_a.font.bold = True
        p_a.font.color.rgb = col

    # Arrow 2 ->
    arr2 = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(9.63), Inches(4.0), Inches(0.24), Inches(0.35))
    arr2.fill.solid()
    arr2.fill.fore_color.rgb = C_PRIMARY
    arr2.line.fill.background()

    # Right Column: ĐẦU RA (ỨNG DỤNG)
    card_out = add_card(slide, Inches(9.93), Inches(1.25), Inches(2.6), Inches(5.8), bg_color=C_CARD, border_color=C_PRIMARY, border_width=1.5)
    add_pill(slide, Inches(10.08), Inches(1.4), Inches(2.3), Inches(0.45), "ĐẦU RA\n(ỨNG DỤNG)", C_PRIMARY_LIGHT, C_PRIMARY_DARK, font_size=9.5, bold=True)

    tb_out = slide.shapes.add_textbox(Inches(10.08), Inches(2.05), Inches(2.3), Inches(4.8))
    tf_out = tb_out.text_frame
    tf_out.word_wrap = True

    add_bullet_item_with_icon(slide, Inches(10.08), Inches(2.1), Inches(2.3), Inches(1.1), "✓", C_NORMAL_TEXT, C_NORMAL_BG, "Đáp ứng chuẩn y tế:", "Bảng chỉ số gắn cờ Bình Thường / CAO / THẤP chuẩn xác.", title_size=10, desc_size=8.5)
    add_bullet_item_with_icon(slide, Inches(10.08), Inches(3.4), Inches(2.3), Inches(1.1), "✓", C_NORMAL_TEXT, C_NORMAL_BG, "Trải nghiệm cá nhân:", "Lịch 4 cữ thông minh, đếm ngược và thông báo thời gian thực.", title_size=10, desc_size=8.5)
    add_bullet_item_with_icon(slide, Inches(10.08), Inches(4.7), Inches(2.3), Inches(1.1), "✓", C_NORMAL_TEXT, C_NORMAL_BG, "Báo cáo hữu ích:", "Biểu đồ xu hướng đa kỳ và mã QR kết nối gia đình 2 chiều.", title_size=10, desc_size=8.5)


# =========================================================================
# SLIDE 9: KIẾN TRÚC KỸ THUẬT & MÔ HÌNH DỮ LIỆU (Exact Matching to Template Image 8)
# =========================================================================
def build_slide_9(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)
    add_header(slide, "KIẾN TRÚC KỸ THUẬT & MÔ HÌNH DỮ LIỆU")

    # 4 Flow Steps matching detailed pipeline layout of Image 8
    steps_data = [
        ("TẦNG 1: THU NHẬN & TIỀN XỬ LÝ (INPUT & VISION)", [
            "• Nhận diện đa định dạng: Ảnh chụp điện thoại (JPG, PNG), tài liệu số hóa (PDF).",
            "• OpenCV tiền xử lý: Khử bóng lóa, xoay nắn góc nghiêng, tăng cường độ nét chữ.",
            "• PaddleOCR v3: Bóc tách cấu trúc bảng chỉ số xét nghiệm và đơn thuốc viết tay.",
            "• Bộ lọc che PII 100%: Tự động phát hiện và xóa thông tin CCCD, BHYT cục bộ."
        ], C_PRIMARY_LIGHT, C_PRIMARY_DARK),

        ("TẦNG 2: TRI THỨC Y KHOA & MEDICAL RAG (KNOWLEDGE LAYER)", [
            "• Vector Store ChromaDB: Lưu trữ embeddings chuẩn hóa từ Dược thư Quốc gia Việt Nam.",
            "• Cơ chế trích xuất theo ngữ cảnh (Contextual Retrieval) đối chiếu khoảng chuẩn theo tuổi.",
            "• Local LLM Qwen 2.5 7B: Xử lý cục bộ on-premise, bảo mật tuyệt đối dữ liệu y tế.",
            "• Kiểm chứng chéo (Double-check): Chống ảo giác y khoa, từ chối suy diễn vô căn cứ."
        ], C_PRIMARY_PALE, C_PRIMARY),

        ("TẦNG 3: CƠ SỞ DỮ LIỆU CHUẨN HÓA 10 BẢNG & RLS", [
            "• Supabase PostgreSQL thiết kế 10 bảng chuẩn hóa:",
            "  - Định danh & Liên kết: profiles, user_credentials, care_links",
            "  - Số hóa hồ sơ: documents, extractions (raw_json & confirmed_json)",
            "  - Dữ liệu lâm sàng: lab_results, medications, schedules, dose_logs",
            "  - Tri thức y khoa: kb_chunks (vectors), medical_explanations (citations)",
            "• Row-Level Security (RLS): Phân quyền nghiêm ngặt chỉ bệnh nhân và người thân được xem."
        ], C_PRIMARY_LIGHT, C_PRIMARY_DARK),

        ("TẦNG 4: ỨNG DỤNG ĐA NỀN TẢNG (CLIENT APPLICATION)", [
            "• Mobile Client: React Native, Expo SDK 58, TypeScript, Audio TTS Engine, WCAG AAA.",
            "• Web Portal: Next.js 14 App Router, Tailwind CSS, Lucide Icons, tra cứu hồ sơ tập trung.",
            "• API Server: FastAPI (Python 3.10+ ASGI), Pydantic v2, JWT Security, tốc độ < 1.2s."
        ], C_PRIMARY_PALE, C_PRIMARY)
    ]

    card_y = Inches(1.25)
    for title, points, bg_col, text_col in steps_data:
        box = add_card(slide, Inches(0.8), card_y, Inches(11.733), Inches(1.3), bg_color=C_CARD, border_color=C_PRIMARY, border_width=1.2)
        add_pill(slide, Inches(1.0), card_y + Inches(0.12), Inches(4.5), Inches(0.32), title, bg_col, text_col, font_size=9.5, bold=True)

        tb = slide.shapes.add_textbox(Inches(5.7), card_y + Inches(0.08), Inches(6.6), Inches(1.15))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_top = tf.margin_bottom = tf.margin_left = tf.margin_right = 0

        for idx, pt in enumerate(points):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.text = pt
            p.font.name = FONT_FAMILY
            p.font.size = Pt(8.5)
            p.font.color.rgb = C_TEXT_MAIN
            if idx > 0:
                p.space_before = Pt(1.5)

        card_y += Inches(1.42)


# =========================================================================
# SLIDE 10: ĐIỂM KHÁC BIỆT CỦA MEDIREAD AI (Exact Matching to Template Image 9)
# =========================================================================
def build_slide_10(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)
    add_header(slide, "ĐIỂM KHÁC BIỆT CỦA MEDIREAD AI")

    # Table matching Image 9 form
    rows = 6
    cols = 5
    table_shape = slide.shapes.add_table(rows, cols, Inches(0.8), Inches(1.3), Inches(11.733), Inches(4.85))
    table = table_shape.table

    table.columns[0].width = Inches(2.533) # Tiêu chí
    table.columns[1].width = Inches(2.2)   # Sổ tay giấy
    table.columns[2].width = Inches(2.2)   # Chatbot AI
    table.columns[3].width = Inches(2.2)   # App Bệnh viện
    table.columns[4].width = Inches(2.6)   # MediRead AI (Highlighted)

    headers = [
        "TÍNH NĂNG CHÍNH",
        "LƯU TRỮ GIẤY\n/ SỔ TAY",
        "CHATBOT AI\n(ChatGPT / Gemini)",
        "APP BỆNH VIỆN\nTRUYỀN THỐNG",
        "mediread AI\n(GIẢI PHÁP CỦA CHÚNG TÔI)"
    ]

    for c_idx, h_text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_PRIMARY_DARK if c_idx == 4 else RGBColor(241, 245, 249)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        p.text = h_text
        p.font.name = FONT_FAMILY
        p.font.size = Pt(10)
        p.font.bold = True
        p.font.color.rgb = C_WHITE if c_idx == 4 else C_PRIMARY_DARK

    matrix_data = [
        ("Học tập / Đọc hiểu cá nhân hóa", "⚠️ Tự đọc thủ công", "⚠️ Dễ nhầm cột, đơn vị", "⚠️ Chỉ xem PDF scan", "✓ PaddleOCR v3 + Code tính cờ"),
        ("Phân tích lỗ hổng / Bất thường", "✕ Không có phân tích", "✕ Nguy cơ ảo giác y tế", "✕ Chỉ hiện số liệu thô", "✓ RAG Dược thư QG có nguồn"),
        ("Bảo mật dữ liệu nhạy cảm (PII)", "✕ Dễ thất lạc giấy tờ", "✕ Gửi ảnh ra cloud ngoài", "⚠️ Phụ thuộc 1 viện", "✓ Che PII 100% + Local AI"),
        ("Giao diện trợ năng người già", "✕ Chữ in nhỏ khó đọc", "✕ Phải gõ chữ phức tạp", "✕ Giao diện nhiều bước", "✓ WCAG AAA, Nút to, TTS"),
        ("Lịch nhắc 4 cữ & Nối người thân", "✕ Phải tự nhớ liều", "✕ Không có nhắc giờ", "⚠️ Chỉ báo giờ đơn lẻ", "✓ Lịch 4 cữ + QR Care Link")
    ]

    for r_idx, row in enumerate(matrix_data):
        for c_idx, val in enumerate(row):
            cell = table.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            if c_idx == 4:
                cell.fill.fore_color.rgb = C_PRIMARY_LIGHT
            else:
                cell.fill.fore_color.rgb = C_CARD if r_idx % 2 == 0 else RGBColor(248, 250, 252)

            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER
            p.text = val
            p.font.name = FONT_FAMILY
            p.font.size = Pt(10)
            p.font.bold = True if (c_idx == 0 or c_idx == 4) else False

            if c_idx == 4:
                p.font.color.rgb = C_PRIMARY_DARK
            elif "✓" in val:
                p.font.color.rgb = C_NORMAL_TEXT
            elif "✕" in val:
                p.font.color.rgb = C_HIGH_TEXT
            elif "⚠️" in val:
                p.font.color.rgb = C_WARNING_TEXT
            else:
                p.font.color.rgb = C_TEXT_MAIN

    # Bottom Highlight Pill on MediRead column (matches template 'GIẢI PHÁP CỦA CHÚNG TÔI')
    add_pill(slide, Inches(10.0), Inches(6.28), Inches(2.4), Inches(0.4), "GIẢI PHÁP CỦA CHÚNG TÔI", C_PRIMARY, C_WHITE, font_size=10, bold=True)

    # Bottom Banner Takeaway (matches template bottom quote)
    tb_bot = slide.shapes.add_textbox(Inches(0.8), Inches(6.8), Inches(11.733), Inches(0.4))
    tf_b = tb_bot.text_frame
    p_b = tf_b.paragraphs[0]
    p_b.alignment = PP_ALIGN.CENTER
    p_b.text = "Thiếu một nền tảng y tế hỗ trợ bởi AI giúp đọc hiểu thông minh hơn và an toàn hóa việc dùng thuốc tại Việt Nam"
    p_b.font.name = FONT_FAMILY
    p_b.font.size = Pt(11)
    p_b.font.bold = True
    p_b.font.color.rgb = C_PRIMARY_DARK


# =========================================================================
# SLIDE 11: KẾT QUẢ THỰC NGHIỆM & KẾ HOẠCH PHÁT TRIỂN
# =========================================================================
def build_slide_11(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)
    add_header(slide, "KẾT QUẢ THỰC NGHIỆM & LỘ TRÌNH PHÁT TRIỂN")

    # Left Card: Empirical Results
    card_l = add_card(slide, Inches(0.8), Inches(1.25), Inches(5.7), Inches(5.8), bg_color=C_CARD, border_color=C_PRIMARY, border_width=1.5)
    add_pill(slide, Inches(1.0), Inches(1.45), Inches(5.3), Inches(0.45), "📊 Kết Quả Kiểm Thử Thực Tế (Empirical Results)", C_PRIMARY_LIGHT, C_PRIMARY_DARK, font_size=11, bold=True)

    stats = [
        ("78 / 78", "Ảnh mẫu xét nghiệm & toa thuốc thực tế kiểm thử hoàn tất", C_PRIMARY, C_PRIMARY_LIGHT),
        ("95.2%", "Độ chính xác bóc tách bảng chỉ số và liều dùng thuốc", C_NORMAL_TEXT, C_NORMAL_BG),
        ("100%", "Dữ liệu định danh cá nhân (PII) được phát hiện & che an toàn", C_PRIMARY_DARK, C_PRIMARY_PALE),
        ("4.8 / 5.0 ★", "Điểm số hài lòng từ khảo sát người cao tuổi và con cái thử nghiệm", C_WARNING_TEXT, C_WARNING_BG)
    ]

    for idx, (num, label, col, bg) in enumerate(stats):
        box_y = Inches(2.1) + idx * Inches(1.15)
        add_card(slide, Inches(1.0), box_y, Inches(5.3), Inches(1.0), bg_color=bg, border_color=C_BORDER, border_width=1)

        tb = slide.shapes.add_textbox(Inches(1.2), box_y + Inches(0.08), Inches(4.9), Inches(0.85))
        tf = tb.text_frame
        tf.word_wrap = True

        p1 = tf.paragraphs[0]
        p1.text = num
        p1.font.name = FONT_FAMILY
        p1.font.size = Pt(19)
        p1.font.bold = True
        p1.font.color.rgb = col

        p2 = tf.add_paragraph()
        p2.text = label
        p2.font.name = FONT_FAMILY
        p2.font.size = Pt(9.5)
        p2.font.color.rgb = C_TEXT_MAIN
        p2.space_before = Pt(2)

    # Right Card: Product Roadmap
    card_r = add_card(slide, Inches(6.833), Inches(1.25), Inches(5.7), Inches(5.8), bg_color=C_CARD, border_color=C_PRIMARY, border_width=1.5)
    add_pill(slide, Inches(7.033), Inches(1.45), Inches(5.3), Inches(0.45), "🚀 Lộ Trình Phát Triển (Product Roadmap)", C_PRIMARY_PALE, C_PRIMARY, font_size=11, bold=True)

    roadmap_steps = [
        ("GIAI ĐOẠN 1: HOÀN THIỆN NỀN TẢNG (HIỆN TẠI)", C_PRIMARY, [
            "• Hoàn thiện ứng dụng Mobile React Native (Android/iOS) và Web Portal.",
            "• Tối ưu mô hình PaddleOCR v3 bóc tách chính xác 17+ chỉ số máu & nước tiểu.",
            "• Triển khai Medical RAG trích dẫn Dược thư Quốc gia và bảo vệ che PII 100%."
        ]),
        ("GIAI ĐOẠN 2: KẾT NỐI IOT & ĐA BỆNH VIỆN (Q3 - Q4/2026)", C_PRIMARY_DARK, [
            "• Tích hợp đồng bộ thiết bị đo huyết áp, đường huyết cá nhân qua Bluetooth IoT.",
            "• Nâng cấp hệ thống cảnh báo tương tác thuốc liên viện theo chuẩn HL7/FHIR.",
            "• Mở rộng giọng đọc vùng miền (Bắc - Trung - Nam) tăng tính gần gũi cho các cụ."
        ]),
        ("GIAI ĐOẠN 3: TRIỂN KHAI THỰC TẾ & CỘNG ĐỒNG (2027)", C_HIGH_TEXT, [
            "• Phối hợp thử nghiệm tại các Trung tâm Y tế phường/xã và Viện dưỡng lão tại Đà Nẵng.",
            "• Phát triển trợ lý AI đồng hành chăm sóc sức khỏe toàn diện cho hàng triệu gia đình Việt."
        ])
    ]

    box_y = Inches(2.1)
    for title, col, points in roadmap_steps:
        box = add_card(slide, Inches(7.033), box_y, Inches(5.3), Inches(1.4), bg_color=C_CARD, border_color=col, border_width=1.2)
        tf_b = box.text_frame
        tf_b.word_wrap = True
        tf_b.margin_left = tf_b.margin_right = Inches(0.18)
        tf_b.margin_top = Inches(0.1)

        p = tf_b.paragraphs[0]
        p.text = title
        p.font.name = FONT_FAMILY
        p.font.size = Pt(10.5)
        p.font.bold = True
        p.font.color.rgb = col

        for pt in points:
            p_pt = tf_b.add_paragraph()
            p_pt.text = pt
            p_pt.font.name = FONT_FAMILY
            p_pt.font.size = Pt(9)
            p_pt.font.color.rgb = C_TEXT_MUTED
            p_pt.space_before = Pt(2)

        box_y += Inches(1.52)


# =========================================================================
# SLIDE 12: SLIDE CẢM ƠN (Thank You Slide)
# =========================================================================
def build_slide_12(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, C_BG)

    # Main Center Card
    center_card = add_card(slide, Inches(1.5), Inches(0.9), Inches(10.333), Inches(5.7), bg_color=C_CARD, border_color=C_PRIMARY, border_width=2)

    # Icon
    if os.path.exists(APP_ICON):
        try:
            slide.shapes.add_picture(APP_ICON, Inches(5.8), Inches(1.3), width=Inches(1.75), height=Inches(1.75))
        except Exception:
            pass

    tb = slide.shapes.add_textbox(Inches(2.0), Inches(3.2), Inches(9.333), Inches(3.2))
    tf = tb.text_frame
    tf.word_wrap = True

    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    p1.text = "CẢM ƠN THẦY CÔ VÀ CÁC BẠN ĐÃ LẮNG NGHE!"
    p1.font.name = FONT_FAMILY
    p1.font.size = Pt(25)
    p1.font.bold = True
    p1.font.color.rgb = C_PRIMARY_DARK

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.text = "MediRead AI — Thấu hiểu chỉ số, An tâm điều trị cho mọi gia đình Việt"
    p2.font.name = FONT_FAMILY
    p2.font.size = Pt(15)
    p2.font.bold = True
    p2.font.color.rgb = C_PRIMARY
    p2.space_before = Pt(6)

    p3 = tf.add_paragraph()
    p3.alignment = PP_ALIGN.CENTER
    p3.text = "ĐỘI THI: VẠN SỰ NHƯ Ý • KHOA KHOA HỌC MÁY TÍNH\nTRƯỜNG ĐẠI HỌC CÔNG NGHỆ THÔNG TIN VÀ TRUYỀN THÔNG VIỆT - HÀN (VKU)"
    p3.font.name = FONT_FAMILY
    p3.font.size = Pt(12)
    p3.font.bold = True
    p3.font.color.rgb = C_TEXT_MAIN
    p3.space_before = Pt(14)

    p4 = tf.add_paragraph()
    p4.alignment = PP_ALIGN.CENTER
    p4.text = "Đội trưởng: Huỳnh Lưu Ly    •    Nguyễn Thị Thanh Thảo    •    Võ Thị Thu\nDANANG AI4LIFE 2026 — AI FOR LIFE"
    p4.font.name = FONT_FAMILY
    p4.font.size = Pt(11)
    p4.font.color.rgb = C_TEXT_MUTED
    p4.space_before = Pt(6)


# =========================================================================
# MAIN EXECUTION
# =========================================================================
def main():
    print("Building MediRead AI Presentation (V2 - Exact Template Matching)...")
    prs = create_deck()

    build_slide_1(prs)   # Cover
    build_slide_2(prs)   # Problem (Image 1 form)
    build_slide_3(prs)   # Solution (Image 2 form)
    build_slide_4(prs)   # Patient Features (Image 3 form)
    build_slide_5(prs)   # 3-Step Process (Image 4 form)
    build_slide_6(prs)   # Caregiver Features (Image 5 form)
    build_slide_7(prs)   # Accessibility & AI Assistant (Image 6 form)
    build_slide_8(prs)   # Core Tech: Multi-Agent Architecture (Image 7 form)
    build_slide_9(prs)   # Tech Stack & 10 Tables Schema (Image 8 form)
    build_slide_10(prs)  # Competitive Advantage Matrix (Image 9 form)
    build_slide_11(prs)  # Results & Roadmap
    build_slide_12(prs)  # Thank you

    output_dir = r"D:\Do An Cuoi Ki\mediread"
    output_path = os.path.join(output_dir, "MediRead_AI_Slide_Bao_Cao.pptx")
    prs.save(output_path)
    print(f"Successfully generated PowerPoint presentation at: {output_path}")

    # Also save to conversation artifacts directory
    artifact_path = r"C:\Users\Lưu Ly\.gemini\antigravity\brain\9c91d96a-da48-4df4-838c-1f9a5b286307\MediRead_AI_Slide_Bao_Cao.pptx"
    try:
        prs.save(artifact_path)
        print(f"Also saved to artifact path: {artifact_path}")
    except Exception as e:
        print(f"Artifact save warning: {e}")

if __name__ == "__main__":
    main()
