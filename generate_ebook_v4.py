#!/usr/bin/env python3
"""Lộc Đặng Ebook v4 — Mini Tool Banner Generator — DOCX Generator"""

import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

# ── Brand Colors ──
RED    = RGBColor(0xC2, 0x26, 0x20)
GOLD   = RGBColor(0xD4, 0xAF, 0x37)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
BLACK  = RGBColor(0x1A, 0x1A, 0x1A)
NAVY   = RGBColor(0x1B, 0x2A, 0x4A)
GRAY   = RGBColor(0x4A, 0x4A, 0x4A)
GREEN  = RGBColor(0x2E, 0x7D, 0x32)
AMBER  = RGBColor(0xB8, 0x6E, 0x00)

CALLOUT = {
    'tip':     {'hex': '2E7D32', 'bg': 'F1F8E9', 'label': 'MẸO'},
    'warning': {'hex': 'B86E00', 'bg': 'FFF8E1', 'label': 'LƯU Ý'},
    'key':     {'hex': 'C22620', 'bg': 'FFF0F0', 'label': 'ĐIỂM CHÍNH'},
    'exercise':{'hex': '1B2A4A', 'bg': 'E8EAF6', 'label': 'BÀI TẬP'},
    'data':    {'hex': 'D4AF37', 'bg': 'FFFDE7', 'label': 'DỮ LIỆU'},
}


def _font(run, name='Arial', size=12, color=None, bold=False, italic=False):
    run.font.name = name
    run.font.size = Pt(size)
    if color: run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:ascii'), name)
    rFonts.set(qn('w:hAnsi'), name)
    rFonts.set(qn('w:cs'), name)
    rFonts.set(qn('w:eastAsia'), 'Arial')


def _spacing(p, line=1.5, before=0, after=6):
    pPr = p._element.get_or_add_pPr()
    sp = pPr.find(qn('w:spacing'))
    if sp is None:
        sp = parse_xml(f'<w:spacing {nsdecls("w")}/>')
        pPr.append(sp)
    sp.set(qn('w:line'), str(int(240 * line)))
    sp.set(qn('w:lineRule'), 'auto')
    sp.set(qn('w:before'), str(int(before * 20)))
    sp.set(qn('w:after'), str(int(after * 20)))


def _add_callout(doc, ctype, text):
    cfg = CALLOUT.get(ctype, CALLOUT['tip'])
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.right_indent = Cm(1.0)
    _spacing(p, line=1.4, before=10, after=10)
    pPr = p._element.get_or_add_pPr()
    pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{cfg["bg"]}" w:val="clear"/>'))
    pPr.append(parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="36" w:space="10" w:color="{cfg["hex"]}"/>'
        f'<w:top w:val="single" w:sz="4" w:space="4" w:color="{cfg["hex"]}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="4" w:color="{cfg["hex"]}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="4" w:color="{cfg["hex"]}"/>'
        f'</w:pBdr>'))
    run_label = p.add_run(f'{cfg["label"]}: ')
    _font(run_label, size=11, color=RGBColor(int(cfg['hex'][:2],16), int(cfg['hex'][2:4],16), int(cfg['hex'][4:],16)), bold=True)
    run_text = p.add_run(text)
    _font(run_text, size=11, color=BLACK)


def _add_screenshot(doc, filename, caption, screenshots_dir='screenshots'):
    """Insert real screenshot image with caption, or placeholder if file missing."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(p, before=12, after=4)

    img_path = os.path.join(screenshots_dir, filename)
    if os.path.exists(img_path):
        # Insert real image — max width 14cm to fit A4 margins
        # python-docx: doc.add_picture returns InlineShape, must call on doc not run
        doc.add_picture(img_path, width=Cm(14.0))
        # Move the picture into the centered paragraph
        pic_paragraph = doc.paragraphs[-1]
        pic_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _spacing(pic_paragraph, before=12, after=4)
        # Remove the empty paragraph we created above
        p._element.getparent().remove(p._element)
    else:
        # Fallback: placeholder box
        pPr = p._element.get_or_add_pPr()
        pPr.append(parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:top w:val="single" w:sz="8" w:space="8" w:color="DDDDDD"/>'
            f'<w:left w:val="single" w:sz="8" w:space="8" w:color="DDDDDD"/>'
            f'<w:bottom w:val="single" w:sz="8" w:space="8" w:color="DDDDDD"/>'
            f'<w:right w:val="single" w:sz="8" w:space="8" w:color="DDDDDD"/>'
            f'</w:pBdr>'))
        pPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F5F5F5" w:val="clear"/>'))
        run = p.add_run(f'[CHÈN ẢNH: {filename}]')
        _font(run, size=11, color=GRAY, italic=True)

    # Caption
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _spacing(cap, before=2, after=12)
    run_cap = cap.add_run(caption)
    _font(run_cap, size=10, color=GRAY, italic=True)


def _body(doc, text):
    p = doc.add_paragraph()
    _spacing(p)
    run = p.add_run(text)
    _font(run, size=12, color=BLACK)
    return p


def _h2(doc, text):
    """Section heading — uses Heading 2 style for TOC navigation."""
    p = doc.add_heading(text, level=2)
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(8)
    for run in p.runs:
        run.font.color.rgb = NAVY
        run.font.name = 'Arial'
        run.font.size = Pt(20)
        run.font.bold = True
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:ascii'), 'Arial')
        rFonts.set(qn('w:hAnsi'), 'Arial')
        rFonts.set(qn('w:cs'), 'Arial')


def _h3(doc, text):
    """Sub-heading — uses Heading 3 style for TOC navigation."""
    p = doc.add_heading(text, level=3)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    for run in p.runs:
        run.font.color.rgb = BLACK
        run.font.name = 'Arial'
        run.font.size = Pt(16)
        run.font.bold = True
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:ascii'), 'Arial')
        rFonts.set(qn('w:hAnsi'), 'Arial')
        rFonts.set(qn('w:cs'), 'Arial')


def _bullet(doc, text):
    p = doc.add_paragraph()
    p.style = 'List Bullet'
    _spacing(p, before=2, after=4)
    run = p.add_run(text)
    _font(run, size=12, color=BLACK)


def _numbered(doc, text):
    p = doc.add_paragraph()
    p.style = 'List Number'
    _spacing(p, before=2, after=4)
    run = p.add_run(text)
    _font(run, size=12, color=BLACK)


def _bold_body(doc, bold_text, normal_text):
    p = doc.add_paragraph()
    _spacing(p)
    r1 = p.add_run(bold_text)
    _font(r1, size=12, color=BLACK, bold=True)
    r2 = p.add_run(normal_text)
    _font(r2, size=12, color=BLACK)


# ══════════════════════════════════════════════════════
#  COVER PAGE
# ══════════════════════════════════════════════════════
def add_cover(doc):
    table = doc.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = table.cell(0, 0)
    cell.width = Cm(16.0)
    tc = cell._element
    tcPr = tc.find(qn('w:tcPr'))
    if tcPr is None:
        tcPr = parse_xml(f'<w:tcPr {nsdecls("w")}/>')
        tc.insert(0, tcPr)
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="C22620" w:val="clear"/>'))
    tcPr.append(parse_xml(f'<w:vAlign {nsdecls("w")} w:val="center"/>'))
    tcPr.append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="none" w:sz="0"/><w:left w:val="none" w:sz="0"/>'
        f'<w:bottom w:val="none" w:sz="0"/><w:right w:val="none" w:sz="0"/>'
        f'</w:tcBorders>'))
    table.rows[0]._element.get_or_add_trPr().append(
        parse_xml(f'<w:trHeight {nsdecls("w")} w:val="13000" w:hRule="atLeast"/>'))

    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(60)

    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(8)
    r = p.add_run('LỘC ĐẶNG')
    _font(r, size=36, color=GOLD, bold=True)

    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(20)
    r = p.add_run('━' * 30)
    _font(r, size=14, color=GOLD)

    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(12)
    r = p.add_run('Mini Tool Banner Generator\ncho Phòng Marketing')
    _font(r, size=36, color=WHITE, bold=True)

    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(40)
    r = p.add_run('Hướng dẫn sử dụng chi tiết\nTừ thiết lập đến tạo banner chuyên nghiệp')
    _font(r, size=20, color=WHITE)

    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(8)
    r = p.add_run('Đồng hành phát triển')
    _font(r, size=18, color=GOLD, italic=True)

    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(20)
    r = p.add_run('Phiên bản 4 — 05/2026')
    _font(r, size=16, color=WHITE)

    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run('locdang.com')
    _font(r, size=13.5, color=GOLD)

    doc.add_page_break()


# ══════════════════════════════════════════════════════
#  TABLE OF CONTENTS
# ══════════════════════════════════════════════════════
def add_toc(doc):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run('MỤC LỤC')
    _font(r, size=28, color=RED, bold=True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(20)
    r = p.add_run('━' * 40)
    _font(r, size=10, color=GOLD)

    entries = [
        ('', 'Lời mở đầu'),
        ('1', 'Tổng quan về công cụ sinh banner'),
        ('2', 'Hướng dẫn sử dụng công cụ tùy chỉnh thương hiệu'),
        ('3', 'Sử dụng Banner Generator — Hướng dẫn chi tiết'),
        ('4', 'Thực hành — Tạo banner cho 5 trường hợp thực tế'),
        ('5', 'Mẫu banner — 11 mẫu cho 8 mục đích marketing'),
        ('6', 'Triển khai và chia sẻ cho đội ngũ'),
        ('7', 'Nâng cao — Tối ưu hóa và mở rộng'),
        ('', 'Phụ lục'),
    ]
    for num, title in entries:
        p = doc.add_paragraph()
        _spacing(p, before=2, after=4)
        if num:
            r = p.add_run(f'Chương {num}: ')
            _font(r, size=13, color=RED, bold=True)
        r = p.add_run(title)
        _font(r, size=13, color=BLACK, bold=True)

    doc.add_page_break()


# ══════════════════════════════════════════════════════
#  CHAPTER HELPERS
# ══════════════════════════════════════════════════════
def ch_title(doc, num, title):
    """Chapter title — uses Heading 1 style for TOC navigation. Adds page break before."""
    doc.add_page_break()

    if num:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(f'Chương {num}')
        _font(r, size=16, color=RED)

    p = doc.add_heading(title, level=1)
    p.paragraph_format.space_after = Pt(4)
    for run in p.runs:
        run.font.color.rgb = RED
        run.font.name = 'Arial'
        run.font.size = Pt(28)
        run.font.bold = True
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:ascii'), 'Arial')
        rFonts.set(qn('w:hAnsi'), 'Arial')
        rFonts.set(qn('w:cs'), 'Arial')

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(12)
    r = p.add_run('━' * 50)
    _font(r, size=8, color=GOLD)


def ch_summary(doc, points):
    _h2(doc, 'Tóm tắt chương')
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run('━' * 25)
    _font(r, size=6, color=GOLD)
    for pt in points:
        _bullet(doc, pt)


def ch_questions(doc, questions):
    _h2(doc, 'Câu hỏi ôn tập')
    for i, q in enumerate(questions, 1):
        p = doc.add_paragraph()
        _spacing(p, before=2, after=4)
        r = p.add_run(f'{i}. {q}')
        _font(r, size=12, color=BLACK)


# ══════════════════════════════════════════════════════
#  FOREWORD
# ══════════════════════════════════════════════════════
def add_foreword(doc):
    ch_title(doc, '', 'Lời mở đầu')

    _body(doc, 'Banner quảng cáo là một trong những công cụ marketing quan trọng nhất đối với mọi doanh nghiệp. Từ bài đăng mạng xã hội, ảnh bìa sự kiện, đến slide thuyết trình — banner xuất hiện ở khắp nơi, và chất lượng của banner ảnh hưởng trực tiếp đến hình ảnh thương hiệu.')

    _body(doc, 'Song không phải doanh nghiệp nào cũng có đủ ngân sách thuê thiết kế viên, hoặc thời gian chờ đợi mỗi lần cần banner mới. Đó là lý do công cụ sinh banner ra đời — giúp đội marketing tự tạo banner chuyên nghiệp, nhanh chóng, và nhất quán với thương hiệu.')

    _h3(doc, 'Đối tượng độc giả')

    _bullet(doc, 'Nhân viên marketing cần tạo banner hàng ngày nhưng không rành thiết kế')
    _bullet(doc, 'Chủ doanh nghiệp muốn tiết kiệm chi phí thuê thiết kế')
    _bullet(doc, 'Người quản lý thương hiệu cần đảm bảo tính nhất quán trên mọi ấn phẩm')
    _bullet(doc, 'Người phát triển web muốn tạo công cụ banner cho khách hàng')

    _h3(doc, 'Cách sử dụng ebook này')

    _body(doc, 'Ebook được thiết kế để đọc theo thứ tự. Mỗi chương xây dựng dựa trên kiến thức chương trước. Nếu bạn đã quen với công cụ, có thể nhảy thẳng sang Chương 4 (Thực hành) để bắt tay vào tạo banner ngay.')

    _add_callout(doc, 'tip', 'Mỗi chương kết thúc bằng phần tóm tắt và câu hỏi ôn tập. Hãy tận dụng để củng cố kiến thức trước khi chuyển sang chương tiếp theo.')

    _h3(doc, 'Tóm tắt các chương')

    _bullet(doc, 'Chương 1 — Tổng quan về công cụ sinh banner: Hiểu công cụ là gì, tại sao cần, và kiến trúc hoạt động')
    _bullet(doc, 'Chương 2 — Hướng dẫn sử dụng công cụ tùy chỉnh thương hiệu: Thiết lập logo, màu sắc, font chữ, nội dung mặc định (có hình minh họa)')
    _bullet(doc, 'Chương 3 — Sử dụng Banner Generator: Hướng dẫn chi tiết cách dùng tool banner đã tạo, từ nhập nội dung đến xuất file')
    _bullet(doc, 'Chương 4 — Thực hành tạo banner: 5 bài thực hành cụ thể cho 5 trường hợp marketing khác nhau')
    _bullet(doc, 'Chương 5 — Mẫu banner: Tổng hợp 11 mẫu banner và cách chọn mẫu phù hợp cho từng mục đích')
    _bullet(doc, 'Chương 6 — Triển khai và chia sẻ: Đưa tool lên Internet, chia sẻ cho đội ngũ, bảo trì cập nhật')
    _bullet(doc, 'Chương 7 — Nâng cao: Tạo hàng loạt, tích hợp mã QR, theo dõi hiệu quả')

    ch_summary(doc, [
        'Ebook hướng dẫn sử dụng công cụ sinh banner từ A đến Z',
        'Phù hợp cho marketing, chủ doanh nghiệp, quản lý thương hiệu',
        'Có hình minh họa và bài thực hành cụ thể',
    ])
    ch_questions(doc, [
        'Công cụ sinh banner giải quyết vấn đề gì cho doanh nghiệp?',
        'Bạn thuộc nhóm đối tượng nào trong số các độc giả được liệt kê?',
    ])
    doc.add_page_break()


# ══════════════════════════════════════════════════════
#  CHAPTER 1: TỔNG QUAN
# ══════════════════════════════════════════════════════
def add_ch1(doc):
    ch_title(doc, 1, 'Tổng quan về công cụ sinh banner')

    _h2(doc, 'Công cụ sinh banner là gì?')

    _body(doc, 'Công cụ sinh banner là một ứng dụng web chạy trên trình duyệt, cho phép bạn tạo banner quảng cáo chuyên nghiệp mà không cần phần mềm thiết kế đắt tiền. Toàn bộ công cụ nằm trong một file HTML duy nhất — không cần cài đặt, không cần server, chỉ cần mở bằng Chrome hoặc Edge.')

    _add_callout(doc, 'key', 'Công cụ sinh banner không thay thế thiết kế viên. Nó giúp đội marketing tự xử lý các banner lặp đi lặp lại (khóa học, sự kiện, vinh danh), để thiết kế viên tập trung vào các dự án sáng tạo phức tạp hơn.')

    _h2(doc, 'Tại sao cần công cụ sinh banner nội bộ?')

    _h3(doc, 'Bốn vấn đề phổ biến')

    _bold_body(doc, '1. Không nhất quán: ', 'Mỗi nhân viên tự thiết kế banner theo ý mình, dẫn đến màu sắc, font chữ, và phong cách khác nhau trên cùng một thương hiệu.')

    _bold_body(doc, '2. Chậm chạp: ', 'Mỗi banner cần chờ thiết kế viên, mất từ vài giờ đến vài ngày. Trong khi đó, bài post mạng xã hội cần đăng ngay.')

    _bold_body(doc, '3. Tốn kém: ', 'Thuê thiết kế viên ngoài hoặc agency cho mỗi banner tốn từ 200.000 đến 1.000.000 VNĐ.')

    _bold_body(doc, '4. Khó bảo trì: ', 'Khi đổi màu thương hiệu hoặc font chữ, phải cập nhật thủ công toàn bộ banner cũ.')

    _h2(doc, 'Kiến trúc tổng quan')

    _body(doc, 'Công cụ gồm hai phần chính:')

    _bold_body(doc, 'Phần 1 — Công cụ tùy chỉnh thương hiệu (brand-customizer-v3.html): ', 'Đây là "nhà máy" tạo ra banner generator riêng cho thương hiệu của bạn. Bạn nhập logo, tên thương hiệu, màu sắc, font chữ → tool xuất ra một file HTML hoàn chỉnh chứa banner generator đã được tùy chỉnh.')

    _bold_body(doc, 'Phần 2 — Banner Generator (file HTML xuất ra): ', 'Đây là công cụ mà đội marketing sẽ sử dụng hàng ngày. Có sẵn màu sắc, font chữ, logo của thương hiệu. Chỉ cần nhập nội dung → chọn mẫu → tải về.')

    _add_callout(doc, 'data', 'Theo nghiên cứu của HubSpot (2024), bài đăng có hình ảnh banner chuyên nghiệp nhận được Engagement Rate cao gấp 2.3 lần so với bài chỉ có chữ.')

    _h2(doc, 'Công nghệ sử dụng')

    _body(doc, 'Toàn bộ công cụ được xây dựng bằng HTML5, CSS3 và JavaScript thuần. Không cần framework, không cần backend, không cần database. Các thư viện ngoài được tải từ mạng (html2canvas cho xuất ảnh, JSZip cho nén file).')

    ch_summary(doc, [
        'Công cụ sinh banner là ứng dụng web chạy trên trình duyệt, không cần cài đặt',
        'Giải quyết 4 vấn đề: không nhất quán, chậm, tốn kém, khó bảo trì',
        'Kiến trúc hai phần: công cụ tùy chỉnh + banner generator',
        'Sử dụng HTML5, CSS3, JavaScript thuần',
    ])
    ch_questions(doc, [
        'Sự khác biệt giữa "công cụ tùy chỉnh thương hiệu" và "banner generator" là gì?',
        'Tại sao công cụ sinh banner không thay thế hoàn toàn thiết kế viên?',
    ])
    doc.add_page_break()


# ══════════════════════════════════════════════════════
#  CHAPTER 2: HƯỚNG DẪN SỬ DỤNG CÔNG CỤ TÙY CHỈNH
# ══════════════════════════════════════════════════════
def add_ch2(doc):
    ch_title(doc, 2, 'Hướng dẫn sử dụng công cụ tùy chỉnh thương hiệu')

    _body(doc, 'Chương này hướng dẫn chi tiết cách sử dụng công cụ tùy chỉnh thương hiệu (brand-customizer-v3.html) để tạo ra banner generator riêng cho thương hiệu của bạn. Mỗi bước đều có hình minh họa thực tế.')

    _add_screenshot(doc, '01-full-interface.png', 'Hình 2.1 — Giao diện tổng quan của công cụ tùy chỉnh thương hiệu')

    _h2(doc, 'Bước 1: Mở công cụ')

    _body(doc, 'Mở file brand-customizer-v3.html bằng trình duyệt Chrome hoặc Edge. Giao diện hiển thị ba bước chính ở thanh tiến trình phía trên:')

    _numbered(doc, 'Thiết lập thương hiệu — nhập logo, tên, màu sắc, nội dung mặc định')
    _numbered(doc, 'Thử nghiệm và tải — xem trước banner generator đã tùy chỉnh')
    _numbered(doc, 'Tải về — tải file HTML hoàn chỉnh')

    _add_callout(doc, 'warning', 'Không dùng Safari hoặc Firefox — một số tính năng xuất ảnh có thể không hoạt động đúng. Chrome hoặc Edge được khuyến nghị.')

    _h2(doc, 'Bước 2: Tải logo thương hiệu')

    _body(doc, 'Phần đầu tiên trong bảng điều khiển bên trái là "Logo thương hiệu". Click vào vùng upload để chọn file logo từ máy tính.')

    _add_screenshot(doc, '02-form-panel.png', 'Hình 2.2 — Bảng điều khiển với phần logo, thông tin thương hiệu, và màu sắc')

    _h3(doc, 'Yêu cầu file logo')
    _bullet(doc, 'Định dạng: JPG, PNG, SVG, hoặc WebP')
    _bullet(doc, 'Khuyến nghị: ảnh tròn (circular) cho kết quả đẹp nhất')
    _bullet(doc, 'Kích thước: tối thiểu 200×200 pixel để không bị mờ khi phóng to')

    _add_callout(doc, 'tip', 'Nếu logo có nền trắng, hãy dùng định dạng PNG với nền trong suốt (transparent). Logo tròn nền trong suốt cho kết quả chuyên nghiệp nhất trên mọi mẫu banner.')

    _body(doc, 'Sau khi tải lên, logo sẽ hiển thị trong vùng xem trước. Bạn có thể click nút "Xóa logo" để tải logo khác.')

    _h2(doc, 'Bước 3: Nhập thông tin thương hiệu')

    _body(doc, 'Phần "Thông tin thương hiệu" có ba trường:')

    _bold_body(doc, 'Tên thương hiệu (bắt buộc): ', 'Nhập tên thương hiệu chính, ví dụ "Lộc Đặng". Tên này sẽ xuất hiện trên header và footer của banner generator.')

    _bold_body(doc, 'Tagline / Slogan: ', 'Nhập câu slogan ngắn gọn, ví dụ "Vibe coding & AI Automation cho CEO SMEs". Slogan sẽ hiển thị ở một số mẫu banner.')

    _bold_body(doc, 'Website / Domain (bắt buộc): ', 'Nhập tên miền, ví dụ "locdang.com". Website sẽ hiển thị ở watermark trên banner và footer.')

    _h2(doc, 'Bước 4: Chọn màu sắc thương hiệu')

    _body(doc, 'Phần "Màu sắc thương hiệu" cho phép chọn hai màu chính:')

    _bold_body(doc, 'Màu chính (Primary): ', 'Màu chủ đạo của thương hiệu, xuất hiện trên nền banner, viền, và các điểm nhấn. Sử dụng color picker hoặc nhập mã hex trực tiếp.')

    _bold_body(doc, 'Màu phụ (Accent): ', 'Màu điểm nhấn, thường là màu vàng hoặc màu tương phản, xuất hiện trên divider, watermark, và tiêu đề phụ.')

    _add_callout(doc, 'key', 'Màu sắc quyết định 80% cảm nhận thương hiệu trên banner. Hãy đảm bảo hai màu có độ tương phản đủ cao (tối thiểu 4.5:1 theo tiêu chuẩn WCAG AA) để chữ đọc được trên mọi nền.')

    _h2(doc, 'Bước 5: Chọn mục đích sử dụng và nội dung mặc định')

    _body(doc, 'Dropdown "Mục đích sử dụng" có 8 lựa chọn, mỗi lựa chọn thay đổi 3 trường nội dung cho phù hợp:')

    _h3(doc, 'Bảng các mục đích sử dụng')

    _bold_body(doc, 'Đào tạo: ', 'Tên khóa học, Chủ đề buổi học, Giảng viên')
    _bold_body(doc, 'Vinh danh: ', 'Danh hiệu, Họ tên nhân sự, Chức danh')
    _bold_body(doc, 'Sự kiện: ', 'Loại sự kiện, Tên sự kiện, Thời gian và địa điểm')
    _bold_body(doc, 'Tổng kết: ', 'Tiêu đề tổng kết, Giai đoạn, Chỉ số nổi bật')
    _bold_body(doc, 'Post MXH: ', 'Chủ đề bài post, Hashtag và nền tảng, Lời kêu gọi hành động')
    _bold_body(doc, 'Blog: ', 'Tiêu đề bài viết, Danh mục, Tác giả')
    _bold_body(doc, 'Quảng cáo: ', 'Thông điệp chính, Ưu đãi, Lời kêu gọi hành động và link')
    _bold_body(doc, 'Tuyển dụng: ', 'Vị trí tuyển dụng, Mức lương, Địa điểm')

    _add_screenshot(doc, '05-purpose-honor.png', 'Hình 2.3 — Giao diện khi chọn mục đích "Vinh danh"')

    _add_screenshot(doc, '06-purpose-ads.png', 'Hình 2.4 — Giao diện khi chọn mục đích "Quảng cáo"')

    _body(doc, 'Nhập nội dung mặc định cho 3 trường. Nội dung này sẽ được điền sẵn trong banner generator, giúp đội marketing không cần nhập lại từ đầu mỗi lần tạo banner.')

    _h2(doc, 'Bước 6: Xem trước và thử nghiệm')

    _body(doc, 'Mỗi thay đổi trong form bên trái được cập nhật ngay vào vùng xem trước bên phải. Banner generator đã tùy chỉnh hiển thị trong một iframe — bạn có thể tương tác trực tiếp: chọn mẫu, nhập nội dung, xem banner thật.')

    _add_screenshot(doc, '03-preview-collapsed.png', 'Hình 2.5 — Vùng xem trước với banner generator đã tùy chỉnh')

    _add_callout(doc, 'tip', 'Nhấn nút "Làm mới" nếu vùng xem trước không tự cập nhật. Nhấn "Thu gọn" để ẩn iframe khi chỉ cần chỉnh form.')

    _h2(doc, 'Bước 7: Tải về')

    _body(doc, 'Cuộn xuống cuối trang để thấy phần "Tải về" với các lựa chọn:')

    _add_screenshot(doc, '04-download-section.png', 'Hình 2.6 — Phần tải về với các lựa chọn')

    _bold_body(doc, 'Tải Banner Tool (.html): ', 'File HTML standalone — file quan trọng nhất. Mở bằng Chrome/Edge để tạo banner không giới hạn. Chỉ cần điền "Tên thương hiệu" và "Website" trước khi tải.')

    _bold_body(doc, 'Tải HDSD (.md): ', 'Hướng dẫn sử dụng dạng Markdown — mở bằng Notion, Obsidian, hoặc bất kỳ trình soạn thảo nào.')

    _bold_body(doc, 'Tải HDSD (.txt): ', 'Hướng dẫn dạng văn bản thuần — mở bằng bất kỳ phần mềm nào.')

    _bold_body(doc, 'Tải HDSD Deploy (GitHub Pages): ', 'Hướng dẫn cách đưa tool lên Internet miễn phí qua GitHub Pages.')

    _add_callout(doc, 'warning', 'Phải điền đủ "Tên thương hiệu" và "Website" trước khi nhấn tải. Nếu thiếu, tool sẽ hiện cảnh báo vàng bên dưới.')

    ch_summary(doc, [
        'Mở file HTML bằng Chrome/Edge, đi qua 3 bước: thiết lập → thử nghiệm → tải về',
        'Logo nên là PNG nền trong suốt, dạng tròn, tối thiểu 200×200 pixel',
        'Chọn 2 màu sắc chính xác theo branding — nhập mã hex hoặc dùng color picker',
        '8 mục đích sử dụng, mỗi mục có 3 trường nội dung riêng',
        'Vùng xem trước cập nhật real-time — tương tác được trực tiếp',
        'Tải file HTML standalone — mở bằng Chrome/Edge để dùng ngay',
    ])
    ch_questions(doc, [
        'Tại sao nên dùng Chrome hoặc Edge thay vì Safari?',
        'Mục đích sử dụng nào phù hợp nhất cho việc vinh danh nhân viên xuất sắc?',
        'Làm thế nào để đảm bảo màu sắc banner đủ tương phản để đọc được?',
    ])
    doc.add_page_break()


# ══════════════════════════════════════════════════════
#  CHAPTER 3: SỬ DỤNG BANNER GENERATOR
# ══════════════════════════════════════════════════════
def add_ch3(doc):
    ch_title(doc, 3, 'Sử dụng Banner Generator — Hướng dẫn chi tiết')

    _body(doc, 'Sau khi tải file Banner Tool (.html) từ công cụ tùy chỉnh, bạn đã có một banner generator hoàn chỉnh với sẵn màu sắc, logo, và nội dung mặc định của thương hiệu. Chương này hướng dẫn chi tiết cách sử dụng tool này để tạo banner chuyên nghiệp.')

    _h2(doc, 'Giao diện Banner Generator')

    _body(doc, 'Giao diện gồm ba phần chính:')

    _bold_body(doc, 'Header: ', 'Hiển thị tên thương hiệu và "Banner Generator". Nếu có logo, logo sẽ xuất hiện bên trái.')

    _bold_body(doc, 'Panel bên trái: ', 'Bảng điều khiển với các accordion (có thể mở/đóng): Nội dung, Kích thước và mẫu, Typography, Khoảng cách và vị trí, Tiện ích.')

    _bold_body(doc, 'Vùng xem trước bên phải: ', 'Hiển thị banner thật với kích thước và mẫu đã chọn. Có thể click trực tiếp vào chữ để sửa, và kéo để di chuyển.')

    _h2(doc, 'Nhập nội dung banner')

    _body(doc, 'Mở accordion "Nội dung" (mặc định đã mở). Có các trường:')

    _bullet(doc, 'Tên khóa học (hoặc tiêu đề chính)')
    _bullet(doc, 'Chủ đề buổi học (hoặc phụ đề)')
    _bullet(doc, 'Tên giảng viên — tối đa 3 người')
    _bullet(doc, 'Ngày tháng')
    _bullet(doc, 'Ảnh diễn giả — tối đa 3 ảnh, dùng cho mẫu 9, 10, 11')

    _body(doc, 'Nội dung sẽ cập nhật ngay trên banner xem trước khi bạn gõ.')

    _h2(doc, 'Chọn kích thước xuất')

    _body(doc, 'Mở accordion "Kích thước và mẫu". Dropdown "Kích thước xuất" có 9 lựa chọn:')

    _h3(doc, 'Slide / Banner')
    _bullet(doc, 'Slide 16:9 — 1920 × 1080 pixel (chuẩn cho bài thuyết trình)')

    _h3(doc, 'Ảnh đại diện')
    _bullet(doc, 'Facebook Avatar — 1080 × 1080 pixel')
    _bullet(doc, 'Zalo Avatar — 1080 × 1080 pixel')

    _h3(doc, 'Ảnh bìa')
    _bullet(doc, 'Facebook Cover — 1640 × 624 pixel')
    _bullet(doc, 'Zalo Cover — 1920 × 720 pixel')

    _h3(doc, 'Bài đăng Facebook')
    _bullet(doc, 'FB Post vuông — 1080 × 1080 pixel')
    _bullet(doc, 'FB Post ngang — 1200 × 630 pixel')
    _bullet(doc, 'FB Post dọc — 1080 × 1350 pixel')
    _bullet(doc, 'FB Story / Reels — 1080 × 1920 pixel')

    _h2(doc, 'Chọn mẫu banner')

    _body(doc, 'Ngay dưới dropdown kích thước là lưới 11 mẫu banner, chia hai nhóm:')

    _bold_body(doc, 'Không cần ảnh (8 mẫu): ', 'Mẫu 1-8. Chỉ cần nhập chữ. Phù hợp cho hầu hết mục đích: khóa học, sự kiện, quảng cáo, tuyển dụng.')

    _bold_body(doc, 'Có ảnh diễn giả (3 mẫu): ', 'Mẫu 9-11. Cần tải ảnh diễn giả để hiển thị. Phù hợp cho vinh danh, diễn giả chính.')

    _body(doc, 'Click vào mẫu để chọn. Banner xem trước sẽ cập nhật ngay.')

    _h2(doc, 'Tùy chỉnh Typography')

    _body(doc, 'Mở accordion "Typography" để tinh chỉnh chữ:')

    _bullet(doc, 'Font tiêu đề: Oswald, Inter, Playfair Display, Montserrat, Raleway, Lora')
    _bullet(doc, 'Font nội dung: cùng 6 lựa chọn')
    _bullet(doc, 'Cỡ chữ tiêu đề: 24 đến 120 pixel (thanh trượt)')
    _bullet(doc, 'Cỡ chữ phụ: 12 đến 48 pixel')
    _bullet(doc, 'Căn chỉnh: Trái / Giữa / Phải')
    _bullet(doc, 'Letter spacing: khoảng cách giữa các chữ cái')
    _bullet(doc, 'Line height: khoảng cách giữa các dòng')
    _bullet(doc, 'Word spacing: khoảng cách giữa các từ')

    _add_callout(doc, 'tip', 'Font "Oswald" cho tiêu đề mạnh mẽ, chuyên nghiệp. Font "Playfair Display" cho phong cách sang trọng, quý tộc. Font "Inter" cho phong cách hiện đại, tối giản.')

    _h2(doc, 'Tùy chỉnh khoảng cách và vị trí')

    _body(doc, 'Accordion "Khoảng cách và vị trí" cho phép điều chỉnh:')

    _bullet(doc, 'Padding tổng thể: khoảng cách từ nội dung đến viền banner (0-120 pixel)')
    _bullet(doc, 'Khoảng cách giữa các thành phần: khoảng cách giữa tiêu đề, phụ đề, tên giảng viên (0-60 pixel)')
    _bullet(doc, 'Vị trí nội dung: lưới 9 ô (trên-trung tâm-dưới × trái-giữa-phải)')

    _h2(doc, 'Chỉnh sửa trực tiếp trên banner')

    _body(doc, 'Một tính năng mạnh mẽ: bạn có thể click trực tiếp vào chữ trên banner để sửa nội dung mà không cần quay lại panel bên trái. Nội dung sẽ tự động cập nhật.')

    _body(doc, 'Ngoài ra, bạn có thể kéo các thành phần chữ để di chuyển vị trí — hữu ích khi cần điều chỉnh nhỏ cho cân đối.')

    _h2(doc, 'Xuất file banner')

    _body(doc, 'Ngay dưới banner xem trước có các nút xuất file:')

    _bold_body(doc, 'Tải PNG 2x: ', 'Xuất ảnh PNG chất lượng cao (gấp đôi kích thước gốc). Khuyến nghị dùng cho hầu hết trường hợp.')

    _bold_body(doc, 'Tải JPG: ', 'Xuất ảnh JPG với thanh trượt chất lượng (60-100%). Dung lượng nhỏ hơn PNG.')

    _bold_body(doc, 'Copy clipboard: ', 'Sao chép ảnh trực tiếp vào clipboard — dán ngay vào Canva, Google Docs, hoặc Messenger.')

    _bold_body(doc, 'Tải ZIP tất cả: ', 'Xuất toàn bộ 11 mẫu banner cùng lúc, đóng gói trong file ZIP. Tiết kiệm thời gian khi cần nhiều mẫu.')

    _bold_body(doc, 'Tạo preview: ', 'Làm mới banner xem trước (nếu font chưa tải xong).')

    _h3(doc, 'Phím tắt')
    _bullet(doc, 'Space — tạo preview mới')
    _bullet(doc, 'Ctrl+S — tải PNG ngay')
    _bullet(doc, 'Ctrl+Z — hoàn tác')
    _bullet(doc, 'Ctrl+Y — làm lại')

    _add_callout(doc, 'tip', 'Nếu chữ bị mờ hoặc font hiển thị sai, nhấn Space hoặc nút "Tạo preview" để tải lại font. Vấn đề này xảy ra khi Google Fonts chưa tải xong.')

    ch_summary(doc, [
        'Banner Generator đã có sẵn màu sắc, logo, nội dung mặc định của thương hiệu',
        '9 kích thước xuất cho các nền tảng khác nhau (Facebook, Zalo, Slide)',
        '11 mẫu banner — 8 mẫu chỉ dùng chữ, 3 mẫu cần ảnh diễn giả',
        'Tùy chỉnh đầy đủ: font, cỡ chữ, căn chỉnh, khoảng cách, vị trí',
        'Chỉnh sửa trực tiếp trên banner — click vào chữ để sửa, kéo để di chuyển',
        'Xuất PNG 2x (khuyến nghị), JPG, clipboard, hoặc ZIP tất cả 11 mẫu',
    ])
    ch_questions(doc, [
        'Mẫu nào phù hợp cho banner vinh danh nhân sự? (Gợi ý: mẫu 9 hoặc 11)',
        'Sự khác biệt giữa PNG 2x và JPG là gì? Khi nào nên dùng cái nào?',
        'Làm thế nào để chỉnh nội dung banner mà không cần dùng panel bên trái?',
    ])
    doc.add_page_break()


# ══════════════════════════════════════════════════════
#  CHAPTER 4: THỰC HÀNH 5 TRƯỜNG HỢP
# ══════════════════════════════════════════════════════
def add_ch4(doc):
    ch_title(doc, 4, 'Thực hành — Tạo banner cho 5 trường hợp thực tế')

    _body(doc, 'Chương này đưa bạn qua 5 bài thực hành cụ thể, mỗi bài tạo một banner cho một trường hợp marketing thực tế. Bạn sẽ học cách chọn mẫu, nhập nội dung, và tinh chỉnh cho kết quả tốt nhất.')

    # ── THỰC HÀNH 1 ──
    _h2(doc, 'Thực hành 1: Banner khóa học đào tạo')

    _h3(doc, 'Mục đích')
    _body(doc, 'Tạo banner cho khóa học "Tư duy lãnh đạo chiến lược K09" của thương hiệu Lộc Đặng. Banner sẽ dùng cho bài post Facebook và slide thuyết trình.')

    _h3(doc, 'Thiết lập trên công cụ tùy chỉnh')
    _numbered(doc, 'Logo: tải logo Lộc Đặng (PNG nền trong suốt)')
    _numbered(doc, 'Tên thương hiệu: Lộc Đặng')
    _numbered(doc, 'Website: locdang.com')
    _numbered(doc, 'Màu chính: #C22620 (đỏ)')
    _numbered(doc, 'Màu phụ: #D4AF37 (vàng)')
    _numbered(doc, 'Mục đích: Đào tạo')
    _numbered(doc, 'Tên khóa học: Tư duy lãnh đạo chiến lược K09')
    _numbered(doc, 'Chủ đề: Buổi 1 — Tầm nhìn lãnh đạo')
    _numbered(doc, 'Giảng viên: TS. Nguyễn Văn A')

    _h3(doc, 'Thiết lập trên Banner Generator')
    _numbered(doc, 'Mở file banner tool đã tải')
    _numbered(doc, 'Chọn kích thước: FB Post dọc — 1080 × 1350 (phù hợp cho bài post Facebook)')
    _numbered(doc, 'Chọn mẫu 1 (Đỏ dọc) — mẫu kinh điển cho đào tạo')
    _numbered(doc, 'Kiểm tra banner xem trước — đảm bảo chữ không bị tràn')
    _numbered(doc, 'Nhấn "Tải PNG 2x" để xuất ảnh chất lượng cao')

    _add_callout(doc, 'tip', 'Nếu tiêu đề quá dài và bị tràn ra ngoài banner, hãy giảm cỡ chữ tiêu đề xuống (ví dụ từ 84px xuống 72px) hoặc dùng nút "Tự động căn chỉnh" trong accordion "Tiện ích".')

    _add_screenshot(doc, '01-full-interface.png', 'Hình 4.1 — Kết quả banner khóa học đào tạo với mẫu 1')

    _h3(doc, 'Biến thể')
    _body(doc, 'Thử thay đổi mẫu và kích thước cho cùng nội dung:')
    _bullet(doc, 'Mẫu 2 (Trắng ngang) + kích thước FB Post ngang — cho bài post Facebook khác')
    _bullet(doc, 'Mẫu 8 (Executive navy) + Slide 16:9 — cho slide mở đầu buổi học')
    _bullet(doc, 'Mẫu 5 (Tối giản) + Zalo Avatar — cho ảnh đại diện Zalo Official Account')

    # ── THỰC HÀNH 2 ──
    _h2(doc, 'Thực hành 2: Banner vinh danh nhân sự')

    _h3(doc, 'Mục đích')
    _body(doc, 'Tạo banner vinh danh nhân viên xuất sắc tháng. Banner sẽ tag tên nhân viên trên Facebook.')

    _h3(doc, 'Thiết lập trên công cụ tùy chỉnh')
    _numbered(doc, 'Mục đích: Vinh danh')
    _numbered(doc, 'Danh hiệu: NHÂN VIÊN XUẤT SẮC THÁNG 4/2026')
    _numbered(doc, 'Họ tên: Trần Thị Bích Ngân')
    _numbered(doc, 'Chức danh: Trưởng phòng Marketing')

    _h3(doc, 'Thiết lập trên Banner Generator')
    _numbered(doc, 'Chọn kích thước: FB Post vuông — 1080 × 1080')
    _numbered(doc, 'Chọn mẫu 3 (Đen sang trọng) — tạo cảm giác trân trọng, vinh danh')
    _numbered(doc, 'Tải ảnh chân dung nhân viên vào ô "Ảnh diễn giả" đầu tiên')
    _numbered(doc, 'Nhấn "Tải PNG 2x"')

    _add_callout(doc, 'key', 'Mẫu 3 (Đen sang trọng) và mẫu 11 (Speaker featured) là hai lựa chọn tốt nhất cho vinh danh. Mẫu 11 đặc biệt ấn tượng khi có ảnh chân dung người được vinh danh.')

    _add_screenshot(doc, '05-purpose-honor.png', 'Hình 4.2 — Cấu hình mục đích Vinh danh')
    _add_screenshot(doc, '08-banner-honor.png', 'Hình 4.2b — Kết quả banner vinh danh với mẫu 3 (Đen sang trọng)')

    _h3(doc, 'Mẹo cho banner vinh danh')
    _bullet(doc, 'Dùng font "Playfair Display" cho tiêu đề — tạo cảm giác sang trọng')
    _bullet(doc, 'Tăng letter spacing lên 2-3px cho tên nhân viên — tạo sự trang trọng')
    _bullet(doc, 'Chọn vị trí nội dung "Giữa" để banner cân đối')

    # ── THỰC HÀNH 3 ──
    _h2(doc, 'Thực hành 3: Banner quảng cáo sản phẩm')

    _h3(doc, 'Mục đích')
    _body(doc, 'Tạo banner quảng cáo cho khóa học mới, với thông điệp mạnh mẽ và lời kêu gọi hành động rõ ràng.')

    _h3(doc, 'Thiết lập trên công cụ tùy chỉnh')
    _numbered(doc, 'Mục đích: Quảng cáo')
    _numbered(doc, 'Thông điệp chính: Tăng doanh thu 3 lần trong 90 ngày')
    _numbered(doc, 'Ưu đãi: Giảm 50% — chỉ còn 10 suất')
    _numbered(doc, 'Lời kêu gọi hành động: Đăng ký ngay — locdang.com/khoahoc')

    _h3(doc, 'Thiết lập trên Banner Generator')
    _numbered(doc, 'Chọn kích thước: FB Post dọc — 1080 × 1350 (tỷ lệ dọc thu hút sự chú ý trên Facebook)')
    _numbered(doc, 'Chọn mẫu 5 (Tối giản) — thông điệp rõ ràng, không phân tán')
    _numbered(doc, 'Tăng cỡ chữ tiêu đề lên 90-100px cho thông điệp chính nổi bật')
    _numbered(doc, 'Nhấn "Tải PNG 2x"')

    _add_screenshot(doc, '06-purpose-ads.png', 'Hình 4.3 — Cấu hình mục đích Quảng cáo')
    _add_screenshot(doc, '09-banner-ads.png', 'Hình 4.3b — Kết quả banner quảng cáo với mẫu 5 (Tối giản)')

    _add_callout(doc, 'tip', 'Cho banner quảng cáo, thông điệp chính phải đọc được trong 3 giây. Dùng chữ to, ít chữ, và nhiều khoảng trắng. Tránh chọn mẫu có quá nhiều chi tiết trang trí.')

    # ── THỰC HÀNH 4 ──
    _h2(doc, 'Thực hành 4: Banner sự kiện')

    _h3(doc, 'Mục đích')
    _body(doc, 'Tạo banner cho sự kiện offline — hội thảo kinh doanh. Cần hiển thị rõ thời gian, địa điểm.')

    _h3(doc, 'Thiết lập trên công cụ tùy chỉnh')
    _numbered(doc, 'Mục đích: Sự kiện')
    _numbered(doc, 'Loại sự kiện: HỘI THẢO DOANH NHÂN')
    _numbered(doc, 'Tên sự kiện: Vibe Coding & AI Automation cho CEO')
    _numbered(doc, 'Thời gian và địa điểm: 09:00 · 15/06/2026 · Trung tâm Hội nghị TP.HCM')

    _h3(doc, 'Thiết lập trên Banner Generator')
    _numbered(doc, 'Chọn kích thước: FB Story / Reels — 1080 × 1920 (phù hợp cho Story và Reels)')
    _numbered(doc, 'Chọn mẫu 7 (Magazine) — phong cách tạp chí, phù hợp cho sự kiện')
    _numbered(doc, 'Điều chỉnh vị trí nội dung sang "Trái" cho cân đối với layout Magazine')
    _numbered(doc, 'Nhấn "Tải PNG 2x"')

    _add_screenshot(doc, '07-purpose-event.png', 'Hình 4.4 — Cấu hình mục đích Sự kiện')
    _add_screenshot(doc, '10-banner-event.png', 'Hình 4.4b — Kết quả banner sự kiện với mẫu 7 (Magazine)')

    _add_callout(doc, 'warning', 'Mẫu 7 (Magazine) có layout chia hai cột. Nội dung bên trái hiển thị thương hiệu và tiêu đề, bên phải hiển thị chi tiết. Hãy đặt vị trí nội dung "Trái" hoặc "Giữa" cho kết quả tốt nhất.')

    # ── THỰC HÀNH 5 ──
    _h2(doc, 'Thực hành 5: Banner tuyển dụng')

    _h3(doc, 'Mục đích')
    _body(doc, 'Tạo banner tuyển dụng cho vị trí Business Development Manager. Banner cần thu hút ứng viên tiềm năng.')

    _h3(doc, 'Thiết lập trên công cụ tùy chỉnh')
    _numbered(doc, 'Mục đích: Tuyển dụng')
    _numbered(doc, 'Vị trí: Business Development Manager')
    _numbered(doc, 'Mức lương: 25–40 triệu · Full-time')
    _numbered(doc, 'Địa điểm: TP.HCM · Remote OK')

    _h3(doc, 'Thiết lập trên Banner Generator')
    _numbered(doc, 'Chọn kích thước: FB Post vuông — 1080 × 1080')
    _numbered(doc, 'Chọn mẫu 4 (Split đen/trắng) — thiết kế ấn tượng, thu hút sự chú ý')
    _numbered(doc, 'Font tiêu đề: Montserrat — hiện đại, chuyên nghiệp')
    _numbered(doc, 'Nhấn "Tải PNG 2x"')

    _add_callout(doc, 'tip', 'Banner tuyển dụng nên dùng tone chuyên nghiệp nhưng thân thiện. Mẫu 4 (Split) và mẫu 8 (Executive navy) là hai lựa chọn tốt nhất. Tránh màu quá sặc sỡ — ứng viên cần cảm thấy tin tưởng.')

    _add_screenshot(doc, '11-banner-recruit.png', 'Hình 4.5 — Kết quả banner tuyển dụng với mẫu 4 (Split đen/trắng)')

    _h3(doc, 'Xuất tất cả mẫu cùng lúc')

    _body(doc, 'Nếu cần banner cho nhiều nền tảng cùng lúc (Facebook, Zalo, Slide), nhấn nút "Tải ZIP tất cả". Tool sẽ xuất 11 banner với 11 mẫu khác nhau cùng kích thước đã chọn, đóng gói trong một file ZIP. Bạn chỉ cần chọn mẫu phù hợp nhất từ bộ 11 ảnh.')

    ch_summary(doc, [
        '5 trường hợp thực tế: đào tạo, vinh danh, quảng cáo, sự kiện, tuyển dụng',
        'Mỗi trường hợp chọn mẫu và kích thước phù hợp khác nhau',
        'Banner quảng cáo: thông điệp to, ít chữ, đọc trong 3 giây',
        'Banner vinh danh: mẫu 3 hoặc 11, font Playfair Display, tải ảnh chân dung',
        'Banner sự kiện: mẫu 7 Magazine, kích thước FB Story/Reels',
        'Dùng "Tải ZIP tất cả" khi cần nhiều mẫu cùng lúc',
    ])
    ch_questions(doc, [
        'Mẫu nào phù hợp nhất cho banner vinh danh? Tại sao?',
        'Làm thế nào để đảm bảo banner quảng cáo truyền tải thông điệp trong 3 giây?',
        'Khi nào nên dùng "Tải ZIP tất cả" thay vì tải từng ảnh?',
    ])
    doc.add_page_break()


# ══════════════════════════════════════════════════════
#  CHAPTER 5: MẪU BANNER
# ══════════════════════════════════════════════════════
def add_ch5(doc):
    ch_title(doc, 5, 'Mẫu banner — 11 mẫu cho 8 mục đích marketing')

    _body(doc, 'Banner Generator cung cấp 11 mẫu thiết kế, mỗi mẫu có phong cách và ứng dụng riêng. Chương này mô tả chi tiết từng mẫu và gợi ý trường hợp sử dụng tốt nhất.')

    _h2(doc, 'Nhóm 1: Không cần ảnh (8 mẫu)')

    templates_no_img = [
        ('Mẫu 1 — Đỏ dọc', 'Nền đỏ đặc trưng với thanh vàng ở trên và dưới. Tiêu đề vàng, nội dung trắng. Phong cách kinh điển, mạnh mẽ. Phù hợp nhất cho: khóa học đào tạo, bài giảng, hoạt động thương hiệu.'),
        ('Mẫu 2 — Trắng ngang', 'Layout chia hai: bên trái hiển thị thương hiệu (nền đỏ), bên phải hiển thị nội dung (nền trắng). Thanh viền đỏ bao quanh. Phù hợp nhất cho: khóa học, sự kiện cần hiển thị đầy đủ thông tin.'),
        ('Mẫu 3 — Đen sang trọng', 'Nền đen với khung viền vàng và góc vàng trang trí. Toàn bộ chữ màu vàng trên nền đen. Phong cách sang trọng, trang trọng. Phù hợp nhất cho: vinh danh, giải thưởng, sự kiện VIP.'),
        ('Mẫu 4 — Split đen/trắng', 'Layout chia đôi trên-dưới: nửa trên nền đen (thương hiệu), nửa dưới nền trắng (nội dung). Thanh vàng phân cách. Phù hợp nhất cho: tuyển dụng, thông báo, chia sẻ thông tin.'),
        ('Mẫu 5 — Tối giản', 'Nền trắng, thanh đỏ bên trái, thông điệp chữ đen. Phong cách clean, modern, tập trung vào nội dung. Phù hợp nhất cho: quảng cáo, bài post mạng xã hội, blog.'),
        ('Mẫu 6 — Khung vàng', 'Nền đen với khung viền vàng kép (ngoài dày, trong mỏng). Chữ vàng. Phong cách hoàng gia, premium. Phù hợp nhất cho: sự kiện quan trọng, kỷ niệm, lễ kỷ niệm.'),
        ('Mẫu 7 — Magazine', 'Layout tạp chí — chia hai cột: bên trái hiển thị thương hiệu và tiêu đề lớn, bên phải hiển thị chi tiết. Có đường kẻ đỏ phân cách. Phù hợp nhất cho: bài viết blog, báo cáo, sự kiện có nhiều thông tin.'),
        ('Mẫu 8 — Executive navy', 'Nền xanh navy với thanh đỏ trên và thanh vàng bên trái. Chữ vàng và trắng. Phong cách doanh nghiệp, chuyên nghiệp. Phù hợp nhất cho: đào tạo doanh nghiệp, tuyển dụng cấp cao, báo cáo.'),
    ]
    for name, desc in templates_no_img:
        _h3(doc, name)
        _body(doc, desc)

    _h2(doc, 'Nhóm 2: Có ảnh diễn giả (3 mẫu)')

    templates_img = [
        ('Mẫu 9 — Speaker 1 ảnh', 'Layout chia hai: bên trái (55%) nền đỏ hiển thị thông tin, bên phải hiển thị ảnh chân dung diễn giả trong khung tròn viền vàng. Phù hợp nhất cho: vinh danh cá nhân, giới thiệu diễn giả chính, guest speaker.'),
        ('Mẫu 10 — Speaker 3 ảnh', 'Hiển thị tối đa 3 ảnh chân dung trong khung tròn viền đỏ, xếp hàng ngang phía dưới banner. Thông tin sự kiện phía trên. Phù hợp nhất cho: panel discussion, hội thảo nhiều diễn giả, giới thiệu đội ngũ.'),
        ('Mẫu 11 — Speaker featured', 'Layout chia hai: bên trái (40%) hiển thị ảnh chân dung lớn (dạng chữ nhật đầy đủ), bên phải (60%) nền đen với thông tin. Ảnh chiếm diện tích lớn, tạo ấn tượng mạnh. Phù hợp nhất cho: vinh danh nhân vật chính, CEO, keynote speaker.'),
    ]
    for name, desc in templates_img:
        _h3(doc, name)
        _body(doc, desc)

    _h2(doc, 'Bảng chọn mẫu theo mục đích')

    _body(doc, 'Dưới đây là gợi ý chọn mẫu cho từng mục đích marketing:')

    purposes = [
        ('Đào tạo', 'Mẫu 1 (Đỏ dọc), Mẫu 2 (Trắng ngang), Mẫu 8 (Executive navy)'),
        ('Vinh danh', 'Mẫu 3 (Đen sang trọng), Mẫu 9 (Speaker 1 ảnh), Mẫu 11 (Speaker featured)'),
        ('Sự kiện', 'Mẫu 7 (Magazine), Mẫu 6 (Khung vàng), Mẫu 4 (Split)'),
        ('Quảng cáo', 'Mẫu 5 (Tối giản), Mẫu 1 (Đỏ dọc), Mẫu 4 (Split)'),
        ('Tổng kết', 'Mẫu 8 (Executive navy), Mẫu 7 (Magazine), Mẫu 3 (Đen sang trọng)'),
        ('Post MXH', 'Mẫu 5 (Tối giản), Mẫu 4 (Split), Mẫu 1 (Đỏ dọc)'),
        ('Blog', 'Mẫu 7 (Magazine), Mẫu 5 (Tối giản), Mẫu 8 (Executive navy)'),
        ('Tuyển dụng', 'Mẫu 4 (Split), Mẫu 8 (Executive navy), Mẫu 5 (Tối giản)'),
    ]
    for purpose, templates in purposes:
        _bold_body(doc, f'{purpose}: ', templates)

    _add_callout(doc, 'key', 'Không có mẫu "tốt nhất". Mẫu phù hợp phụ thuộc vào nội dung, nền tảng, và đối tượng người xem. Hãy thử 2-3 mẫu cho mỗi banner và chọn cái nhìn chuyên nghiệp nhất.')

    ch_summary(doc, [
        '11 mẫu banner chia 2 nhóm: 8 mẫu không cần ảnh, 3 mẫu cần ảnh diễn giả',
        'Mỗi mẫu có phong cách riêng — từ kinh điển đến sang trọng đến tối giản',
        'Chọn mẫu theo mục đích marketing và nền tảng đăng tải',
        'Mẫu 9, 10, 11 yêu cầu tải ảnh chân dung diễn giả để hiển thị',
    ])
    ch_questions(doc, [
        'Mẫu nào bạn sẽ chọn cho banner tuyển dụng vị trí cấp cao? Tại sao?',
        'Khi nào nên dùng mẫu có ảnh diễn giả thay vì mẫu chỉ dùng chữ?',
        'Mẫu 7 (Magazine) phù hợp cho loại nội dung nào? Tại sao?',
    ])
    doc.add_page_break()


# ══════════════════════════════════════════════════════
#  CHAPTER 6: TRIỂN KHAI
# ══════════════════════════════════════════════════════
def add_ch6(doc):
    ch_title(doc, 6, 'Triển khai và chia sẻ cho đội ngũ')

    _h2(doc, 'Ba phương án triển khai')

    _h3(doc, 'Phương án 1: Dùng trực tiếp file HTML')
    _body(doc, 'Đơn giản nhất — gửi file banner tool (.html) cho đội marketing qua Zalo, Google Drive, hoặc email. Nhân viên chỉ cần mở bằng Chrome. Không cần Internet sau khi tải xong.')

    _h3(doc, 'Phương án 2: GitHub Pages (khuyến nghị)')
    _body(doc, 'Đưa tool lên Internet miễn phí qua GitHub Pages. Mọi người truy cập bằng link — không cần tải file.')

    _numbered(doc, 'Tạo tài khoản GitHub (miễn phí) nếu chưa có')
    _numbered(doc, 'Tạo repository mới, ví dụ "banner-tool"')
    _numbered(doc, 'Upload file banner tool (.html) lên repository, đổi tên thành index.html')
    _numbered(doc, 'Vào Settings → Pages → Source: chọn "main" branch → Save')
    _numbered(doc, 'Sau 1-2 phút, tool sẽ truy cập được tại: https://[username].github.io/banner-tool/')

    _add_callout(doc, 'tip', 'GitHub Pages hoàn toàn miễn phí, hỗ trợ HTTPS, và không giới hạn lượt truy cập. Phù hợp cho công cụ nội bộ doanh nghiệp.')

    _h3(doc, 'Phương án 3: Server nội bộ')
    _body(doc, 'Nếu doanh nghiệp có server hoặc intranet, đặt file HTML lên server. Đội ngũ truy cập qua địa chỉ nội bộ. Phù hợp cho doanh nghiệp lớn có chính sách bảo mật nghiêm ngặt.')

    _h2(doc, 'Hướng dẫn sử dụng cho đội marketing')

    _body(doc, 'Sau khi triển khai, gửi cho đội marketing hướng dẫn ngắn gọn:')

    _numbered(doc, 'Mở link (hoặc file) bằng Chrome hoặc Edge')
    _numbered(doc, 'Nhập nội dung banner vào các trường bên trái')
    _numbered(doc, 'Chọn mẫu banner phù hợp')
    _numbered(doc, 'Nhấn "Tải PNG 2x" để tải ảnh chất lượng cao')

    _add_callout(doc, 'key', 'Tạo bookmark trên Chrome cho link tool. Đặt tên bookmark ngắn gọn, ví dụ "Lộc Đặng Banner". Nhân viên chỉ cần 1 click để mở tool.')

    _h2(doc, 'Bảo trì và cập nhật')

    _body(doc, 'Khi cần thay đổi thương hiệu (màu mới, logo mới, font mới):')

    _numbered(doc, 'Mở file brand-customizer-v3.html (công cụ tùy chỉnh gốc)')
    _numbered(doc, 'Cập nhật thông tin mới (màu sắc, logo, nội dung mặc định)')
    _numbered(doc, 'Tải file banner tool mới')
    _numbered(doc, 'Upload lên GitHub Pages (thay thế file cũ)')
    _numbered(doc, 'Thông báo cho đội ngũ — tool sẽ tự động cập nhật khi reload trang')

    _add_callout(doc, 'warning', 'Khi cập nhật, thông tin preset đã lưu (trong localStorage của trình duyệt) có thể mất. Nhắc đội ngũ không phụ thuộc vào preset cũ.')

    ch_summary(doc, [
        'Ba phương án triển khai: file HTML trực tiếp, GitHub Pages (khuyến nghị), server nội bộ',
        'GitHub Pages miễn phí, hỗ trợ HTTPS, phù hợp cho công cụ nội bộ',
        'Hướng dẫn sử dụng ngắn gọn: mở → nhập → chọn mẫu → tải',
        'Cập nhật dễ dàng: mở tool tùy chỉnh → tải file mới → upload lên GitHub Pages',
    ])
    ch_questions(doc, [
        'Phương án triển khai nào phù hợp nhất cho doanh nghiệp có 5-10 nhân viên marketing?',
        'Làm thế nào để cập nhật màu sắc thương hiệu trên banner tool đã triển khai?',
    ])
    doc.add_page_break()


# ══════════════════════════════════════════════════════
#  CHAPTER 7: NÂNG CAO
# ══════════════════════════════════════════════════════
def add_ch7(doc):
    ch_title(doc, 7, 'Nâng cao — Tối ưu hóa và mở rộng')

    _h2(doc, 'Tạo banner hàng loạt')

    _body(doc, 'Khi cần tạo banner cho nhiều kích thước cùng lúc (Facebook, Zalo, Slide), dùng nút "Tải ZIP tất cả". Tool sẽ tự động xuất 11 banner với 11 mẫu khác nhau cùng kích thước đã chọn, đóng gói trong một file ZIP duy nhất.')

    _body(doc, 'Mẹo cho tạo hàng loạt hiệu quả:')

    _bullet(doc, 'Chọn kích thước phổ biến nhất trước (thường là FB Post dọc 1080×1350)')
    _bullet(doc, 'Nhập nội dung đầy đủ, tinh chỉnh typography')
    _bullet(doc, 'Nhấn "Tải ZIP tất cả" — sẽ có 11 banner cùng nội dung, khác mẫu')
    _bullet(doc, 'Lặp lại với kích thước khác nếu cần (Slide, Zalo Cover, FB Story)')

    _h2(doc, 'Tối ưu chất lượng xuất')

    _h3(doc, 'Chọn định dạng phù hợp')
    _bullet(doc, 'PNG 2x — chất lượng cao nhất, dung lượng lớn (~2-5 MB). Dùng cho banner chính, in ấn.')
    _bullet(doc, 'JPG 92% — chất lượng tốt, dung lượng nhỏ (~500 KB-1 MB). Dùng cho bài post mạng xã hội.')
    _bullet(doc, 'JPG 80% — chất lượng chấp nhận được, dung lượng rất nhỏ (~200-500 KB). Dùng cho ảnh đại diện.')

    _h3(doc, 'Tối ưu font')
    _body(doc, 'Nếu font hiển thị sai hoặc mờ, nhấn Space hoặc nút "Tạo preview" để tải lại. Tool tự động tải font từ Google Fonts — cần kết nối Internet lần đầu. Sau đó font được lưu trong bộ nhớ cache.')

    _h2(doc, 'Lưu và tái sử dụng preset')

    _body(doc, 'Accordion "Tiện ích" có 3 nút:')

    _bold_body(doc, 'Lưu preset: ', 'Lưu toàn bộ cấu hình hiện tại (nội dung, mẫu, font, kích thước) vào localStorage của trình duyệt.')
    _bold_body(doc, 'Tải preset: ', 'Khôi phục cấu hình đã lưu trước đó.')
    _bold_body(doc, 'Reset: ', 'Xóa toàn bộ và quay về mặc định.')

    _add_callout(doc, 'warning', 'Preset được lưu trong localStorage — nếu xóa dữ liệu duyệt web hoặc đổi trình duyệt, preset sẽ mất. Hãy lưu nội dung quan trọng ở nơi khác.')

    _h2(doc, 'Mở rộng trong tương lai')

    _body(doc, 'Một số tính năng có thể được phát triển thêm cho công cụ:')

    _bullet(doc, 'Tích hợp mã QR — tự động tạo mã QR chứa link trang đích, đặt trên banner')
    _bullet(doc, 'Theo dõi hiệu quả — thêm tham số UTM vào link quảng cáo trên banner')
    _bullet(doc, 'Nội dung bằng trí tuệ nhân tạo — kết nối API để tự động gợi ý tiêu đề, phụ đề, lời kêu gọi hành động')
    _bullet(doc, 'Hỗ trợ đa ngôn ngữ — thêm tiếng Anh, tiếng Nhật cho banner quốc tế')

    ch_summary(doc, [
        'Dùng "Tải ZIP tất cả" để tạo 11 banner cùng lúc',
        'PNG 2x cho chất lượng cao nhất, JPG 92% cho mạng xã hội',
        'Preset lưu cấu hình vào trình duyệt — cẩn thận khi xóa dữ liệu',
        'Tương lai: mã QR, UTM tracking, nội dung AI, đa ngôn ngữ',
    ])
    ch_questions(doc, [
        'Khi nào nên dùng PNG thay vì JPG cho banner?',
        'Làm thế nào để lưu cấu hình banner và tái sử dụng sau này?',
    ])
    doc.add_page_break()


# ══════════════════════════════════════════════════════
#  APPENDIX
# ══════════════════════════════════════════════════════
def add_appendix(doc):
    ch_title(doc, '', 'Phụ lục')

    _h2(doc, 'Thuật ngữ')

    glossary = [
        ('Banner', 'Ảnh quảng cáo dạng hình chữ nhật, dùng cho mạng xã hội, website, hoặc slide thuyết trình'),
        ('Banner Generator', 'Công cụ tự động tạo banner — chỉ cần nhập nội dung, chọn mẫu, tải về'),
        ('Brand Customizer', 'Công cụ tùy chỉnh banner generator theo thương hiệu (logo, màu sắc, font)'),
        ('Hex Code', 'Mã màu 6 ký tự, ví dụ #C22620 cho màu đỏ. Dùng trong web design'),
        ('Color Picker', 'Công cụ chọn màu trực quan — click vào bảng màu để chọn'),
        ('Typography', 'Nghệ thuật sắp xếp chữ — bao gồm font, cỡ chữ, khoảng cách'),
        ('Watermark', 'Chữ hoặc logo nhỏ góc banner — ví dụ "locdang.com"'),
        ('PNG', 'Định dạng ảnh không mất chất lượng, hỗ trợ nền trong suốt'),
        ('JPG', 'Định dạng ảnh nén — dung lượng nhỏ hơn PNG nhưng mất một chút chất lượng'),
        ('ZIP', 'Định dạng nén — gói nhiều file thành một file duy nhất'),
        ('localStorage', 'Bộ nhớ của trình duyệt — lưu dữ liệu cục bộ, mất khi xóa dữ liệu duyệt web'),
        ('Accordion', 'Thành phần giao diện có thể mở/đóng — tiết kiệm không gian màn hình'),
        ('GitHub Pages', 'Dịch vụ lưu trữ web tĩnh miễn phí của GitHub'),
        ('Repository', 'Kho chứa mã nguồn trên GitHub — tương tự một thư mục dự án'),
        ('UTM', 'Tham số theo dõi thêm vào link — giúp đo lường hiệu quả quảng cáo'),
    ]
    for term, definition in glossary:
        _bold_body(doc, f'{term}: ', definition)

    _h2(doc, 'Tài liệu tham khảo')

    _bullet(doc, 'Mã nguồn công cụ: https://github.com/hailoc12/slide_generator')
    _bullet(doc, 'Công cụ gốc Xleader Banner Generator: https://xleadershr.github.io/xld_generatorslide_tool/')
    _bullet(doc, 'HTML5 Canvas API: https://developer.mozilla.org/vi/docs/Web/API/Canvas_API')
    _bullet(doc, 'Tiêu chuẩn WCAG 2.1 về độ tương phản: https://www.w3.org/WAI/WCAG21/Understanding/contrast-minimum.html')
    _bullet(doc, 'Kích thước ảnh mạng xã hội 2026: https://www.socialmediaexaminer.com/social-media-image-sizes/')

    _h2(doc, 'Danh sách kiểm tra — Triển khai công cụ sinh banner')

    _h3(doc, 'Thu thập thông tin thương hiệu')
    _bullet(doc, 'Logo định dạng PNG nền trong suốt (khuyến nghị dạng tròn)')
    _bullet(doc, 'Tên thương hiệu chính xác')
    _bullet(doc, 'Tagline hoặc slogan (nếu có)')
    _bullet(doc, 'Website hoặc tên miền')
    _bullet(doc, 'Mã hex màu chính (Primary)')
    _bullet(doc, 'Mã hex màu phụ (Accent)')

    _h3(doc, 'Thiết lập công cụ')
    _bullet(doc, 'Mở brand-customizer-v3.html bằng Chrome/Edge')
    _bullet(doc, 'Tải logo lên')
    _bullet(doc, 'Nhập đầy đủ thông tin thương hiệu')
    _bullet(doc, 'Chọn màu sắc chính xác theo mã hex')
    _bullet(doc, 'Chọn mục đích sử dụng và nhập nội dung mặc định')
    _bullet(doc, 'Xem trước banner generator đã tùy chỉnh')

    _h3(doc, 'Kiểm tra')
    _bullet(doc, 'Mở file banner tool đã tải bằng Chrome')
    _bullet(doc, 'Kiểm tra logo hiển thị đúng trên header')
    _bullet(doc, 'Kiểm tra màu sắc hiển thị đúng')
    _bullet(doc, 'Tạo một banner thử nghiệm và tải PNG')
    _bullet(doc, 'Mở file PNG kiểm tra chất lượng')

    _h3(doc, 'Triển khai')
    _bullet(doc, 'Upload lên GitHub Pages (hoặc gửi file cho đội)')
    _bullet(doc, 'Tạo bookmark trên Chrome cho đội marketing')
    _bullet(doc, 'Gửi hướng dẫn sử dụng ngắn gọn')


# ══════════════════════════════════════════════════════
#  HEADERS & FOOTERS
# ══════════════════════════════════════════════════════
def add_headers_footers(doc):
    for idx, section in enumerate(doc.sections):
        header = section.header
        header.is_linked_to_previous = False
        footer = section.footer
        footer.is_linked_to_previous = False

        if idx == 0:
            header.paragraphs[0].text = ''
            footer.paragraphs[0].text = ''
            continue

        hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        hp.paragraph_format.space_after = Pt(4)
        r = hp.add_run('LỘC ĐẶNG')
        _font(r, size=12, color=RED, bold=True)
        r = hp.add_run('  |  ')
        _font(r, size=10, color=GRAY)
        r = hp.add_run('Mini Tool Banner Generator')
        _font(r, size=10, color=GRAY)

        pPr = hp._element.get_or_add_pPr()
        pPr.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="4" w:color="D4AF37"/></w:pBdr>'))

        fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fp.paragraph_format.space_before = Pt(4)

        pPr_f = fp._element.get_or_add_pPr()
        pPr_f.append(parse_xml(f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="4" w:color="D4AF37"/></w:pBdr>'))

        r = fp.add_run('Trang ')
        _font(r, size=9, color=GRAY)

        fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
        run1 = fp.add_run()
        run1._element.append(fldChar1)
        instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
        run2 = fp.add_run()
        run2._element.append(instrText)
        fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
        run3 = fp.add_run()
        run3._element.append(fldChar2)

        r = fp.add_run('  |  ')
        _font(r, size=9, color=GRAY)
        r = fp.add_run('locdang.com')
        _font(r, size=9, color=GOLD)


# ══════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════
def main():
    output = '/Users/shimazu/Library/Mobile Documents/com~apple~CloudDocs/Documents/9. active/slide_generator/locdang_ebook_mini-tool-banner-generator_v4.docx'

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)

    add_cover(doc)
    add_toc(doc)
    add_foreword(doc)
    add_ch1(doc)
    add_ch2(doc)
    add_ch3(doc)
    add_ch4(doc)
    add_ch5(doc)
    add_ch6(doc)
    add_ch7(doc)
    add_appendix(doc)
    add_headers_footers(doc)

    doc.save(output)
    print(f'✅ Ebook v4 đã tạo thành công: {output}')

if __name__ == '__main__':
    main()
