"""dinh_dang.py - Định dạng Excel dùng chung cho mọi dạng bài."""

import io

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

FONT = "Arial"
XANH = Font(name=FONT, color="0000FF")              # ô nhập liệu (đề bài)
DEN = Font(name=FONT)                                # ô công thức
DAM = Font(name=FONT, bold=True)
NGHIENG = Font(name=FONT, italic=True)
TIEUDE = Font(name=FONT, bold=True, color="FFFFFF")
NEN_TIEUDE = PatternFill("solid", fgColor="1F4E78")
NEN_VANG = PatternFill("solid", fgColor="FFFF00")
VIEN = Border(*(Side(style="thin", color="999999"),) * 4)


def o_tieu_de(ws, hang, cot, chu):
    c = ws.cell(hang, cot, chu)
    c.font, c.fill, c.border = TIEUDE, NEN_TIEUDE, VIEN
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    return c


def ghi(ws, hang, cot, gia_tri, font=DEN, dinh_dang=None, nen=None, vien=True):
    c = ws.cell(hang, cot, gia_tri)
    c.font = font
    if dinh_dang:
        c.number_format = dinh_dang
    if nen:
        c.fill = nen
    if vien:
        c.border = VIEN
    return c


def luu_bytes(wb):
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def so(x, chu_so=2):
    """Định dạng số dễ đọc: 1,234.56 (bỏ phần lẻ nếu là số nguyên)."""
    if x is None:
        return "-"
    if abs(x - round(x)) < 1e-9:
        return f"{int(round(x)):,}"
    return f"{x:,.{chu_so}f}"
