"""
hoa_von.py - Dạng bài PHÂN TÍCH HÒA VỐN (chi phí - khối lượng - lợi nhuận).
"""

from openpyxl import Workbook
from openpyxl.styles import Font

from dinh_dang import DAM, DEN, FONT, NEN_VANG, NGHIENG, XANH, ghi, luu_bytes, o_tieu_de, so


def phan_tich_hoa_von(gia, bien_phi, dinh_phi, san_luong, loi_nhuan_muc_tieu=0.0):
    if gia <= 0:
        raise ValueError("Giá bán phải lớn hơn 0.")
    if bien_phi < 0 or dinh_phi < 0 or san_luong < 0:
        raise ValueError("Biến phí, định phí và sản lượng không được âm.")
    if gia <= bien_phi:
        raise ValueError("Giá bán phải lớn hơn biến phí/đơn vị, nếu không sẽ không bao giờ hòa vốn.")

    lai_gop = gia - bien_phi
    q_hv = dinh_phi / lai_gop
    loi_nhuan = lai_gop * san_luong - dinh_phi
    kq = {
        "lai_gop_don_vi": lai_gop,
        "ty_le_lai_gop": lai_gop / gia,
        "san_luong_hoa_von": q_hv,
        "doanh_thu_hoa_von": q_hv * gia,
        "loi_nhuan": loi_nhuan,
        "bien_an_toan_don_vi": san_luong - q_hv,
        "bien_an_toan_ty_le": (san_luong - q_hv) / san_luong if san_luong > 0 else None,
        "don_bay_hoat_dong": (lai_gop * san_luong / loi_nhuan) if loi_nhuan > 1e-9 else None,
        "san_luong_muc_tieu": (dinh_phi + loi_nhuan_muc_tieu) / lai_gop if loi_nhuan_muc_tieu else None,
    }
    q_max = max(2 * q_hv, san_luong, 1)
    buoc = max(1, -(-q_max // 10))              # làm tròn lên
    bang = []
    for k in range(11):
        q = k * buoc
        bang.append({"Sản lượng": q, "Doanh thu": gia * q, "Tổng chi phí": dinh_phi + bien_phi * q,
                     "Lợi nhuận": gia * q - dinh_phi - bien_phi * q})
    kq["bang"] = bang
    return kq


def giai_thich_hoa_von(gia, bien_phi, dinh_phi, san_luong, loi_nhuan_muc_tieu, kq):
    d = ["**1. Cách hiểu đề**",
         f"Giá bán {so(gia)}/đơn vị, biến phí {so(bien_phi)}/đơn vị, định phí {so(dinh_phi)}. "
         "Mỗi đơn vị bán thêm đóng góp một phần (lãi gộp) để bù đắp định phí; khi đã bù đủ thì bắt đầu có lãi.", "",
         "**2. Kết quả**",
         f"- Lãi gộp đơn vị = {so(gia)} − {so(bien_phi)} = **{so(kq['lai_gop_don_vi'])}** "
         f"(tỷ lệ lãi gộp {kq['ty_le_lai_gop'] * 100:.1f}%)",
         f"- **Sản lượng hòa vốn** = định phí ÷ lãi gộp đơn vị = **{so(kq['san_luong_hoa_von'])}** đơn vị",
         f"- **Doanh thu hòa vốn** = **{so(kq['doanh_thu_hoa_von'])}**",
         f"- Lợi nhuận tại sản lượng {so(san_luong)}: **{so(kq['loi_nhuan'])}**"]
    if kq["bien_an_toan_ty_le"] is not None:
        if kq["bien_an_toan_don_vi"] >= 0:
            d.append(f"- **Biên an toàn** = {so(kq['bien_an_toan_don_vi'])} đơn vị "
                     f"(**{kq['bien_an_toan_ty_le'] * 100:.1f}%** sản lượng dự kiến): sản lượng có thể giảm "
                     "tối đa chừng đó trước khi bị lỗ.")
        else:
            d.append(f"- Sản lượng dự kiến **thấp hơn** điểm hòa vốn {so(-kq['bien_an_toan_don_vi'])} đơn vị → đang **lỗ**.")
    if kq["don_bay_hoat_dong"] is not None:
        d.append(f"- **Độ lớn đòn bẩy hoạt động (DOL)** = lãi gộp ÷ lợi nhuận = **{kq['don_bay_hoat_dong']:.2f}**: "
                 f"doanh thu tăng 1% thì lợi nhuận tăng khoảng {kq['don_bay_hoat_dong']:.2f}%.")
    if kq["san_luong_muc_tieu"] is not None:
        d.append(f"- Để đạt lợi nhuận mục tiêu {so(loi_nhuan_muc_tieu)}: cần bán **{so(kq['san_luong_muc_tieu'])}** "
                 "đơn vị (= (định phí + lợi nhuận mục tiêu) ÷ lãi gộp đơn vị).")
    d += ["", "**3. Công thức Excel**",
          "- Lãi gộp đơn vị: `=Giá - Biến phí`", "- Sản lượng hòa vốn: `=Định phí / Lãi gộp đơn vị`",
          "- Lợi nhuận: `=Lãi gộp đơn vị * Sản lượng - Định phí`",
          "- Nếu đề bài hỏi theo kiểu Goal Seek: Data > What-If Analysis > Goal Seek, đặt ô Lợi nhuận = 0 "
          "bằng cách thay đổi ô Sản lượng."]
    return "\n".join(d)


def tao_excel_hoa_von(gia, bien_phi, dinh_phi, san_luong, loi_nhuan_muc_tieu, kq):
    wb = Workbook()
    ws = wb.active
    ws.title = "HoaVon"
    ws["A1"] = "PHÂN TÍCH HÒA VỐN"
    ws["A1"].font = Font(name=FONT, bold=True, size=14)

    nhap = [("Giá bán / đơn vị", gia), ("Biến phí / đơn vị", bien_phi), ("Định phí", dinh_phi),
            ("Sản lượng dự kiến", san_luong), ("Lợi nhuận mục tiêu (0 = không có)", loi_nhuan_muc_tieu)]
    for i, (ten, v) in enumerate(nhap):
        ghi(ws, 3 + i, 1, ten, DAM)
        ghi(ws, 3 + i, 2, v, XANH, "#,##0.00")
    # B3 giá, B4 biến phí, B5 định phí, B6 sản lượng, B7 LN mục tiêu
    ket_qua = [
        ("Lãi gộp / đơn vị", "=B3-B4", "#,##0.00"),                                   # B9
        ("Tỷ lệ lãi gộp", "=B9/B3", "0.0%"),                                          # B10
        ("Sản lượng hòa vốn", "=B5/B9", "#,##0.00"),                                  # B11
        ("Doanh thu hòa vốn", "=B11*B3", "#,##0.00"),                                 # B12
        ("Lợi nhuận tại sản lượng dự kiến", "=B9*B6-B5", "#,##0.00"),                 # B13
        ("Biên an toàn (đơn vị)", "=B6-B11", "#,##0.00"),                             # B14
        ("Biên an toàn (%)", '=IF(B6>0,B14/B6,"Không áp dụng")', "0.0%"),             # B15
        ("Độ lớn đòn bẩy hoạt động (DOL)", '=IF(B13>0,B9*B6/B13,"Không áp dụng")', "0.00"),  # B16
        ("Sản lượng đạt lợi nhuận mục tiêu", '=IF(B7<>0,(B5+B7)/B9,"Không áp dụng")', "#,##0.00"),  # B17
    ]
    for i, (ten, ct, fmt) in enumerate(ket_qua):
        ghi(ws, 9 + i, 1, ten, DAM)
        ghi(ws, 9 + i, 2, ct, DAM, fmt, NEN_VANG)

    h = 20
    ghi(ws, h - 1, 1, "Bước nhảy sản lượng (bảng bên dưới)", DAM)
    ghi(ws, h - 1, 2, "=MAX(1,ROUNDUP(MAX(2*B11,B6,1)/10,0))", DEN, "0")
    for j, t in enumerate(["Sản lượng", "Doanh thu", "Tổng chi phí", "Lợi nhuận"], start=1):
        o_tieu_de(ws, h, j, t)
    for k in range(11):
        r = h + 1 + k
        ghi(ws, r, 1, 0 if k == 0 else f"=A{r - 1}+$B${h - 1}", DEN, "#,##0")
        ghi(ws, r, 2, f"=A{r}*$B$3", DEN, "#,##0.00")
        ghi(ws, r, 3, f"=$B$5+$B$4*A{r}", DEN, "#,##0.00")
        ghi(ws, r, 4, f"=B{r}-C{r}", DEN, "#,##0.00")
    ws.cell(h + 13, 1, "Chữ xanh = dữ liệu đề bài, bạn có thể sửa để thử phương án khác.").font = NGHIENG
    ws.column_dimensions["A"].width = 40
    for c in "BCD":
        ws.column_dimensions[c].width = 18
    return luu_bytes(wb)
