"""
tai_chinh.py - Hai dạng bài tài chính phổ biến:
  A) VAY & TRẢ NỢ     : bang_tra_no(), giai_thich_tra_no(), tao_excel_tra_no()
  B) ĐÁNH GIÁ DỰ ÁN   : phan_tich_du_an(), giai_thich_du_an(), tao_excel_du_an()
"""

from openpyxl import Workbook
from openpyxl.styles import Font
from scipy.optimize import brentq

from dinh_dang import (DAM, DEN, FONT, NEN_VANG, NGHIENG, XANH, ghi, luu_bytes,
                       o_tieu_de, so)

NIEN_KIM = "Niên kim (trả đều gốc + lãi mỗi kỳ)"
GOC_DEU = "Gốc đều (gốc cố định, lãi giảm dần)"
TOI_DA_KY = 600


# =============================================================== A) VAY & TRẢ NỢ
def bang_tra_no(vay, lai_nam, so_nam, so_ky_nam, kieu):
    """lai_nam là phân số (0.08 = 8%). Trả về dict kết quả + bảng từng kỳ."""
    if vay <= 0:
        raise ValueError("Số tiền vay phải lớn hơn 0.")
    if lai_nam < 0:
        raise ValueError("Lãi suất không được âm.")
    if so_nam <= 0 or so_ky_nam <= 0:
        raise ValueError("Thời hạn và số kỳ trả mỗi năm phải lớn hơn 0.")
    n_float = so_nam * so_ky_nam
    n = int(round(n_float))
    if abs(n_float - n) > 1e-9 or n < 1:
        raise ValueError("Thời hạn × số kỳ/năm phải là số nguyên (ví dụ 5 năm × 12 kỳ = 60 kỳ).")
    if n > TOI_DA_KY:
        raise ValueError(f"Tối đa {TOI_DA_KY} kỳ trả nợ.")

    r = lai_nam / so_ky_nam
    if kieu == NIEN_KIM:
        tra = vay / n if r == 0 else vay * r / (1 - (1 + r) ** (-n))
    else:
        goc_moi_ky = vay / n

    bang, no = [], vay
    for ky in range(1, n + 1):
        lai = no * r
        if kieu == NIEN_KIM:
            goc, tong = tra - lai, tra
        else:
            goc, tong = goc_moi_ky, goc_moi_ky + lai
        no_cuoi = no - goc
        if ky == n or abs(no_cuoi) < 1e-8:
            no_cuoi = 0.0 if abs(no_cuoi) < 1e-6 else no_cuoi
        bang.append({"Kỳ": ky, "Nợ đầu kỳ": no, "Tiền lãi": lai, "Tiền gốc": goc,
                     "Tổng trả": tong, "Nợ cuối kỳ": no_cuoi})
        no = no_cuoi

    tong_tra = sum(b["Tổng trả"] for b in bang)
    return {
        "so_ky": n, "lai_ky": r, "kieu": kieu,
        "tra_moi_ky": bang[0]["Tổng trả"],
        "tra_ky_cuoi": bang[-1]["Tổng trả"],
        "tong_tra": tong_tra, "tong_lai": tong_tra - vay,
        "bang": bang,
    }


def giai_thich_tra_no(vay, lai_nam, so_ky_nam, kq):
    n, r = kq["so_ky"], kq["lai_ky"]
    d = ["**1. Cách hiểu đề**",
         f"Vay **{so(vay)}**, lãi suất **{lai_nam * 100:.2f}%/năm**, trả {so_ky_nam:g} kỳ mỗi năm "
         f"→ tổng **{n} kỳ**, lãi suất mỗi kỳ = {lai_nam * 100:.2f}% ÷ {so_ky_nam:g} = **{r * 100:.4f}%**.",
         "(Đề bài có thể quy ước cách tính lãi khác, hãy đối chiếu với đề của bạn.)", ""]
    d.append("**2. Kết quả**")
    if kq["kieu"] == NIEN_KIM:
        d += [f"- Số tiền trả mỗi kỳ (không đổi): **{so(kq['tra_moi_ky'])}**"]
    else:
        d += [f"- Kỳ đầu trả nhiều nhất: **{so(kq['tra_moi_ky'])}**; kỳ cuối trả ít nhất: **{so(kq['tra_ky_cuoi'])}**"]
    d += [f"- Tổng số tiền trả: **{so(kq['tong_tra'])}**",
          f"- Tổng tiền lãi phải trả: **{so(kq['tong_lai'])}**", ""]
    d.append("**3. Ý nghĩa**")
    if kq["kieu"] == NIEN_KIM:
        d.append("Mỗi kỳ trả một số tiền bằng nhau. Những kỳ đầu **phần lớn là tiền lãi** (vì nợ gốc còn lớn), "
                 "những kỳ sau **phần gốc tăng dần, phần lãi giảm dần**.")
        d += ["", "**4. Hàm Excel tương ứng** (r = lãi suất mỗi kỳ, n = số kỳ, PV = số tiền vay)",
              "- Tiền trả mỗi kỳ: `=-PMT(r, n, PV)`",
              "- Tiền lãi của kỳ k: `=-IPMT(r, k, n, PV)`",
              "- Tiền gốc của kỳ k: `=-PPMT(r, k, n, PV)`"]
    else:
        d.append("Mỗi kỳ trả **cùng một khoản gốc** (= tiền vay ÷ số kỳ) cộng với lãi tính trên dư nợ còn lại, "
                 "nên **tổng trả giảm dần theo thời gian** và tổng lãi thường thấp hơn niên kim.")
        d += ["", "**4. Công thức Excel**",
              "- Gốc mỗi kỳ: `=PV/n`", "- Lãi kỳ k: `=Nợ đầu kỳ * r`", "- Nợ cuối kỳ: `=Nợ đầu kỳ - Gốc`"]
    return "\n".join(d)


def tao_excel_tra_no(vay, lai_nam, so_nam, so_ky_nam, kieu, kq):
    n = kq["so_ky"]
    nien_kim = kieu == NIEN_KIM
    wb = Workbook()
    ws = wb.active
    ws.title = "KhauHao"
    ws["A1"] = "BẢNG TRẢ NỢ"
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    ghi(ws, 3, 1, "Số tiền vay", DAM);          ghi(ws, 3, 2, vay, XANH, "#,##0")
    ghi(ws, 4, 1, "Lãi suất năm", DAM);         ghi(ws, 4, 2, lai_nam, XANH, "0.00%")
    ghi(ws, 5, 1, "Thời hạn (năm)", DAM);       ghi(ws, 5, 2, so_nam, XANH, "0.##")
    ghi(ws, 6, 1, "Số kỳ trả mỗi năm", DAM);    ghi(ws, 6, 2, so_ky_nam, XANH, "0")
    ghi(ws, 7, 1, "Tổng số kỳ", DAM);           ghi(ws, 7, 2, "=B5*B6", DEN, "0")
    ghi(ws, 8, 1, "Lãi suất mỗi kỳ", DAM);      ghi(ws, 8, 2, "=B4/B6", DEN, "0.0000%")
    if nien_kim:
        ghi(ws, 9, 1, "Tiền trả mỗi kỳ", DAM)
        ghi(ws, 9, 2, "=-PMT(B8,B7,B3)", DAM, "#,##0.00", NEN_VANG)
    else:
        ghi(ws, 9, 1, "Gốc trả mỗi kỳ", DAM)
        ghi(ws, 9, 2, "=B3/B7", DAM, "#,##0.00", NEN_VANG)

    h = 11
    for j, t in enumerate(["Kỳ", "Nợ đầu kỳ", "Tiền lãi", "Tiền gốc", "Tổng trả", "Nợ cuối kỳ"], start=1):
        o_tieu_de(ws, h, j, t)
    for k in range(1, n + 1):
        r = h + k
        ghi(ws, r, 1, k, DEN, "0")
        ghi(ws, r, 2, "=$B$3" if k == 1 else f"=F{r - 1}", DEN, "#,##0.00")
        ghi(ws, r, 3, f"=B{r}*$B$8", DEN, "#,##0.00")
        if nien_kim:
            ghi(ws, r, 5, "=$B$9", DEN, "#,##0.00")
            ghi(ws, r, 4, f"=E{r}-C{r}", DEN, "#,##0.00")
        else:
            ghi(ws, r, 4, "=$B$9", DEN, "#,##0.00")
            ghi(ws, r, 5, f"=C{r}+D{r}", DEN, "#,##0.00")
        ghi(ws, r, 6, f"=B{r}-D{r}", DEN, "#,##0.00")
    r_tong = h + n + 1
    ghi(ws, r_tong, 1, "Tổng", DAM)
    for c, cl in ((3, "C"), (4, "D"), (5, "E")):
        ghi(ws, r_tong, c, f"=SUM({cl}{h + 1}:{cl}{h + n})", DAM, "#,##0.00", NEN_VANG)

    ws.cell(r_tong + 2, 1, "Chữ xanh = dữ liệu đề bài, bạn có thể sửa để tính phương án khác.").font = NGHIENG
    if nien_kim:
        ws.cell(r_tong + 3, 1,
                "Hàm tương đương: lãi kỳ k =-IPMT(B8,k,B7,B3); gốc kỳ k =-PPMT(B8,k,B7,B3).").font = NGHIENG
    ws.column_dimensions["A"].width = 22
    for c in "BCDEF":
        ws.column_dimensions[c].width = 18
    return luu_bytes(wb)


# ============================================================ B) ĐÁNH GIÁ DỰ ÁN
def _npv(lai, dong_tien):
    return sum(cf / (1 + lai) ** t for t, cf in enumerate(dong_tien))


def _hoan_von(dong_tien):
    """Thời gian hoàn vốn (năm), nội suy tuyến tính trong năm hoàn vốn. None nếu không hoàn vốn."""
    luy_ke = 0.0
    for t, cf in enumerate(dong_tien):
        truoc = luy_ke
        luy_ke += cf
        if luy_ke >= -1e-12 and t > 0:
            return (t - 1) + (-truoc) / cf if cf != 0 else float(t)
        if luy_ke >= -1e-12 and t == 0:
            return 0.0
    return None


def _irr(dong_tien):
    """IRR bằng cách dò tìm đổi dấu của NPV rồi giải chính xác. None nếu không tồn tại."""
    if not (min(dong_tien) < 0 < max(dong_tien)):
        return None
    luoi = [-0.99, -0.9, -0.7, -0.5, -0.3, -0.1, 0.0] + [i / 100 for i in range(1, 100)] + \
           [1 + i / 10 for i in range(0, 100)]
    prev_r, prev_v = luoi[0], _npv(luoi[0], dong_tien)
    for r in luoi[1:]:
        v = _npv(r, dong_tien)
        if prev_v == 0:
            return prev_r
        if prev_v * v < 0:
            return brentq(lambda x: _npv(x, dong_tien), prev_r, r, xtol=1e-12)
        prev_r, prev_v = r, v
    return None


def phan_tich_du_an(dong_tien, lai):
    """dong_tien: [năm 0, năm 1, ...]; lai là phân số (0.1 = 10%)."""
    if len(dong_tien) < 2:
        raise ValueError("Cần ít nhất dòng tiền năm 0 và năm 1.")
    if lai <= -1:
        raise ValueError("Tỷ suất chiết khấu phải lớn hơn -100%.")
    hs = [1 / (1 + lai) ** t for t in range(len(dong_tien))]
    pv = [cf * h for cf, h in zip(dong_tien, hs)]
    luy_ke, luy_ke_pv, a, b = [], [], 0.0, 0.0
    for cf, p in zip(dong_tien, pv):
        a, b = a + cf, b + p
        luy_ke.append(a)
        luy_ke_pv.append(b)
    doi_dau = sum(1 for i in range(1, len(dong_tien))
                  if dong_tien[i] * dong_tien[i - 1] < 0 and dong_tien[i - 1] != 0)
    von = -dong_tien[0] if dong_tien[0] < 0 else None
    return {
        "npv": sum(pv), "irr": _irr(dong_tien),
        "pi": (sum(pv[1:]) / von) if von else None,
        "hoan_von": _hoan_von(dong_tien),
        "hoan_von_chiet_khau": _hoan_von(pv),
        "he_so": hs, "pv": pv, "luy_ke": luy_ke, "luy_ke_pv": luy_ke_pv,
        "so_lan_doi_dau": doi_dau,
    }


def giai_thich_du_an(dong_tien, lai, kq):
    d = ["**1. Cách hiểu đề**",
         f"Dự án có dòng tiền từ năm 0 đến năm {len(dong_tien) - 1}, tỷ suất chiết khấu **{lai * 100:.2f}%/năm**. "
         "Mỗi dòng tiền được quy về hiện tại bằng cách chia cho (1 + r)^t.", "",
         "**2. Kết quả**",
         f"- **NPV** (giá trị hiện tại ròng) = **{so(kq['npv'])}**"]
    if kq["irr"] is not None:
        d.append(f"- **IRR** (tỷ suất hoàn vốn nội bộ) = **{kq['irr'] * 100:.2f}%**")
    else:
        d.append("- **IRR**: không xác định (dòng tiền không đổi dấu, hoặc không tìm được nghiệm)")
    if kq["pi"] is not None:
        d.append(f"- **PI** (chỉ số sinh lời) = **{kq['pi']:.3f}**")
    d.append("- Thời gian hoàn vốn: " + (f"**{kq['hoan_von']:.2f} năm**" if kq["hoan_von"] is not None
                                          else "**chưa hoàn vốn** trong thời gian dự án"))
    d.append("- Thời gian hoàn vốn có chiết khấu: " +
             (f"**{kq['hoan_von_chiet_khau']:.2f} năm**" if kq["hoan_von_chiet_khau"] is not None
              else "**chưa hoàn vốn** trong thời gian dự án"))
    d += ["", "**3. Nhận xét**"]
    if kq["npv"] > 0:
        d.append(f"NPV > 0 → dự án **tạo ra giá trị**, nên **chấp nhận** theo tiêu chí NPV.")
    elif kq["npv"] < 0:
        d.append("NPV < 0 → dự án **làm giảm giá trị**, nên **không nên chấp nhận** theo tiêu chí NPV.")
    else:
        d.append("NPV = 0 → dự án vừa đủ hoàn vốn theo tỷ suất yêu cầu, lựa chọn trung lập.")
    if kq["irr"] is not None:
        so_sanh = "lớn hơn" if kq["irr"] > lai else "nhỏ hơn"
        d.append(f"IRR {so_sanh} tỷ suất yêu cầu ({lai * 100:.2f}%), cùng kết luận với NPV "
                 "(với dự án có dòng tiền thông thường).")
    if kq["so_lan_doi_dau"] > 1:
        d.append("⚠️ Dòng tiền **đổi dấu nhiều lần** nên có thể tồn tại nhiều IRR; hãy ưu tiên dùng NPV.")
    d += ["", "**4. Hàm Excel tương ứng**",
          "- NPV: `=NPV(r, dòng tiền năm 1..n) + dòng tiền năm 0` (hàm NPV của Excel mặc định coi dòng tiền "
          "đầu tiên ở **cuối năm 1**, nên phải cộng riêng năm 0)",
          "- IRR: `=IRR(dòng tiền năm 0..n)`"]
    return "\n".join(d)


def tao_excel_du_an(dong_tien, lai, kq):
    n = len(dong_tien) - 1
    wb = Workbook()
    ws = wb.active
    ws.title = "DuAn"
    ws["A1"] = "ĐÁNH GIÁ DỰ ÁN ĐẦU TƯ"
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    ghi(ws, 3, 1, "Tỷ suất chiết khấu", DAM)
    ghi(ws, 3, 2, lai, XANH, "0.00%")

    h = 5
    for j, t in enumerate(["Năm", "Dòng tiền", "Hệ số chiết khấu", "Giá trị hiện tại",
                           "Dòng tiền lũy kế", "PV lũy kế"], start=1):
        o_tieu_de(ws, h, j, t)
    r0, rn = h + 1, h + 1 + n
    for t, cf in enumerate(dong_tien):
        r = r0 + t
        ghi(ws, r, 1, t, DEN, "0")
        ghi(ws, r, 2, cf, XANH, "#,##0.00")
        ghi(ws, r, 3, f"=1/(1+$B$3)^A{r}", DEN, "0.0000")
        ghi(ws, r, 4, f"=B{r}*C{r}", DEN, "#,##0.00")
        ghi(ws, r, 5, f"=B{r}" if t == 0 else f"=E{r - 1}+B{r}", DEN, "#,##0.00")
        ghi(ws, r, 6, f"=D{r}" if t == 0 else f"=F{r - 1}+D{r}", DEN, "#,##0.00")

    r = rn + 2
    ghi(ws, r, 1, "NPV (cộng các PV)", DAM);     ghi(ws, r, 2, f"=SUM(D{r0}:D{rn})", DAM, "#,##0.00", NEN_VANG)
    ghi(ws, r + 1, 1, "NPV (hàm NPV)", DAM)
    ghi(ws, r + 1, 2, f"=NPV(B3,B{r0 + 1}:B{rn})+B{r0}", DAM, "#,##0.00", NEN_VANG)
    ghi(ws, r + 2, 1, "IRR", DAM)
    ghi(ws, r + 2, 2, f'=IFERROR(IRR(B{r0}:B{rn}),"Không xác định")', DAM, "0.00%", NEN_VANG)
    ghi(ws, r + 3, 1, "PI", DAM)
    ghi(ws, r + 3, 2, f'=IF(B{r0}<0,SUM(D{r0 + 1}:D{rn})/-B{r0},"Không áp dụng")', DAM, "0.000", NEN_VANG)
    ws.cell(r + 5, 1, "Hoàn vốn: năm đầu tiên cột 'Dòng tiền lũy kế' (hoặc 'PV lũy kế') chuyển từ âm sang dương.").font = NGHIENG
    ws.cell(r + 6, 1, "Chữ xanh = dữ liệu đề bài, bạn có thể sửa để thử phương án khác.").font = NGHIENG
    ws.column_dimensions["A"].width = 24
    for c in "BCDEF":
        ws.column_dimensions[c].width = 20
    return luu_bytes(wb)
