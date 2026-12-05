"""
toi_uu.py - Dạng bài TỐI ƯU HÓA (Solver): max/min, ràng buộc <= >= =, biến nguyên, cận biến.

  doc_bai_toan_lp()   : chuyển bảng nhập trên web thành dữ liệu bài toán
  giai_thich_lp()     : lời giải thích bằng tiếng Việt
  tao_excel_lp()      : file Excel có mô hình (công thức) + hướng dẫn thiết lập Solver
"""

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter as L

from dinh_dang import (DAM, DEN, FONT, NEN_VANG, NGHIENG, XANH, ghi, luu_bytes,
                       o_tieu_de, so)

COT_TEN, COT_HS, COT_NGUYEN = "Tên biến", "Hệ số mục tiêu", "Số nguyên?"
COT_DUOI, COT_TREN = "Cận dưới", "Cận trên (trống = không giới hạn)"
COT_TEN_RB, COT_DAU, COT_VE_PHAI = "Tên ràng buộc", "Dấu", "Vế phải"


def ten_cot_he_so(i):
    return f"Hệ số biến {i + 1}"


# ---------------------------------------------------------------- ĐỌC ĐỀ BÀI
def doc_bai_toan_lp(sense_text, bien_df, rb_df):
    """Chuyển 2 bảng nhập thành (sense, bien, muc_tieu, rang_buoc). Lỗi nhập → ValueError."""
    n = len(bien_df)
    ten = []
    for i, v in enumerate(bien_df[COT_TEN]):
        t = str(v).strip() if pd.notna(v) and str(v).strip() else f"x{i + 1}"
        ten.append(t)
    if len(set(ten)) < n:
        raise ValueError("Tên các biến đang bị trùng nhau. Hãy đặt tên khác nhau.")

    hs = pd.to_numeric(bien_df[COT_HS], errors="coerce")
    if hs.isna().any():
        raise ValueError("Cột 'Hệ số mục tiêu' có ô trống hoặc không phải số.")

    bien = []
    for i in range(n):
        duoi = pd.to_numeric(bien_df[COT_DUOI].iloc[i], errors="coerce")
        tren = pd.to_numeric(bien_df[COT_TREN].iloc[i], errors="coerce")
        bien.append({
            "name": ten[i],
            "lower": 0.0 if pd.isna(duoi) else float(duoi),
            "upper": None if pd.isna(tren) else float(tren),
            "integer": bool(bien_df[COT_NGUYEN].iloc[i]),
        })
        if bien[-1]["upper"] is not None and bien[-1]["upper"] < bien[-1]["lower"]:
            raise ValueError(f"Biến '{ten[i]}' có cận trên nhỏ hơn cận dưới.")

    rang_buoc = []
    for j in range(len(rb_df)):
        he_so = []
        for i in range(n):
            v = pd.to_numeric(rb_df[ten_cot_he_so(i)].iloc[j], errors="coerce")
            he_so.append(0.0 if pd.isna(v) else float(v))      # ô trống = 0
        dau = rb_df[COT_DAU].iloc[j]
        if dau not in ("<=", ">=", "="):
            raise ValueError(f"Ràng buộc số {j + 1}: hãy chọn dấu <=, >= hoặc =.")
        ve_phai = pd.to_numeric(rb_df[COT_VE_PHAI].iloc[j], errors="coerce")
        if pd.isna(ve_phai):
            raise ValueError(f"Ràng buộc số {j + 1}: 'Vế phải' đang trống.")
        t = rb_df[COT_TEN_RB].iloc[j]
        rang_buoc.append({
            "name": str(t).strip() if pd.notna(t) and str(t).strip() else f"Ràng buộc {j + 1}",
            "coefficients": he_so,
            "operator": dau,
            "rhs": float(ve_phai),
        })

    sense = "max" if sense_text.lower().startswith("tối đa") else "min"
    return sense, bien, [float(v) for v in hs], rang_buoc


# ---------------------------------------------------------------- GIẢI THÍCH
def giai_thich_lp(sense, bien, kq):
    """Lời giải thích cho kết quả của optimizer.giai_toi_uu()."""
    if kq["status"] == "infeasible":
        return ("Bài toán **vô nghiệm**: không có phương án nào thỏa mãn đồng thời mọi ràng buộc. "
                "Hãy kiểm tra lại dấu (≤/≥) và vế phải, đặc biệt là các ràng buộc 'tối thiểu' "
                "có đang mâu thuẫn với các ràng buộc 'tối đa' không.")
    if kq["status"] == "unbounded":
        return ("Bài toán **không giới hạn**: mục tiêu có thể tốt lên mãi mà không bị chặn. "
                "Thường do thiếu một ràng buộc, hoặc nhập nhầm dấu/hệ số. Hãy kiểm tra lại đề.")
    if kq["status"] != "optimal":
        return f"Không giải được bài toán: {kq.get('message', '')}"

    muc_tieu = "tối đa hóa" if sense == "max" else "tối thiểu hóa"
    ten_bien = ", ".join(v["name"] for v in bien)
    d = []
    d.append("**1. Bài toán đang hỏi gì?**")
    d.append(f"Cần chọn giá trị cho các biến quyết định ({ten_bien}) sao cho hàm mục tiêu "
             f"**{muc_tieu}** mà vẫn thỏa mãn mọi ràng buộc.")
    d.append("")
    d.append("**2. Kết quả**")
    for v in kq["variables"]:
        d.append(f"- {v['name']} = **{so(v['value'])}**")
    d.append(f"- Giá trị hàm mục tiêu {'lớn nhất' if sense == 'max' else 'nhỏ nhất'}: "
             f"**{so(kq['objective_value'])}**")

    d.append("")
    d.append("**3. Ràng buộc nào đang 'chặt'?**")
    for c in kq["constraints"]:
        if c["binding"]:
            y = {"<=": "đã dùng hết giới hạn", ">=": "vừa đúng mức tối thiểu yêu cầu",
                 "=": "luôn được thỏa (ràng buộc đẳng thức)"}[c["operator"]]
            d.append(f"- **{c['name']}**: {so(c['activity'])} {c['operator']} {so(c['rhs'])} → {y}.")
        else:
            y = ("còn dư " if c["operator"] == "<=" else "vượt mức yêu cầu ") + so(abs(c["slack"]))
            d.append(f"- {c['name']}: {so(c['activity'])} {c['operator']} {so(c['rhs'])} → {y}, "
                     "chưa phải điểm nghẽn.")

    co_gia_an = [c for c in kq["constraints"]
                 if c["shadow_price"] is not None and abs(c["shadow_price"]) > 1e-9]
    if co_gia_an:
        d.append("")
        d.append("**4. Giá ẩn (shadow price)**")
        for c in co_gia_an:
            g = c["shadow_price"]
            huong = "tăng" if g > 0 else "giảm"
            d.append(f"- **{c['name']}**: nếu vế phải tăng thêm 1 đơn vị thì giá trị mục tiêu "
                     f"{huong} khoảng **{so(abs(g))}** (chỉ đúng trong một khoảng thay đổi nhỏ của vế phải).")

    xau = []
    for v in kq["variables"]:
        rc = v["reduced_cost"]
        if rc is not None and abs(rc) > 1e-9 and abs(v["value"]) < 1e-9:
            xau.append(f"- **{v['name']} = 0**: nếu ép biến này tăng thêm 1 đơn vị, "
                       f"giá trị mục tiêu thay đổi {rc:+,.2f}, tức là làm kết quả **xấu đi** "
                       "nên phương án tối ưu không dùng biến này (đây là 'chi phí quy giảm').")
    if xau:
        d.append("")
        d.append("**5. Vì sao có biến bằng 0?**")
        d.extend(xau)

    if "note" in kq:
        d.append("")
        d.append(f"*Lưu ý: {kq['note']}*")
    return "\n".join(d)


# ---------------------------------------------------------------- FILE EXCEL
def tao_excel_lp(sense, bien, muc_tieu, rang_buoc, kq):
    """File Excel: sheet MoHinh (công thức) + sheet HuongDanSolver. Trả về bytes."""
    if kq["status"] != "optimal":
        raise ValueError("Chưa có nghiệm tối ưu để tạo file.")
    n, m = len(bien), len(rang_buoc)

    wb = Workbook()
    ws = wb.active
    ws.title = "MoHinh"
    ws["A1"] = "MÔ HÌNH TỐI ƯU HÓA"
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    ws["A2"] = ("Chữ xanh = dữ liệu đề bài. Hàng 'Giá trị biến' đang chứa nghiệm tối ưu; "
                "muốn luyện tập hãy xóa về 0 rồi chạy Solver theo sheet HuongDanSolver.")
    ws["A2"].font = NGHIENG

    h = 4
    r_bien, r_hs = h + 1, h + 2
    r_rb1 = h + 3
    r_rbn = r_rb1 + m - 1
    r_mt = r_rbn + 2
    r_duoi, r_tren = r_mt + 2, r_mt + 3
    c1, cn = 2, n + 1                 # cột biến đầu / cuối
    c_vt, c_dau, c_vp, c_du = n + 2, n + 3, n + 4, n + 5

    o_tieu_de(ws, h, 1, "")
    for i, v in enumerate(bien):
        o_tieu_de(ws, h, c1 + i, v["name"])
    for c, t in zip((c_vt, c_dau, c_vp, c_du), ("Vế trái", "Dấu", "Vế phải", "Chênh lệch")):
        o_tieu_de(ws, h, c, t)

    ghi(ws, r_bien, 1, "Giá trị biến", DAM)
    ghi(ws, r_hs, 1, "Hệ số mục tiêu", DAM)
    for i, v in enumerate(bien):
        ghi(ws, r_bien, c1 + i, kq["variables"][i]["value"], DAM, "#,##0.##", NEN_VANG)
        ghi(ws, r_hs, c1 + i, muc_tieu[i], XANH, "#,##0.##")

    vung_bien = f"${L(c1)}${r_bien}:${L(cn)}${r_bien}"
    for j, rb in enumerate(rang_buoc):
        r = r_rb1 + j
        ghi(ws, r, 1, rb["name"], DEN)
        for i in range(n):
            ghi(ws, r, c1 + i, rb["coefficients"][i], XANH, "#,##0.##")
        ghi(ws, r, c_vt, f"=SUMPRODUCT({vung_bien},{L(c1)}{r}:{L(cn)}{r})", DEN, "#,##0.##")
        ghi(ws, r, c_dau, rb["operator"], DEN)
        ghi(ws, r, c_vp, rb["rhs"], XANH, "#,##0.##")
        if rb["operator"] == "<=":
            cong_thuc = f"={L(c_vp)}{r}-{L(c_vt)}{r}"
        else:
            cong_thuc = f"={L(c_vt)}{r}-{L(c_vp)}{r}"
        ghi(ws, r, c_du, cong_thuc, DEN, "#,##0.##")
        ws.cell(r, c_dau).alignment = Alignment(horizontal="center")

    ten_mt = "GIÁ TRỊ MỤC TIÊU (Max)" if sense == "max" else "GIÁ TRỊ MỤC TIÊU (Min)"
    ghi(ws, r_mt, 1, ten_mt, DAM)
    ghi(ws, r_mt, 2, f"=SUMPRODUCT({vung_bien},{L(c1)}{r_hs}:{L(cn)}{r_hs})",
        DAM, "#,##0.##", NEN_VANG)

    ghi(ws, r_duoi, 1, "Cận dưới", DAM)
    ghi(ws, r_tren, 1, "Cận trên (trống = không giới hạn)", DAM)
    for i, v in enumerate(bien):
        ghi(ws, r_duoi, c1 + i, v["lower"], XANH, "#,##0.##")
        ghi(ws, r_tren, c1 + i, v["upper"], XANH, "#,##0.##")

    ws.column_dimensions["A"].width = 32
    for c in range(2, c_du + 1):
        ws.column_dimensions[L(c)].width = 16
    ws.row_dimensions[h].height = 30

    # ---- hướng dẫn Solver
    hd = wb.create_sheet("HuongDanSolver")
    dong = [("CÁCH THIẾT LẬP SOLVER (sheet MoHinh)", None), ("", None),
            ("Bước 0", "Bật Solver: File > Options > Add-ins > Manage: Excel Add-ins > Go > tick 'Solver Add-in'. "
                       "Sau đó vào Data > Solver."),
            ("Bước 1", "Xóa hàng 'Giá trị biến' về 0 nếu muốn tự luyện tập."),
            ("Set Objective", f"$B${r_mt}"),
            ("To", "Max" if sense == "max" else "Min"),
            ("By Changing Variable Cells", vung_bien)]

    # gom các ràng buộc liền nhau cùng dấu thành một dòng
    nhom = []
    for j, rb in enumerate(rang_buoc):
        r = r_rb1 + j
        if nhom and nhom[-1][0] == rb["operator"] and nhom[-1][2] == r - 1:
            nhom[-1][2] = r
        else:
            nhom.append([rb["operator"], r, r])
    for k, (dau, ra, rb_) in enumerate(nhom):
        vt = f"${L(c_vt)}${ra}:${L(c_vt)}${rb_}" if ra != rb_ else f"${L(c_vt)}${ra}"
        vp = f"${L(c_vp)}${ra}:${L(c_vp)}${rb_}" if ra != rb_ else f"${L(c_vp)}${ra}"
        dong.append(("Subject to the Constraints" if k == 0 else "", f"{vt} {dau} {vp}"))

    if any(v["lower"] != 0 for v in bien):
        for i, v in enumerate(bien):
            if v["lower"] != 0:
                o = f"${L(c1 + i)}${r_bien}"
                dong.append(("Ràng buộc cận dưới", f"{o} >= ${L(c1 + i)}${r_duoi}"))
        co_duoi = " (các biến còn lại có cận dưới 0)"
    else:
        co_duoi = ""
    for i, v in enumerate(bien):
        if v["upper"] is not None:
            o = f"${L(c1 + i)}${r_bien}"
            dong.append(("Ràng buộc cận trên", f"{o} <= ${L(c1 + i)}${r_tren}"))
    if all(v["integer"] for v in bien):
        dong.append(("Ràng buộc số nguyên", f"{vung_bien} = int"))
    else:
        for i, v in enumerate(bien):
            if v["integer"]:
                dong.append(("Ràng buộc số nguyên", f"${L(c1 + i)}${r_bien} = int"))

    dong.append(("Tick", "'Make Unconstrained Variables Non-Negative'" + co_duoi))
    dong.append(("Select a Solving Method", "Simplex LP"))
    dong.append(("Cuối cùng", "Bấm Solve > Keep Solver Solution rồi đối chiếu với đáp án của website."))
    dong += [("", None), ("LỖI THƯỜNG GẶP", None),
             ("1", "Quên tick 'Make Unconstrained Variables Non-Negative' → Solver cho giá trị âm."),
             ("2", "Chọn nhầm Max/Min."),
             ("3", "Vế trái nhập số cứng thay vì công thức SUMPRODUCT → Solver không điều chỉnh được."),
             ("4", "Ràng buộc để sai chiều dấu (<= thay vì >=).")]
    for i, (a, b) in enumerate(dong, start=1):
        hd.cell(i, 1, a).font = DAM
        if b is not None:
            hd.cell(i, 2, b).font = DEN
            hd.cell(i, 2).alignment = Alignment(wrap_text=True, vertical="top")
    hd["A1"].font = Font(name=FONT, bold=True, size=13)
    hd.column_dimensions["A"].width = 32
    hd.column_dimensions["B"].width = 95
    return luu_bytes(wb)
