#!/usr/bin/env python3
"""Bảng theo dõi thanh toán theo đợt: thu hồi tạm ứng, giữ lại, lũy kế.

python bang_thanh_toan.py dot.csv --gia-hd 20000000000 --tam-ung 3000000000 --giu-lai 5 --von cong -o thanh_toan.xlsx
Cột: dot, gia_tri   (giá trị nghiệm thu TRONG đợt, cùng cơ sở thuế với giá hợp đồng)

Thu hồi tạm ứng tuyến tính theo lũy kế nghiệm thu, hết khi lũy kế đạt --moc-thu-hoi % giá hợp đồng.
Trừ theo tỷ lệ mỗi đợt: --thu-hoi-pct 40 --thu-hoi-tu-dot 2. Cách khác thì dùng cột tùy chọn thu_hoi (số tiền từng đợt).
"""
import argparse

from openpyxl import Workbook

from xlsx_chung import (NEN_CANH_BAO, NEN_NHAP, NEN_NHOM, TIEN, LoiDuLieu, an_toan, chay, chu, doc_bang,
                        ghi_hang, hang_tieu_de, luu, so, tieu_de, trang_in)

TY = 1_000_000_000


def tam_ung_toi_thieu(gia):
    """% tối thiểu, hợp đồng THI CÔNG, đầu tư công/PPP - Điều 12 Nghị định 210/2026/NĐ-CP."""
    return 10 if gia > 50 * TY else 15 if gia >= 10 * TY else 20


def kiem_tra(gia, tam_ung, moc, von, bao_lanh):
    cb = []
    if von == "cong":
        pt = tam_ung / gia * 100
        if pt > 30:
            cb.append(f"Tạm ứng {pt:.1f}% vượt 30% giá hợp đồng: cần người quyết định đầu tư cho phép")
        if 0 < pt < tam_ung_toi_thieu(gia):
            cb.append(f"Tạm ứng {pt:.1f}% thấp hơn mức tối thiểu {tam_ung_toi_thieu(gia)}% của hợp đồng thi công cỡ này")
        if tam_ung > TY and not bao_lanh:
            cb.append("Tạm ứng trên 1 tỷ đồng: bắt buộc có bảo lãnh tạm ứng (thêm --co-bao-lanh nếu đã có)")
        if moc > 80:
            cb.append(f"Mốc thu hồi hết {moc}% vượt mốc 80% giá hợp đồng")
    return cb


def theo_ty_le(tam_ung, pct, tu_dot, gia_tri):
    """Mỗi đợt từ tu_dot trừ pct % giá trị đợt, đến khi hết tạm ứng."""
    kq, con = [], tam_ung
    for i, gt in enumerate(gia_tri, 1):
        x = min(round(gt * pct / 100), con) if i >= tu_dot else 0
        kq.append(x)
        con -= x
    return kq


def tinh(gia, tam_ung, giu_lai, moc, cac_dot):
    """cac_dot: [(tên, giá trị, thu hồi chỉ định | None)] -> list dict."""
    kq, lk, lk_th = [], 0.0, 0.0
    for ten, gt, chi_dinh in cac_dot:
        lk += gt
        if chi_dinh is None:
            th = max(0, round(min(tam_ung, tam_ung * lk / (gia * moc / 100))) - lk_th)
        else:
            th = chi_dinh
        lk_th += th
        gl = round(gt * giu_lai / 100)
        kq.append({"dot": ten, "gt": gt, "lk": lk, "thu_hoi": th, "lk_th": lk_th, "giu_lai": gl, "de_nghi": gt - th - gl})
    return kq


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("bang")
    p.add_argument("--gia-hd", type=float, required=True)
    p.add_argument("--tam-ung", type=float, required=True, help="số tiền đã tạm ứng (0 nếu không)")
    p.add_argument("--giu-lai", type=float, required=True, help="%% giữ lại mỗi đợt theo hợp đồng (0 nếu không)")
    p.add_argument("--moc-thu-hoi", type=float, default=80, help="%% giá hợp đồng mà tại đó thu hồi hết tạm ứng")
    p.add_argument("--thu-hoi-pct", type=float, help="%% giá trị mỗi đợt dùng để trừ tạm ứng")
    p.add_argument("--thu-hoi-tu-dot", type=int, default=1, help="bắt đầu trừ từ đợt thứ mấy")
    p.add_argument("--von", choices=["cong", "khac"], required=True, help="cong = đầu tư công/PPP")
    p.add_argument("--co-bao-lanh", action="store_true")
    p.add_argument("-o", "--ra", default="thanh_toan.xlsx")
    a = p.parse_args()
    if a.gia_hd <= 0 or a.tam_ung < 0 or a.tam_ung > a.gia_hd or not 0 < a.moc_thu_hoi <= 100 or not 0 <= a.giu_lai < 100:
        p.error("giá hợp đồng, tạm ứng, mốc thu hồi hoặc tỷ lệ giữ lại không hợp lệ")
    if a.thu_hoi_pct is not None and not 0 < a.thu_hoi_pct <= 100:
        p.error("--thu-hoi-pct phải trong 0-100")

    dot = [(chu(d, "dot"), so(d, "gia_tri"), so(d, "thu_hoi") if chu(d, "thu_hoi") else None)
           for d in doc_bang(a.bang, ["dot", "gia_tri"])]
    if len({x[2] is None for x in dot}) > 1:
        raise LoiDuLieu("Cột thu_hoi phải điền cho mọi đợt hoặc để trống hết")
    if a.thu_hoi_pct is not None:
        if dot[0][2] is not None:
            raise LoiDuLieu("Chỉ dùng một cách: cột thu_hoi hoặc --thu-hoi-pct")
        dot = [(t, g, x) for (t, g, _), x in zip(dot, theo_ty_le(a.tam_ung, a.thu_hoi_pct, a.thu_hoi_tu_dot, [x[1] for x in dot]))]
    tuyen_tinh = dot[0][2] is None
    kq = tinh(a.gia_hd, a.tam_ung, a.giu_lai, a.moc_thu_hoi, dot)
    cb = kiem_tra(a.gia_hd, a.tam_ung, a.moc_thu_hoi, a.von, a.co_bao_lanh)
    if kq[-1]["lk"] > a.gia_hd:
        cb.append("Lũy kế nghiệm thu vượt giá hợp đồng: cần phụ lục hoặc điều chỉnh trước khi thanh toán phần vượt")
    if kq[-1]["lk_th"] > a.tam_ung + 1:
        cb.append("Thu hồi vượt số đã tạm ứng")
    if a.von == "cong" and kq[-1]["lk"] >= a.gia_hd * a.moc_thu_hoi / 100 and kq[-1]["lk_th"] < a.tam_ung - 1:
        cb.append(f"Đã qua mốc {a.moc_thu_hoi:g}% mà chưa thu hồi hết tạm ứng")
    if a.von == "khac" and kq[-1]["lk"] >= a.gia_hd and kq[-1]["lk_th"] < a.tam_ung - 1:
        cb.append(f"Nghiệm thu hết giá hợp đồng mà còn {a.tam_ung - kq[-1]['lk_th']:,.0f} tạm ứng chưa thu hồi; cần chốt cách trừ")
    cb += [f"Đợt {k['dot']}: giá trị đề nghị âm" for k in kq if k["de_nghi"] < 0]

    wb = Workbook()
    ws = wb.active
    ws.title = "Thanh toán"
    tieu_de(ws, "BẢNG THEO DÕI THANH TOÁN HỢP ĐỒNG", 9)
    for i, (t, v, f) in enumerate([("Giá hợp đồng", a.gia_hd, TIEN), ("Đã tạm ứng", a.tam_ung, TIEN),
                                   ("Giữ lại mỗi đợt (%)", a.giu_lai, "0.##"), ("Thu hồi hết tại (% giá HĐ)", a.moc_thu_hoi, "0.##") if tuyen_tinh
                                   else (f"Trừ mỗi đợt từ đợt {a.thu_hoi_tu_dot} (%)", a.thu_hoi_pct, "0.##") if a.thu_hoi_pct
                                   else ("Thu hồi", "Theo số ấn định", "@")], 3):
        ghi_hang(ws, i, [t, v], {2: f})
        ws.cell(i, 2).fill = NEN_NHAP
    hang_tieu_de(ws, 8, ["Đợt", "Giá trị nghiệm thu", "Lũy kế nghiệm thu", "% giá HĐ", "Thu hồi tạm ứng", "Tạm ứng còn lại",
                         "Giữ lại", "Đề nghị thanh toán", "Lũy kế đề nghị"], [28, 20, 20, 10, 19, 19, 17, 20, 20])
    for i, (ten, gt, chi_dinh) in enumerate(dot, 9):
        if a.thu_hoi_pct is not None:
            th = f"=MIN(ROUND(B{i}*$B$6/100,0),$B$4-SUM(E$8:E{i - 1}))" if i - 8 >= a.thu_hoi_tu_dot else 0
        else:
            th = chi_dinh if chi_dinh is not None else f"=MAX(0,ROUND(MIN($B$4,$B$4*C{i}/($B$3*$B$6/100)),0)-SUM(E$8:E{i - 1}))"
        ghi_hang(ws, i, [an_toan(ten), gt, f"=SUM(B$9:B{i})", f"=C{i}/$B$3", th, f"=$B$4-SUM(E$9:E{i})",
                         f"=ROUND(B{i}*$B$5/100,0)", f"=B{i}-E{i}-G{i}", f"=SUM(H$9:H{i})"],
                 {k: TIEN for k in (2, 3, 5, 6, 7, 8, 9)} | {4: "0.0%"})
    c = 8 + len(dot)
    ghi_hang(ws, c + 1, ["Cộng"] + [f"=SUM({x}9:{x}{c})" if x in "BEGH" else None for x in "BCDEFGHI"],
             {k: TIEN for k in (2, 5, 7, 8)}, dam=True, nen=NEN_NHOM)
    for i, t in enumerate(cb, c + 3):
        ws.cell(i, 1, "Cảnh báo: " + t).fill = NEN_CANH_BAO
    trang_in(ws)
    luu(wb, a.ra)

    print(f"Đã ghi {a.ra}")
    for k in kq:
        print(f"  {k['dot']}: nghiệm thu {k['gt']:,.0f} | thu hồi {k['thu_hoi']:,.0f} | giữ lại {k['giu_lai']:,.0f} | đề nghị {k['de_nghi']:,.0f}")
    print(f"  Tạm ứng còn phải thu hồi: {a.tam_ung - kq[-1]['lk_th']:,.0f}")
    for t in cb:
        print("CẢNH BÁO:", t)


if __name__ == "__main__":
    chay(main)
