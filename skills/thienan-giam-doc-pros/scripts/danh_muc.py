#!/usr/bin/env python3
"""Đánh giá danh mục công trình: CPI, SPI, dự báo lãi khi hoàn thành.

python danh_muc.py cong_trinh.csv -o danh_muc.xlsx
Cột: cong_trinh, gia_hd, gia_von_kh, pct_kh, pct_tt, chi_phi_tt  (tùy chọn: uoc_con_lai, nghiem_thu, da_thu)
"""
import argparse

from openpyxl import Workbook
from openpyxl.styles import PatternFill

from xlsx_chung import (NEN_NHOM, TIEN, LoiDuLieu, an_toan, chay, chu, doc_bang, ghi_canh_bao, ghi_hang, hang_tieu_de, luu, so,
                        tieu_de, trang_in)

MAU = {"ĐỎ": "F8CBAD", "VÀNG": "FFE699", "CHƯA XÉT": "D9D9D9", "XANH": "C6E0B4"}


def danh_gia(gia_hd, bac, pkh, ptt, ac, con_lai=None, do=(0.90, 0.85), vang=0.95):
    ev, pv = bac * ptt / 100, bac * pkh / 100
    cpi = ev / ac if ac else None
    spi = ev / pv if pv else None
    if ptt >= 100 and con_lai is None:
        eac = ac
    elif con_lai is not None:
        eac = ac + con_lai
    elif ptt < 10 or not cpi:
        eac = ac + bac - ev
    else:
        eac = bac / cpi
    lai, lai_kh = gia_hd - eac, gia_hd - bac
    xet_cpi, xet_spi = ptt >= 10, pkh >= 10  # quá ít khối lượng thì chỉ số dao động mạnh, chưa xét
    ly_do = []
    if lai < 0:
        ly_do.append("dự báo lỗ")
    if xet_cpi and cpi is not None and cpi < do[0]:
        ly_do.append(f"CPI {cpi:.2f}")
    if xet_spi and spi is not None and spi < do[1]:
        ly_do.append(f"SPI {spi:.2f}")
    lai_cpi = gia_hd - (ac if ptt >= 100 else bac / cpi) if cpi and xet_cpi else lai
    lac_quan = con_lai is not None and xet_cpi and ptt < 100 and lai_cpi < lai - 0.1 * abs(lai)
    if lac_quan and lai_cpi < 0 <= lai:
        ly_do.append("theo CPI hiện tại thì lỗ")
    if ly_do:
        den = "ĐỎ"
    else:
        if xet_cpi and cpi is not None and cpi < vang:
            ly_do.append(f"CPI {cpi:.2f}")
        if xet_spi and spi is not None and spi < vang:
            ly_do.append(f"SPI {spi:.2f}")
        den = "XANH" if xet_cpi else "CHƯA XÉT"
    if lai >= 0 and lai_kh > 0 and lai < 0.8 * lai_kh:
        ly_do.append(f"lãi dự báo giảm {(1 - lai / lai_kh) * 100:.0f}%")
    if lac_quan:
        ly_do.append(f"ước còn lại thấp, theo CPI chỉ lãi {lai_cpi:,.0f}")
    if ly_do and den != "ĐỎ":
        den = "VÀNG"
    return {"lai_cpi": lai_cpi, "lai_nay": gia_hd * ptt / 100 - ac, "ev": ev, "cpi": cpi, "spi": spi, "eac": eac, "lai": lai, "lai_kh": lai_kh, "den": den, "ly_do": ly_do}


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("bang")
    p.add_argument("--cpi-do", type=float, default=0.90)
    p.add_argument("--spi-do", type=float, default=0.85)
    p.add_argument("--vang", type=float, default=0.95)
    p.add_argument("-o", "--ra", default="danh_muc.xlsx")
    a = p.parse_args()

    ds, cb = [], []
    for d in doc_bang(a.bang, ["cong_trinh", "gia_hd", "gia_von_kh", "pct_kh", "pct_tt", "chi_phi_tt"]):
        ten = chu(d, "cong_trinh")
        hd, bac, pkh, ptt, ac = (so(d, c) for c in ("gia_hd", "gia_von_kh", "pct_kh", "pct_tt", "chi_phi_tt"))
        if hd <= 0 or bac <= 0:
            raise LoiDuLieu(f"{ten}: giá hợp đồng và giá vốn kế hoạch phải lớn hơn 0")
        if max(pkh, ptt) > 100:
            raise LoiDuLieu(f"{ten}: phần trăm phải nằm trong 0-100")
        cl = so(d, "uoc_con_lai") if chu(d, "uoc_con_lai") else None
        nt = so(d, "nghiem_thu") if chu(d, "nghiem_thu") else None
        thu = so(d, "da_thu") if chu(d, "da_thu") else None
        k = danh_gia(hd, bac, pkh, ptt, ac, cl, (a.cpi_do, a.spi_do), a.vang)
        k.update(ten=ten, hd=hd, bac=bac, pkh=pkh, ptt=ptt, ac=ac, cl=cl,
                 do_dang=None if nt is None else hd * ptt / 100 - nt, chua_thu=None if nt is None or thu is None else nt - thu)
        if cl is not None and ptt >= 10 and k["cpi"] and k["cpi"] < 1 and cl < 0.9 * (bac - k["ev"]) / k["cpi"]:
            cb.append(f"{ten}: ước tính còn lại {cl:,.0f} thấp hơn nhiều so với mức suy từ CPI {(bac - k['ev']) / k['cpi']:,.0f}; theo CPI thì lãi là {k['lai_cpi']:,.0f} chứ không phải {k['lai']:,.0f}")
        if ptt > 0 and ac == 0:
            cb.append(f"{ten}: có khối lượng nhưng chi phí bằng 0")
        if ptt < 10:
            cb.append(f"{ten}: mới {ptt:g}% khối lượng, dự báo chưa đáng tin")
        if k["do_dang"] is not None and k["do_dang"] > 0.1 * hd:
            cb.append(f"{ten}: dở dang chưa nghiệm thu {k['do_dang']:,.0f}, trên 10% giá hợp đồng")
        if k["do_dang"] is not None and k["do_dang"] < -0.001 * hd:
            cb.append(f"{ten}: nghiệm thu cao hơn giá trị làm được {-k['do_dang']:,.0f}; % khối lượng sai hoặc giá hợp đồng thiếu, thừa phát sinh")
        if ptt >= 100 and k["do_dang"] and k["do_dang"] > 0.001 * hd:
            cb.append(f"{ten}: đã xong mà còn {k['do_dang']:,.0f} chưa nghiệm thu; kiểm tra giá hợp đồng có cộng nhầm phát sinh chưa ký không (nếu có, lãi giảm đúng số này)")
        if k["chua_thu"] is not None and k["chua_thu"] < 0:
            cb.append(f"{ten}: đã thu nhiều hơn nghiệm thu {-k['chua_thu']:,.0f}, thường là tạm ứng; không tính là lãi và không trừ vào phải thu của công trình khác")
            k["chua_thu"] = 0.0
        ds.append(k)
    gia = sorted(k["hd"] for k in ds)
    if len(gia) > 1 and gia[-1] >= 1000 * gia[0]:
        cb.append(f"Giá hợp đồng lớn nhất gấp {gia[-1] / gia[0]:,.0f} lần nhỏ nhất: kiểm có dòng nhập lệch đơn vị (đồng, triệu, tỷ) không")
    ds.sort(key=lambda k: (list(MAU).index(k["den"]), k["lai"]))

    wb = Workbook()
    ws = wb.active
    ws.title = "Danh mục"
    cot = ["Công trình", "Đèn", "Lý do", "Giá hợp đồng", "Giá vốn KH", "% KH", "% TT", "Chi phí TT", "Giá trị làm được",
           "CPI", "SPI", "Dự báo giá vốn", "Lãi KH", "Lãi dự báo", "Biên lãi dự báo", "Dở dang chưa NT", "Đã NT chưa thu", "Lãi nếu giữ CPI hiện tại", "Lãi tạm tính đến nay"]
    tieu_de(ws, "SỨC KHỎE DANH MỤC CÔNG TRÌNH (chưa VAT)", len(cot))
    hang_tieu_de(ws, 3, cot, [26, 9, 24, 17, 17, 7, 7, 17, 17, 7, 7, 17, 16, 16, 10, 16, 16, 17, 17])
    dd = {k: TIEN for k in (4, 5, 8, 9, 12, 13, 14, 16, 17, 18, 19)} | {10: "0.00", 11: "0.00", 15: "0.0%"}
    for i, k in enumerate(ds, 4):
        if k["cl"] is not None:
            eac = f"=H{i}+{k['cl']!r}"
        elif k["ptt"] >= 100:
            eac = f"=H{i}"
        elif k["ptt"] < 10 or not k["cpi"]:
            eac = f"=H{i}+E{i}-I{i}"
        else:
            eac = f"=E{i}/J{i}"
        ghi_hang(ws, i, [an_toan(k["ten"]), k["den"], "; ".join(k["ly_do"]), k["hd"], k["bac"], k["pkh"], k["ptt"], k["ac"],
                         f"=E{i}*G{i}/100", f'=IF(H{i}=0,"",I{i}/H{i})', f'=IF(F{i}=0,"",G{i}/F{i})', eac, f"=D{i}-E{i}",
                         f"=D{i}-L{i}", f"=N{i}/D{i}", k["do_dang"], k["chua_thu"],
                         f"=D{i}-H{i}" if k["ptt"] >= 100 else f"=IF(N(J{i})=0,N{i},D{i}-E{i}/J{i})" if k["ptt"] >= 10 else f"=N{i}", f"=D{i}*G{i}/100-H{i}"], dd)
        ws.cell(i, 2).fill = PatternFill("solid", fgColor=MAU[k["den"]])
    c = 3 + len(ds)
    ghi_hang(ws, c + 1, ["TỔNG"] + [f"=SUM({x}4:{x}{c})" if x in "DEHILMNPQRS" else f"=N{c + 1}/D{c + 1}" if x == "O" else None
                                  for x in "BCDEFGHIJKLMNOPQRS"], dd, dam=True, nen=NEN_NHOM)
    dd_lon = max((k for k in ds if k["do_dang"]), key=lambda k: k["do_dang"], default=None)
    if dd_lon and dd_lon["do_dang"] > 0:
        cb.append(f"Dở dang chưa nghiệm thu lớn nhất: {dd_lon['ten']} {dd_lon['do_dang']:,.0f}")
    ws.cell(c + 2, 1, "Lãi dự báo là lãi khi HOÀN THÀNH công trình, không phải lãi năm nay. Lãi năm = lãi tạm tính đến nay trừ phần đã ghi nhận các năm trước.")
    ghi_canh_bao(ws, c + 4, cb)
    trang_in(ws)
    luu(wb, a.ra)

    print(f"Đã ghi {a.ra}")
    for k in ds:
        f = lambda x: "-" if x is None else f"{x:.2f}"  # noqa: E731
        print(f"  [{k['den']}] {k['ten']}: CPI {f(k['cpi'])}, SPI {f(k['spi'])}, lãi KH {k['lai_kh']:,.0f} -> dự báo {k['lai']:,.0f}"
              + (f" ({'; '.join(k['ly_do'])})" if k["ly_do"] else ""))
    print(f"  Tổng lãi KHI HOÀN THÀNH (không phải lãi năm): kế hoạch {sum(k['lai_kh'] for k in ds):,.0f}, dự báo {sum(k['lai'] for k in ds):,.0f}, thận trọng (giữ CPI hiện tại) {sum(min(k['lai'], k['lai_cpi']) for k in ds):,.0f}")
    print(f"  Lãi tạm tính từ khởi công đến nay: {sum(k['lai_nay'] for k in ds):,.0f}")


if __name__ == "__main__":
    chay(main)
