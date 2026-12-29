#!/usr/bin/env python3
"""Dự báo dòng tiền theo tuần, kịch bản cơ sở và thận trọng.

python dong_tien.py thu_chi.csv --bat-dau 2027-01-04 --ton-dau 5000000000 --toi-thieu 2000000000 --tre 4 -o dong_tien.xlsx
Cột: ngay, loai (thu/chi), nhom, noi_dung, so_tien, chac_chan (co/khong, chỉ dùng cho khoản thu)
     tùy chọn: tre  (số tuần trễ riêng của khách đó, thay cho --tre)
               quy_rieng (tên công trình: tiền tạm ứng phải dùng đúng mục đích; ghi cùng tên ở khoản thu và các khoản chi từ tiền đó)
chac_chan = co chỉ khi có ủy nhiệm chi hoặc văn bản xác nhận ngày trả; lời hứa miệng, hồ sơ mới duyệt là khong.
Khoản khong vẫn nằm trong kịch bản cơ sở, kịch bản thận trọng lùi theo --tre: nêu riêng tổng khoản khong khi kết luận.
Số dư "dùng được" = số dư trừ phần tạm ứng chưa chi của các quỹ riêng. Xét theo từng ngày, vì trong tuần tiền có thể ra trước, vào sau.
"""
import argparse
import datetime as dt

from openpyxl import Workbook

from xlsx_chung import (NEN_CANH_BAO, NEN_NHOM, TIEN, LoiDuLieu, an_toan, chay, chu, chuan_hoa, doc_bang, ghi_canh_bao, ghi_hang,
                        hang_tieu_de, luu, ngay, so, tieu_de, trang_in)


def xep_tuan(khoan, bat_dau, so_tuan, tre=0):
    """khoan: [(ngày, 'thu'|'chi', tiền, chắc chắn[, tuần trễ riêng, ...])] -> ([thu], [chi]) theo tuần. Quá hạn dồn vào tuần 1."""
    thu, chi = [0.0] * so_tuan, [0.0] * so_tuan
    for d, loai, tien, chac, *them in khoan:
        t = max((d - bat_dau).days // 7, 0)
        if loai == "thu" and not chac:
            t += tre if not tre or not them or them[0] is None else them[0]
        if t < so_tuan:
            (thu if loai == "thu" else chi)[t] += tien
    return thu, chi


def theo_ngay(khoan, ton_dau, bat_dau, so_tuan, tre=0):
    """khoan: [(ngày, loại, tiền, chắc, tuần trễ riêng hoặc None, quỹ)] -> [(ngày, thu, chi, số dư, giữ riêng, dùng được)] những ngày có phát sinh."""
    ket = bat_dau + dt.timedelta(7 * so_tuan - 1)
    ds = {bat_dau: []}
    for d, loai, tien, chac, rieng, quy in khoan:
        if loai == "thu" and not chac:
            d += dt.timedelta(7 * (0 if not tre else tre if rieng is None else rieng))
        d = max(d, bat_dau)
        if d <= ket:
            ds.setdefault(d, []).append((loai, tien, quy))
    du, quy_du, kq = ton_dau, {}, []
    for d in sorted(ds):
        t = sum(x[1] for x in ds[d] if x[0] == "thu")
        c = sum(x[1] for x in ds[d] if x[0] == "chi")
        for loai, tien, quy in ds[d]:
            if quy:
                quy_du[quy] = quy_du.get(quy, 0) + (tien if loai == "thu" else -tien)
        du += t - c
        giu = sum(max(x, 0) for x in quy_du.values())
        kq.append((d, t, c, du, giu, du - giu))
    return kq


def luy_ke(ton_dau, thu, chi):
    kq = []
    for a, b in zip(thu, chi):
        ton_dau += a - b
        kq.append(ton_dau)
    return kq


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("bang")
    p.add_argument("--bat-dau", required=True)
    p.add_argument("--ton-dau", type=float, required=True, help="tiền dùng được ngay, không tính tiền bị phong tỏa, ký quỹ")
    p.add_argument("--toi-thieu", type=float, required=True, help="số dư an toàn muốn giữ")
    p.add_argument("--han-muc", type=float, default=0, help="hạn mức vay còn rút được")
    p.add_argument("--tre", type=int, default=4, help="số tuần lùi khoản thu chưa chắc ở kịch bản thận trọng")
    p.add_argument("--so-tuan", type=int, default=13)
    p.add_argument("-o", "--ra", default="dong_tien.xlsx")
    a = p.parse_args()
    if a.so_tuan < 1 or a.tre < 0:
        p.error("số tuần phải từ 1, số tuần trễ không âm")
    bd = ngay(a.bat_dau)

    khoan, cb, ngoai, qua_han, day_ra, chi_tiet = [], [], 0, 0.0, 0.0, []
    bang = doc_bang(a.bang, ["ngay", "loai", "noi_dung", "so_tien", "chac_chan"])
    for d in bang:
        loai, chac = chuan_hoa(d["loai"]), chuan_hoa(d["chac_chan"])
        if loai not in ("thu", "chi"):
            raise LoiDuLieu(f"Dòng {d['_hang']}: loai phải là thu hoặc chi")
        if loai == "thu" and chac not in ("co", "khong"):
            raise LoiDuLieu(f"Dòng {d['_hang']}: khoản thu phải ghi chac_chan là co hoặc khong")
        n, t = ngay(d["ngay"], f"Dòng {d['_hang']}"), so(d, "so_tien")
        khoan.append((n, loai, t, chac == "co"))
        rieng = int(so(d, "tre")) if chu(d, "tre") else None
        chi_tiet.append((*khoan[-1], rieng, chu(d, "quy_rieng")))
        lui = 0 if loai == "chi" or chac == "co" else a.tre if rieng is None else rieng
        if (n - bd).days // 7 < a.so_tuan <= max((n - bd).days, 0) // 7 + lui:
            day_ra += t
        if n < bd:
            qua_han += t if loai == "thu" else 0
        if (n - bd).days // 7 >= a.so_tuan:
            ngoai += 1
    if qua_han:
        cb.append(f"Có {qua_han:,.0f} khoản thu đã quá ngày dự kiến, đang xếp vào tuần 1; cập nhật lại ngày thu thực tế")
    if ngoai:
        cb.append(f"{ngoai} khoản nằm ngoài {a.so_tuan} tuần, chưa tính")
    if day_ra:
        cb.append(f"Kịch bản thận trọng đẩy {day_ra:,.0f} tiền thu ra ngoài {a.so_tuan} tuần")
    ten_chi = " ".join(chuan_hoa(chu(d, "nhom") + " " + chu(d, "noi_dung")) for k, d in zip(khoan, bang) if k[1] == "chi")
    for tu, ten in ((("thue", "gtgt", "tndn"), "thuế (GTGT, TNDN, TNCN)"), (("bao_hiem", "bhxh"), "bảo hiểm xã hội"), (("ngan_hang", "goc", "lai_vay"), "gốc, lãi vay")):
        if not any(x in ten_chi for x in tu):
            cb.append(f"Không thấy khoản chi {ten}; số thiếu thật có thể lớn hơn")
    if any(k[1] == "thu" and "tam_ung" in chuan_hoa(chu(d, "nhom") + " " + chu(d, "noi_dung")) and not chu(d, "quy_rieng") for k, d in zip(khoan, bang)):
        cb.append("Có tiền tạm ứng nhưng chưa ghi quy_rieng: bảng đang coi như được dùng cho mọi việc")
    if not any(k[1] == "chi" and any(x in chuan_hoa(chu(d, "nhom") + " " + chu(d, "noi_dung")) for x in ("luong", "nhan_cong"))
               for k, d in zip(khoan, bang)):
        cb.append("Không thấy khoản chi lương; kiểm tra dữ liệu đã đủ chưa")

    kb = {"Cơ sở": xep_tuan(chi_tiet, bd, a.so_tuan), "Thận trọng": xep_tuan(chi_tiet, bd, a.so_tuan, a.tre)}
    ng = {"Cơ sở": theo_ngay(chi_tiet, a.ton_dau, bd, a.so_tuan), "Thận trọng": theo_ngay(chi_tiet, a.ton_dau, bd, a.so_tuan, a.tre)}
    wb = Workbook()
    ws = wb.active
    ws.title = "Dòng tiền"
    tieu_de(ws, f"DỰ BÁO DÒNG TIỀN {a.so_tuan} TUẦN", 12)
    ghi_hang(ws, 3, ["Tồn đầu", a.ton_dau, None, "Số dư an toàn", a.toi_thieu, None, "Hạn mức còn", a.han_muc], {2: TIEN, 5: TIEN, 8: TIEN})
    hang_tieu_de(ws, 5, ["Tuần", "Từ ngày", "Cơ sở: thu", "Cơ sở: chi", "Cơ sở: tồn cuối", "Cơ sở: so an toàn",
                         "Thận trọng: thu", "Thận trọng: chi", "Thận trọng: tồn cuối", "Thận trọng: so an toàn",
                         "Cơ sở: DÙNG ĐƯỢC thấp nhất trong tuần", "Thận trọng: DÙNG ĐƯỢC thấp nhất trong tuần"],
                 [14, 16, 18, 18, 18, 18, 18, 18, 18, 18, 20, 20])
    lk = {k: luy_ke(a.ton_dau, *v) for k, v in kb.items()}

    def thap_trong_tuan(v):
        """Số dùng được thấp nhất trong từng tuần, tính cả số mang sang từ trước."""
        kq, truoc = [], v[0][5]
        for t in range(a.so_tuan):
            x = [y[5] for y in v if (y[0] - bd).days // 7 == t]
            kq.append(min([truoc, *x]) if t else min(x))
            truoc = x[-1] if x else truoc
        return kq

    td_min = {k: thap_trong_tuan(v) for k, v in ng.items()}
    for t in range(a.so_tuan):
        i = 6 + t
        r = [t + 1, bd + dt.timedelta(7 * t)]
        for (thu, chi), (x, y, z) in zip(kb.values(), ("CDE", "GHI")):
            r += [thu[t], chi[t], f"={'$B$3' if t == 0 else z + str(i - 1)}+{x}{i}-{y}{i}", f"={z}{i}-$E$3"]
        r += [td_min["Cơ sở"][t], td_min["Thận trọng"][t]]
        ghi_hang(ws, i, r, {2: "dd/mm/yyyy"} | {k: TIEN for k in range(3, 13)})
        for cot, ten in ((11, "Cơ sở"), (12, "Thận trọng")):
            if td_min[ten][t] < a.toi_thieu:
                ws.cell(i, cot).fill = NEN_CANH_BAO
        for (ten, cot) in (("Cơ sở", 6), ("Thận trọng", 10)):
            if lk[ten][t] < a.toi_thieu:
                ws.cell(i, cot).fill = NEN_CANH_BAO
    c = 5 + a.so_tuan
    ghi_hang(ws, c + 1, ["Cộng", None] + [f"=SUM({x}6:{x}{c})" if x in "CDGH" else None for x in "CDEFGHIJKL"],
             {k: TIEN for k in range(3, 11)}, dam=True, nen=NEN_NHOM)
    td = wb.create_sheet("Theo ngày")
    tieu_de(td, "SỐ DƯ THEO NGÀY CÓ PHÁT SINH", 7)
    hang_tieu_de(td, 3, ["Kịch bản", "Ngày", "Thu", "Chi", "Số dư", "Tạm ứng phải giữ riêng", "Dùng được"], [14, 13, 18, 18, 18, 18, 18])
    h = 4
    for ten, v in ng.items():
        for j, (d_, t_, c_, _, giu, dung) in enumerate(v):
            ghi_hang(td, h, [ten, d_, t_, c_, f"={a.ton_dau!r}+C{h}-D{h}" if j == 0 else f"=E{h - 1}+C{h}-D{h}", giu, f"=E{h}-F{h}"],
                     {2: "dd/mm/yyyy"} | {k: TIEN for k in range(3, 8)})
            if dung < a.toi_thieu:
                td.cell(h, 7).fill = NEN_CANH_BAO
            h += 1
    ct = wb.create_sheet("Dữ liệu")
    hang_tieu_de(ct, 1, ["Ngày", "Loại", "Nhóm", "Nội dung", "Số tiền", "Chắc chắn", "Trễ riêng (tuần)", "Quỹ riêng"], [12, 8, 20, 50, 20, 11, 10, 20])
    for i, (k, d) in enumerate(sorted(zip(khoan, bang), key=lambda x: x[0][0]), 2):
        ghi_hang(ct, i, [k[0], k[1], an_toan(chu(d, "nhom")), an_toan(chu(d, "noi_dung")), k[2],
                         ("có" if k[3] else "không") if k[1] == "thu" else "", chu(d, "tre") or None, an_toan(chu(d, "quy_rieng"))], {1: "dd/mm/yyyy", 5: TIEN})

    print(f"Đã ghi {a.ra}")
    for ten, v in lk.items():
        thap = min(ng[ten], key=lambda x: x[5])
        m = thap[5]
        print(f"  {ten}: thấp nhất ngày {thap[0]:%d/%m/%Y}: dùng được {m:,.0f}" + (f" (số dư {thap[3]:,.0f}, giữ riêng {thap[4]:,.0f})" if thap[4] else "")
              + f"; cuối tuần thấp nhất {min(v):,.0f}; cuối kỳ {v[-1]:,.0f}")
        cang = [t + 1 for t, x in enumerate(td_min[ten]) if x < a.toi_thieu]
        if cang:
            print(f"    Các tuần dưới số dư an toàn: {', '.join(map(str, cang))}")
        thieu = a.toi_thieu - m
        if thieu > 0:
            dau = next(x[0] for x in ng[ten] if x[5] < a.toi_thieu)
            s = f"{ten}: từ ngày {dau:%d/%m/%Y} dưới số dư an toàn, cần thu xếp tối đa {thieu:,.0f}"
            cb.append(s + ("; hạn mức hiện có đủ bù" if thieu <= a.han_muc else f"; vượt hạn mức {thieu - a.han_muc:,.0f}"))
    ghi_canh_bao(ws, c + 3, cb)
    trang_in(td)
    trang_in(ws)
    trang_in(ct)
    luu(wb, a.ra)


if __name__ == "__main__":
    chay(main)
