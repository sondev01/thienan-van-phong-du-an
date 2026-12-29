# Skill Bộ phận Văn phòng dự án

4 người, 4 chức danh. Mỗi vị trí có skill phụ trách, cộng một skill ghi góp ý.

| Vị trí | Skill | Công cụ Excel |
|---|---|---|
| Giám đốc công ty Pros | `thienan-giam-doc-pros` | danh_muc, dong_tien |
| Nhân viên kế toán | `thienan-ke-toan-du-an` | bang_thanh_toan, tuoi_no |
| Cán bộ Quản lý thiết kế | `thienan-can-bo-quan-ly-thiet-ke` | theo_doi_han |
| Chuyên viên Hợp đồng, đấu thầu | `thienan-hop-dong-dau-thau-du-an` | so_sanh_bao_gia, theo_doi_han |
| Cả phòng | `thienan-gop-y-van-phong-du-an` | |

> Phần việc từng vị trí đang suy từ tên chức danh và thông lệ ngành. Người phụ trách phòng cần duyệt và điền `shared/quy-dinh-phong.md` trước khi dùng rộng. Căn cứ pháp lý rà ngày 29/12/2026, chưa đối chiếu bản ký số.

## Cài đặt

Ứng dụng Claude: **Plugin › Thêm › Thêm marketplace**, nhập `sondev01/thienan-van-phong-du-an`.

Claude Code:

```
/plugin marketplace add sondev01/thienan-van-phong-du-an
/plugin install thienan-van-phong-du-an@thienan-van-phong-du-an
```

## Skill tốt lên như thế nào

1. Nhân viên sửa câu trả lời, skill góp ý tạo ra một dòng chuẩn.
2. Người giữ sổ dán dòng đó vào `gop-y/so-gop-y.csv`.
3. Mỗi tuần chạy `python tools/tong_hop_gop_y.py` để gom các góp ý trùng nhau.
4. Người phụ trách duyệt hoặc từ chối, ghi vào cột `trang_thai`, `nguoi_duyet`.
5. Sửa skill hoặc `shared/quy-dinh-phong.md`, chạy lại `kiem-thu/tinh-huong.md`.
6. Tăng số phiên bản, ghi `CHANGELOG.md`, đẩy lên GitHub.

Skill không tự thay đổi khi chưa duyệt.

## Sửa repo

`shared/` là bản gốc. Sửa xong chạy:

```
python tools/dong_bo.py && python tools/kiem_tra.py && python -m unittest discover tests
```

Repo để riêng tư. Không đưa giá mua, tên người, số tài khoản lên đây.
