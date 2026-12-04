# HƯỚNG DẪN CÀI ĐẶT – TRỢ LÝ KẾ TOÁN CÔNG TRÌNH (Telegram + AI)

## 1. Cách hệ thống hoạt động

```
Giám sát nhắn Telegram  ──►  AI khớp tên với HỢP ĐỒNG  ──►  Bot gửi lại để kiểm tra
                                                              │ bấm ✅ Xác nhận
             ┌────────────────────────────────────────────────┼──────────────────────────┐
             ▼                                                ▼                          ▼
  (1) Phiếu Word (font chuẩn)            (2) Excel TỔNG HỢP (sheet NhatKy +      (3) Excel THEO DÕI hồ sơ
      gửi lại file để in                     TongHop tự cộng theo khu)               (Chưa in → Đã in → Đã ký)
```

Cả 3 file dùng **chung tên vật tư lấy từ file hợp đồng**, nên tên trên Word và Excel luôn khớp nhau.

## 2. Cấu trúc thư mục

```
ketoan_bot/
├── bot.py               # bot Telegram
├── xu_ly.py             # AI đọc tin + ghi Word/Excel
├── config.py            # cấu hình: token, tên dự án, khu, giám sát, font
├── tao_file_mau.py      # tạo bộ file mẫu (chạy 1 lần)
├── requirements.txt
├── du_lieu/
│   ├── HopDong_KhoiLuong.xlsx   # BẢNG KL HỢP ĐỒNG CHUẨN (thay bằng file thật)
│   ├── Mau_Phieu_KhoiLuong.docx # mẫu phiếu Word (sửa được trong Word)
│   ├── TongHop_KhoiLuong.xlsx   # Excel tổng hợp
│   └── TheoDoi_HoSo.xlsx        # Excel theo dõi in/trình ký
└── phieu_word/          # các phiếu Word sinh ra
```

## 3. Cài đặt (máy Windows văn phòng hoặc VPS)

**Bước 1 – Cài Python 3.11+** từ python.org (Windows: tick "Add Python to PATH").

**Bước 2 – Cài thư viện:** mở cmd trong thư mục `ketoan_bot`:
```
pip install -r requirements.txt
```

**Bước 3 – Tạo bot Telegram:** nhắn `@BotFather` → `/newbot` → đặt tên → nhận **TOKEN**.

**Bước 4 – Lấy API key AI:** đăng ký tại console.anthropic.com → API Keys → Create Key.
(Chi phí rất thấp: mỗi tin nhắn khoảng vài chục đồng với model Haiku.)
Nếu chưa có key, bot vẫn chạy ở chế độ dự phòng: giám sát phải gõ gần đúng tên chuẩn, dạng `tên: số lượng`.

**Bước 5 – Đặt khóa (Windows cmd):**
```
setx TELEGRAM_TOKEN "123456:ABC..."
setx ANTHROPIC_API_KEY "sk-ant-..."
```
Đóng và mở lại cmd.

## 4. Đưa file hợp đồng thật vào

Mở `du_lieu/HopDong_KhoiLuong.xlsx`, sheet **HopDong**, giữ đúng 6 cột:

| STT | Mã VT | Tên vật tư | ĐVT | KL hợp đồng | Đơn giá |
|---|---|---|---|---|---|
| 1 | CAP-01 | Cáp điện CXV 4x16mm2 | m | 1500 | 285000 |

- Dán ~100 vật tư của bạn vào. **Mã VT phải duy nhất** (nếu hợp đồng không có mã, tự đặt: CAP-01, ONG-01…).
- Tên vật tư nên ghi đủ quy cách (tiết diện, đường kính, số cực, dòng A) → AI khớp chính xác hơn.

Sau đó tạo lại 3 file còn lại theo danh mục thật:
```
python tao_file_mau.py --giu-hop-dong
```
⚠️ Lệnh này tạo mới file tổng hợp/theo dõi (xóa dữ liệu cũ) – chỉ chạy lúc bắt đầu dự án.

## 5. Cấu hình `config.py`

- `TEN_DU_AN`, `TEN_HOP_DONG`: in lên đầu phiếu.
- `DANH_SACH_KHU`: các khu → thành các cột trong sheet TongHop.
- `FONT_TEN`, `FONT_CO`: font chuẩn cho mọi phiếu (mặc định Times New Roman 13).
- `GIAM_SAT`: mỗi giám sát nhắn `/start` cho bot để biết **user id**, rồi điền:
  ```python
  GIAM_SAT = {
      123456789: ("Nguyễn Văn A", "Khu A"),
      987654321: ("Trần Văn B", "Khu B"),
  }
  ```
  Giám sát đã đăng ký thì không cần ghi khu trong tin nhắn. Đặt `CHI_CHO_GIAM_SAT_DA_DANG_KY = True` để chặn người lạ.

## 6. Dùng mẫu phiếu Word của công ty

Mở `Mau_Phieu_KhoiLuong.docx` bằng Word và sửa thoải mái (logo, tiêu đề, khung ký), chỉ cần giữ các thẻ:

- `{{TEN_DU_AN}}` `{{TEN_HOP_DONG}}` `{{SO_PHIEU}}` `{{KHU}}` `{{NGAY}}` `{{GIAM_SAT}}`
- Bảng vật tư giữ 3 dòng đặc biệt:
  - dòng chứa `{%tr for r in rows %}`
  - dòng `{{r.stt}} | {{r.ten}} | {{r.dvt}} | {{r.kl}} | {{r.ghi_chu}}`
  - dòng chứa `{%tr endfor %}`

Dù mẫu gốc lẫn font gì, bot luôn ép toàn bộ phiếu về 1 font chuẩn trong config.

## 7. Chạy bot

```
python bot.py
```
Để chạy 24/7: dùng máy văn phòng luôn bật (Task Scheduler → chạy lúc khởi động) hoặc VPS.

## 8. Cách giám sát nhắn

```
Khu A 04/12
cap cxv 4x16: 120m
ong pvc d20 50 cay
mcb 16a 10c
```
Bot trả lời danh sách đã khớp tên chuẩn + cảnh báo nếu **lũy kế vượt KL hợp đồng** + dòng nào không khớp → giám sát bấm **✅ Xác nhận ghi**. Bot ghi 3 file và gửi lại phiếu Word để in.

## 9. Theo dõi hồ sơ in / trình ký

| Lệnh | Tác dụng |
|---|---|
| `/tt PKL-0003 dain` | Đánh dấu đã in (ghi ngày in) |
| `/tt PKL-0003 trinhky` | Đã trình ký (ghi ngày trình) |
| `/tt PKL-0003 daky` | Đã ký (ghi ngày ký) |
| `/tt PKL-0003 tralai sai KL cáp` | Trả lại sửa + ghi chú |
| `/chuaky` | Danh sách phiếu chưa ký xong |
| `/vattu` | Xem danh mục tên chuẩn |

## 10. Lưu ý quan trọng

1. **Không mở file Excel tổng hợp/theo dõi khi bot đang ghi.** Nếu đang mở, bot báo lỗi và giữ phiếu để bấm Xác nhận lại sau khi đóng file. Muốn xem thường xuyên: mở chế độ Read-only, hoặc copy ra file khác.
2. Sheet **TongHop** dùng công thức SUMIFS từ sheet **NhatKy** → không cần sửa tay; muốn sửa sai thì sửa/xóa dòng trong NhatKy.
3. Sao lưu thư mục `du_lieu/` hằng ngày (Google Drive/OneDrive đồng bộ thư mục backup, không đồng bộ trực tiếp file đang ghi).
4. Bước Xác nhận là chốt chặn: AI không bao giờ tự ghi khi giám sát chưa kiểm tra. Mã AI trả về mà không có trong hợp đồng sẽ bị loại.
