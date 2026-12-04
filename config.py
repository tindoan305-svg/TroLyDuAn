# ===================== CẤU HÌNH TRỢ LÝ KẾ TOÁN CÔNG TRÌNH =====================
import os

# --- Khóa bí mật (nên đặt bằng biến môi trường, không ghi thẳng vào file) ---
TELEGRAM_TOKEN = os.getenv("TELEGRAM_TOKEN", "")        # lấy từ @BotFather
ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY", "")  # lấy từ console.anthropic.com
AI_MODEL = "claude-haiku-5-5"   # rẻ, nhanh, đủ tốt để khớp tên vật tư

# --- Thông tin dự án ---
TEN_DU_AN = "CÔNG TRÌNH ĐIỆN NHÀ XƯỞNG ABC"
TEN_HOP_DONG = "HĐ số 01/2026/HĐTC"

# --- Đường dẫn file ---
THU_MUC = os.path.dirname(os.path.abspath(__file__))
FILE_HOP_DONG = os.path.join(THU_MUC, "du_lieu", "HopDong_KhoiLuong.xlsx")   # bảng KL hợp đồng chuẩn
FILE_MAU_WORD = os.path.join(THU_MUC, "du_lieu", "Mau_Phieu_KhoiLuong.docx") # mẫu phiếu Word
FILE_TONG_HOP = os.path.join(THU_MUC, "du_lieu", "TongHop_KhoiLuong.xlsx")   # Excel tổng hợp
FILE_THEO_DOI = os.path.join(THU_MUC, "du_lieu", "TheoDoi_HoSo.xlsx")        # theo dõi in/trình ký
THU_MUC_PHIEU = os.path.join(THU_MUC, "phieu_word")                          # nơi lưu phiếu Word

# --- Chuẩn hóa font cho mọi phiếu Word ---
FONT_TEN = "Times New Roman"
FONT_CO = 13

# --- Danh sách khu (cột trong sheet TongHop) ---
DANH_SACH_KHU = ["Khu A", "Khu B", "Khu C", "Khu D"]

# --- Giám sát: Telegram user id -> (tên, khu mặc định) ---
# Gõ /start với bot để biết user id của mình, rồi điền vào đây.
GIAM_SAT = {
    # 123456789: ("Nguyễn Văn A", "Khu A"),
    # 987654321: ("Trần Văn B", "Khu B"),
}
CHI_CHO_GIAM_SAT_DA_DANG_KY = False   # True = chặn người lạ nhắn bot

# --- Các trạng thái hồ sơ trong file theo dõi ---
TRANG_THAI = {
    "dain": "Đã in",
    "trinhky": "Đã trình ký",
    "daky": "Đã ký",
    "tralai": "Trả lại sửa",
}
