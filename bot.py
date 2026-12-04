"""Bot Telegram – Trợ lý kế toán công trình.  Chạy:  python bot.py"""
import asyncio, datetime, logging, uuid
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (ApplicationBuilder, CommandHandler, MessageHandler,
                          CallbackQueryHandler, ContextTypes, filters)
import config as C
import xu_ly as X

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(message)s")
KHOA_FILE = asyncio.Lock()          # tránh 2 giám sát ghi file cùng lúc
CHO_XAC_NHAN = {}                   # id -> phiếu đang chờ bấm Xác nhận
VT = X.doc_vat_tu()

def thong_tin_gs(user):
    return C.GIAM_SAT.get(user.id, (user.full_name, ""))

    await u.message.reply_text(
        f"Chào {u.effective_user.full_name}! User id của bạn: {u.effective_user.id}\n\n"
        "Nhắn khối lượng theo mẫu:\n"
        "Khu A 04/12\nCáp CXV 4x16: 120m\nỐng PVC D20: 50 cây\nMCB 16A: 10 cái\n\n"
        "Lệnh: /vattu – danh mục chuẩn | /chuaky – hồ sơ chưa ký\n"
        "/tt PKL-0001 dain|trinhky|daky|tralai [ghi chú] – cập nhật trạng thái")

async def danh_muc(u: Update, c):
    vt = X.doc_vat_tu()
    text = "\n".join(f'{v["ma"]}: {v["ten"]} ({v["dvt"]})' for v in vt.values())
    for i in range(0, len(text), 3800):
        await u.message.reply_text(text[i:i + 3800])

async def nhan_tin(u: Update, c: ContextTypes.DEFAULT_TYPE):
    user = u.effective_user
    if C.CHI_CHO_GIAM_SAT_DA_DANG_KY and user.id not in C.GIAM_SAT:
        return await u.message.reply_text("Bạn chưa được đăng ký là giám sát.")
    ten_gs, khu_md = thong_tin_gs(user)
    await u.message.reply_text("⏳ Đang đọc khối lượng...")
    try:
        kq = await asyncio.to_thread(X.phan_tich, u.message.text, VT)
    except Exception as e:
        logging.exception(e)
        return await u.message.reply_text(f"❌ Lỗi khi đọc tin nhắn: {e}")

    khu = kq.get("khu") or khu_md
    if not khu:
        return await u.message.reply_text("⚠️ Chưa rõ khu nào. Ghi thêm dòng đầu, ví dụ: Khu A")
    khu = next((k for k in C.DANH_SACH_KHU if k.lower() == khu.lower()), khu)
    if not kq["vat_tu"]:
        return await u.message.reply_text("⚠️ Không khớp được vật tư nào với hợp đồng. Gõ /vattu để xem tên chuẩn.")

    ds = [dict(**VT[x["ma"]], kl=x["kl"], ghi_chu=x.get("ghi_chu", "")) for x in kq["vat_tu"]]
    phieu = dict(ngay=kq.get("ngay") or datetime.date.today().strftime("%d/%m/%Y"),
                 khu=khu, giam_sat=ten_gs, vat_tu=ds, tin_goc=u.message.text)

    # Cảnh báo vượt khối lượng hợp đồng
    lk = await asyncio.to_thread(X.luy_ke, [x["ma"] for x in ds])
    dong = [f'{i}. {x["ten"]}: {X.dinh_dang_so(x["kl"])} {x["dvt"]}' for i, x in enumerate(ds, 1)]
    canh_bao = [f'⚠️ {x["ten"]}: lũy kế {X.dinh_dang_so(lk.get(x["ma"], 0) + x["kl"])} > HĐ {X.dinh_dang_so(x["kl_hd"])}'
                for x in ds if x["kl_hd"] and lk.get(x["ma"], 0) + x["kl"] > x["kl_hd"]]
    text = f"📋 {khu} – {phieu['ngay']} – {ten_gs}\n" + "\n".join(dong)
    if kq["khong_khop"]:
        text += "\n\n❓ Không khớp được (chưa ghi):\n- " + "\n- ".join(kq["khong_khop"])
    if canh_bao:
        text += "\n\n" + "\n".join(canh_bao)
    ma = uuid.uuid4().hex[:10]; CHO_XAC_NHAN[ma] = phieu
    nut = InlineKeyboardMarkup([[InlineKeyboardButton("✅ Xác nhận ghi", callback_data=f"ok|{ma}"),
                                 InlineKeyboardButton("❌ Hủy", callback_data=f"huy|{ma}")]])
    await u.message.reply_text(text + "\n\nKiểm tra đúng chưa?", reply_markup=nut)

async def bam_nut(u: Update, c: ContextTypes.DEFAULT_TYPE):
    q = u.callback_query; await q.answer()
    hanh_dong, ma = q.data.split("|")
    phieu = CHO_XAC_NHAN.pop(ma, None)
    if not phieu:
        return await q.edit_message_text("Phiếu này đã xử lý hoặc hết hạn.")
    if hanh_dong == "huy":
        return await q.edit_message_text(q.message.text.replace("Kiểm tra đúng chưa?", "🚫 Đã hủy."))
    try:
        async with KHOA_FILE:
            word, co_cot = await asyncio.to_thread(X.luu_phieu, phieu)
    except PermissionError:
        CHO_XAC_NHAN[ma] = phieu
        return await q.message.reply_text("❌ File Excel đang được mở trên máy. Đóng file rồi bấm Xác nhận lại.")
    await q.edit_message_text(q.message.text.replace("Kiểm tra đúng chưa?",
                              f"✅ Đã ghi phiếu {phieu['so_phieu']} vào Word + Tổng hợp + Theo dõi."))
    if not co_cot:
        await q.message.reply_text(f"ℹ️ '{phieu['khu']}' chưa có cột trong sheet TongHop "
                                   "(tổng KL vẫn tính đúng). Thêm khu vào config.py nếu cần.")
    with open(word, "rb") as f:
        await q.message.reply_document(f, caption=f"Phiếu {phieu['so_phieu']} – in và trình ký")

async def trang_thai(u: Update, c: ContextTypes.DEFAULT_TYPE):
    if len(c.args) < 2 or c.args[1] not in C.TRANG_THAI:
        return await u.message.reply_text("Cú pháp: /tt PKL-0001 dain|trinhky|daky|tralai [ghi chú]")
    async with KHOA_FILE:
        ok = await asyncio.to_thread(X.cap_nhat_trang_thai, c.args[0], c.args[1], " ".join(c.args[2:]))
    await u.message.reply_text(f"✅ {c.args[0]} → {C.TRANG_THAI[c.args[1]]}" if ok else "Không tìm thấy số phiếu.")

async def chua_ky(u: Update, c):
    ds = X.ds_chua_xong()
    if not ds:
        return await u.message.reply_text("🎉 Tất cả phiếu đã ký.")
    await u.message.reply_text("📑 Hồ sơ chưa ký xong:\n" +
                               "\n".join(f"{r[0]} | {r[2]} | {r[1]} | {r[7]}" for r in ds))

def main():
    app = ApplicationBuilder().token(C.TELEGRAM_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("vattu", danh_muc))
    app.add_handler(CommandHandler("tt", trang_thai))
    app.add_handler(CommandHandler("chuaky", chua_ky))
    app.add_handler(CallbackQueryHandler(bam_nut))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, nhan_tin))
    print("Bot đang chạy... (Ctrl+C để dừng)")
    app.run_polling()

if __name__ == "__main__":
    main()
