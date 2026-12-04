"""Phần lõi: hiểu tin nhắn bằng AI, ghi Word, ghi Excel tổng hợp, ghi file theo dõi."""
import os, re, json, datetime
from openpyxl import load_workbook
from docxtpl import DocxTemplate
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
from rapidfuzz import process, fuzz
import config as C

# ============ 1. ĐỌC DANH MỤC VẬT TƯ CHUẨN TỪ HỢP ĐỒNG ============
def doc_vat_tu():
    ws = load_workbook(C.FILE_HOP_DONG, data_only=True)["HopDong"]
    return {str(r[1]).strip(): dict(ma=str(r[1]).strip(), ten=r[2], dvt=r[3],
                                     kl_hd=float(r[4] or 0), don_gia=float(r[5] or 0))
            for r in ws.iter_rows(min_row=2, values_only=True) if r[1]}

# ============ 2. AI HIỂU TIN NHẮN & KHỚP TÊN VẬT TƯ ============
CONG_CU = {
    "name": "ghi_khoi_luong",
    "description": "Trả kết quả bóc tách tin nhắn khối lượng vật tư",
    "input_schema": {
        "type": "object",
        "properties": {
            "khu": {"type": "string", "description": "Khu thi công, để trống nếu tin nhắn không nói"},
            "ngay": {"type": "string", "description": "dd/mm/yyyy nếu tin nhắn có nói ngày, không thì để trống"},
            "vat_tu": {"type": "array", "items": {"type": "object", "properties": {
                "ma": {"type": "string", "description": "Mã VT chuẩn trong danh mục"},
                "kl": {"type": "number"},
                "ghi_chu": {"type": "string"},
                "chu_goc": {"type": "string", "description": "Đoạn chữ gốc giám sát gõ"}},
                "required": ["ma", "kl", "chu_goc"]}},
            "khong_khop": {"type": "array", "items": {"type": "string"},
                           "description": "Các dòng không chắc chắn khớp được vật tư nào"}},
        "required": ["vat_tu", "khong_khop"]}}

def phan_tich_ai(tin_nhan, vt):
    import anthropic
    danh_muc = "\n".join(f'{v["ma"]} | {v["ten"]} | {v["dvt"]}' for v in vt.values())
    he_thong = (
        "Bạn là kế toán công trình điện. Giám sát nhắn khối lượng vật tư bằng tiếng Việt, "
        "có thể viết tắt, sai chính tả, không dấu (vd 'cap 4x16 120m', 'ong pvc d20 50 cay', 'MCB 16A 10c').\n"
        "Nhiệm vụ: khớp từng dòng với ĐÚNG 1 mã trong DANH MỤC dưới đây và lấy khối lượng.\n"
        "- Phải khớp đúng quy cách (tiết diện, đường kính, dòng định mức, số cực). "
        "Sai quy cách thì đưa vào khong_khop, KHÔNG đoán.\n"
        "- Nếu đơn vị giám sát dùng khác ĐVT hợp đồng (vd cuộn vs m) mà không quy đổi chắc chắn được, "
        "đưa vào khong_khop.\n"
        "- Cùng 1 mã xuất hiện nhiều lần thì cộng dồn.\n\n"
        f"DANH MỤC (Mã | Tên | ĐVT):\n{danh_muc}")
    kq = anthropic.Anthropic(api_key=C.ANTHROPIC_API_KEY).messages.create(
        model=C.AI_MODEL, max_tokens=2000, system=he_thong,
        tools=[CONG_CU], tool_choice={"type": "tool", "name": "ghi_khoi_luong"},
        messages=[{"role": "user", "content": tin_nhan}])
    data = next(b.input for b in kq.content if b.type == "tool_use")
    # Chốt chặn: loại mã AI tự bịa không có trong hợp đồng
    hop_le = [x for x in data.get("vat_tu", []) if x["ma"] in vt]
    sai = [x["chu_goc"] for x in data.get("vat_tu", []) if x["ma"] not in vt]
    data["vat_tu"] = hop_le
    data["khong_khop"] = data.get("khong_khop", []) + sai
    return data

def phan_tich_du_phong(tin_nhan, vt, nguong=80):
    """Không cần AI: mỗi dòng dạng 'tên vật tư : số lượng'. Dùng khi chưa có API key."""
    ten_sang_ma = {v["ten"].lower(): k for k, v in vt.items()}
    ds, loi = [], []
    for dong in tin_nhan.splitlines():
        m = re.search(r"^(.*?)[\s:=\-]+([\d.,]+)\s*\D*$", dong.strip())
        if not m:
            continue
        ten, so = m.group(1).strip(" -:"), float(m.group(2).replace(",", "."))
        hit = process.extractOne(ten.lower(), list(ten_sang_ma), scorer=fuzz.token_set_ratio)
        if hit and hit[1] >= nguong:
            ds.append(dict(ma=ten_sang_ma[hit[0]], kl=so, chu_goc=dong))
        else:
            loi.append(dong)
    return {"khu": "", "ngay": "", "vat_tu": ds, "khong_khop": loi}

def phan_tich(tin_nhan, vt):
    return phan_tich_ai(tin_nhan, vt) if C.ANTHROPIC_API_KEY else phan_tich_du_phong(tin_nhan, vt)

# ============ 3. TIỆN ÍCH ============
def so_phieu_moi():
    ws = load_workbook(C.FILE_THEO_DOI)["TheoDoi"]
    so = [int(m.group(1)) for (v,) in ws.iter_rows(min_row=2, max_col=1, values_only=True)
          if v and (m := re.search(r"(\d+)$", str(v)))]
    return f"PKL-{(max(so) + 1 if so else 1):04d}"

def luy_ke(vt_ma_list):
    """Tổng KL đã ghi cho từng mã (để cảnh báo vượt hợp đồng)."""
    ws = load_workbook(C.FILE_TONG_HOP, data_only=False)["NhatKy"]
    tong = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r[4] in vt_ma_list:
            tong[r[4]] = tong.get(r[4], 0) + float(r[7] or 0)
    return tong

def chuan_hoa_font(doc):
    """Ép toàn bộ chữ trong file Word về 1 font + cỡ chữ (kể cả trong bảng)."""
    def xu_ly_doan(paras):
        for p in paras:
            for r in p.runs:
                r.font.name = C.FONT_TEN
                r.font.size = Pt(C.FONT_CO) if not (r.font.size and r.font.size > Pt(C.FONT_CO)) else r.font.size
                rpr = r._element.get_or_add_rPr()
                rf = rpr.find(qn("w:rFonts"))
                if rf is None:
                    rf = rpr.makeelement(qn("w:rFonts"), {}); rpr.insert(0, rf)
                for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
                    rf.set(qn(a), C.FONT_TEN)
    def duyet_bang(tables):
        for t in tables:
            for row in t.rows:
                for cell in row.cells:
                    xu_ly_doan(cell.paragraphs); duyet_bang(cell.tables)
    xu_ly_doan(doc.paragraphs); duyet_bang(doc.tables)
    for s in doc.sections:
        xu_ly_doan(s.header.paragraphs); xu_ly_doan(s.footer.paragraphs)
    st = doc.styles["Normal"]; st.font.name = C.FONT_TEN; st.font.size = Pt(C.FONT_CO)

def dinh_dang_so(x):
    return f"{x:,.2f}".rstrip("0").rstrip(".").replace(",", "X").replace(".", ",").replace("X", ".")

# ============ 4. THAO TÁC 1: TẠO PHIẾU WORD ============
def tao_phieu_word(phieu):
    tpl = DocxTemplate(C.FILE_MAU_WORD)
    tpl.render({
        "TEN_DU_AN": C.TEN_DU_AN, "TEN_HOP_DONG": C.TEN_HOP_DONG,
        "SO_PHIEU": phieu["so_phieu"], "NGAY": phieu["ngay"],
        "KHU": phieu["khu"], "GIAM_SAT": phieu["giam_sat"],
        "rows": [dict(stt=i, ten=x["ten"], dvt=x["dvt"], kl=dinh_dang_so(x["kl"]), ghi_chu=x.get("ghi_chu", ""))
                 for i, x in enumerate(phieu["vat_tu"], 1)]})
    ten_file = f'{phieu["so_phieu"]}_{phieu["khu"].replace(" ", "")}_{phieu["ngay"].replace("/", "-")}.docx'
    duong_dan = os.path.join(C.THU_MUC_PHIEU, ten_file)
    tpl.save(duong_dan)
    doc = Document(duong_dan); chuan_hoa_font(doc); doc.save(duong_dan)
    return duong_dan

# ============ 5. THAO TÁC 2: GHI EXCEL TỔNG HỢP ============
def ghi_tong_hop(phieu):
    wb = load_workbook(C.FILE_TONG_HOP)
    ws = wb["NhatKy"]
    for x in phieu["vat_tu"]:
        ws.append([phieu["ngay"], phieu["so_phieu"], phieu["khu"], phieu["giam_sat"], x["ma"], x["ten"],
                   x["dvt"], x["kl"], x["don_gia"], x["kl"] * x["don_gia"], phieu.get("tin_goc", "")])
        r = ws.max_row
        ws.cell(r, 9).number_format = ws.cell(r, 10).number_format = "#,##0"
    # Khu mới chưa có cột trong TongHop -> báo để thêm (tổng KL vẫn tính đúng)
    th = wb["TongHop"]
    khu_co = [c.value for c in th[1]]
    wb.save(C.FILE_TONG_HOP)
    return phieu["khu"] in khu_co

# ============ 6. THAO TÁC 3: GHI FILE THEO DÕI HỒ SƠ ============
def ghi_theo_doi(phieu, duong_dan_word):
    wb = load_workbook(C.FILE_THEO_DOI); ws = wb["TheoDoi"]
    gia_tri = sum(x["kl"] * x["don_gia"] for x in phieu["vat_tu"])
    ws.append([phieu["so_phieu"], phieu["ngay"], phieu["khu"], phieu["giam_sat"], len(phieu["vat_tu"]),
               gia_tri, os.path.basename(duong_dan_word), "Chưa in", "", "", "", ""])
    ws.cell(ws.max_row, 6).number_format = "#,##0"
    wb.save(C.FILE_THEO_DOI)

def cap_nhat_trang_thai(so_phieu, ma_tt, ghi_chu=""):
    wb = load_workbook(C.FILE_THEO_DOI); ws = wb["TheoDoi"]
    hom_nay = datetime.date.today().strftime("%d/%m/%Y")
    cot_ngay = {"dain": 9, "trinhky": 10, "daky": 11}
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(r, 1).value).upper() == so_phieu.upper():
            ws.cell(r, 8).value = C.TRANG_THAI[ma_tt]
            if ma_tt in cot_ngay:
                ws.cell(r, cot_ngay[ma_tt]).value = hom_nay
            if ghi_chu:
                ws.cell(r, 12).value = ghi_chu
            wb.save(C.FILE_THEO_DOI)
            return True
    return False

def ds_chua_xong():
    ws = load_workbook(C.FILE_THEO_DOI)["TheoDoi"]
    return [r for r in ws.iter_rows(min_row=2, values_only=True) if r[0] and r[7] != "Đã ký"]

# ============ 7. CHẠY CẢ 3 THAO TÁC ============
def luu_phieu(phieu):
    phieu["so_phieu"] = so_phieu_moi()
    word = tao_phieu_word(phieu)
    co_cot_khu = ghi_tong_hop(phieu)
    ghi_theo_doi(phieu, word)
    return word, co_cot_khu
