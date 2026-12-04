"""Tạo bộ file mẫu ban đầu: hợp đồng, mẫu phiếu Word, Excel tổng hợp, Excel theo dõi.
Chạy 1 lần:  python tao_file_mau.py
- Nếu đã có file hợp đồng thật: chép đè vào du_lieu/HopDong_KhoiLuong.xlsx (giữ đúng cột) rồi chạy
  python tao_file_mau.py --giu-hop-dong   để chỉ tạo lại 3 file còn lại từ hợp đồng thật.
"""
import os, sys
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import config as C

os.makedirs(os.path.dirname(C.FILE_HOP_DONG), exist_ok=True)
os.makedirs(C.THU_MUC_PHIEU, exist_ok=True)

DAM = Font(bold=True, name="Times New Roman")
NEN = PatternFill("solid", fgColor="DDEBF7")
VIEN = Border(*(Side(style="thin"),) * 4)

def ke_bang(ws, so_cot, dong_cuoi):
    for r in ws.iter_rows(min_row=1, max_row=dong_cuoi, max_col=so_cot):
        for c in r:
            c.border = VIEN

# ---------- 1. File hợp đồng (mẫu – thay bằng file thật) ----------
def tao_hop_dong():
    vt = [("CAP-01", "Cáp điện CXV 4x16mm2", "m", 1500, 285000),
          ("CAP-02", "Cáp điện CXV 4x25mm2", "m", 800, 420000),
          ("CAP-03", "Dây điện CV 2.5mm2", "m", 6000, 9500),
          ("ONG-01", "Ống luồn dây PVC D20", "cây", 900, 18000),
          ("ONG-02", "Ống ruột gà D25", "m", 1200, 7000),
          ("MCB-01", "Aptomat MCB 1P 16A", "cái", 300, 85000),
          ("MCB-02", "Aptomat MCCB 3P 100A", "cái", 20, 2350000),
          ("DEN-01", "Đèn LED panel 600x600 40W", "bộ", 450, 520000),
          ("TU-01", "Tủ điện phân phối DB 24 module", "tủ", 12, 3800000),
          ("MANG-01", "Máng cáp sơn tĩnh điện 200x100", "m", 600, 265000)]
    wb = Workbook(); ws = wb.active; ws.title = "HopDong"
    ws.append(["STT", "Mã VT", "Tên vật tư", "ĐVT", "KL hợp đồng", "Đơn giá"])
    for i, v in enumerate(vt, 1):
        ws.append([i, *v])
    for c in ws[1]: c.font = DAM; c.fill = NEN
    for col, w in zip("ABCDEF", [6, 10, 40, 8, 14, 14]): ws.column_dimensions[col].width = w
    ke_bang(ws, 6, ws.max_row); wb.save(C.FILE_HOP_DONG)

def doc_hop_dong():
    ws = load_workbook(C.FILE_HOP_DONG, data_only=True)["HopDong"]
    return [dict(ma=r[1], ten=r[2], dvt=r[3], kl_hd=r[4] or 0, don_gia=r[5] or 0)
            for r in ws.iter_rows(min_row=2, values_only=True) if r[1]]

# ---------- 2. Mẫu phiếu Word (docxtpl) ----------
def tao_mau_word():
    d = Document()
    for s in d.sections:
        s.left_margin = Cm(3); s.right_margin = Cm(1.5); s.top_margin = Cm(2); s.bottom_margin = Cm(2)
    def p(text, bold=False, center=False, size=13):
        para = d.add_paragraph(); r = para.add_run(text); r.bold = bold; r.font.size = Pt(size)
        if center: para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return para
    p("{{TEN_DU_AN}}", bold=True, center=True)
    p("PHIẾU XÁC NHẬN KHỐI LƯỢNG VẬT TƯ THI CÔNG", bold=True, center=True, size=15)
    p("Số phiếu: {{SO_PHIEU}}", center=True)
    p("Hợp đồng: {{TEN_HOP_DONG}}")
    p("Khu vực thi công: {{KHU}}          Ngày: {{NGAY}}")
    p("Giám sát phụ trách: {{GIAM_SAT}}")
    t = d.add_table(rows=4, cols=5); t.style = "Table Grid"
    tieu_de = ["STT", "Tên vật tư", "ĐVT", "Khối lượng", "Ghi chú"]
    for i, h in enumerate(tieu_de):
        t.cell(0, i).text = h; t.cell(0, i).paragraphs[0].runs[0].bold = True
    t.cell(1, 0).text = "{%tr for r in rows %}"
    for i, k in enumerate(["stt", "ten", "dvt", "kl", "ghi_chu"]):
        t.cell(2, i).text = "{{r.%s}}" % k
    t.cell(3, 0).text = "{%tr endfor %}"
    t.autofit = False
    rong = [Cm(1.5), Cm(7.5), Cm(1.8), Cm(2.7), Cm(3)]
    for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), rong):
        gc.set(qn("w:w"), str(int(w.twips)))
    for i, w in enumerate(rong):
        for row in t.rows: row.cells[i].width = w
    for c in t.rows[0].cells: c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    p("")
    ky = d.add_table(rows=2, cols=3)
    for i, h in enumerate(["GIÁM SÁT KHU VỰC", "CHỈ HUY TRƯỞNG", "ĐẠI DIỆN CHỦ ĐẦU TƯ"]):
        ky.cell(0, i).text = h; ky.cell(0, i).paragraphs[0].runs[0].bold = True
        ky.cell(0, i).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        ky.cell(1, i).text = "(Ký, ghi rõ họ tên)"
        ky.cell(1, i).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    d.save(C.FILE_MAU_WORD)

# ---------- 3. Excel tổng hợp ----------
def tao_tong_hop(vt):
    wb = Workbook()
    nk = wb.active; nk.title = "NhatKy"
    nk.append(["Ngày", "Số phiếu", "Khu", "Giám sát", "Mã VT", "Tên vật tư", "ĐVT",
               "Khối lượng", "Đơn giá", "Thành tiền", "Tin nhắn gốc"])
    for c in nk[1]: c.font = DAM; c.fill = NEN
    for col, w in zip("ABCDEFGHIJK", [12, 12, 10, 18, 10, 38, 7, 12, 13, 15, 40]):
        nk.column_dimensions[col].width = w

    th = wb.create_sheet("TongHop")
    khu = C.DANH_SACH_KHU
    hdr = ["STT", "Mã VT", "Tên vật tư", "ĐVT", "KL hợp đồng", "Đơn giá", *khu,
           "Tổng KL thực hiện", "% so HĐ", "KL còn lại", "Thành tiền"]
    th.append(hdr)
    n = len(khu); c_tong = 7 + n
    L = get_column_letter
    for i, v in enumerate(vt, 2):
        row = [i - 1, v["ma"], v["ten"], v["dvt"], v["kl_hd"], v["don_gia"]]
        for j, k in enumerate(khu):
            row.append(f'=SUMIFS(NhatKy!$H:$H,NhatKy!$E:$E,$B{i},NhatKy!$C:$C,{L(7+j)}$1)')
        row += [f'=SUMIFS(NhatKy!$H:$H,NhatKy!$E:$E,$B{i})',
                f'=IF(E{i}=0,"",{L(c_tong)}{i}/E{i})',
                f'=E{i}-{L(c_tong)}{i}',
                f'={L(c_tong)}{i}*F{i}']
        th.append(row)
        th[f"{L(c_tong+1)}{i}"].number_format = "0.0%"
        for col in (6, c_tong + 3): th.cell(i, col).number_format = "#,##0"
    last = len(vt) + 1
    th.append(["", "", "TỔNG CỘNG", "", "", "", *[""] * n, "", "", "",
               f"=SUM({L(c_tong+3)}2:{L(c_tong+3)}{last})"])
    th.cell(last + 1, c_tong + 3).number_format = "#,##0"; th.cell(last + 1, 3).font = DAM
    for c in th[1]: c.font = DAM; c.fill = NEN; c.alignment = Alignment(wrap_text=True, horizontal="center")
    th.column_dimensions["C"].width = 38
    for j in range(5, c_tong + 4): th.column_dimensions[L(j)].width = 13
    th.freeze_panes = "D2"; ke_bang(th, c_tong + 3, last + 1)
    wb.move_sheet("TongHop", -1)
    wb.save(C.FILE_TONG_HOP)

# ---------- 4. Excel theo dõi hồ sơ ----------
def tao_theo_doi():
    wb = Workbook(); ws = wb.active; ws.title = "TheoDoi"
    ws.append(["Số phiếu", "Ngày phiếu", "Khu", "Giám sát", "Số hạng mục", "Giá trị (đ)",
               "Tên file Word", "Trạng thái", "Ngày in", "Ngày trình ký", "Ngày ký", "Ghi chú"])
    for c in ws[1]: c.font = DAM; c.fill = NEN
    for col, w in zip("ABCDEFGHIJKL", [12, 12, 10, 18, 11, 14, 38, 16, 12, 13, 12, 30]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"; wb.save(C.FILE_THEO_DOI)

if __name__ == "__main__":
    if "--giu-hop-dong" not in sys.argv:
        tao_hop_dong()
    vt = doc_hop_dong()
    tao_mau_word(); tao_tong_hop(vt); tao_theo_doi()
    print(f"Đã tạo bộ file mẫu với {len(vt)} vật tư trong thư mục du_lieu/")
