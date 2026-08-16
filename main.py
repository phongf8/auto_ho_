import openpyxl
from docx import Document
from docx.shared import RGBColor 
import os
import sys
import winsound
import threading
import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from num2words import num2words 
import json  
import comtypes.client 
import io
import json
import os
import zipfile
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import HTMLResponse, StreamingResponse
from docxtpl import DocxTemplate
import openpyxl

app = FastAPI(title="Hệ thống xuất hồ sơ Pro")
# ------------------------------------------------------------------------------
# 1. XÁC ĐỊNH THƯ MỤC GỐC AN TOÀN & ĐỌC CẤU HÌNH ĐỘNG TỪ JSON
# ------------------------------------------------------------------------------
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CONFIG_PATH = os.path.join(BASE_DIR, "config.json")

THU_MUC_QUICK_LINKS = {}
GROUP_HOP_DONG = []
GROUP_CDT = []
GROUP_NHA_THAU = []
FIELDS = []
SOFTWARE_NAME = "HỆ THỐNG XUẤT HỒ SƠ TỰ ĐỘNG PRO"
BRAND_NAME = "CÔNG TY TNHH NGỌC HÂN"

try:
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            config_data = json.load(f)
            SOFTWARE_NAME = config_data.get("SOFTWARE_NAME", SOFTWARE_NAME)
            BRAND_NAME = config_data.get("BRAND_NAME", BRAND_NAME)
            
            projects = config_data.get("PROJECTS", {})
            for name, folder in projects.items():
                THU_MUC_QUICK_LINKS[name] = os.path.join(BASE_DIR, folder)
                
            fields_config = config_data.get("FIELDS_CONFIG", {})
            GROUP_HOP_DONG = [tuple(x) for x in fields_config.get("GROUP_HOP_DONG", [])]
            GROUP_CDT = [tuple(x) for x in fields_config.get("GROUP_CDT", [])]
            GROUP_NHA_THAU = [tuple(x) for x in fields_config.get("GROUP_NHA_THAU", [])]
            
            FIELDS = GROUP_HOP_DONG + GROUP_CDT + GROUP_NHA_THAU
            print("[OK] Đã nạp cấu hình thành công từ config.json")
    else:
        messagebox.showerror("Thiếu File Cấu Hình", f"Không tìm thấy file {CONFIG_PATH}!\nVui lòng tạo file này trước khi khởi động ứng dụng.")
        sys.exit()
except Exception as e:
    messagebox.showerror("Lỗi Cấu Hình JSON", f"Cấu trúc file config.json bị lỗi cú pháp!\nChi tiết: {str(e)}")
    sys.exit()

# ------------------------------------------------------------------------------
# 2. KHỞI TẠO CÁC BIẾN HỆ THỐNG TOÀN CỤC & MÃ MÀU CHUẨN UX
# ------------------------------------------------------------------------------
PURPLE_COLOR = RGBColor(128, 0, 128)
entries = {}
danh_sach_thu_muc = [] 
thu_muc_out_cuoi = ""
db_cdt = {}  
db_nhathau = {}  

COLOR_BG = "#ffffff"
COLOR_ORANGE = "#f97316"       
COLOR_ORANGE_HOVER = "#c2410c" 
COLOR_TEXT = "#1e293b"         
COLOR_TEXT_MUTED = "#64748b"   
COLOR_BORDER_STATIC = "#94a3b8" # Màu xám đậm rõ nét cho trạng thái tĩnh

PASTEL_COLORS = [
    {"bg": "#e0f2fe", "fg": "#0369a1", "hover": "#bae6fd"},  
    {"bg": "#fce7f3", "fg": "#be185d", "hover": "#fbcfe8"},  
    {"bg": "#f3e8ff", "fg": "#6b21a8", "hover": "#e9d5ff"},  
    {"bg": "#ccfbf1", "fg": "#0f766e", "hover": "#99f6e4"},  
    {"bg": "#fef9c3", "fg": "#a16207", "hover": "#fef08a"},  
]

def VND_chu_hoa_dau(van_ban):
    if not van_ban: return ""
    return van_ban[0].upper() + van_ban[1:] + " đồng chẵn."

def tu_dong_dich_tien(event=None):
    if "{{gia-tri-hop-dong}}" not in entries or "{{gia-tien-bang-chu}}" not in entries:
        return
    ent = entries["{{gia-tri-hop-dong}}"]
    vi_tri_con_tro = ent.index(tk.INSERT)
    chuoi_goc = ent.get().strip()
    so_sach = chuoi_goc.replace(".", "").replace(",", "").replace(" ", "")
    
    if so_sach.isdigit():
        so_da_format = "{:,}".format(int(so_sach)).replace(",", ".")
        if chuoi_goc != so_da_format:
            ent.delete(0, tk.END)
            ent.insert(0, so_da_format)
            try: ent.icursor(vi_tri_con_tro + (len(so_da_format) - len(chuoi_goc)))
            except: pass
            
        try:
            chu_tien = num2words(int(so_sach), lang='vi')
            chu_tien_chuan = VND_chu_hoa_dau(chu_tien)
            entries["{{gia-tien-bang-chu}}"].delete(0, tk.END)
            entries["{{gia-tien-bang-chu}}"].insert(0, chu_tien_chuan)
        except Exception:
            pass

def safe_replace_text(paragraph, data):
    for key, value in data.items():
        if key not in paragraph.text:
            continue
        for run in paragraph.runs:
            if key in run.text:
                run.text = run.text.replace(key, value)
                run.font.color.rgb = PURPLE_COLOR
        if key in paragraph.text:
            i = 0
            while i < len(paragraph.runs):
                run = paragraph.runs[i]
                if key[0] in run.text:
                    match_text = ""
                    match_runs = []
                    for j in range(i, len(paragraph.runs)):
                        match_text += paragraph.runs[j].text
                        match_runs.append(paragraph.runs[j])
                        if key in match_text:
                            first_run = match_runs[0]
                            combined_text = "".join([r.text for r in match_runs])
                            new_text = combined_text.replace(key, value)
                            first_run.text = new_text
                            first_run.font.color.rgb = PURPLE_COLOR
                            for r in match_runs[1:]:
                                r.text = ""
                            break
                i += 1

def docx_replace_smart(doc, data):
    for p in doc.paragraphs:
        safe_replace_text(p, data)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    safe_replace_text(p, data)
    for section in doc.sections:
        for p in section.header.paragraphs:
            safe_replace_text(p, data)
        for p in section.footer.paragraphs:
            safe_replace_text(p, data)

def ghi_log(chuoi_text, kieu_chu="normal"):
    txt_log.config(state="normal")
    thoi_gian = datetime.datetime.now().strftime("[%H:%M:%S] ")
    txt_log.insert(tk.END, thoi_gian + chuoi_text + "\n", kieu_chu)
    txt_log.see(tk.END)
    txt_log.config(state="disabled")
    
    if kieu_chu == "error":
        lbl_status_1.config(text="⚠️ Trạng thái: Phát sinh lỗi hệ thống!", fg="#dc3545")
        lbl_status_2.config(text=f"Nhật ký lỗi: {chuoi_text}", fg="#dc3545")
    elif kieu_chu == "success":
        lbl_status_1.config(text="🎉 Trạng thái: Tiến trình hoàn tất xuất sắc!", fg="#20c997")
        lbl_status_2.config(text=f"Nhật ký: {chuoi_text}", fg=COLOR_TEXT_MUTED)
    else:
        lbl_status_1.config(text="⚙️ Trạng thái: Hệ thống đang xử lý dữ liệu hồ sơ...", fg=COLOR_TEXT)
        lbl_status_2.config(text=f"Nhật ký: {chuoi_text}", fg=COLOR_TEXT_MUTED)
        
    root.update_idletasks()

def on_cdt_changed(event):
    ten_cdt = entries["{{chu-dau-tu}}"].get()
    if ten_cdt in db_cdt:
        info = db_cdt[ten_cdt]
        fields_to_fill = ["{{male-cdt}}","{{dai-dien-cdt}}", "{{chuc-vu-cdt}}", "{{sdt-cdt}}", "{{stk-cdt}}", "{{mst-cdt}}"]
        for key in fields_to_fill:
            if key in entries:
                entries[key].delete(0, tk.END)
                entries[key].insert(0, info.get(key, ""))

def on_nhathau_changed(event):
    ten_nt = entries["{{nha-thau}}"].get()
    if ten_nt in db_nhathau:
        info = db_nhathau[ten_nt]
        fields_to_fill = ["{{male-nha-thau}}","{{dai-dien-nha-thau}}", "{{dia-chi-nha-thau}}", "{{chuc-vu-nha-thau}}", "{{sdt-nha-thau}}", "{{stk-nha-thau}}", "{{mst-nha-thau}}"]
        for key in fields_to_fill:
            if key in entries:
                entries[key].delete(0, tk.END)
                entries[key].insert(0, info.get(key, ""))

def load_data_from_excel(thu_muc_chinh):
    file_excel = os.path.join(thu_muc_chinh, "nhap_lieu.xlsx")
    if os.path.exists(file_excel):
        wb = None
        try:
            wb = openpyxl.load_workbook(file_excel, data_only=True)
            db_cdt.clear()
            if "ChuDauTu" in wb.sheetnames:
                sheet_cdt = wb["ChuDauTu"]
                for row in sheet_cdt.iter_rows(min_row=2, values_only=True):
                    if row[0]: 
                        db_cdt[str(row[0]).strip()] = {
                            "{{male-cdt}}": str(row[1]).strip() if row[1] is not None else "",
                            "{{dai-dien-cdt}}": str(row[2]).strip() if row[2] is not None else "",
                            "{{chuc-vu-cdt}}": str(row[3]).strip() if row[3] is not None else "",
                            "{{sdt-cdt}}": str(row[4]).strip() if row[4] is not None else "",
                            "{{stk-cdt}}": str(row[5]).strip() if row[5] is not None else "",
                            "{{mst-cdt}}": str(row[6]).strip() if row[6] is not None else ""
                        }
                if "{{chu-dau-tu}}" in entries:
                    entries["{{chu-dau-tu}}"]['values'] = list(db_cdt.keys())

            db_nhathau.clear()
            if "NhaThau" in wb.sheetnames:
                sheet_nt = wb["NhaThau"]
                for row in sheet_nt.iter_rows(min_row=2, values_only=True):
                    if row[0]: 
                        db_nhathau[str(row[0]).strip()] = {
                            "{{male-nha-thau}}": str(row[1]).strip() if row[1] is not None else "",
                            "{{dai-dien-nha-thau}}": str(row[2]).strip() if row[2] is not None else "",
                            "{{dia-chi-nha-thau}}": str(row[3]).strip() if row[3] is not None else "",
                            "{{chuc-vu-nha-thau}}": str(row[4]).strip() if row[4] is not None else "",
                            "{{sdt-nha-thau}}": str(row[5]).strip() if row[5] is not None else "",
                            "{{stk-nha-thau}}": str(row[6]).strip() if row[6] is not None else "",
                            "{{mst-nha-thau}}": str(row[7]).strip() if row[7] is not None else ""
                        }
                if "{{nha-thau}}" in entries:
                    entries["{{nha-thau}}"]['values'] = list(db_nhathau.keys())

            sheet = wb["NhapLieu"] if "NhapLieu" in wb.sheetnames else wb.active
            for key, label, cell_coord in FIELDS:
                if key in entries:
                    val = sheet[cell_coord].value
                    entries[key].delete(0, tk.END)
                    if val is not None:
                        entries[key].insert(0, str(val).strip())
            
            tu_dong_dich_tien()
            ghi_log(f"Đã nạp bộ dữ liệu xem trước dự án: {os.path.basename(thu_muc_chinh)}")
        except Exception as e:
            ghi_log(f"Lỗi hiển thị dữ liệu xem trước: {str(e)}", "error")
        finally:
            if wb is not None:
                wb.close()
    root.update_idletasks()

def browse_multiple_folders():
    global danh_sach_thu_muc
    thu_muc = filedialog.askdirectory(title="Chọn các thư mục dự án cần làm hồ sơ")
    if thu_muc:
        ap_dung_thu_muc_kiem_tra(thu_muc)

def ap_dung_thu_muc_kiem_tra(duong_dan_thu_muc):
    global danh_sach_thu_muc
    thu_muc_abs = os.path.abspath(duong_dan_thu_muc)
    if thu_muc_abs not in danh_sach_thu_muc:
        danh_sach_thu_muc.append(thu_muc_abs)
        van_ban_hien_thi = f"📁 Đang làm việc: {os.path.basename(thu_muc_abs)} (Hàng đợi đang xếp: {len(danh_sach_thu_muc)} thư mục)"
        lbl_path.config(text=van_ban_hien_thi, fg=COLOR_TEXT)
        ghi_log(f"Đã xếp hàng thư mục dự án: {os.path.basename(thu_muc_abs)}")
        load_data_from_excel(thu_muc_abs)
        btn_run.config(state="normal", bg=COLOR_ORANGE)

def thread_xu_ly_ho_so():
    if danh_sach_thu_muc:
        thu_muc_cuoi = danh_sach_thu_muc[-1]
        file_excel_cuoi = os.path.join(thu_muc_cuoi, "nhap_lieu.xlsx")
        wb_save = None
        try:
            if os.path.exists(file_excel_cuoi):
                wb_save = openpyxl.load_workbook(file_excel_cuoi)
                sheet = wb_save["NhapLieu"] if "NhapLieu" in wb_save.sheetnames else wb_save.active
                for key, label, cell_coord in FIELDS:
                    if key in entries:
                        try:
                            if not cell_coord or not isinstance(cell_coord, str): continue
                            sheet[cell_coord] = entries[key].get().strip()
                        except Exception: 
                            continue
                wb_save.save(file_excel_cuoi)
                ghi_log("Đã tự động ghi lưu dữ liệu từ Form vào file Excel.")
        except Exception as excel_err:
            winsound.PlaySound("SystemHand", winsound.SND_ALIAS)
            messagebox.showerror("Lỗi Khóa File", f"Hãy TẮT file Excel đang mở trước khi bấm chạy!\nChi tiết: {str(excel_err)}")
            kich_hoat_lai_giao_dien()
            return
        finally:
            if wb_save is not None:
                try: wb_save.close()
                except: pass
    
    global thu_muc_out_cuoi
    btn_run.config(state="disabled", text="💥 HỆ THỐNG ĐANG BIÊN TẬP HỒ SƠ TỰ ĐỘNG...", bg="#cbd5e1", fg=COLOR_TEXT_MUTED)
    btn_browse.config(state="disabled")
    btn_clear.config(state="disabled")
    btn_open_dir.config(state="disabled")
    
    progress_bar['value'] = 0
    txt_log.config(state="normal")
    txt_log.delete('1.0', tk.END)
    txt_log.config(state="disabled")

    tong_so_thu_muc = len(danh_sach_thu_muc)
    tong_so_file_da_xuat = 0
    co_check_pdf = var_pdf.get()

    word_app = None
    if co_check_pdf:
        try:
            comtypes.CoInitialize() 
            word_app = comtypes.client.CreateObject('Word.Application')
            word_app.Visible = False
        except Exception as init_word_err:
            ghi_log(f"[!] Không khởi động được MS Word độc lập: {str(init_word_err)}", "error")

    for index, thu_muc_hien_tai in enumerate(danh_sach_thu_muc):
        ghi_log(f"Đang xử lý gói ({index+1}/{tong_so_thu_muc}): {os.path.basename(thu_muc_hien_tai)}")
        file_excel = os.path.join(thu_muc_hien_tai, "nhap_lieu.xlsx")
        
        if not os.path.exists(file_excel):
            ghi_log("Lỗi: Không tìm thấy file nhap_lieu.xlsx!", "error")
            cap_nhat_progress(index + 1, tong_so_thu_muc)
            continue
            
        wb_read = None
        try:
            wb_read = openpyxl.load_workbook(file_excel, data_only=True)
            sheet = wb_read["NhapLieu"] if "NhapLieu" in wb_read.sheetnames else wb_read.active
            
            thong_tin_thu_muc = {}
            for key, label, cell_coord in FIELDS:
                val = sheet[cell_coord].value
                thong_tin_thu_muc[key] = str(val).strip() if val is not None else ""
                
            ten_goi_thau = thong_tin_thu_muc.get("{{ten-goi-thau}}", "")
            for char in ['\\', '/', ':', '*', '?', '"', '<', '>', '|']:
                ten_goi_thau = ten_goi_thau.replace(char, "")

            cac_file_mau = [f for f in os.listdir(thu_muc_hien_tai) if f.lower().endswith(".docx") and not f.startswith("HoSo_")]
            if not cac_file_mau:
                ghi_log("Lỗi: Thiếu file Word mẫu (.docx) trong thư mục!", "error")
                cap_nhat_progress(index + 1, tong_so_thu_muc)
                continue

            thu_muc_out = os.path.join(thu_muc_hien_tai, "HoSo_Xuat_Ban")
            os.makedirs(thu_muc_out, exist_ok=True)
            thu_muc_out_cuoi = thu_muc_out  

            for file_mau in cac_file_mau:
                duong_dan_mau = os.path.join(thu_muc_hien_tai, file_mau)
                doc = Document(duong_dan_mau)
                docx_replace_smart(doc, thong_tin_thu_muc)
                
                name_part, ext_part = os.path.splitext(file_mau)
                new_filename = f"{name_part}_{ten_goi_thau}{ext_part}" if ten_goi_thau else f"HoSo_{file_mau}"
                duong_dan_word_out = os.path.abspath(os.path.join(thu_muc_out, new_filename))
                
                doc.save(duong_dan_word_out)
                ghi_log(f"Đã tạo file Word mới: {new_filename}")
                tong_so_file_da_xuat += 1
                
                if co_check_pdf and word_app is not None:
                    ghi_log(f"Đang sinh bản PDF chất lượng cao cho {new_filename}...")
                    pdf_filename = f"{name_part}_{ten_goi_thau}.pdf" if ten_goi_thau else f"HoSo_{name_part}.pdf"
                    duong_dan_pdf_out = os.path.abspath(os.path.join(thu_muc_out, pdf_filename))
                    try:
                        word_doc = word_app.Documents.Open(duong_dan_word_out)
                        word_doc.SaveAs(duong_dan_pdf_out, FileFormat=17)
                        word_doc.Close()
                        ghi_log(f"Xuất PDF thành công.")
                    except Exception as pdf_error:
                        ghi_log(f"Thất bại xuất PDF: {str(pdf_error)}", "error")

        except Exception as e:
            ghi_log(f"Lỗi hệ thống khi quét hồ sơ: {str(e)}", "error")
        finally:
            if wb_read is not None:
                wb_read.close()
        
        cap_nhat_progress(index + 1, tong_so_thu_muc)

    if word_app is not None:
        try:
            word_app.Quit()
            comtypes.CoUninitialize()
        except: pass

    if tong_so_file_da_xuat > 0:
        try: winsound.PlaySound("SystemNotification", winsound.SND_ALIAS | winsound.SND_ASYNC)
        except Exception: pass
        ghi_log(f"Hoàn thành xuất bản tự động {tong_so_file_da_xuat} tài liệu!", "success")
        messagebox.showinfo("Thành công", f"Đã xuất bản tự động thành công {tong_so_file_da_xuat} tài liệu!")
        btn_open_dir.config(state="normal") 
    else:
        try: winsound.PlaySound("SystemHand", winsound.SND_ALIAS)
        except Exception: pass
        ghi_log("TIẾN TRÌNH THẤT BẠI. KHÔNG CÓ FILE ĐƯỢC IN RA!", "error")
        messagebox.showwarning("Cảnh báo", "Không xuất được file nào. Vui lòng kiểm tra lại cấu trúc dữ liệu.")

    kich_hoat_lai_giao_dien()

def cap_nhat_progress(hien_tai, tong_so):
    phan_tram = int((hien_tai / tong_so) * 100)
    progress_bar['value'] = phan_tram
    root.update_idletasks()

def kich_hoat_lai_giao_dien():
    btn_run.config(state="normal", text="⚡ KÍCH HOẠT TIẾN TRÌNH XUẤT HỒ SƠ", bg=COLOR_ORANGE, fg="white")
    btn_browse.config(state="normal")
    btn_clear.config(state="normal")
    if thu_muc_out_cuoi:
        btn_open_dir.config(state="normal")

def chay_tien_trinh_ngam():
    thread = threading.Thread(target=thread_xu_ly_ho_so)
    thread.daemon = True
    thread.start()

def mo_nhanh_thu_muc_output():
    if thu_muc_out_cuoi and os.path.exists(thu_muc_out_cuoi):
        os.startfile(thu_muc_out_cuoi)
    else:
        messagebox.showwarning("Thông báo", "Chưa tìm thấy thư mục đầu ra của dự án nào!")

def clear_selected_folders():
    global danh_sach_thu_muc, thu_muc_out_cuoi
    danh_sach_thu_muc.clear()
    thu_muc_out_cuoi = ""
    lbl_path.config(text="Chưa chọn thư mục nào. Vui lòng thêm thư mục dự án...", fg=COLOR_TEXT_MUTED)
    btn_run.config(state="disabled", bg="#cbd5e1")
    btn_open_dir.config(state="disabled")
    progress_bar['value'] = 0
    for key in FIELDS:
        if key[0] in entries:
            entries[key[0]].delete(0, tk.END)
    txt_log.config(state="normal")
    txt_log.delete('1.0', tk.END)
    txt_log.config(state="disabled")
    lbl_status_1.config(text="Trạng thái: Đã xóa sạch hàng đợi. Hệ thống trống.", fg=COLOR_TEXT)
    lbl_status_2.config(text="Nhật ký: Sẵn sàng nhận nhiệm vụ mới từ fen.", fg=COLOR_TEXT_MUTED)

# ==========================================
# 2. API TRẢ VỀ GIAO DIỆN WEB & XỬ LÝ FILE
# ==========================================

# Khi truy cập trang web, hiển thị giao diện index.html
@app.get("/", response_class=HTMLResponse)
def read_root():
    if os.path.exists("index.html"):
        with open("index.html", "r", encoding="utf-8") as f:
            return f.read()
    return "<h1>Chưa tìm thấy file index.html!</h1>"

# API đọc file config.json gửi lên giao diện
@app.get("/api/config")
def get_config():
    if os.path.exists("config.json"):
        with open("config.json", "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

# API nhận dữ liệu từ Web và dùng Python xử lý file Word
@app.post("/api/process")
async def process_documents(
    data_json: str = Form(...), files: list[UploadFile] = File(...)
):
    try:
        data_input = json.loads(data_json)
        zip_buffer = io.BytesIO()

        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
            for file in files:
                file_bytes = await file.read()
                doc_stream = io.BytesIO(file_bytes)

                # Dùng docxtpl của Python render (chính là logic code Python bạn đang làm)
                doc = DocxTemplate(doc_stream)
                doc.render(data_input)

                output_stream = io.BytesIO()
                doc.save(output_stream)

                ten_goi_thau = data_input.get("ten-goi-thau", "")
                suffix = f"_{ten_goi_thau}" if ten_goi_thau else ""
                ten_file_moi = (
                    f"{os.path.splitext(file.filename)[0]}{suffix}.docx"
                )

                zip_file.writestr(ten_file_moi, output_stream.getvalue())

        zip_buffer.seek(0)
        return StreamingResponse(
            zip_buffer,
            media_type="application/zip",
            headers={
                "Content-Disposition": "attachment; filename=HoSo_Xuat_Ban.zip"
            },
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="0.0.0.0", port=8000)