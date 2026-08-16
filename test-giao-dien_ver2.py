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
import re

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
COLOR_BORDER_STATIC = "#94a3b8" 
COLOR_BORDER_LINE = "#cbd5e1"    # Đường kẻ xám mảnh tinh tế
COLOR_PLACEHOLDER = "#f26739"   # Màu cam bắt mắt cho chữ gợi ý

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

# ------------------------------------------------------------------------------
# HÀM THUẬT TOÁN MỚI: TỰ ĐỘNG CHUYỂN KIỂU CHỮ THEO TỪ KHÓA TRONG FILE WORD
# ------------------------------------------------------------------------------
def Bien_Doi_Chu_Theo_Tu_Khoa(ruot_tu_khoa, gia_tri_nhap):
    """
    Phân tích kiểu gõ của từ khóa trong Word để biến đổi chuỗi nhập vào:
    - {{CHU_DAU_TU}} -> PHÒNG KINH TẾ (In hoa)
    - {{Chu_Dau_Tu}} -> Phòng Kinh Tế (Viết hoa đầu từ)
    - {{chu_dau_tu}} -> phòng kinh tế (Viết thường)
    - {{chu-dau-tu}} -> Phòng Kinh Tế (Giữ nguyên gốc)
    """
    if not gia_tri_nhap: return ""
    
    # Loại bỏ dấu gạch ngang/gạch dưới để kiểm tra hoa thường
    chuoi_sach = ruot_tu_khoa.replace("_", "").replace("-", "")
    
    if chuoi_sach.isupper():
        return gia_tri_nhap.upper()
    elif chuoi_sach.islower():
        return gia_tri_nhap.lower()
    elif ruot_tu_khoa.replace("-", "_").istitle():
        return gia_tri_nhap.title()
    
    return gia_tri_nhap

def safe_replace_text(paragraph, data):
    """
    Thay thế từ khóa thông minh không phân biệt hoa/thường hay gạch ngang/dưới.
    Tự đồng bộ kiểu chữ trong Word theo định dạng của Tag {{...}}.
    """
    # 1. Chuẩn hóa bộ từ khóa dữ liệu sang dạng Regex linh hoạt
    map_du_lieu = {}
    for k, v in data.items():
        ten_goc = k.replace("{", "").replace("}", "").strip()
        # Tạo regex cho phép thay thế linh hoạt dấu '-' hoặc '_'
        pattern_str = r"\{\{\s*" + re.escape(ten_goc).replace(r"\-", r"[\-_]") + r"\s*\}\}"
        map_du_lieu[pattern_str] = v

    # 2. Xử lý quét thay thế trên đoạn văn (Paragraph)
    full_text = paragraph.text
    for pattern_str, gia_tri_goc in map_du_lieu.items():
        matches = list(re.finditer(pattern_str, full_text, re.IGNORECASE))
        if not matches:
            continue
            
        # Tìm và thay thế từng từ khóa xuất hiện
        for m in reversed(matches):
            tu_khoa_found = m.group(0) # Ví dụ tìm thấy: {{CHU_DAU_TU}}
            ruot = tu_khoa_found.replace("{", "").replace("}", "").strip()
            
            # Biến đổi giá trị nhập liệu theo đúng kiểu chữ của tu_khoa_found
            gia_tri_bien_doi = Bien_Doi_Chu_Theo_Tu_Khoa(ruot, gia_tri_goc)
            
            # Thay thế trên từng Run để giữ nguyên định dạng (Style, Font, Color)
            for run in paragraph.runs:
                if tu_khoa_found in run.text:
                    run.text = run.text.replace(tu_khoa_found, gia_tri_bien_doi)
                    run.font.color.rgb = PURPLE_COLOR

            # Xử lý trường hợp từ khóa bị chia nhỏ rải rác qua nhiều Run liên tiếp
            if tu_khoa_found in paragraph.text:
                i = 0
                while i < len(paragraph.runs):
                    run = paragraph.runs[i]
                    if tu_khoa_found[0] in run.text:
                        match_text = ""
                        match_runs = []
                        for j in range(i, len(paragraph.runs)):
                            match_text += paragraph.runs[j].text
                            match_runs.append(paragraph.runs[j])
                            if tu_khoa_found in match_text:
                                first_run = match_runs[0]
                                combined_text = "".join([r.text for r in match_runs])
                                new_text = combined_text.replace(tu_khoa_found, gia_tri_bien_doi)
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
                entries[key].config(fg="black") # Chuyển chữ về đen khi chọn combobox

def on_nhathau_changed(event):
    ten_nt = entries["{{nha-thau}}"].get()
    if ten_nt in db_nhathau:
        info = db_nhathau[ten_nt]
        fields_to_fill = ["{{male-nha-thau}}","{{dai-dien-nha-thau}}", "{{dia-chi-nha-thau}}", "{{chuc-vu-nha-thau}}", "{{sdt-nha-thau}}", "{{stk-nha-thau}}", "{{mst-nha-thau}}"]
        for key in fields_to_fill:
            if key in entries:
                entries[key].delete(0, tk.END)
                entries[key].insert(0, info.get(key, ""))
                entries[key].config(fg="black") # Chuyển chữ về đen khi chọn combobox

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
                        entries[key].config(fg="black")
            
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
                            val_get = entries[key].get().strip()
                            # Nếu là chữ ví dụ mẫu thì không lưu vào Excel
                            if "Ví dụ:" not in val_get:
                                sheet[cell_coord] = val_get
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

# ------------------------------------------------------------------------------
# 3. XÂY DỰNG KHUNG ĐỒ HỌA ĐỒNG BỘ 100% UX
# ------------------------------------------------------------------------------
root = tk.Tk()
root.title(f"{SOFTWARE_NAME} - {BRAND_NAME}")

screen_width = root.winfo_screenwidth()
screen_height = root.winfo_screenheight()
window_width = int(screen_width * 0.8)
window_height = int(screen_height * 0.85)
start_x = int((screen_width - window_width) / 2)
start_y = int((screen_height - window_height) / 2)
root.geometry(f"{window_width}x{window_height}+{start_x}+{start_y}")
root.configure(bg=COLOR_BG)

root.grid_rowconfigure(0, weight=0) 
root.grid_rowconfigure(1, weight=1) 
root.grid_rowconfigure(2, weight=0) 
root.grid_columnconfigure(0, weight=1)

style = ttk.Style()
style.theme_use("clam")
style.configure("Vertical.TScrollbar", background="#e2e8f0", troughcolor=COLOR_BG, bordercolor="#e2e8f0")
style.layout("Orange.TProgressbar", style.layout("Horizontal.TProgressbar"))
style.configure("Orange.TProgressbar", thickness=8, troughcolor="#f1f5f9", background=COLOR_ORANGE, bordercolor="#f1f5f9")

style.configure("TCombobox", 
                fieldbackground="#ffffff", 
                background="#ffffff", 
                darkcolor=COLOR_BORDER_STATIC, 
                lightcolor=COLOR_BORDER_STATIC,
                bordercolor=COLOR_BORDER_STATIC,
                arrowcolor=COLOR_TEXT_MUTED,
                font=("Segoe UI", 10))

# ------------------------------------------------------------------------------
# TẦNG 1: TOP PANEL
# ------------------------------------------------------------------------------
top_panel = tk.Frame(root, bg=COLOR_BG, padx=20, pady=5)
top_panel.grid(row=0, column=0, sticky="ew")

row_system_btns = tk.Frame(top_panel, bg=COLOR_BG, pady=6)
row_system_btns.pack(fill="x")

btn_browse = tk.Button(row_system_btns, text="＋ Thêm Thư Mục", font=("Segoe UI", 9, "bold"), bg=COLOR_ORANGE, fg="white", bd=0, padx=15, pady=6, cursor="hand2", activebackground=COLOR_ORANGE_HOVER, activeforeground="white", command=browse_multiple_folders)
btn_browse.pack(side="left", padx=(0, 10))

btn_clear = tk.Button(row_system_btns, text="🗑 Xóa Hàng Đợi", font=("Segoe UI", 9, "bold"), bg=COLOR_ORANGE, fg="white", bd=0, padx=15, pady=6, cursor="hand2", activebackground=COLOR_ORANGE_HOVER, activeforeground="white", command=clear_selected_folders)
btn_clear.pack(side="left", padx=10)

btn_open_dir = tk.Button(row_system_btns, text="📂 Mở Thư Mục Bản In", font=("Segoe UI", 9, "bold"), bg=COLOR_ORANGE, fg="white", disabledforeground="#94a3b8", state="disabled", bd=0, padx=15, pady=6, cursor="hand2", activebackground=COLOR_ORANGE_HOVER, activeforeground="white", command=mo_nhanh_thu_muc_output)
btn_open_dir.pack(side="left", padx=10)

var_pdf = tk.IntVar(value=0)
chk_pdf = tk.Checkbutton(row_system_btns, text="Biên dịch tệp PDF kèm theo", variable=var_pdf, font=("Segoe UI", 9), bg=COLOR_BG, fg=COLOR_TEXT, selectcolor="#ffffff", activebackground=COLOR_BG, activeforeground=COLOR_TEXT)
chk_pdf.pack(side="right", padx=10)

row_project_btns = tk.Frame(top_panel, bg=COLOR_BG, pady=6)
row_project_btns.pack(fill="x")

lbl_hint_project = tk.Label(row_project_btns, text="Lối tắt dự án:", font=("Segoe UI", 9, "bold"), fg=COLOR_TEXT_MUTED, bg=COLOR_BG)
lbl_hint_project.pack(side="left", padx=(0, 8))

def set_pastel_hover(button, bg_color, hover_color):
    button.bind("<Enter>", lambda e: button.config(bg=hover_color))
    button.bind("<Leave>", lambda e: button.config(bg=bg_color))

for idx, name_btn in enumerate(THU_MUC_QUICK_LINKS.keys()):
    color_pack = PASTEL_COLORS[idx % len(PASTEL_COLORS)]
    btn_q = tk.Button(
        row_project_btns, 
        text=f"📁 {name_btn}", 
        font=("Segoe UI", 9, "bold"), 
        bg=color_pack["bg"], 
        fg=color_pack["fg"], 
        bd=0, 
        padx=14, 
        pady=5, 
        cursor="hand2", 
        activebackground=color_pack["hover"], 
        activeforeground=color_pack["fg"],
        command=lambda name=name_btn: ap_dung_thu_muc_kiem_tra(THU_MUC_QUICK_LINKS[name])
    )
    btn_q.pack(side="left", padx=5)
    set_pastel_hover(btn_q, color_pack["bg"], color_pack["hover"])

# Đường kẻ phân chia mảnh Tầng 1
line_top = tk.Frame(root, bg=COLOR_BORDER_LINE, height=1)
line_top.grid(row=0, column=0, sticky="s")

# ------------------------------------------------------------------------------
# TẦNG 2: BODY PANEL (FORM NHẬP LIỆU)
# ------------------------------------------------------------------------------
workspace = tk.Frame(root, bg=COLOR_BG, padx=20, pady=15)
workspace.grid(row=1, column=0, sticky="nsew")

lbl_path = tk.Label(workspace, text="Chưa chọn thư mục nào. Vui lòng bấm nút Thêm Thư Mục hoặc chọn nhanh dự án...", font=("Segoe UI", 10, "bold"), fg=COLOR_TEXT_MUTED, bg=COLOR_BG)
lbl_path.pack(anchor="w", pady=(0, 10))

canvas = tk.Canvas(workspace, bg=COLOR_BG, bd=0, highlightthickness=0)
scrollbar = ttk.Scrollbar(workspace, orient="vertical", command=canvas.yview)
scrollable_frame = tk.Frame(canvas, bg=COLOR_BG)

canvas.bind('<Configure>', lambda e: canvas.itemconfig(canvas_window, width=e.width))
scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
canvas_window = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
canvas.configure(yscrollcommand=scrollbar.set)

def _on_mousewheel(event):
    canvas.yview_scroll(int(-1*(event.delta/120)), "units")
canvas.bind_all("<MouseWheel>", _on_mousewheel)

canvas.pack(side="left", fill="both", expand=True)
scrollbar.pack(side="right", fill="y")

def lay_placeholder_thong_minh(key, label_text):
    if "ngày" in label_text.lower(): return "Ví dụ: 25/12/2026"
    if "thứ ngày" in label_text.lower(): return "Ví dụ: ngày 25 tháng 12 năm 2026"
    if "tiền" in label_text.lower() or "giá trị" in label_text.lower(): return "Ví dụ: 500.000.000"
    if "số" in label_text.lower() and "đồng" not in label_text.lower(): return "Ví dụ: Số 12/2026"
    if "mã số thuế" in label_text.lower() or "mst" in label_text.lower(): return "Ví dụ: 0102345678"
    if "tài khoản" in label_text.lower() or "stk" in label_text.lower(): return "Ví dụ: 190345678910"
    if "điện thoại" in label_text.lower() or "sđt" in label_text.lower(): return "Ví dụ: 0912.345.678"
    return f"Ví dụ: Nhập {label_text.lower()}..."

def build_group_ui(parent_frame, title_text, list_fields):
    if not list_fields: return
    card = tk.LabelFrame(parent_frame, text=f"  {title_text}  ", font=("Segoe UI", 10, "bold"), bg=COLOR_BG, fg=COLOR_ORANGE, bd=1, relief="solid")
    card.pack(fill="x", padx=5, pady=10, ipady=8)
    
    for item in list_fields:
        key = item[0]
        label = item[1]
        row = tk.Frame(card, bg=COLOR_BG)
        row.pack(fill="x", pady=6, padx=12) 
        row.grid_columnconfigure(2, weight=1)
        
        clean_label = label.split(" (")[0]
        lbl_num = label.split(" (")[-1].replace(")", "") if "(" in label else ""
        
        # Đã cập nhật: Width 28, IN HOA + IN ĐẬM cho tiêu đề thẳng tắp
        lbl_text = tk.Label(row, text=clean_label.upper(), width=28, anchor="w", font=("Segoe UI", 9, "bold"), fg=COLOR_TEXT, bg=COLOR_BG)
        lbl_text.grid(row=0, column=0, sticky="w", pady=2)
        
        if lbl_num:
            lbl_tag = tk.Label(row, text=lbl_num, width=5, font=("Segoe UI", 8, "bold"), fg=COLOR_ORANGE, bg="#fff7ed", anchor="center")
            lbl_tag.grid(row=0, column=1, padx=(0, 10), sticky="w")

        if key in ["{{chu-dau-tu}}", "{{nha-thau}}"]:
            ent = ttk.Combobox(row, font=("Segoe UI", 10), style="TCombobox")
            ent.grid(row=0, column=2, sticky="ew", ipady=4) 
            if key == "{{chu-dau-tu}}":
                ent.bind("<<ComboboxSelected>>", on_cdt_changed)
            else:
                ent.bind("<<ComboboxSelected>>", on_nhathau_changed)
        else:
            # Hiển thị chữ gợi ý mẫu màu CAM nổi bật
            ent = tk.Entry(row, font=("Segoe UI", 11), bg="#ffffff", fg=COLOR_PLACEHOLDER, bd=1, relief="solid", highlightthickness=0)
            ent.grid(row=0, column=2, sticky="ew", ipady=5, padx=(2, 5))
            
            placeholder_text = lay_placeholder_thong_minh(key, clean_label)
            ent.insert(0, placeholder_text)
            
            if key == "{{gia-tri-hop-dong}}":
                ent.bind("<KeyRelease>", tu_dong_dich_tien)
                ent.bind("<FocusOut>", tu_dong_dich_tien)
                
            def on_focus_in(event, entry=ent, p_txt=placeholder_text):
                if entry.get() == p_txt:
                    entry.delete(0, tk.END)
                    entry.config(bg="white", fg="black")

            def on_focus_out(event, entry=ent, p_txt=placeholder_text):
                if entry.get().strip() == "":
                    entry.insert(0, p_txt)
                    entry.config(bg="#ffffff", fg=COLOR_PLACEHOLDER)

            ent.bind("<FocusIn>", on_focus_in)
            ent.bind("<FocusOut>", on_focus_out)
            
        entries[key] = ent

build_group_ui(scrollable_frame, "1. CẤU HÌNH ĐIỀU KHOẢN HỢP ĐỒNG & TIẾN ĐỘ", GROUP_HOP_DONG)
build_group_ui(scrollable_frame, "2. THÔNG TIN PHÁP LÝ CHỦ ĐẦU TƯ (BÊN A)", GROUP_CDT)
build_group_ui(scrollable_frame, "3. THÔNG TIN NĂNG LỰC ĐƠN VỊ NHÀ THẦU (BÊN B)", GROUP_NHA_THAU)

list_entry_widgets = list(entries.values())
for i, widget in enumerate(list_entry_widgets):
    if i < len(list_entry_widgets) - 1:
        widget.bind("<Tab>", lambda e, next_w=list_entry_widgets[i+1]: [next_w.focus_set(), "break"][1])

txt_log = tk.Text(root, state="disabled")
txt_log.tag_config("normal")
txt_log.tag_config("error")
txt_log.tag_config("success")

# ------------------------------------------------------------------------------
# TẦNG 3: FOOTER PANEL
# ------------------------------------------------------------------------------
# Đường kẻ phân chia mảnh Tầng 3
line_bottom = tk.Frame(root, bg=COLOR_BORDER_LINE, height=1)
line_bottom.grid(row=2, column=0, sticky="n")

footer_panel = tk.Frame(root, bg=COLOR_BG, padx=20, pady=12)
footer_panel.grid(row=2, column=0, sticky="ew")

footer_left = tk.Frame(footer_panel, bg=COLOR_BG)
footer_left.pack(side="left", fill="both", expand=True)

lbl_status_1 = tk.Label(footer_left, text="🟢 Trạng thái: Hệ thống sẵn sàng làm việc.", font=("Segoe UI", 9, "bold"), fg=COLOR_TEXT, bg=COLOR_BG, anchor="w")
lbl_status_1.pack(fill="x")

lbl_status_2 = tk.Label(footer_left, text="Nhật ký: Đang chờ nạp cấu hình thư mục từ fen...", font=("Segoe UI", 9), fg=COLOR_TEXT_MUTED, bg=COLOR_BG, anchor="w")
lbl_status_2.pack(fill="x", pady=(2, 0))

footer_right = tk.Frame(footer_panel, bg=COLOR_BG)
footer_right.pack(side="right", fill="y", padx=(15, 0))

progress_bar = ttk.Progressbar(footer_right, orient="horizontal", length=220, mode="determinate", style="Orange.TProgressbar")
progress_bar.pack(side="left", padx=(0, 15), pady=6)

btn_run = tk.Button(footer_right, text="⚡ KÍCH HOẠT TIẾN TRÌNH", font=("Segoe UI", 10, "bold"), bg="#cbd5e1", fg=COLOR_TEXT_MUTED, disabledforeground="#94a3b8", state="disabled", bd=0, padx=20, pady=6, cursor="hand2")
btn_run.config(command=chay_tien_trinh_ngam)
btn_run.pack(side="right")

def btn_run_enter(e):
    if btn_run['state'] == 'normal': btn_run.config(bg=COLOR_ORANGE_HOVER)
def btn_run_leave(e):
    if btn_run['state'] == 'normal': btn_run.config(bg=COLOR_ORANGE)
btn_run.bind("<Enter>", btn_run_enter)
btn_run.bind("<Leave>", btn_run_leave)

root.mainloop()