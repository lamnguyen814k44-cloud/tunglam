import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import shutil
from copy import copy
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter
# Thư viện quan trọng để tự sửa công thức khi chuyển dòng
from openpyxl.formula.translate import Translator 
import re

# =============================================================================
# HÀM BỔ TRỢ
# =============================================================================
def sanitize_name(name):
    return re.sub(r'[<>:"/\\|?*]', '_', str(name)).strip()

def parse_cols(col_str):
    if not col_str: return []
    return [c.strip().upper() for c in col_str.split(',') if c.strip()]

def copy_cell_style(src_cell, tgt_cell):
    """Copy định dạng từ ô cũ sang ô mới (Font, Border, Fill, Alignment...)."""
    if src_cell.has_style:
        tgt_cell.font = copy(src_cell.font)
        tgt_cell.border = copy(src_cell.border)
        tgt_cell.fill = copy(src_cell.fill)
        tgt_cell.number_format = copy(src_cell.number_format)
        tgt_cell.protection = copy(src_cell.protection)
        tgt_cell.alignment = copy(src_cell.alignment)

# =============================================================================
# LOGIC: TẠO SHEET MỚI -> DÁN DÒNG -> DỊCH CÔNG THỨC -> XÓA SHEET CŨ
# =============================================================================
def process_new_sheet_paste(input_path, source_sheets, src_cols_str, 
                            target_sheet, tgt_cols_str, output_folder,
                            header_row):
    
    src_letters = parse_cols(src_cols_str)
    tgt_letters = parse_cols(tgt_cols_str) if tgt_cols_str.strip() else src_letters.copy()

    if len(src_letters) != len(tgt_letters):
        return "❌ Lỗi: Số lượng cột Key không khớp."

    print("--- BẮT ĐẦU: DÁN QUA SHEET MỚI & DỊCH CÔNG THỨC ---")
    
    # 1. ĐỌC DỮ LIỆU ĐỂ LỌC
    try:
        # Pandas đọc dữ liệu (header_row - 1 vì pandas index từ 0)
        pd_header = header_row - 1
        df_target = pd.read_excel(input_path, sheet_name=target_sheet, header=pd_header, dtype=str)
        
        target_headers = []
        for letter in tgt_letters:
            idx = column_index_from_string(letter) - 1
            if idx >= len(df_target.columns): return f"❌ Lỗi cột đích {letter}"
            target_headers.append(df_target.columns[idx])
            
        df_tgt_filled = df_target[target_headers].fillna('Empty')
        target_tuples = list(df_tgt_filled.itertuples(index=False, name=None))
        
    except Exception as e:
        return f"❌ Lỗi đọc Data: {e}"

    success_count = 0
    
    for s_name in source_sheets:
        try:
            print(f"-> Đang xử lý: {s_name}")
            
            # --- A. Lấy Key Nguồn ---
            df_source = pd.read_excel(input_path, sheet_name=s_name, dtype=str)
            source_headers = []
            valid = True
            for letter in src_letters:
                idx = column_index_from_string(letter) - 1
                if idx >= len(df_source.columns): valid = False; break
                source_headers.append(df_source.columns[idx])
            
            if not valid: continue

            valid_keys = set(df_source[source_headers].fillna('Empty').itertuples(index=False, name=None))
            
            # --- B. Xác định dòng cần LẤY (Keep) ---
            # Chỉ lấy những dòng khớp Key
            # Lưu ý: Index này là index của data (chưa tính header)
            data_indices_to_keep = [i for i, val in enumerate(target_tuples) if val in valid_keys]
            
            # --- C. Tạo File Output ---
            out_name = f"{sanitize_name(s_name)}.xlsx"
            out_path = os.path.join(output_folder, out_name)
            
            # Copy file gốc (Để lấy môi trường Workbook)
            shutil.copy2(input_path, out_path)
            
            wb = load_workbook(out_path)
            ws_old = wb[target_sheet] # Sheet Cũ
            
            # Xóa các sheet thừa khác ngay từ đầu cho nhẹ
            for s in wb.sheetnames:
                if s != target_sheet: del wb[s]

            # --- D. TẠO SHEET MỚI (SHEET ĐÍCH) ---
            # Tạo một sheet tạm để dán dữ liệu vào
            ws_new = wb.create_sheet(title="Temp_Data")
            
            # 1. COPY HEADER & CÁC DÒNG TRÊN HEADER (Logo, Tiêu đề...)
            # Copy từ dòng 1 đến dòng Header
            print("   📋 Đang dán tiêu đề...")
            for row_idx in range(1, header_row + 1):
                for col_idx in range(1, ws_old.max_column + 1):
                    src_cell = ws_old.cell(row=row_idx, column=col_idx)
                    tgt_cell = ws_new.cell(row=row_idx, column=col_idx)
                    
                    tgt_cell.value = src_cell.value
                    copy_cell_style(src_cell, tgt_cell)
                    
            # 2. COPY DỮ LIỆU (DÁN TỪNG DÒNG KHỚP)
            # data_indices_to_keep là index trong pandas (0-based)
            # Dòng thực tế trong Excel = header_row + 1 + index
            
            print(f"   📋 Đang dán {len(data_indices_to_keep)} dòng dữ liệu & dịch công thức...")
            
            current_write_row = header_row + 1
            
            for pd_idx in data_indices_to_keep:
                source_row_num = header_row + 1 + pd_idx
                
                # Duyệt qua từng ô trong dòng cũ để copy sang dòng mới
                for col_idx in range(1, ws_old.max_column + 1):
                    src_cell = ws_old.cell(row=source_row_num, column=col_idx)
                    tgt_cell = ws_new.cell(row=current_write_row, column=col_idx)
                    
                    # A. COPY STYLE
                    copy_cell_style(src_cell, tgt_cell)
                    
                    # B. COPY VALUE & DỊCH CÔNG THỨC
                    if src_cell.data_type == 'f':
                        # Nếu là công thức -> Dùng Translator để dịch tọa độ
                        # Ví dụ: Cũ ở A100 -> Mới ở A5. Công thức sẽ tự sửa theo.
                        try:
                            formula = src_cell.value
                            # Dịch công thức từ vị trí cũ (src_cell.coordinate) sang vị trí mới (tgt_cell.coordinate)
                            new_formula = Translator(formula, origin=src_cell.coordinate).translate_formula(tgt_cell.coordinate)
                            tgt_cell.value = new_formula
                        except:
                            # Nếu lỗi dịch (ít gặp), giữ nguyên công thức cũ
                            tgt_cell.value = src_cell.value
                    else:
                        # Giá trị thường
                        tgt_cell.value = src_cell.value
                
                current_write_row += 1

            # 3. COPY ĐỘ RỘNG CỘT (COLUMN DIMENSIONS)
            for col_letter, dim in ws_old.column_dimensions.items():
                ws_new.column_dimensions[col_letter].width = dim.width
                ws_new.column_dimensions[col_letter].hidden = dim.hidden

            # --- E. XÓA SHEET CŨ & ĐỔI TÊN SHEET MỚI ---
            del wb[target_sheet]       # Xóa sheet cũ
            ws_new.title = sanitize_name(s_name) # Đổi tên sheet mới thành tên chuẩn
            
            # --- F. FIX LẠI HÀM SUBTOTAL/SUM CUỐI CÙNG (NẾU CÓ) ---
            # (Tùy chọn: Nếu bạn có dòng tổng cộng ở cuối, nó chưa được copy qua)
            # Để đơn giản, tool này tập trung vào việc trích xuất Data.
            # Nếu cần dòng tổng cộng tự động, ta thêm 1 dòng cuối cùng.
            
            # Force Recalculation
            wb.calculation.calcMode = 'auto'
            wb.save(out_path)
            wb.close()
            success_count += 1
            print(f"✅ Xong: {out_name}")

        except Exception as e:
            print(f"❌ Lỗi {s_name}: {e}")
            import traceback
            traceback.print_exc()

    return f"✅ Hoàn tất! Đã tạo {success_count} file.\n(Phương pháp: Dán qua Sheet Mới & Reset dòng)."

# =============================================================================
# GIAO DIỆN
# =============================================================================
class CleanExtractApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Tool Tách File - Dán Sheet Mới (Sạch 100%)")
        self.geometry("700x720")
        
        self.input_path = None; self.sheet_names = []; self.output_folder = None
        self.setup_ui()

    def setup_ui(self):
        main = ttk.Frame(self, padding=20)
        main.pack(fill=tk.BOTH, expand=True)
        
        ttk.Label(main, text="✨ TÁCH FILE: DÁN QUA SHEET MỚI", 
                 font=("Arial", 16, "bold"), foreground="#006064").pack(pady=(0,15))
        
        # 1. FILE
        f_grp = ttk.LabelFrame(main, text="1. Nguồn Dữ Liệu", padding=10)
        f_grp.pack(fill=tk.BOTH, expand=True, pady=5)
        
        r1 = ttk.Frame(f_grp); r1.pack(fill=tk.X)
        self.lbl_file = ttk.Label(r1, text="...", foreground="gray")
        self.lbl_file.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(r1, text="📂 File Excel", command=self.select_file).pack(side=tk.RIGHT)
        
        self.lst_source = tk.Listbox(f_grp, selectmode=tk.MULTIPLE, height=5); self.lst_source.pack(fill=tk.X, pady=5)
        
        r2 = ttk.Frame(f_grp); r2.pack(fill=tk.X)
        ttk.Label(r2, text="Key Nguồn (VD: A):").pack(side=tk.LEFT)
        self.ent_src = ttk.Entry(r2, width=15); self.ent_src.pack(side=tk.LEFT, padx=5)

        # 2. TARGET
        t_grp = ttk.LabelFrame(main, text="2. Cấu hình Data & Header", padding=10)
        t_grp.pack(fill=tk.X, pady=5)
        
        r3 = ttk.Frame(t_grp); r3.pack(fill=tk.X, pady=5)
        ttk.Label(r3, text="Sheet Data:").pack(side=tk.LEFT)
        self.cbo_target = ttk.Combobox(r3, state="readonly", width=25); self.cbo_target.pack(side=tk.LEFT, padx=5)
        ttk.Label(r3, text="Key Đích:").pack(side=tk.LEFT, padx=(10,0))
        self.ent_tgt = ttk.Entry(r3, width=15); self.ent_tgt.pack(side=tk.LEFT, padx=5)
        
        # Header Row
        r4 = ttk.Frame(t_grp, padding=(0,10)); r4.pack(fill=tk.X)
        ttk.Label(r4, text="👉 Dòng Tiêu Đề (Header):", font=("Arial", 10, "bold"), foreground="red").pack(side=tk.LEFT)
        self.ent_header = ttk.Entry(r4, width=5, font=("Arial", 11, "bold"), justify='center')
        self.ent_header.insert(0, "1")
        self.ent_header.pack(side=tk.LEFT, padx=5)
        ttk.Label(r4, text="(Copy từ dòng 1 đến dòng này. Data bắt đầu sau dòng này)", font=("Arial", 9, "italic")).pack(side=tk.LEFT)

        # NOTE
        lbl_note = ttk.Label(main, text="💡 Tool sẽ tạo Sheet Mới, dán tiêu đề, sau đó nhặt từng dòng khớp Key dán vào.\nCông thức sẽ được TỰ ĐỘNG DỊCH CHUYỂN (vd: dòng 100 về dòng 5).", 
                            foreground="blue", font=("Arial", 9), justify=tk.LEFT)
        lbl_note.pack(pady=10)

        # 3. RUN
        r5 = ttk.Frame(main); r5.pack(fill=tk.X)
        self.lbl_out = ttk.Label(r5, text="...", foreground="gray"); self.lbl_out.pack(side=tk.LEFT)
        ttk.Button(r5, text="📂 Folder Lưu", command=self.select_output).pack(side=tk.RIGHT)
        
        self.btn_run = tk.Button(main, text="🚀 CHẠY TÁI CẤU TRÚC FILE", command=self.run, 
                                 bg="#006064", fg="white", font=("Arial", 12, "bold"), state=tk.DISABLED)
        self.btn_run.pack(fill=tk.X, pady=10)

    def select_file(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if p:
            self.input_path = p; self.lbl_file.config(text=os.path.basename(p))
            try:
                wb = load_workbook(p, read_only=True, data_only=True)
                self.sheet_names = wb.sheetnames; wb.close()
                self.lst_source.delete(0, tk.END)
                for s in self.sheet_names: self.lst_source.insert(tk.END, s)
                self.cbo_target['values'] = self.sheet_names; self.cbo_target.current(0)
                self.check()
            except: pass

    def select_output(self):
        d = filedialog.askdirectory(); 
        if d: self.output_folder = d; self.lbl_out.config(text=d); self.check()
        
    def check(self):
        if self.input_path and self.output_folder: self.btn_run.config(state=tk.NORMAL)

    def run(self):
        src_sheets = [self.lst_source.get(i) for i in self.lst_source.curselection()]
        if not src_sheets: return messagebox.showwarning("Thiếu thông tin", "Chọn sheet nguồn!")
        try:
            h_row = int(self.ent_header.get())
            if h_row < 1: raise ValueError
        except: return messagebox.showerror("Lỗi", "Dòng Header lỗi!")

        self.btn_run.config(state=tk.DISABLED, text="⏳ Đang xử lý (Chế độ này hơi chậm)...")
        self.update()
        try:
            res = process_new_sheet_paste(self.input_path, src_sheets, self.ent_src.get(), 
                                          self.cbo_target.get(), self.ent_tgt.get(), 
                                          self.output_folder, h_row)
            messagebox.showinfo("Xong", res)
            if "✅" in res: os.startfile(self.output_folder)
        except Exception as e: messagebox.showerror("Lỗi", str(e))
        finally: self.btn_run.config(state=tk.NORMAL, text="🚀 CHẠY TÁI CẤU TRÚC FILE")

if __name__ == "__main__":
    app = CleanExtractApp()
    app.mainloop()
