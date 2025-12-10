"""
Ứng dụng Gộp Excel - PHIÊN BẢN V22 (TÙY CHỌN SUBTOTAL)
- ⭐ V22: TÙY CHỌN CHẾ ĐỘ SUBTOTAL
         + Bật/Tắt Subtotal
         + Chế độ TỰ ĐỘNG: 1 sheet → theo Key Riêng | Nhiều sheet → theo nhóm ghép
         + Chế độ TOÀN BỘ: Subtotal theo Key Riêng (bỏ qua Key Chung)
         + Chế độ NHÓM: Subtotal theo Key Riêng trong mỗi nhóm Key Chung
- ⭐ V21: Hỗ trợ CHẾ ĐỘ 1 SHEET
- ⭐ V20: GHI TUẦN TỰ - A,A,B,B,A,A giữ nguyên thứ tự
- ⭐ V19: Interleaved - Master+Subs xen kẽ theo key
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
import threading
import os
from collections import defaultdict

class MergeExcelApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Gộp Excel Pro V22: Tùy chọn Subtotal cho 1 Sheet & Nhiều Sheet")
        self.root.geometry("1300x900")
        
        self.files_data = [] 
        self.columns = []
        
        # --- CẤU HÌNH MÀU SẮC GIAO DIỆN ---
        self.bg_key_chung = "#FFF2CC"   # Vàng nhạt
        self.bg_key_rieng = "#E2EFDA"   # Xanh lá nhạt
        self.bg_value     = "#DDEBF7"   # Xanh dương nhạt

        # --- CẤU HÌNH STYLE EXCEL ---
        self.style_master_fill = PatternFill("solid", fgColor="FFD9E2F3") 
        self.style_master_font = Font(bold=True, color="FF1F4E79")       
        self.style_sub_fill    = PatternFill("solid", fgColor="FFE2EFDA") 
        self.style_sub_font    = Font(bold=True, color="FF375623")       
        
        self.sheet_configs = {} 
        self.current_selected_sheet_key = None 
        
        self.setup_ui()
    
    def setup_ui(self):
        # Container chính
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # === PHẦN A: QUẢN LÝ FILE ===
        top_frame = ttk.LabelFrame(main_frame, text="A. QUẢN LÝ FILE & TẢI DỮ LIỆU", padding=5)
        top_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Dòng 1: Button thêm file & Chọn Master
        row1 = ttk.Frame(top_frame)
        row1.pack(fill=tk.X, pady=2)
        ttk.Button(row1, text="1. Thêm File Excel", command=self.add_files).pack(side=tk.LEFT, padx=5)
        
        ttk.Label(row1, text="| File Nguồn (Template):").pack(side=tk.LEFT, padx=5)
        self.source_file_combo = ttk.Combobox(row1, state="readonly", width=30)
        self.source_file_combo.pack(side=tk.LEFT, padx=2)
        self.source_file_combo.bind("<<ComboboxSelected>>", self.on_src_file_change)
        
        ttk.Label(row1, text="Sheet Nguồn:").pack(side=tk.LEFT, padx=5)
        self.source_sheet_combo = ttk.Combobox(row1, state="readonly", width=20)
        self.source_sheet_combo.pack(side=tk.LEFT, padx=2)

        # Dòng 2: Listbox File & Sheet
        row2 = ttk.Frame(top_frame)
        row2.pack(fill=tk.BOTH, expand=True, pady=5)
        
        f_frame = ttk.LabelFrame(row2, text="Danh sách File (Click để xem Sheet)")
        f_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=2)
        self.file_listbox = tk.Listbox(f_frame, height=5, exportselection=False)
        self.file_listbox.pack(fill=tk.BOTH, expand=True)
        self.file_listbox.bind("<<ListboxSelect>>", self.on_file_listbox_select)
        
        s_frame = ttk.LabelFrame(row2, text="Danh sách Sheet (Chọn Sheet -> Nhập Header -> Tải)")
        s_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=2)
        
        self.sheet_listbox = tk.Listbox(s_frame, selectmode=tk.MULTIPLE, height=3, exportselection=False)
        self.sheet_listbox.pack(fill=tk.BOTH, expand=True)
        
        ctrl_frame = ttk.Frame(s_frame)
        ctrl_frame.pack(fill=tk.X, pady=5)
        ttk.Label(ctrl_frame, text="Dòng Tiêu Đề:", font=("Arial", 9, "bold")).pack(side=tk.LEFT, padx=(0,5))
        self.header_var = tk.StringVar(value="3") 
        ttk.Entry(ctrl_frame, textvariable=self.header_var, width=5, justify='center').pack(side=tk.LEFT)
        
        tk.Button(ctrl_frame, text="⬇️ TẢI DỮ LIỆU", command=self.load_selected_sheet, 
                  bg="#DDDDDD", fg="black", font=("Arial", 9, "bold")).pack(side=tk.RIGHT, fill=tk.X, padx=5, expand=True)
        
        # Dòng 3: Listbox đã tải
        loaded_frame = ttk.LabelFrame(top_frame, text="DANH SÁCH ĐÃ TẢI", padding=5)
        loaded_frame.pack(fill=tk.X, pady=5)
        self.loaded_listbox = tk.Listbox(loaded_frame, height=4, exportselection=False, bg="#F0F0F0", fg="blue", font=("Arial", 10, "bold"))
        self.loaded_listbox.pack(fill=tk.X)
        self.loaded_listbox.bind("<<ListboxSelect>>", self.on_loaded_sheet_select)

        # === PHẦN B: CẤU HÌNH KEY ===
        keys_container = ttk.Frame(main_frame)
        keys_container.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # 5.1 Key Chung
        frame_51 = tk.LabelFrame(keys_container, text="5.1 KEY CHUNG (Để ghép file)", bg=self.bg_key_chung, font=("Arial", 10, "bold"))
        frame_51.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=2)
        self.merge_key_lb = tk.Listbox(frame_51, selectmode=tk.MULTIPLE, exportselection=False, bg=self.bg_key_chung)
        self.merge_key_lb.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 5.2 Key Riêng
        self.lbl_key_rieng = tk.StringVar(value="5.2 KEY RIÊNG (Sắp xếp nội bộ)")
        frame_52 = tk.LabelFrame(keys_container, text="5.2 KEY RIÊNG", labelwidget=tk.Label(keys_container, textvariable=self.lbl_key_rieng, bg=self.bg_key_rieng, font=("Arial", 10, "bold")), bg=self.bg_key_rieng)
        frame_52.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=2)
        self.sub_key_lb = tk.Listbox(frame_52, selectmode=tk.MULTIPLE, exportselection=False, bg=self.bg_key_rieng)
        self.sub_key_lb.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        self.sub_key_lb.bind("<<ListboxSelect>>", self.on_sub_key_select)
        
        # ⭐ 5.3 Cột Tên Subtotal (MỚI)
        frame_53 = tk.LabelFrame(keys_container, text="5.3 CỘT TÊN SUBTOTAL (Ctrl+D)", bg="#FFE6E6", font=("Arial", 10, "bold"))
        frame_53.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=2)
        self.name_col_lb = tk.Listbox(frame_53, selectmode=tk.MULTIPLE, exportselection=False, bg="#FFE6E6")
        self.name_col_lb.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 6. Value
        frame_6 = tk.LabelFrame(keys_container, text="6. CỘT TÍNH TOÁN (Subtotal)", bg=self.bg_value, font=("Arial", 10, "bold"))
        frame_6.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=2)
        self.val_lb = tk.Listbox(frame_6, selectmode=tk.MULTIPLE, exportselection=False, bg=self.bg_value)
        self.val_lb.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # ⭐ PHẦN C: TÙY CHỌN CHẾ ĐỘ SUBTOTAL
        options_frame = tk.LabelFrame(main_frame, text="⚙️ TÙY CHỌN CHẾ ĐỘ XỬ LÝ", font=("Arial", 10, "bold"), bg="#F5F5F5")
        options_frame.pack(fill=tk.X, pady=5)
        
        # Dòng 1: Checkbox bật/tắt Subtotal + Checkbox key chữ
        row_opt1 = ttk.Frame(options_frame)
        row_opt1.pack(fill=tk.X, pady=2)
        
        # Checkbox bật/tắt Subtotal
        self.enable_subtotal_var = tk.BooleanVar(value=True)
        self.chk_subtotal = tk.Checkbutton(
            row_opt1, text="✅ Tạo dòng Subtotal", 
            variable=self.enable_subtotal_var, 
            font=("Arial", 10, "bold"), bg="#F5F5F5",
            command=self.on_subtotal_toggle
        )
        self.chk_subtotal.pack(side=tk.LEFT, padx=10, pady=3)
        
        # ⭐ MỚI: Checkbox cho phép subtotal key chữ
        self.allow_text_key_var = tk.BooleanVar(value=False)
        self.chk_text_key = tk.Checkbutton(
            row_opt1, text="🔤 Subtotal cả Key CHỮ (A, B, C...)", 
            variable=self.allow_text_key_var, 
            font=("Arial", 10), bg="#E8F5E9"
        )
        self.chk_text_key.pack(side=tk.LEFT, padx=20, pady=3)
        
        # Label giải thích
        tk.Label(row_opt1, text="(Mặc định chỉ subtotal Key SỐ và ô RỖNG)", 
                 font=("Arial", 9, "italic"), bg="#F5F5F5", fg="gray").pack(side=tk.LEFT, padx=5)
        
        # Dòng 2: Radio button chọn chế độ
        row_opt2 = ttk.Frame(options_frame)
        row_opt2.pack(fill=tk.X, pady=2)
        
        tk.Label(row_opt2, text="Chế độ:", font=("Arial", 9, "bold"), bg="#F5F5F5").pack(side=tk.LEFT, padx=10)
        
        # Radio button chọn chế độ
        self.subtotal_mode_var = tk.StringVar(value="auto")
        
        self.rb_auto = tk.Radiobutton(
            row_opt2, text="🔄 Tự động", 
            variable=self.subtotal_mode_var, value="auto",
            font=("Arial", 9), bg="#F5F5F5"
        )
        self.rb_auto.pack(side=tk.LEFT, padx=5, pady=3)
        
        self.rb_full = tk.Radiobutton(
            row_opt2, text="📊 Toàn bộ theo Key Riêng (bỏ qua Key Chung)", 
            variable=self.subtotal_mode_var, value="full_by_subkey",
            font=("Arial", 9), bg="#F5F5F5"
        )
        self.rb_full.pack(side=tk.LEFT, padx=5, pady=3)
        
        self.rb_group = tk.Radiobutton(
            row_opt2, text="📁 Theo nhóm Key Chung", 
            variable=self.subtotal_mode_var, value="by_merge_key",
            font=("Arial", 9), bg="#F5F5F5"
        )
        self.rb_group.pack(side=tk.LEFT, padx=5, pady=3)

        # Footer Button
        self.btn_export = tk.Button(main_frame, text="💾 XUẤT FILE KẾT QUẢ", command=self.start_export, bg="#4CAF50", fg="white", font=("Arial", 12, "bold"), height=2)
        self.btn_export.pack(fill=tk.X, pady=10)
        
    # --- LOGIC XỬ LÝ SỰ KIỆN ---
    def add_files(self):
        fps = filedialog.askopenfilenames(filetypes=[("Excel", "*.xlsx")])
        for fp in fps:
            if fp not in [f['file'] for f in self.files_data]:
                self.files_data.append({'file': fp})
                self.file_listbox.insert(tk.END, os.path.basename(fp))
        vals = [os.path.basename(f['file']) for f in self.files_data]
        self.source_file_combo['values'] = vals

    def on_file_listbox_select(self, e):
        sel = self.file_listbox.curselection()
        if sel:
            fp = self.files_data[sel[0]]['file']
            try:
                wb = load_workbook(fp, read_only=True)
                self.sheet_listbox.delete(0, tk.END)
                for s in wb.sheetnames: self.sheet_listbox.insert(tk.END, s)
                wb.close()
            except: pass

    def on_src_file_change(self, e):
        fname = self.source_file_combo.get()
        fp = next((f['file'] for f in self.files_data if os.path.basename(f['file']) == fname), None)
        if fp:
            try:
                wb = load_workbook(fp, read_only=True)
                self.source_sheet_combo['values'] = wb.sheetnames
                if wb.sheetnames: self.source_sheet_combo.current(0)
                wb.close()
            except: pass

    def load_selected_sheet(self):
        sel_f = self.file_listbox.curselection()
        sel_s = self.sheet_listbox.curselection()
        
        if not sel_f or not sel_s:
            messagebox.showwarning("Thiếu", "Chọn File và Sheet trước khi tải!")
            return
        
        fp = self.files_data[sel_f[0]]['file']
        fname = os.path.basename(fp)
        
        try:
            h = int(self.header_var.get()) - 1
        except:
            messagebox.showerror("Lỗi", "Dòng tiêu đề phải là số!")
            return
        
        for idx in sel_s:
            sname = self.sheet_listbox.get(idx)
            unique_key = f"{fname} | {sname}"
            
            if any(d.get('unique_key') == unique_key for d in self.files_data if 'df' in d): continue
            
            try:
                # ⭐ TỐI ƯU CHO FILE LỚN (50K+ DÒNG) - CHỈ DÙNG PANDAS
                print(f"    📂 Đang đọc: {sname} từ {os.path.basename(fp)}...")
                
                # Đọc trực tiếp bằng pandas (nhanh nhất)
                df = pd.read_excel(fp, sheet_name=sname, header=h, engine='openpyxl')
                
                # Chuyển tên cột thành string
                df.columns = df.columns.astype(str)
                
                print(f"    ✓ Đã đọc {len(df)} dòng × {len(df.columns)} cột") 
                
                self.sheet_configs[unique_key] = [] 
                self.files_data.append({
                    'file': fp, 'sheet': sname, 'df': df, 
                    'unique_key': unique_key, 'header_row': h + 1
                })
                self.loaded_listbox.insert(tk.END, unique_key)
                
                # Cập nhật danh sách cột (Mở rộng nếu file mới có nhiều cột hơn)
                if not self.columns or len(df.columns) > len(self.columns):
                    self.columns = list(df.columns) 
                    self.update_column_listboxes()
                
                self.loaded_listbox.selection_clear(0, tk.END)
                self.loaded_listbox.selection_set(tk.END)
                self.on_loaded_sheet_select(None)
                    
            except Exception as e:
                messagebox.showerror("Lỗi", str(e))

    def update_column_listboxes(self):
        for lb in [self.merge_key_lb, self.sub_key_lb, self.name_col_lb, self.val_lb]:
            lb.delete(0, tk.END)
            for i, c in enumerate(self.columns):
                lb.insert(tk.END, f"{get_column_letter(i+1)}: {c}")

    def on_loaded_sheet_select(self, event):
        sel = self.loaded_listbox.curselection()
        if not sel: return
        unique_key = self.loaded_listbox.get(sel[0])
        self.current_selected_sheet_key = unique_key
        self.lbl_key_rieng.set(f"5.2 KEY RIÊNG: {unique_key}")
        
        saved = self.sheet_configs.get(unique_key, [])
        self.sub_key_lb.selection_clear(0, tk.END)
        for i in saved:
            self.sub_key_lb.selection_set(i)
            self.sub_key_lb.see(i)

    def on_sub_key_select(self, event):
        if self.current_selected_sheet_key:
            self.sheet_configs[self.current_selected_sheet_key] = list(self.sub_key_lb.curselection())

    def on_subtotal_toggle(self):
        """Bật/tắt các tùy chọn subtotal khi checkbox thay đổi"""
        enabled = self.enable_subtotal_var.get()
        state = tk.NORMAL if enabled else tk.DISABLED
        self.rb_auto.config(state=state)
        self.rb_full.config(state=state)
        self.rb_group.config(state=state)
        self.chk_text_key.config(state=state)

    def start_export(self):
        t = threading.Thread(target=self.process_export)
        t.start()

    # =========================================================================
    # LOGIC XỬ LÝ CHÍNH (ĐÃ NÂNG CẤP)
    # =========================================================================
    
    def clean_key_columns(self, df, cols):
        """
        Chuẩn hóa dữ liệu Key để ghép chính xác:
        1. Chuyển hết về String.
        2. Xóa khoảng trắng thừa.
        3. Quy đổi tất cả các dạng Rỗng (NaN, None, '') về mã '###EMPTY###'.
        4. Xử lý lệch số: 1.0 -> 1.
        """
        for c in cols:
            if c in df.columns:
                # Bước 1: Chuyển về string
                df[c] = df[c].astype(str)
                # Bước 2: Xóa khoảng trắng thừa
                df[c] = df[c].str.strip()
                # Bước 3: Quy đổi rỗng (phải check cả sau khi strip)
                df[c] = df[c].replace(['nan', 'NaN', 'None', 'NaT', '<NA>'], '###EMPTY###')
                # Thêm check cho chuỗi rỗng sau khi strip
                df[c] = df[c].apply(lambda x: '###EMPTY###' if x == '' else x)
                # Bước 4: Cắt đuôi .0 nếu có (trừ trường hợp là mã EMPTY)
                df[c] = df[c].apply(lambda x: x[:-2] if x.endswith('.0') and x != '###EMPTY###' else x)

    def process_export(self):
        try:
            self.btn_export.config(state="disabled")
            merge_idxs = list(self.merge_key_lb.curselection())
            val_idxs = list(self.val_lb.curselection())
            src_f = self.source_file_combo.get()
            src_s = self.source_sheet_combo.get()
            
            # ⭐ V22: Lấy chế độ subtotal để kiểm tra
            subtotal_mode = self.subtotal_mode_var.get()
            
            # ⭐ CHỈ BẮT BUỘC KEY CHUNG KHI:
            # - Chế độ "by_merge_key" (theo nhóm Key Chung)
            # - Chế độ "auto" VÀ có nhiều sheet
            loaded = [d for d in self.files_data if 'df' in d]
            other_entries_count = len([e for e in loaded if os.path.basename(e['file'])!=src_f or e.get('sheet')!=src_s])
            
            need_merge_key = (subtotal_mode == "by_merge_key") or (subtotal_mode == "auto" and other_entries_count > 0)
            
            if not src_f:
                messagebox.showwarning("Thiếu", "Chưa chọn File Nguồn!")
                return
            
            if need_merge_key and not merge_idxs:
                messagebox.showwarning("Thiếu", "Chế độ này yêu cầu chọn Key Chung!\n\nNếu muốn bỏ qua Key Chung, hãy chọn chế độ:\n'📊 Toàn bộ theo Key Riêng'")
                return

            out_path = filedialog.asksaveasfilename(defaultextension=".xlsx")
            if not out_path: return

            master = next((e for e in loaded if os.path.basename(e['file'])==src_f and e['sheet']==src_s), None)
            if not master: 
                messagebox.showerror("Lỗi", "Không tìm thấy Sheet Nguồn!")
                return
            
            other_entries = [e for e in loaded if e != master]
            
            # ⭐ BƯỚC 0: ĐẾM SỐ DÒNG TRƯỚC KHI GHÉP
            total_rows_before = 0
            rows_by_sheet = {}
            
            print("\n" + "="*60)
            print("📊 THỐNG KÊ SỐ DÒNG TRƯỚC KHI GHÉP")
            print("="*60)
            
            # Đếm Master
            master_rows = len(master['df'])
            rows_by_sheet[master['unique_key']] = master_rows
            total_rows_before += master_rows
            print(f"✓ Master [{master['unique_key']}]: {master_rows:,} dòng")
            
            # Đếm các sheet con
            for oe in other_entries:
                sheet_rows = len(oe['df'])
                rows_by_sheet[oe['unique_key']] = sheet_rows
                total_rows_before += sheet_rows
                print(f"✓ Sub [{oe['unique_key']}]: {sheet_rows:,} dòng")
            
            print(f"\n📌 TỔNG SỐ DÒNG INPUT: {total_rows_before:,} dòng")
            
            if total_rows_before > 10000:
                print(f"⚠️  FILE LỚN PHÁT HIỆN! Quá trình ghép có thể mất vài phút...")
            
            print("="*60 + "\n")
            
            # Lấy danh sách tên cột Key Chung (có thể rỗng nếu chế độ full_by_subkey)
            merge_cols = [self.columns[i] for i in merge_idxs if i < len(self.columns)]
            
            # ⭐ LẤY CỘT TÊN SUBTOTAL
            name_col_idxs = list(self.name_col_lb.curselection())
            name_cols = [self.columns[i] for i in name_col_idxs if i < len(self.columns)]
            
            # --- BƯỚC 1: CHUẨN HÓA KEY TOÀN BỘ FILE (chỉ khi có merge_cols) ---
            if merge_cols:
                self.clean_key_columns(master['df'], merge_cols)
                for oe in other_entries:
                    self.clean_key_columns(oe['df'], merge_cols)
            
            # Mở file Excel để ghi
            wb = load_workbook(master['file'])
            ws = wb[master['sheet']]
            
            # --- FIX: TÍNH MAX COLUMN THEO DỮ LIỆU THỰC TẾ ---
            max_col = max(ws.max_column, len(self.columns))
            
            # --- FIX: XÓA DỮ LIỆU CŨ AN TOÀN ---
            start_row = master['header_row'] + 1
            if ws.max_row >= start_row:
                amount_to_delete = ws.max_row - start_row + 1
                if amount_to_delete > 0:
                    ws.delete_rows(start_row, amount_to_delete)

            df_m = master['df']
            
            # ⭐ FIX: THÊM CỘT INDEX GỐC ĐỂ GIỮ NGUYÊN THỨ TỰ
            df_m = df_m.reset_index(drop=True)
            df_m['_original_order'] = df_m.index
            
            curr = start_row
            
            # ⭐ ĐẾM SỐ DÒNG ĐÃ GHI
            total_data_rows_written = 0
            total_subtotal_rows_written = 0
            
            # ⭐ THEO DÕI CÁC DÒNG ĐÃ KHỚP (để tìm dòng không khớp)
            matched_indices_by_sheet = defaultdict(set)
            
            # ⭐ GHI TUẦN TỰ THEO THỨ TỰ GỐC - KHÔNG GROUPING
            # Đánh dấu dòng đã ghi
            written_master_indices = set()
            
            # ⭐ V22: LẤY TÙY CHỌN CHẾ ĐỘ SUBTOTAL
            enable_subtotal = self.enable_subtotal_var.get()
            subtotal_mode = self.subtotal_mode_var.get()
            allow_text_key = self.allow_text_key_var.get()  # ⭐ MỚI: Cho phép key chữ
            
            print(f"🔄 Bắt đầu xử lý...")
            print(f"   ├─ Subtotal: {'BẬT' if enable_subtotal else 'TẮT'}")
            print(f"   ├─ Key chữ: {'CÓ' if allow_text_key else 'KHÔNG'}")
            print(f"   └─ Chế độ: {subtotal_mode}")
            
            # ⭐ XÁC ĐỊNH CHẾ ĐỘ XỬ LÝ
            # auto: 1 sheet → full_by_subkey, nhiều sheet → by_merge_key
            # full_by_subkey: Ghi toàn bộ, subtotal theo Key Riêng
            # by_merge_key: Ghi theo nhóm Key Chung, subtotal theo Key Riêng trong mỗi nhóm
            
            actual_mode = subtotal_mode
            if subtotal_mode == "auto":
                actual_mode = "full_by_subkey" if not other_entries else "by_merge_key"
            
            print(f"   ⭐ Chế độ thực tế: {actual_mode}")
            
            # ⭐ CHẾ ĐỘ 1: GHI TOÀN BỘ THEO KEY RIÊNG (full_by_subkey)
            if actual_mode == "full_by_subkey":
                print("📌 Chế độ FULL: Ghi toàn bộ dữ liệu, Subtotal theo Key Riêng")
                
                # Ghi toàn bộ dữ liệu Master
                m_sub_idxs = self.sheet_configs.get(master['unique_key'], [])
                m_sub_cols = [self.columns[i] for i in m_sub_idxs if i < len(self.columns)]
                
                # Đánh dấu tất cả đã khớp
                for i in range(len(df_m)):
                    matched_indices_by_sheet[master['unique_key']].add(i)
                
                curr, data_written, subtotal_written = self._write_group(
                    ws, df_m, m_sub_cols, val_idxs, curr, max_col, "Master", True, name_cols, enable_subtotal, allow_text_key
                )
                total_data_rows_written += data_written
                total_subtotal_rows_written += subtotal_written
                
                # Ghi các file con (nếu có)
                for oe in other_entries:
                    odf = oe['df'].copy()
                    odf = odf.reset_index(drop=True)
                    
                    # Đánh dấu tất cả đã khớp
                    for i in range(len(odf)):
                        matched_indices_by_sheet[oe['unique_key']].add(i)
                    
                    o_sub_idxs = self.sheet_configs.get(oe['unique_key'], [])
                    o_sub_cols = [self.columns[i] for i in o_sub_idxs if i < len(self.columns)]
                    lbl = oe['unique_key'].split('|')[-1].strip()
                    
                    curr, data_written, subtotal_written = self._write_group(
                        ws, odf, o_sub_cols, val_idxs, curr, max_col, lbl, False, name_cols, enable_subtotal, allow_text_key
                    )
                    total_data_rows_written += data_written
                    total_subtotal_rows_written += subtotal_written
                
            # ⭐ CHẾ ĐỘ 2: GHI THEO NHÓM KEY CHUNG (by_merge_key)
            else:
                print("📌 Chế độ GROUP: Ghép theo Key Chung, Subtotal theo Key Riêng trong mỗi nhóm")
                idx = 0
                while idx < len(df_m):
                    # Bỏ qua dòng đã ghi
                    if idx in written_master_indices:
                        idx += 1
                        continue
                
                    # Lấy key của dòng hiện tại
                    row = df_m.iloc[idx]
                    if len(merge_cols) == 1:
                        current_key = (row[merge_cols[0]],)
                    else:
                        current_key = tuple(row[col] for col in merge_cols)
                    
                    # ⭐ TÌM TẤT CẢ DÒNG LIÊN TIẾP CÓ CÙNG KEY
                    group_indices = [idx]
                    j = idx + 1
                    while j < len(df_m):
                        next_row = df_m.iloc[j]
                        if len(merge_cols) == 1:
                            next_key = (next_row[merge_cols[0]],)
                        else:
                            next_key = tuple(next_row[col] for col in merge_cols)
                        
                        if next_key == current_key:
                            group_indices.append(j)
                            j += 1
                        else:
                            break  # Key khác, dừng lại
                    
                    # Lấy nhóm dòng liên tiếp có cùng key
                    m_group = df_m.iloc[group_indices]
                    
                    # ⭐ GHI NHẬN INDEX ĐÃ KHỚP TỪ MASTER
                    for gi in group_indices:
                        matched_indices_by_sheet[master['unique_key']].add(gi)
                        written_master_indices.add(gi)
                    
                    # Ghi dữ liệu Master cho nhóm này
                    m_sub_idxs = self.sheet_configs.get(master['unique_key'], [])
                    m_sub_cols = [self.columns[i] for i in m_sub_idxs if i < len(self.columns)]
                    
                    curr, data_written, subtotal_written = self._write_group(ws, m_group, m_sub_cols, val_idxs, curr, max_col, "Master", True, name_cols, enable_subtotal, allow_text_key)
                    total_data_rows_written += data_written
                    total_subtotal_rows_written += subtotal_written
                    
                    # Tìm và Ghi dữ liệu từ các File con cho key này
                    for oe in other_entries:
                        odf = oe['df']
                        # Tạo mask lọc dữ liệu
                        mask = True
                        for i, col_name in enumerate(merge_cols):
                            val = current_key[i] if isinstance(current_key, (list, tuple)) else current_key
                            mask = mask & (odf[col_name] == val)
                        
                        try:
                            sub_df = odf[mask]
                        except:
                            sub_df = pd.DataFrame()

                        if not sub_df.empty:
                            # ⭐ GHI NHẬN INDEX ĐÃ KHỚP TỪ FILE CON
                            for sub_idx in sub_df.index:
                                matched_indices_by_sheet[oe['unique_key']].add(sub_idx)
                            
                            o_sub_idxs = self.sheet_configs.get(oe['unique_key'], [])
                            o_sub_cols = [self.columns[i] for i in o_sub_idxs if i < len(self.columns)]
                            lbl = oe['unique_key'].split('|')[-1].strip()
                            curr, data_written, subtotal_written = self._write_group(ws, sub_df, o_sub_cols, val_idxs, curr, max_col, lbl, False, name_cols, enable_subtotal, allow_text_key)
                            total_data_rows_written += data_written
                            total_subtotal_rows_written += subtotal_written
                    
                    # Chuyển sang nhóm tiếp theo
                    idx = j if j < len(df_m) else len(df_m)

            # ⭐ BƯỚC 2.5: TẠO SHEET RIÊNG CHO DÒNG KHÔNG KHỚP
            print("\n" + "="*60)
            print("🔍 KIỂM TRA DÒNG KHÔNG KHỚP")
            print("="*60)
            
            unmatched_data = []
            unmatched_count = 0
            
            # Kiểm tra từng file
            all_entries = [master] + other_entries
            for entry in all_entries:
                df_entry = entry['df']
                matched_set = matched_indices_by_sheet[entry['unique_key']]
                all_indices = set(df_entry.index)
                unmatched_indices = all_indices - matched_set
                
                if unmatched_indices:
                    unmatched_rows = df_entry.loc[list(unmatched_indices)]
                    unmatched_rows = unmatched_rows.copy()
                    unmatched_rows.insert(0, '_Source', entry['unique_key'])
                    unmatched_data.append(unmatched_rows)
                    unmatched_count += len(unmatched_indices)
                    print(f"⚠️  {entry['unique_key']}: {len(unmatched_indices):,} dòng không khớp")
            
            # Nếu có dòng không khớp, tạo sheet riêng
            if unmatched_data:
                print(f"\n📋 Đang tạo sheet 'UNMATCHED_ROWS' cho {unmatched_count:,} dòng không khớp...")
                
                # Gộp tất cả dòng không khớp
                df_unmatched = pd.concat(unmatched_data, ignore_index=True)
                
                # Tạo sheet mới
                if 'UNMATCHED_ROWS' in wb.sheetnames:
                    del wb['UNMATCHED_ROWS']
                ws_unmatched = wb.create_sheet('UNMATCHED_ROWS')
                
                # Ghi header
                for col_idx, col_name in enumerate(df_unmatched.columns, 1):
                    cell = ws_unmatched.cell(row=1, column=col_idx)
                    cell.value = col_name
                    cell.font = Font(bold=True, color="FF0000")
                    cell.fill = PatternFill("solid", fgColor="FFFFCC")
                
                # Ghi data
                for row_idx, row_data in enumerate(df_unmatched.values, 2):
                    for col_idx, val in enumerate(row_data, 1):
                        cell = ws_unmatched.cell(row=row_idx, column=col_idx)
                        # Trả lại giá trị rỗng
                        if str(val) == "###EMPTY###":
                            val = None
                        cell.value = val
                
                print(f"✓ Đã tạo sheet 'UNMATCHED_ROWS' với {unmatched_count:,} dòng")
            else:
                print("✅ HOÀN HẢO: Không có dòng nào bị bỏ qua!")
            
            print("="*60)

            wb.save(out_path)
            
            # ⭐ BƯỚC 3: KIỂM TRA VÀ BÁO CÁO KẾT QUẢ
            print("\n" + "="*60)
            print("📊 THỐNG KÊ SAU KHI GHÉP")
            print("="*60)
            print(f"✓ Tổng dòng data đã ghi: {total_data_rows_written} dòng")
            print(f"✓ Tổng dòng subtotal: {total_subtotal_rows_written} dòng")
            print(f"✓ Tổng dòng output: {total_data_rows_written + total_subtotal_rows_written} dòng")
            print("="*60)
            
            # So sánh
            expected_output = total_rows_before + total_subtotal_rows_written
            actual_output = total_data_rows_written + total_subtotal_rows_written
            
            result_msg = f"✅ Xuất file hoàn tất (V20 - Sequential No Grouping)!\n\n"
            result_msg += f"📊 THỐNG KÊ CHI TIẾT:\n"
            result_msg += f"{'─'*50}\n"
            result_msg += f"Tổng dòng INPUT: {total_rows_before:,} dòng\n"
            result_msg += f"Dòng data đã ghi: {total_data_rows_written:,} dòng\n"
            result_msg += f"Dòng subtotal: {total_subtotal_rows_written:,} dòng\n"
            result_msg += f"Tổng OUTPUT: {actual_output:,} dòng\n"
            result_msg += f"{'─'*50}\n\n"
            
            # Kiểm tra khớp
            if total_data_rows_written == total_rows_before:
                result_msg += "✅ HOÀN HẢO: Tất cả dòng đã được ghép!\n"
                result_msg += f"   ({total_rows_before:,} input = {total_data_rows_written:,} output)"
            else:
                missing = total_rows_before - total_data_rows_written
                result_msg += f"⚠️ CẢNH BÁO: Có {abs(missing):,} dòng không khớp!\n"
                if missing > 0:
                    result_msg += f"   → {missing:,} dòng KHÔNG TÌM THẤY KEY khớp\n"
                    result_msg += f"   → Đã xuất ra sheet 'UNMATCHED_ROWS' để kiểm tra"
                else:
                    result_msg += f"   → Có {abs(missing):,} dòng THỪA (trùng lặp?)\n"
            
            messagebox.showinfo("Thành công", result_msg)

            
        except Exception as e:
            import traceback
            traceback.print_exc()
            messagebox.showerror("Lỗi", str(e))
        finally:
            self.btn_export.config(state="normal")

    def _write_group(self, ws, df, sub_cols, val_idxs, start_row, max_col, label, is_master, name_cols=[], enable_subtotal=True, allow_text_key=False):
        # ⭐ BƯỚC 1: QUÉT TRƯỚC - PHÂN LOẠI DÒNG VÀ TÌM VỊ TRÍ SUBTOTAL
        df = df.reset_index(drop=True)
        
        valid_sub = [c for c in sub_cols if c in df.columns]
        
        # Danh sách metadata cho mỗi dòng
        row_metadata = []  # [(index, key, is_numeric, should_subtotal_after)]
        
        # ⭐ CHỈ XỬ LÝ SUBTOTAL NẾU ĐƯỢC BẬT
        if enable_subtotal and valid_sub:
            for idx, row in df.iterrows():
                # Lấy key của dòng hiện tại
                if len(valid_sub) == 1:
                    current_key = (row[valid_sub[0]],)
                else:
                    current_key = tuple(row[col] for col in valid_sub)
                
                # Kiểm tra key có được tạo subtotal không (truyền allow_text_key)
                should_subtotal = self._should_create_subtotal(current_key, allow_text_key)
                
                row_metadata.append({
                    'index': idx,
                    'key': current_key,
                    'is_numeric': should_subtotal  # Đổi tên biến để rõ nghĩa hơn
                })
        
        # ⭐ PHÂN TÍCH: TÌM VỊ TRÍ TẠO SUBTOTAL
        # Logic: Tạo subtotal KHI key thay đổi TỪ bất kỳ → SỐ
        subtotal_info = []  # [(end_row_idx, key_for_subtotal, start_row_idx)]
        
        if row_metadata:
            prev_key = None
            group_start_idx = 0
            
            for i, meta in enumerate(row_metadata):
                current_key = meta['key']
                
                # Key thay đổi?
                if prev_key is not None and current_key != prev_key:
                    # ⭐ LOGIC MỚI: Tạo subtotal cho NHÓM VỪA KẾT THÚC nếu nó là SỐ
                    prev_is_numeric = row_metadata[i-1]['is_numeric']
                    
                    if prev_is_numeric:
                        # Nhóm cũ là số → Tạo subtotal
                        subtotal_info.append({
                            'insert_after_idx': i - 1,  # Sau dòng cuối của nhóm cũ
                            'key': prev_key,
                            'start_data_idx': group_start_idx,
                            'end_data_idx': i - 1
                        })
                    
                    group_start_idx = i
                
                prev_key = current_key
            
            # Nhóm cuối cùng
            if prev_key is not None and row_metadata[-1]['is_numeric']:
                subtotal_info.append({
                    'insert_after_idx': len(row_metadata) - 1,
                    'key': prev_key,
                    'start_data_idx': group_start_idx,
                    'end_data_idx': len(row_metadata) - 1
                })
        
        # ⭐ BƯỚC 2: GHI DỮ LIỆU VÀ SUBTOTAL
        curr = start_row
        data_rows_written = 0
        subtotal_rows_written = 0
        
        subtotal_idx = 0
        group_data = []
        group_start_row = curr
        
        for idx, row in df.iterrows():
            # Ghi dòng dữ liệu
            for c_idx in range(max_col):
                col_name = self.columns[c_idx] if c_idx < len(self.columns) else None
                
                if col_name and col_name in df.columns:
                    val = row[col_name]
                else:
                    val = None
                
                cell = ws.cell(row=curr, column=c_idx+1)
                
                if str(val) == "###EMPTY###":
                    val = None
                    
                cell.value = val
                cell.fill = PatternFill(fill_type=None)
                cell.font = Font(color="000000")
            
            group_data.append(row)
            curr += 1
            data_rows_written += 1
            
            # ⭐ KIỂM TRA: SAU DÒNG NÀY CÓ CẦN SUBTOTAL KHÔNG?
            if subtotal_idx < len(subtotal_info):
                info = subtotal_info[subtotal_idx]
                
                if idx == info['insert_after_idx']:
                    # Tạo subtotal ngay bây giờ
                    group_end_row = curr - 1  # Dòng cuối cùng của data
                    group_start_row_excel = group_end_row - len(group_data) + 1  # Dòng đầu tiên của data
                    
                    curr = self._write_subtotal_row(
                        ws, info['key'], 
                        group_start_row_excel,  # Excel row bắt đầu
                        group_end_row,          # Excel row kết thúc
                        group_data, val_idxs, max_col, label,
                        is_master, name_cols, curr
                    )
                    
                    subtotal_rows_written += 1
                    subtotal_idx += 1
                    
                    # Reset cho nhóm mới
                    group_data = []
                    group_start_row = curr
        
        return curr, data_rows_written, subtotal_rows_written
    
    def _should_create_subtotal(self, key, allow_text_key=False):
        """
        Check if key should create subtotal
        - Ô rỗng (None, ###EMPTY###, '') → TẠO subtotal
        - Key là SỐ → TẠO subtotal  
        - Key là CHỮ → TẠO subtotal NẾU allow_text_key=True
        """
        if key is None:
            return True
        
        # ⭐ NẾU CHO PHÉP KEY CHỮ → TẤT CẢ ĐỀU TẠO SUBTOTAL
        if allow_text_key:
            return True
        
        # ⭐ NẾU KHÔNG CHO PHÉP KEY CHỮ → CHỈ TẠO SUBTOTAL CHO SỐ VÀ Ô RỖNG
        if isinstance(key, tuple):
            for key_part in key:
                key_str = str(key_part).strip()
                # Ô rỗng hoặc mã EMPTY → tạo subtotal
                if key_str == '' or key_str == '###EMPTY###' or key_str.lower() in ['nan', 'none', 'nat']:
                    continue  # Coi như hợp lệ, kiểm tra phần tử tiếp theo
                # Kiểm tra có phải số không
                if not key_str.replace('.', '').replace('-', '').replace(',', '').isdigit():
                    return False
        else:
            key_str = str(key).strip()
            # Ô rỗng hoặc mã EMPTY → tạo subtotal
            if key_str == '' or key_str == '###EMPTY###' or key_str.lower() in ['nan', 'none', 'nat']:
                return True
            # Kiểm tra có phải số không
            if not key_str.replace('.', '').replace('-', '').replace(',', '').isdigit():
                return False
        
        return True
    
    def _write_subtotal_row(self, ws, key, start_row, end_row, group_data, val_idxs, max_col, 
                            label, is_master, name_cols, curr_row):
        """Helper function to write a single subtotal row"""
        
        # Lấy dòng đầu tiên để copy giá trị
        first_data_row = group_data[0] if len(group_data) > 0 else None
        
        for c in range(1, max_col+1):
            cell = ws.cell(row=curr_row, column=c)
            cell.fill = self.style_master_fill if is_master else self.style_sub_fill
            cell.font = self.style_master_font if is_master else self.style_sub_font
            
            col_name = self.columns[c-1] if c-1 < len(self.columns) else None
            
            # Copy giá trị cột tên
            if col_name and col_name in name_cols and first_data_row is not None:
                try:
                    name_val = first_data_row[col_name]
                    if str(name_val) == "###EMPTY###":
                        name_val = None
                    cell.value = name_val
                except:
                    cell.value = None
            # Cột đầu: Label
            elif c == 1:
                s_lbl = f"TB {label}: {key}" if key else f"TB {label}"
                cell.value = s_lbl
            # Cột tính toán: SUBTOTAL
            elif (c-1) in val_idxs:
                col_let = get_column_letter(c)
                cell.value = f"=SUBTOTAL(101, {col_let}{start_row}:{col_let}{end_row})"
            else:
                cell.value = None
        
        return curr_row + 1  # Trả về dòng tiếp theo

if __name__ == "__main__":
    root = tk.Tk()
    app = MergeExcelApp(root)
    root.mainloop()
