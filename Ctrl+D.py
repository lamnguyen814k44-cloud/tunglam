import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import openpyxl
from openpyxl.cell.cell import MergedCell 
import os

class ExcelUltimateTool:
    def __init__(self, root):
        self.root = root
        self.root.title("Tool Fill Down (Fix lỗi dòng cuối + Merged Cell)")
        self.root.geometry("700x600")
        
        # Biến lưu trữ
        self.file_path = tk.StringVar()
        self.header_row_var = tk.IntVar(value=1)
        self.all_sheet_names = []
        
        # --- GIAO DIỆN ---
        
        # 1. Chọn File
        frame_input = ttk.LabelFrame(root, text="1. Chọn File Excel")
        frame_input.pack(fill="x", padx=10, pady=5)
        
        btn_browse = ttk.Button(frame_input, text="Mở File...", command=self.browse_file)
        btn_browse.pack(side="left", padx=5, pady=5)
        
        lbl_path = ttk.Label(frame_input, textvariable=self.file_path, foreground="blue")
        lbl_path.pack(side="left", padx=5, pady=5)

        # 2. Chọn Sheet
        frame_sheets = ttk.LabelFrame(root, text="2. Chọn Sheet")
        frame_sheets.pack(fill="x", padx=10, pady=5)

        self.listbox_sheets = tk.Listbox(frame_sheets, selectmode=tk.MULTIPLE, height=5, exportselection=False)
        self.listbox_sheets.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        
        sb_sheets = ttk.Scrollbar(frame_sheets, orient="vertical", command=self.listbox_sheets.yview)
        sb_sheets.pack(side="left", fill="y")
        self.listbox_sheets.config(yscrollcommand=sb_sheets.set)

        btn_all_sheets = ttk.Button(frame_sheets, text="Chọn Hết Sheet", command=lambda: self.select_all(self.listbox_sheets))
        btn_all_sheets.pack(side="left", padx=5, anchor="n")

        # 3. Cấu hình Header
        frame_config = ttk.LabelFrame(root, text="3. Cấu hình Dòng Tiêu Đề")
        frame_config.pack(fill="x", padx=10, pady=5)
        
        ttk.Label(frame_config, text="Dòng tiêu đề (Số dòng trong Excel):").pack(side="left", padx=5)
        self.spin_header = ttk.Spinbox(frame_config, from_=1, to=100, textvariable=self.header_row_var, width=5)
        self.spin_header.pack(side="left", padx=5)
        
        btn_load_cols = ttk.Button(frame_config, text="--> Tải Danh Sách Cột", command=self.load_columns)
        btn_load_cols.pack(side="left", padx=20)

        # 4. Chọn Cột
        frame_cols = ttk.LabelFrame(root, text="4. Chọn Cột Cần Fill")
        frame_cols.pack(fill="both", expand=True, padx=10, pady=5)

        self.listbox_cols = tk.Listbox(frame_cols, selectmode=tk.MULTIPLE, height=8, exportselection=False)
        self.listbox_cols.pack(side="left", fill="both", expand=True, padx=5, pady=5)

        sb_cols = ttk.Scrollbar(frame_cols, orient="vertical", command=self.listbox_cols.yview)
        sb_cols.pack(side="left", fill="y")
        self.listbox_cols.config(yscrollcommand=sb_cols.set)

        btn_all_cols = ttk.Button(frame_cols, text="Chọn Hết Cột", command=lambda: self.select_all(self.listbox_cols))
        btn_all_cols.pack(side="left", padx=5, anchor="n")

        # 5. Nút Xử lý
        btn_process = ttk.Button(root, text="THỰC HIỆN VÀ LƯU FILE", command=self.process_data_openpyxl)
        btn_process.pack(pady=10, ipadx=20, ipady=5)

    # --- HÀM HỖ TRỢ ---
    def select_all(self, listbox_widget):
        listbox_widget.select_set(0, tk.END)

    def browse_file(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xlsm")])
        if filename:
            self.file_path.set(filename)
            self.load_sheets_info(filename)

    def load_sheets_info(self, filename):
        try:
            xls = pd.ExcelFile(filename)
            self.all_sheet_names = xls.sheet_names
            self.listbox_sheets.delete(0, tk.END)
            for sheet in self.all_sheet_names:
                self.listbox_sheets.insert(tk.END, sheet)
            messagebox.showinfo("Thông báo", f"Tìm thấy {len(self.all_sheet_names)} sheet.")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không đọc được file: {e}")

    def load_columns(self):
        input_file = self.file_path.get()
        sheet_indices = self.listbox_sheets.curselection()
        if not input_file or not sheet_indices:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn File và ít nhất 1 Sheet!")
            return

        try:
            first_sheet_name = self.listbox_sheets.get(sheet_indices[0])
            header_row_idx = self.header_row_var.get() - 1 
            df_temp = pd.read_excel(input_file, sheet_name=first_sheet_name, header=header_row_idx, nrows=0)
            cols = list(df_temp.columns)
            self.listbox_cols.delete(0, tk.END)
            for col in cols:
                self.listbox_cols.insert(tk.END, str(col))
            messagebox.showinfo("Thành công", f"Đã tải {len(cols)} cột từ sheet '{first_sheet_name}'.")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không đọc được cột: {e}")

    # === HÀM QUAN TRỌNG: TÌM DÒNG CUỐI THỰC SỰ ===
    def get_real_max_row(self, ws):
        """
        Quét từ dưới lên trên để tìm dòng đầu tiên có dữ liệu.
        Tránh việc lấy nhầm các dòng trống chỉ có format.
        """
        # ws.max_row trả về dòng cuối có format (có thể là dòng trống)
        # Ta quét ngược từ ws.max_row về dòng 1
        for row in range(ws.max_row, 0, -1):
            for cell in ws[row]:
                if cell.value is not None:
                    return row
        return ws.max_row # Nếu sheet trắng trơn

    # --- HÀM XỬ LÝ CHÍNH ---
    def process_data_openpyxl(self):
        input_file = self.file_path.get()
        sheet_indices = self.listbox_sheets.curselection()
        col_indices = self.listbox_cols.curselection()
        header_row_num = self.header_row_var.get()

        if not input_file or not sheet_indices or not col_indices:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng chọn đủ thông tin.")
            return

        selected_sheets = [self.listbox_sheets.get(i) for i in sheet_indices]
        selected_cols_names = [self.listbox_cols.get(i) for i in col_indices]

        output_file = filedialog.asksaveasfilename(defaultextension=".xlsx", 
                                                 filetypes=[("Excel Files", "*.xlsx")],
                                                 initialfile="ket_qua_chuan.xlsx")
        if not output_file: return

        try:
            print("Đang tải file Excel...")
            wb = openpyxl.load_workbook(input_file)
            
            for sheet_name in selected_sheets:
                if sheet_name not in wb.sheetnames: continue
                ws = wb[sheet_name]
                print(f"Đang xử lý sheet: {sheet_name}...")

                # 1. Map tên cột -> index cột
                target_col_indices = []
                try:
                    header_cells = list(ws.iter_rows(min_row=header_row_num, max_row=header_row_num))[0]
                except IndexError: continue

                for cell in header_cells:
                    if cell.value is not None and str(cell.value) in selected_cols_names:
                        target_col_indices.append(cell.column)

                # 2. Tìm dòng cuối thực tế (Real Max Row)
                real_max_row = self.get_real_max_row(ws)
                print(f"Sheet {sheet_name} - Dữ liệu thực đến dòng: {real_max_row}")

                # 3. Xử lý Fill Down
                for col_idx in target_col_indices:
                    last_valid_value = None
                    
                    # Chỉ chạy đến real_max_row thay vì ws.max_row
                    for row_idx in range(header_row_num + 1, real_max_row + 1):
                        cell = ws.cell(row=row_idx, column=col_idx)
                        
                        # Fix lỗi Merged Cell (Ô gộp)
                        if isinstance(cell, MergedCell):
                            continue 

                        val = cell.value

                        # Kiểm tra ô trống
                        is_empty = False
                        if val is None:
                            is_empty = True
                        elif isinstance(val, str) and val.strip() == "":
                            is_empty = True
                        
                        if is_empty:
                            if last_valid_value is not None:
                                try:
                                    cell.value = last_valid_value
                                except AttributeError:
                                    pass 
                        else:
                            last_valid_value = val

            print("Đang lưu file...")
            wb.save(output_file)
            messagebox.showinfo("Hoàn tất", f"Xử lý xong!\nĐã chặn tràn dòng cuối.\nFile lưu tại: {output_file}")
            os.startfile(output_file)

        except Exception as e:
            messagebox.showerror("Lỗi xử lý", f"Có lỗi xảy ra: {e}")
            print(e)

if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelUltimateTool(root)
    root.mainloop()
