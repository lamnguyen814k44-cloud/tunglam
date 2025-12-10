import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl import load_workbook
import os

class ExcelDuplicateRemover:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Duplicate Remover Tool")
        self.root.geometry("700x550")
        self.root.resizable(False, False)
        
        # Biến lưu trữ
        self.file_path = tk.StringVar()
        self.selected_sheet = tk.StringVar()
        self.workbook = None
        self.sheet_names = []
        
        self.create_widgets()
        
    def create_widgets(self):
        # Header
        header_frame = tk.Frame(self.root, bg="#2C3E50", height=60)
        header_frame.pack(fill=tk.X)
        header_frame.pack_propagate(False)
        
        title_label = tk.Label(header_frame, text="Excel Duplicate Remover", 
                              font=("Arial", 18, "bold"), bg="#2C3E50", fg="white")
        title_label.pack(pady=15)
        
        # Main content frame
        main_frame = tk.Frame(self.root, padx=20, pady=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # File selection
        file_frame = tk.LabelFrame(main_frame, text="Chọn File Excel", 
                                   font=("Arial", 10, "bold"), padx=10, pady=10)
        file_frame.pack(fill=tk.X, pady=(0, 15))
        
        file_entry = tk.Entry(file_frame, textvariable=self.file_path, 
                             font=("Arial", 9), state="readonly", width=50)
        file_entry.pack(side=tk.LEFT, padx=(0, 10), fill=tk.X, expand=True)
        
        browse_btn = tk.Button(file_frame, text="Chọn File", command=self.browse_file,
                              bg="#3498DB", fg="white", font=("Arial", 9, "bold"),
                              cursor="hand2", padx=15)
        browse_btn.pack(side=tk.LEFT)
        
        # Sheet selection
        sheet_frame = tk.LabelFrame(main_frame, text="Chọn Sheet", 
                                    font=("Arial", 10, "bold"), padx=10, pady=10)
        sheet_frame.pack(fill=tk.X, pady=(0, 15))
        
        self.sheet_combo = ttk.Combobox(sheet_frame, textvariable=self.selected_sheet,
                                        font=("Arial", 9), state="readonly", width=47)
        self.sheet_combo.pack(side=tk.LEFT, padx=(0, 10), fill=tk.X, expand=True)
        
        refresh_btn = tk.Button(sheet_frame, text="Làm mới", command=self.refresh_sheets,
                               bg="#95A5A6", fg="white", font=("Arial", 9, "bold"),
                               cursor="hand2", padx=15)
        refresh_btn.pack(side=tk.LEFT)
        
        # Column selection
        col_frame = tk.LabelFrame(main_frame, text="Chọn 3 Cột (từ trái sang phải: A, B, C)", 
                                  font=("Arial", 10, "bold"), padx=10, pady=10)
        col_frame.pack(fill=tk.X, pady=(0, 15))
        
        col_input_frame = tk.Frame(col_frame)
        col_input_frame.pack(fill=tk.X)
        
        tk.Label(col_input_frame, text="Cột A:", font=("Arial", 9)).grid(row=0, column=0, padx=5, pady=5, sticky="w")
        self.col_a = tk.Entry(col_input_frame, font=("Arial", 9), width=10)
        self.col_a.grid(row=0, column=1, padx=5, pady=5)
        self.col_a.insert(0, "A")
        
        tk.Label(col_input_frame, text="Cột B:", font=("Arial", 9)).grid(row=0, column=2, padx=5, pady=5, sticky="w")
        self.col_b = tk.Entry(col_input_frame, font=("Arial", 9), width=10)
        self.col_b.grid(row=0, column=3, padx=5, pady=5)
        self.col_b.insert(0, "B")
        
        tk.Label(col_input_frame, text="Cột C:", font=("Arial", 9)).grid(row=0, column=4, padx=5, pady=5, sticky="w")
        self.col_c = tk.Entry(col_input_frame, font=("Arial", 9), width=10)
        self.col_c.grid(row=0, column=5, padx=5, pady=5)
        self.col_c.insert(0, "C")
        
        # Header rows setting
        header_frame = tk.LabelFrame(main_frame, text="Cài đặt dòng tiêu đề", 
                                     font=("Arial", 10, "bold"), padx=10, pady=10)
        header_frame.pack(fill=tk.X, pady=(0, 15))
        
        header_input_frame = tk.Frame(header_frame)
        header_input_frame.pack(fill=tk.X)
        
        tk.Label(header_input_frame, text="Số dòng tiêu đề cần bỏ qua:", 
                font=("Arial", 9)).pack(side=tk.LEFT, padx=5)
        self.header_rows = tk.Entry(header_input_frame, font=("Arial", 9), width=10)
        self.header_rows.pack(side=tk.LEFT, padx=5)
        self.header_rows.insert(0, "0")
        
        tk.Label(header_input_frame, text="(Ví dụ: 5 = bỏ qua 5 dòng đầu)", 
                font=("Arial", 8), fg="gray").pack(side=tk.LEFT, padx=5)
        
        # Info box
        info_frame = tk.LabelFrame(main_frame, text="Quy tắc xử lý", 
                                   font=("Arial", 10, "bold"), padx=10, pady=10)
        info_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 15))
        
        info_text = tk.Text(info_frame, height=6, font=("Arial", 9), 
                           bg="#ECF0F1", wrap=tk.WORD, state="normal")
        info_text.pack(fill=tk.BOTH, expand=True)
        
        rules = """• Nếu cột C trùng cột B → Xóa ô ở cột C
• Nếu cột C, B, A trùng nhau → Xóa ô ở cột B và C
• Tool sẽ quét toàn bộ dữ liệu (bỏ qua dòng tiêu đề)
• File gốc sẽ được backup trước khi xử lý"""
        
        info_text.insert("1.0", rules)
        info_text.config(state="disabled")
        
        # Process button
        process_btn = tk.Button(main_frame, text="Xử Lý Dữ Liệu", 
                               command=self.process_data,
                               bg="#27AE60", fg="white", 
                               font=("Arial", 12, "bold"),
                               cursor="hand2", height=2)
        process_btn.pack(fill=tk.X)
        
    def browse_file(self):
        filename = filedialog.askopenfilename(
            title="Chọn file Excel",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.file_path.set(filename)
            self.load_workbook_sheets()
            
    def load_workbook_sheets(self):
        try:
            self.workbook = load_workbook(self.file_path.get())
            self.sheet_names = self.workbook.sheetnames
            self.sheet_combo['values'] = self.sheet_names
            if self.sheet_names:
                self.sheet_combo.current(0)
            messagebox.showinfo("Thành công", f"Đã load {len(self.sheet_names)} sheet(s)")
        except Exception as e:
            messagebox.showerror("Lỗi", f"Không thể mở file: {str(e)}")
            
    def refresh_sheets(self):
        if self.file_path.get():
            self.load_workbook_sheets()
        else:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn file trước!")
            
    def column_letter_to_index(self, letter):
        """Chuyển đổi chữ cái cột (A, B, C...) thành index (1, 2, 3...)"""
        letter = letter.upper()
        result = 0
        for char in letter:
            result = result * 26 + (ord(char) - ord('A') + 1)
        return result
        
    def process_data(self):
        # Kiểm tra input
        if not self.file_path.get():
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn file Excel!")
            return
            
        if not self.selected_sheet.get():
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn sheet!")
            return
            
        col_a_name = self.col_a.get().strip().upper()
        col_b_name = self.col_b.get().strip().upper()
        col_c_name = self.col_c.get().strip().upper()
        
        if not all([col_a_name, col_b_name, col_c_name]):
            messagebox.showwarning("Cảnh báo", "Vui lòng nhập đầy đủ 3 cột!")
            return
        
        # Kiểm tra số dòng tiêu đề
        try:
            header_rows_count = int(self.header_rows.get().strip())
            if header_rows_count < 0:
                messagebox.showwarning("Cảnh báo", "Số dòng tiêu đề phải >= 0!")
                return
        except ValueError:
            messagebox.showwarning("Cảnh báo", "Số dòng tiêu đề phải là số nguyên!")
            return
            
        try:
            # Backup file
            file_path = self.file_path.get()
            backup_path = file_path.replace('.xlsx', '_backup.xlsx')
            
            import shutil
            shutil.copy2(file_path, backup_path)
            
            # Load workbook và sheet
            wb = load_workbook(file_path)
            sheet = wb[self.selected_sheet.get()]
            
            # Chuyển đổi tên cột thành index
            col_a_idx = self.column_letter_to_index(col_a_name)
            col_b_idx = self.column_letter_to_index(col_b_name)
            col_c_idx = self.column_letter_to_index(col_c_name)
            
            # Đếm số ô đã xóa
            deleted_count = 0
            
            # Quét qua tất cả các hàng (bỏ qua dòng tiêu đề)
            max_row = sheet.max_row
            start_row = header_rows_count + 1  # Bắt đầu từ dòng sau tiêu đề
            
            for row in range(start_row, max_row + 1):
                try:
                    val_a = sheet.cell(row, col_a_idx).value
                    val_b = sheet.cell(row, col_b_idx).value
                    val_c = sheet.cell(row, col_c_idx).value
                    
                    # Bỏ qua nếu tất cả đều None
                    if val_a is None and val_b is None and val_c is None:
                        continue
                    
                    # Quy tắc 1: Nếu C, B, A trùng nhau → xóa B và C
                    if val_a is not None and val_a == val_b == val_c:
                        sheet.cell(row, col_b_idx).value = None
                        sheet.cell(row, col_c_idx).value = None
                        deleted_count += 2
                    # Quy tắc 2: Nếu C trùng B (nhưng không trùng A) → xóa C
                    elif val_b is not None and val_b == val_c and val_a != val_c:
                        sheet.cell(row, col_c_idx).value = None
                        deleted_count += 1
                        
                except Exception as e:
                    print(f"Lỗi tại hàng {row}: {str(e)}")
                    continue
            
            # Lưu file
            wb.save(file_path)
            wb.close()
            
            messagebox.showinfo("Thành công", 
                              f"Đã xử lý xong!\n\n"
                              f"Dòng tiêu đề bỏ qua: {header_rows_count}\n"
                              f"Dòng đã xử lý: {start_row} → {max_row}\n"
                              f"Số ô đã xóa: {deleted_count}\n\n"
                              f"File backup: {backup_path}")
            
        except Exception as e:
            messagebox.showerror("Lỗi", f"Có lỗi xảy ra: {str(e)}")

def main():
    root = tk.Tk()
    app = ExcelDuplicateRemover(root)
    root.mainloop()

if __name__ == "__main__":
    main()
