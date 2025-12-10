import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import numpy as np
import openpyxl
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import Alignment, Border, Side, Font
from collections import defaultdict
import warnings
import shutil
import re
import unicodedata

# =============================================================================
# KHU VỰC 0: CÁC HÀM HELPER CHUNG
# =============================================================================

def _clean_numeric_value(value):
    """Hàm helper để làm sạch giá trị số."""
    if isinstance(value, (int, float)):
        return value
    if isinstance(value, str):
        cleaned = re.sub(r"[^0-9.-]", "", value)
        try:
            return float(cleaned)
        except:
            return None
    return None

def _apply_styles_to_sheet(ws, num_format_str, align_obj, border_obj):
    """Áp dụng style cho sheet - ĐÃ VÔ HIỆU HÓA để tăng tốc."""
    print(f"    ⚡ Bỏ qua định dạng sheet '{ws.title}' (tăng tốc)")
    pass

def _standardize_single_value(s):
    """
    Hàm chuẩn hóa cho Tool 3 - Final Version
    - Logic: BỎ DẤU + IN HOA + RỖNG LÀ KEY HỢP LỆ ("")
    """
    # 1. Xử lý RỖNG
    if pd.isna(s) or s is None:
        return ""
    
    # 2. Chuyển thành chuỗi + IN HOA (Sửa từ lower -> upper)
    s = str(s).upper()
    
    # 3. Xử lý chữ Đ (cho cả hoa và thường để chắc chắn)
    s = s.replace('đ', 'D').replace('Đ', 'D')
    
    # 4. Bỏ dấu tiếng Việt (Normalize)
    try:
        s = unicodedata.normalize('NFKD', s).encode('ASCII', 'ignore').decode('utf-8')
    except Exception:
        pass 
    
    # --- ĐOẠN DƯỚI GIỮ NGUYÊN (Logic riêng của Tool 3) ---
    # Chuẩn hóa viết tắt (lưu ý viết hoa vì s giờ là chữ hoa)
    s = re.sub(r'\bP\.\s*', 'PHUONG ', s, flags=re.IGNORECASE)
    s = re.sub(r'\bQ\.\s*', 'QUAN ', s, flags=re.IGNORECASE)
    s = re.sub(r'\bTP\.\s*', 'THANH PHO ', s, flags=re.IGNORECASE)
    s = re.sub(r'\bTX\.\s*', 'THI XA ', s, flags=re.IGNORECASE)
    s = re.sub(r'\bTT\.\s*', 'THI TRAN ', s, flags=re.IGNORECASE)
    
    # Bỏ ký tự đặc biệt
    s = re.sub(r'[^\w\s]', ' ', s)
    s = re.sub(r'\s+', ' ', s)
    s = s.strip()
    
    # Bỏ prefix (Cần list prefix VIẾT HOA để khớp)
    prefixes = ['DUONG SO', 'DUONG', 'PHO', 'NGO', 'HEM', 'MAT TIEN', 'MT', 'QLO', 'QUOC LO']
    sorted_prefixes = sorted(prefixes, key=len, reverse=True)
    pattern = r'^(' + '|'.join(re.escape(p) for p in sorted_prefixes) + r')\b\s*'
    
    s_no_prefix = re.sub(pattern, '', s, count=1)
    
    if s_no_prefix in ['NAN', 'NONE', '']:
        s_final = s 
    else:
        s_final = s_no_prefix.strip()
    
    # 5. Check rỗng cuối cùng
    if s_final in ['NAN', 'NONE', '']:
        return ""
        
    return s_final

def _standardize_key(series):
    """Chuẩn hóa khóa mạnh cho cột (pandas Series)."""
    return series.apply(_standardize_single_value)

def _standardize_single_string(s):
    """Chuẩn hóa MẠNH một chuỗi (lấy từ ô nhập)."""
    return _standardize_single_value(s)

# =============================================================================
# KHU VỰC 5: LOGIC CHỨC NĂNG 5 - LỌC & SO SÁNH GIÁ (TÙY CHỌN NHIỀU KEY)
# =============================================================================

def logic_5_filter_and_sort(file_path, save_path,
                           # Bước 0: Lọc nhiễu
                           do_noise_filter, s1_noise_key_cols_str, s1_noise_value_cols_str, 
                           # Bước 1: Sheet & Key
                           s1_name, s1_key_cols_str, s1_price_col_str, 
                           s1_pivot_col_1_str, s1_pivot_col_2_str,
                           s2_name, s2_key_cols_str,
                           # Bước 2: So sánh (Động)
                           s2_vt1_col_str, s1_vt1_val_str,
                           s2_vt2_col_str, s1_vt2_val_str,
                           s2_vt3_col_str, s1_vt3_val_str,
                           s2_vt4_col_str, s1_vt4_val_str,
                           # Bước 3: Lọc J, L (List)
                           selected_j_values_list, selected_l_values_list 
                           ):
    """
    Chức năng 5: Lọc & Đánh dấu giá (LOGIC MỚI)
    ⭐ LOGIC MỚI: 
    - Lọc theo J, L
    - "Chon": Giá >= 85% benchmark (đánh dấu X nếu cao >30%)
    - "Nhieu": Giá < 85% benchmark (thấp hơn 15%)
    - BỎ kiểm tra thứ tự VT1>VT2>VT3>VT4
    """
    print("Đang chạy Logic 5: Lọc (J, L) -> Phân loại giá -> Đánh dấu giá cao...")
    
    # ⭐ PARSE KEY
    s1_key_cols_list = [col.strip().upper() for col in s1_key_cols_str.split(',')]
    s2_key_cols_list = [col.strip().upper() for col in s2_key_cols_str.split(',')]
    
    if len(s1_key_cols_list) != len(s2_key_cols_list):
        raise ValueError(f"Số lượng cột Key Nguồn ({len(s1_key_cols_list)}) phải bằng Key Đích ({len(s2_key_cols_list)}).")
    
    print(f"→ Sử dụng {len(s1_key_cols_list)} cột key: Nguồn={s1_key_cols_list}, Đích={s2_key_cols_list}")
    
    if file_path.lower().endswith('.csv'):
        raise ValueError("Chức năng 5 yêu cầu file Excel (.xlsx).")

    try:
        shutil.copy(file_path, save_path)
    except IOError as e:
        raise IOError(f"Không thể sao chép file: {e}")

    # --- BƯỚC 1: ĐỌC SHEET ĐÍCH (TẠO 4 MAP GIÁ) ---
    print(f"Đang đọc Sheet Đích '{s2_name}'...")
    try:
        df_dest = pd.read_excel(file_path, sheet_name=s2_name, header=0, dtype=str)
    except Exception as e:
        raise ValueError(f"Không thể đọc Sheet Đích '{s2_name}': {e}")

    try:
        # Lấy NHIỀU cột key đích
        s2_key_indices = []
        s2_key_col_names = []
        for key_col_str in s2_key_cols_list:
            idx = column_index_from_string(key_col_str) - 1
            s2_key_col_names.append(df_dest.columns[idx])
            s2_key_indices.append(idx)
        
        vt1_col_idx = column_index_from_string(s2_vt1_col_str) - 1
        vt1_col_name = df_dest.columns[vt1_col_idx]
        vt2_col_idx = column_index_from_string(s2_vt2_col_str) - 1
        vt2_col_name = df_dest.columns[vt2_col_idx]
        vt3_col_idx = column_index_from_string(s2_vt3_col_str) - 1
        vt3_col_name = df_dest.columns[vt3_col_idx]
        vt4_col_idx = column_index_from_string(s2_vt4_col_str) - 1
        vt4_col_name = df_dest.columns[vt4_col_idx]
        
    except Exception as e:
        raise ValueError(f"Lỗi Cột Đích: {e}")

    # Chuẩn hóa NHIỀU cột key đích (tạo cột tạm)
    for key_col_name in s2_key_col_names:
        df_dest[f'__STD_{key_col_name}__'] = _standardize_key(df_dest[key_col_name])
    
    # Tạo key ghép cho thứ tự chuẩn (từ cột tạm đã chuẩn hóa)
    std_key_cols_dest = [f'__STD_{col}__' for col in s2_key_col_names]
    df_dest['__COMBINED_KEY__'] = df_dest[std_key_cols_dest].astype(str).agg('|'.join, axis=1)
    master_key_order = df_dest['__COMBINED_KEY__'].dropna().unique()
    print(f"→ Đã lấy {len(master_key_order)} key thứ tự chuẩn (ghép từ {len(s2_key_col_names)} cột).")
    
    # Tạo 4 map giá benchmark (Key Ghép -> Giá)
    def create_benchmark_map(df, key_col_combined, val_col):
        df[val_col] = df[val_col].apply(_clean_numeric_value)
        df_map = df[[key_col_combined, val_col]].dropna(subset=[key_col_combined]).drop_duplicates(subset=[key_col_combined], keep='first')
        return pd.Series(df_map[val_col].values, index=df_map[key_col_combined]).to_dict()

    benchmark_map_1 = create_benchmark_map(df_dest, '__COMBINED_KEY__', vt1_col_name)
    benchmark_map_2 = create_benchmark_map(df_dest, '__COMBINED_KEY__', vt2_col_name)
    benchmark_map_3 = create_benchmark_map(df_dest, '__COMBINED_KEY__', vt3_col_name)
    benchmark_map_4 = create_benchmark_map(df_dest, '__COMBINED_KEY__', vt4_col_name)
    print(f"→ Đã tạo 4 map giá benchmark.")


    # --- BƯỚC 2 & 3: ĐỌC VÀ (TÙY CHỌN) LỌC NHIỄU SHEET NGUỒN ---
    print(f"Đang đọc Sheet Nguồn '{s1_name}'...")
    try:
        df_source = pd.read_excel(file_path, sheet_name=s1_name, header=0, dtype=str)
    except Exception as e:
        raise ValueError(f"Không thể đọc Sheet Nguồn '{s1_name}': {e}")
    
    # --- BƯỚC 0: LỌC NHIỄU ---
    if do_noise_filter:
        print(f"--- Đang chạy Bước 0: Lọc nhiễu ---")
        try:
            noise_key_cols_list = [col.strip().upper() for col in s1_noise_key_cols_str.split(',')]
            noise_key_indices = []
            noise_key_names = []
            for col_str in noise_key_cols_list:
                idx = column_index_from_string(col_str) - 1
                noise_key_indices.append(idx)
                noise_key_names.append(df_source.columns[idx])
            
            check_col_letters = [col.strip().upper() for col in s1_noise_value_cols_str.split(',') if col.strip()]
            if not check_col_letters:
                raise ValueError("Cần nhập ít nhất 1 Cột Giá trị Lọc Nhiễu.")
            
            check_col_names = []
            for col_letter in check_col_letters:
                col_idx = column_index_from_string(col_letter) - 1
                check_col_names.append(df_source.columns[col_idx])
            
            print(f"-> Key Lọc Nhiễu: {noise_key_names}")
            print(f"-> Cột Giá trị Lọc Nhiễu: {check_col_names}")

        except Exception as e:
            raise ValueError(f"Lỗi Cột Lọc Nhiễu: {e}")
        
        # Tạo cột tạm để chuẩn hóa và lọc
        df_source_temp = df_source.copy()
        for col in noise_key_names + check_col_names:
            df_source_temp[f'__STD_{col}__'] = _standardize_key(df_source_temp[col])
        
        std_noise_keys = [f'__STD_{col}__' for col in noise_key_names]
        std_check_cols = [f'__STD_{col}__' for col in check_col_names]
        
        good_groups_mask = pd.Series(True, index=df_source_temp.index)
        for col_to_check in std_check_cols:
            unique_counts_in_group = df_source_temp.groupby(std_noise_keys)[col_to_check].transform('nunique')
            good_groups_mask = good_groups_mask & (unique_counts_in_group == 1)
        
        # Lấy lại dữ liệu GỐC theo index đã lọc
        df_cleaned = df_source[good_groups_mask].copy()
        
        num_removed = len(df_source) - len(df_cleaned)
        print(f"-> Lọc nhiễu hoàn tất: Đã xóa {num_removed} dòng.")
        
        df_source_to_process = df_cleaned
    else:
        print("--- Bỏ qua Bước 0: Lọc nhiễu ---")
        df_source_to_process = df_source.copy()

        
    # --- BƯỚC 4: LỌC J & L ---
    try:
        s1_key_indices = []
        s1_key_col_names = []
        for key_col_str in s1_key_cols_list:
            idx = column_index_from_string(key_col_str) - 1
            s1_key_indices.append(idx)
            s1_key_col_names.append(df_source_to_process.columns[idx])
        
        s1_price_col_idx = column_index_from_string(s1_price_col_str) - 1
        s1_pivot_col_1_idx = column_index_from_string(s1_pivot_col_1_str) - 1
        s1_pivot_col_2_idx = column_index_from_string(s1_pivot_col_2_str) - 1
        
        s1_price_col_name = df_source_to_process.columns[s1_price_col_idx]
        s1_pivot_col_1_name = df_source_to_process.columns[s1_pivot_col_1_idx]
        s1_pivot_col_2_name = df_source_to_process.columns[s1_pivot_col_2_idx]
    except Exception as e:
        raise ValueError(f"Lỗi Cột Nguồn: {e}")

    # Tạo cột tạm để chuẩn hóa key nguồn
    for key_col_name in s1_key_col_names:
        df_source_to_process[f'__STD_{key_col_name}__'] = _standardize_key(df_source_to_process[key_col_name])
    
    df_source_to_process[s1_price_col_name] = df_source_to_process[s1_price_col_name].apply(_clean_numeric_value)
    
    # Chuẩn hóa J, L để lọc
    df_source_to_process[f'__STD_{s1_pivot_col_1_name}__'] = _standardize_key(df_source_to_process[s1_pivot_col_1_name])
    df_source_to_process[f'__STD_{s1_pivot_col_2_name}__'] = _standardize_key(df_source_to_process[s1_pivot_col_2_name])
    
    std_j_values_list = _standardize_string_list(selected_j_values_list)
    std_l_values_list = _standardize_string_list(selected_l_values_list)
    
    print(f"-> Đang lọc theo Cột {s1_pivot_col_1_name} và {s1_pivot_col_2_name}.")

    condition_j = (df_source_to_process[f'__STD_{s1_pivot_col_1_name}__'].isin(std_j_values_list))
    condition_l = (df_source_to_process[f'__STD_{s1_pivot_col_2_name}__'].isin(std_l_values_list))
    df_filtered = df_source_to_process[condition_j & condition_l].copy()
    
    print(f"-> Đã lọc Sheet Nguồn, còn {len(df_filtered)} dòng.")
    if df_filtered.empty:
        print("Cảnh báo: Không có dòng nào khớp.")


    # --- BƯỚC 5 & 6: MAP GIÁ BENCHMARK ĐỘNG ---
    print("Đang map giá benchmark động (theo J)...")
    df_filtered['_Benchmark_Gia'] = np.nan

    std_vt1_val = _standardize_single_string(s1_vt1_val_str)
    std_vt2_val = _standardize_single_string(s1_vt2_val_str)
    std_vt3_val = _standardize_single_string(s1_vt3_val_str)
    std_vt4_val = _standardize_single_string(s1_vt4_val_str)

    # Tạo key ghép nguồn (từ cột tạm đã chuẩn hóa)
    std_key_cols_source = [f'__STD_{col}__' for col in s1_key_col_names]
    df_filtered['__COMBINED_KEY__'] = df_filtered[std_key_cols_source].astype(str).agg('|'.join, axis=1)
    key_col_s1 = df_filtered['__COMBINED_KEY__']
    
    # Map 4 vị trí
    cond_vt1 = (df_filtered[f'__STD_{s1_pivot_col_1_name}__'] == std_vt1_val)
    df_filtered.loc[cond_vt1, '_Benchmark_Gia'] = key_col_s1[cond_vt1].map(benchmark_map_1)
    print(f"-> Map: {cond_vt1.sum()} dòng '{std_vt1_val}' (J) -> Cột {s2_vt1_col_str}")

    cond_vt2 = (df_filtered[f'__STD_{s1_pivot_col_1_name}__'] == std_vt2_val)
    df_filtered.loc[cond_vt2, '_Benchmark_Gia'] = key_col_s1[cond_vt2].map(benchmark_map_2)
    print(f"-> Map: {cond_vt2.sum()} dòng '{std_vt2_val}' (J) -> Cột {s2_vt2_col_str}")
    
    cond_vt3 = (df_filtered[f'__STD_{s1_pivot_col_1_name}__'] == std_vt3_val)
    df_filtered.loc[cond_vt3, '_Benchmark_Gia'] = key_col_s1[cond_vt3].map(benchmark_map_3)
    print(f"-> Map: {cond_vt3.sum()} dòng '{std_vt3_val}' (J) -> Cột {s2_vt3_col_str}")
    
    cond_vt4 = (df_filtered[f'__STD_{s1_pivot_col_1_name}__'] == std_vt4_val)
    df_filtered.loc[cond_vt4, '_Benchmark_Gia'] = key_col_s1[cond_vt4].map(benchmark_map_4)
    print(f"-> Map: {cond_vt4.sum()} dòng '{std_vt4_val}' (J) -> Cột {s2_vt4_col_str}")


    # --- ⭐ BƯỚC 7: PHÂN LOẠI THEO GIÁ (CHỈ 1 ĐIỀU KIỆN) ---
    print(f"\nBước 7: Phân loại theo giá (ngưỡng 85%)...")
    
    gia_nguon = df_filtered[s1_price_col_name]
    gia_dich = df_filtered['_Benchmark_Gia']
    
    # ⭐ Tính tỷ lệ giá (giá nguồn / giá đích)
    df_filtered['_Ty_Le_Gia'] = gia_nguon / gia_dich
    
    # ⭐ CHỈ 1 ĐIỀU KIỆN: Giá >= 85% benchmark
    condition_gia_ok = (df_filtered['_Ty_Le_Gia'] >= 0.85)
    
    # ⭐ TÁCH 2 NHÓM
    df_chon = df_filtered[condition_gia_ok].copy()
    df_nhieu = df_filtered[~condition_gia_ok].copy()
    
    print(f"→ 'Chon' (Giá >= 85%): {len(df_chon)} dòng")
    print(f"→ 'Nhieu' (Giá < 85%, thấp hơn 15%): {len(df_nhieu)} dòng")
    
    # ⭐ ĐÁNH DẤU THEO 3 MỨC (CHỈ Ở SHEET "CHON")
    df_chon['Danh_Dau_Gia'] = ''
    
    ty_le = df_chon['_Ty_Le_Gia']
    
    # 0.85 - 0.95: Chon Thap (thấp hơn giá đích 5-15%)
    condition_chon_thap = (ty_le >= 0.85) & (ty_le < 0.95)
    df_chon.loc[condition_chon_thap, 'Danh_Dau_Gia'] = 'Chon Thap'
    
    # 0.95 - 1.30: Chon Cao (từ -5% đến +30%)
    condition_chon_cao = (ty_le >= 0.95) & (ty_le <= 1.30)
    df_chon.loc[condition_chon_cao, 'Danh_Dau_Gia'] = 'Chon Cao'
    
    # > 1.30: X (cao hơn 30%)
    condition_x = (ty_le > 1.30)
    df_chon.loc[condition_x, 'Danh_Dau_Gia'] = 'X'
    
    num_chon_thap = condition_chon_thap.sum()
    num_chon_cao = condition_chon_cao.sum()
    num_x = condition_x.sum()
    print(f"→ Đánh dấu 'Chon Thap' (85-95%): {num_chon_thap} dòng")
    print(f"→ Đánh dấu 'Chon Cao' (95-130%): {num_chon_cao} dòng")
    print(f"→ Đánh dấu 'X' (>130%): {num_x} dòng")


    # --- BƯỚC 8: SẮP XẾP CẢ 2 SHEET THEO SHEET ĐÍCH + CỘT J ---
    print("Đang sắp xếp cả 2 sheet theo thứ tự chuẩn (Sheet Đích) + Cột J...")
    
    # Sắp xếp "Chon"
    df_chon['__COMBINED_KEY__'] = pd.Categorical(
        df_chon['__COMBINED_KEY__'],
        categories=master_key_order,
        ordered=True
    )
    df_chon_sorted = df_chon.sort_values(
        by=['__COMBINED_KEY__', f'__STD_{s1_pivot_col_1_name}__'],
        ascending=[True, True]
    )
    
    # Sắp xếp "Nhieu"
    df_nhieu['__COMBINED_KEY__'] = pd.Categorical(
        df_nhieu['__COMBINED_KEY__'],
        categories=master_key_order,
        ordered=True
    )
    df_nhieu_sorted = df_nhieu.sort_values(
        by=['__COMBINED_KEY__', f'__STD_{s1_pivot_col_1_name}__'],
        ascending=[True, True]
    )

    # ⭐ XÓA TẤT CẢ CỘT TẠM trước khi xuất
    # GIỮ cột 'Danh_Dau_Gia' cho sheet Chon
    cols_to_drop_chon = ['_Benchmark_Gia', '_Ty_Le_Gia', '__COMBINED_KEY__'] + \
                        [col for col in df_chon_sorted.columns if col.startswith('__STD_')]
    df_final_chon = df_chon_sorted.drop(columns=[col for col in cols_to_drop_chon if col in df_chon_sorted.columns])
    
    # Sheet Nhieu không cần cột đánh dấu
    cols_to_drop_nhieu = ['_Benchmark_Gia', '_Ty_Le_Gia', '__COMBINED_KEY__'] + \
                         [col for col in df_nhieu_sorted.columns if col.startswith('__STD_')]
    df_final_nhieu = df_nhieu_sorted.drop(columns=[col for col in cols_to_drop_nhieu if col in df_nhieu_sorted.columns])

    # --- BƯỚC 9 & 10: LƯU FILE VÀ TRẢ VỀ ---
    print("Đang lưu kết quả...")
    
    with pd.ExcelWriter(save_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        df_final_chon.to_excel(writer, sheet_name="Chon", index=False)
        df_final_nhieu.to_excel(writer, sheet_name="Nhieu", index=False)
        
    try:
        wb = openpyxl.load_workbook(save_path)
        number_format = '#,##0'
        align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        border = Border(
            left=Side(style='thin', color='000000'),
            right=Side(style='thin', color='000000'),
            top=Side(style='thin', color='000000'),
            bottom=Side(style='thin', color='000000')
        )
        if "Chon" in wb: _apply_styles_to_sheet(wb["Chon"], number_format, align, border)
        if "Nhieu" in wb: _apply_styles_to_sheet(wb["Nhieu"], number_format, align, border)
        wb.save(save_path)
    except Exception as e:
        print(f"Lưu ý: Không thể áp dụng định dạng. Lỗi: {e}")

    key_nguon_display = ','.join(s1_key_cols_list)
    key_dich_display = ','.join(s2_key_cols_list)
    
    return (f"✅ Hoàn tất! Đã tạo 2 sheet 'Chon' và 'Nhieu'.\n\n"
            f"- Số cột key: {len(s1_key_cols_list)} (Nguồn: {key_nguon_display} | Đích: {key_dich_display})\n"
            f"- (Lọc nhiễu: {'Đã bật' if do_noise_filter else 'Đã tắt'}).\n"
            f"- Đã lọc theo Cột {s1_pivot_col_1_str} ({len(std_j_values_list)} mục) và {s1_pivot_col_2_str} ({len(std_l_values_list)} mục).\n"
            f"- ⭐ LOGIC MỚI:\n"
            f"  ✅ 'Chon': Giá >= 85% Benchmark\n"
            f"     → 'Chon Thap' (85-95%): {num_chon_thap} dòng\n"
            f"     → 'Chon Cao' (95-130%): {num_chon_cao} dòng\n"
            f"     → 'X' (>130%): {num_x} dòng\n"
            f"  ❌ 'Nhieu': Giá < 85% Benchmark (thấp hơn 15%)\n"
            f"  ❌ BỎ kiểm tra thứ tự VT1>VT2>VT3>VT4\n"
            f"- ⭐ SẮP XẾP 2 CẤP:\n"
            f"  1. Theo thứ tự chuẩn từ Sheet Đích\n"
            f"  2. Trong cùng 1 key, sắp xếp theo Cột {s1_pivot_col_1_str} (Vị trí)\n"
            f"- ⭐ Dữ liệu GIỮ NGUYÊN giá trị gốc (chỉ chuẩn hóa khi so sánh).\n"
            f"- ⭐ Cột 'Danh_Dau_Gia_Cao' (chỉ ở 'Chon'): X = Cao >30%, trống = OK\n\n"
            f"File lưu tại:\n{save_path}")

def _standardize_string_list(string_list):
    """Chuẩn hóa MẠNH một LIST các chuỗi"""
    if not string_list:
        return []
    
    std_list = []
    for s in string_list:
        s_std = _standardize_single_value(s) 
        if pd.notna(s_std):
            std_list.append(s_std)
    return std_list

# =============================================================================
# KHU VỰC 4: LOGIC CHỨC NĂNG 4 - RANDOM GIÁ THEO TRUNG BÌNH
# =============================================================================

# =============================================================================
# LOGIC MỚI CHO TOOL 4 - KEY GHÉP BAO GỒM CỘT VỊ TRÍ
# =============================================================================

def logic_4_random_gia_theo_trung_binh(
    file_path, save_path,
    source_sheet_name, dest_sheet_name,
    source_fixed_keys_str,
    dest_fixed_keys_str,
    source_value_cols_str,
    dest_location_col_str,
    dest_price_col_str,
    check_col_str="AB", # Cột đánh dấu X
    round_to_thousand=True):
    """
    Chức năng 4: Random giá - Logic Mới
    - Cập nhật: Đọc cột Key là STR, cột Giá là SỐ (Khắc phục lỗi không Random được).
    - Random LUÔN NẾU KEY KHỚP (Không cần kiểm tra ngưỡng 85%).
    - Ghi dấu 'x' vào CỘT CỤ THỂ (VD: AB) nếu giá > 130%.
    """
    
    print(f"\n{'='*70}")
    print(f"=== CHỨC NĂNG 4: RANDOM GIÁ (LUÔN CHẠY) & CHECK 'X' TẠI CỘT {check_col_str} ===")
    print(f"{'='*70}")
    
    # Parse input
    source_fixed_keys_list = [col.strip().upper() for col in source_fixed_keys_str.split(',')]
    dest_fixed_keys_list = [col.strip().upper() for col in dest_fixed_keys_str.split(',')]
    source_value_cols_list = [col.strip().upper() for col in source_value_cols_str.split(',')]
    
    dest_location_col = dest_location_col_str.strip().upper()
    dest_price_col = dest_price_col_str.strip().upper()
    check_x_col = check_col_str.strip().upper()
    
    if len(source_fixed_keys_list) != len(dest_fixed_keys_list):
        raise ValueError("Số lượng cột Key cố định Nguồn và Đích không khớp.")

    # ⭐ XÁC ĐỊNH CÁC CỘT CẦN ĐỌC LÀ TEXT (Các cột Key và Vị trí Đích)
    text_cols_dest = dest_fixed_keys_list + [dest_location_col]
    text_cols_source = source_fixed_keys_list

    # Tạo dictionary cho dtype: Chỉ định các cột cần đọc là str
    dtype_dict = {col: str for col in text_cols_dest + text_cols_source}
    
    # Đọc dữ liệu (Bỏ dtype=str chung)
    try:
        # Sheet Nguồn: Key là str, Giá trị Nguồn (E,F,G,H...) là số
        df_source = pd.read_excel(file_path, sheet_name=source_sheet_name, header=0, dtype=dtype_dict) 
        # Sheet Đích: Key và Vị trí (J) là str, Giá (Y) là số
        df_dest = pd.read_excel(file_path, sheet_name=dest_sheet_name, header=0, dtype=dtype_dict)
    except Exception as e:
        raise ValueError(f"Không thể đọc file/sheet: {e}")

    # --- BƯỚC 1: XÂY DỰNG MAP TỪ SHEET NGUỒN ---
    print("→ Đang xây dựng map giá từ Nguồn...")
    
    max_source_col = df_source.shape[1]
    def validate_cols(col_list, sheet_name):
        for col in col_list:
            idx = column_index_from_string(col)
            # Kiểm tra lỗi cột vượt quá giới hạn
            if idx > max_source_col:
                 raise ValueError(f"Lỗi Cột Nguồn: Bạn chọn cột '{col}' (thứ {idx}) nhưng Sheet '{sheet_name}' chỉ có {max_source_col} cột.")

    validate_cols(source_fixed_keys_list, source_sheet_name)
    validate_cols(source_value_cols_list, source_sheet_name)

    try:
        source_fixed_indices = [column_index_from_string(c)-1 for c in source_fixed_keys_list]
        source_fixed_names = [df_source.columns[i] for i in source_fixed_indices]
        
        source_value_indices = [column_index_from_string(c)-1 for c in source_value_cols_str.split(',')]
        source_value_names = [df_source.columns[i] for i in source_value_indices]
    except IndexError:
         raise ValueError("Lỗi chỉ mục cột: Vui lòng kiểm tra lại tên cột Nguồn.")

    # Chuẩn hóa Key cố định Nguồn
    for col in source_fixed_names:
        df_source[col] = _standardize_key(df_source[col])
    
    df_source['__FIXED_KEY__'] = df_source[source_fixed_names].astype(str).agg('|'.join, axis=1)

    source_map = defaultdict(list)
    header_map = {} 
    for raw_header, col_name in zip(source_value_cols_list, source_value_names):
        std_header = _standardize_single_string(str(col_name))
        header_map[col_name] = std_header

    for idx, row in df_source.iterrows():
        fixed_key = row['__FIXED_KEY__']
        if 'nan' in str(fixed_key).lower() or pd.isna(fixed_key) or fixed_key == "": 
            continue
        
        for col_name in source_value_names:
            val = row[col_name]
            # ⭐ KHÔNG CẦN DÙNG _clean_numeric_value vì đã đọc là số, chỉ cần check None
            price = val
            if pd.notna(price) and isinstance(price, (int, float)) and price >= 0:
                std_location = header_map[col_name] 
                if pd.isna(std_location): continue
                full_key = f"{fixed_key}|{std_location}"
                source_map[full_key].append(price)

    final_source_map = {}
    for k, v in source_map.items():
        final_source_map[k] = sum(v) / len(v)

    # --- BƯỚC 2: XỬ LÝ SHEET ĐÍCH ---
    print("→ Đang xử lý Sheet Đích...")
    
    try:
        dest_fixed_indices = [column_index_from_string(c)-1 for c in dest_fixed_keys_list]
        dest_fixed_names = [df_dest.columns[i] for i in dest_fixed_indices]
        
        dest_loc_idx = column_index_from_string(dest_location_col) - 1
        dest_loc_name = df_dest.columns[dest_loc_idx]
        
        dest_price_idx = column_index_from_string(dest_price_col) - 1
        dest_price_name = df_dest.columns[dest_price_idx]
    except IndexError:
        raise ValueError("Cột cấu hình Đích vượt quá số cột thực tế.")

    # Chuẩn hóa Key cố định Đích và Vị trí Đích
    for col in dest_fixed_names:
        df_dest[f"__STD_{col}__"] = _standardize_key(df_dest[col])
    
    std_fixed_cols = [f"__STD_{col}__" for col in dest_fixed_names]
    df_dest['__FIXED_KEY__'] = df_dest[std_fixed_cols].astype(str).agg('|'.join, axis=1)
    df_dest['__STD_LOC__'] = _standardize_key(df_dest[dest_loc_name])
    df_dest['__FULL_KEY__'] = df_dest['__FIXED_KEY__'].astype(str) + "|" + df_dest['__STD_LOC__'].astype(str)

    # --- BƯỚC 3: KIỂM TRA & RANDOM (KHÔNG CẦN NGƯỠNG) ---
    total_updated = 0
    total_kept = 0
    x_marks = {} 

    dest_groups = df_dest.groupby('__FULL_KEY__').groups

    for full_key, row_indices in dest_groups.items():
        if full_key not in final_source_map:
            total_kept += len(row_indices) 
            continue 
            
        target_avg = final_source_map[full_key]
        high_threshold = target_avg * 1.3 
        
        valid_rows = []
        current_prices = [] # Dùng để kiểm tra X, không dùng cho ngưỡng Random

        for idx in row_indices:
            val = df_dest.at[idx, dest_price_name]
            # ⭐ Lấy giá trị dưới dạng số
            p = _clean_numeric_value(val) # Vẫn dùng hàm làm sạch để xử lý các giá trị NaN/Text rác nếu có

            if p is not None:
                # KIỂM TRA > 30% (trên giá cũ): Lưu vào dict
                if p > high_threshold:
                    x_marks[idx] = "x"
                
                valid_rows.append(idx)

            else:
                total_kept += 1 

        # ⭐ RANDOM LUÔN nếu có giá trị hợp lệ để random
        if valid_rows:
            num_needed = len(valid_rows)
            new_prices = _generate_random_prices(target_avg, num_needed, round_to_thousand)
            
            for i, r_idx in enumerate(valid_rows):
                # Update price
                df_dest.at[r_idx, dest_price_name] = new_prices[i]
                total_updated += 1
                
                # Bỏ dấu 'x' vì giá đã được điều chỉnh về gần mức trung bình
                if r_idx in x_marks:
                    del x_marks[r_idx]
        
    total_high_flagged = len(x_marks)

    # --- BƯỚC 4: LƯU FILE ---
    cols_to_drop = [c for c in df_dest.columns if c.startswith('__STD') or c in ['__FIXED_KEY__', '__FULL_KEY__']]
    df_dest_final = df_dest.drop(columns=cols_to_drop)
    
    # ⭐ ÉP KIỂU CUỐI CÙNG CHO CỘT GIÁ (để loại bỏ Text rác nếu có, chuẩn bị cho Format)
    df_dest_final[dest_price_name] = pd.to_numeric(df_dest_final[dest_price_name], errors='coerce')

    try:
        shutil.copy(file_path, save_path)
        with pd.ExcelWriter(save_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df_dest_final.to_excel(writer, sheet_name=dest_sheet_name, index=False)
        
        # --- BƯỚC 5: ĐỊNH DẠNG & GHI DẤU X (OPENPYXL) ---
        wb = openpyxl.load_workbook(save_path)
        if dest_sheet_name in wb:
            ws = wb[dest_sheet_name]
            
            excel_price_col_idx = dest_price_idx + 1
            check_x_col_idx = column_index_from_string(check_x_col)
            
            red_font = Font(color="FF0000", bold=True)
            center_align = Alignment(horizontal='center')

            for row in range(2, ws.max_row + 1):
                # Format giá
                cell_price = ws.cell(row=row, column=excel_price_col_idx)
                if cell_price.value is not None:
                    cell_price.number_format = '#,##0'
                
                pandas_idx = row - 2
                cell_x = ws.cell(row=row, column=check_x_col_idx)
                
                if pandas_idx in x_marks:
                    cell_x.value = "x"
                    cell_x.font = red_font
                    cell_x.alignment = center_align
                else:
                    if str(cell_x.value).lower() == 'x':
                        cell_x.value = None

        wb.save(save_path)

    except Exception as e:
        raise IOError(f"Lỗi ghi file: {e}")

    return (f"✅ Hoàn tất!\n"
            f"**Logic:** Luôn Random giá trị xung quanh ±10% Giá Nguồn nếu Key Khớp.\n"
            f"- Đã ghi dấu 'x' vào Cột {check_x_col} (dòng có giá gốc > 130%).\n"
            f"- Số dòng đánh dấu cao: {total_high_flagged}\n"
            f"- Random & Cập nhật: {total_updated} dòng\n"
            f"- Giữ nguyên (Key không khớp/Giá trị rỗng): {total_kept} dòng\n"
            f"File: {save_path}")


def _generate_random_prices(target_avg, num_rows, round_to_thousand=True):
    """
    Hàm tạo giá Random thông minh:
    1. Nếu 1-2 dòng: Random cao hơn giá nguồn 10-15%.
    2. Nếu >=3 dòng: Random dao động ±10%, nhưng TỔNG khớp để Trung bình = Giá nguồn.
    3. Đảm bảo KHÔNG CÓ SỐ ÂM.
    """

    # --- TRƯỜNG HỢP 1: CHỈ CÓ 1-2 DÒNG ---
    # Yêu cầu: Random cao hơn giá nguồn từ 10-15%
    if num_rows == 1:
        low_limit = target_avg * 1.00051
        high_limit = target_avg * 1.00079
        val = np.random.uniform(low_limit, high_limit)
        if round_to_thousand:
            val = round(val / 100) * 100
        return [max(0, val)]

    # --- TRƯỜNG HỢP 2: CÓ 3 DÒNG TRỞ LÊN ---
    # Yêu cầu: Random các thành phần sao cho Trung bình = Giá nguồn
    
    # Bước A: Random sơ bộ các thành phần trong khoảng ±10%
    low_limit = target_avg * 0.90
    high_limit = target_avg * 1.10
    prices = np.random.uniform(low_limit, high_limit, num_rows)

    # Bước B: Tính toán độ lệch và phân bổ lại
    # Mục tiêu: Tổng các số random phải bằng (Giá nguồn * Số dòng)
    target_sum = target_avg * num_rows
    current_sum = np.sum(prices)
    
    # Chia đều phần sai số cho tất cả các dòng (thay vì dồn vào dòng cuối gây âm)
    diff_per_item = (target_sum - current_sum) / num_rows
    prices += diff_per_item

    # Bước C: Làm tròn và xử lý phần dư (để số chẵn đẹp)
    if round_to_thousand:
        # Làm tròn từng số
        prices = [round(p / 100) * 100 for p in prices]
        
        # Tính lại tổng sau khi làm tròn
        current_sum_rounded = sum(prices)
        diff_rounded = target_sum - current_sum_rounded # Phần dư cần bù đắp (thường là bội số của 1000)

        # Rải phần dư vào các phần tử ngẫu nhiên
        # (Mỗi lần rải 100đ)
        step = 100
        max_iter = 1000 # Chốt chặn tránh lặp vô tận
        iter_count = 0

        while diff_rounded != 0 and iter_count < max_iter:
            idx = np.random.randint(0, num_rows)
            
            if diff_rounded > 0:
                # Cần cộng thêm: Cộng thoải mái
                prices[idx] += step
                diff_rounded -= step
            elif diff_rounded < 0:
                # Cần trừ bớt: Chỉ trừ khi số đó đủ lớn (để KHÔNG BỊ ÂM)
                if prices[idx] >= step:
                    prices[idx] -= step
                    diff_rounded += step
            
            iter_count += 1

    # Bước D: Chốt chặn cuối cùng (đảm bảo không số nào < 0)
    prices = [max(0, p) for p in prices]
    
    return prices

# =============================================================================
# KHU VỰC 1: LOGIC CHỨC NĂNG 1 - LỌC DỮ LIỆU (CHỈ LỌC - TÙY CHỌN KEY)
# =============================================================================

def logic_1_loc_du_lieu(file_path, selected_sheet_names, save_path, 
                        conflict_key_cols_str, conflict_check_col_str,
                        keep_max_on_conflict=False):  # ⭐ THÊM THAM SỐ
    """
    Chức năng 1: Chỉ lọc dữ liệu (KHÔNG tính AVG) - TÙY CHỌN NHIỀU CỘT KEY
    ⭐ GIỮ NGUYÊN GIÁ TRỊ GỐC - Chỉ chuẩn hóa khi so sánh
    ⭐ MỚI: Tùy chọn giữ 1 dòng giá trị lớn nhất khi xung đột
    """
    
    conflict_key_cols_list = [col.strip().upper() for col in conflict_key_cols_str.split(',')]
    conflict_check_col = conflict_check_col_str.strip().upper()
    
    print(f"→ Cột Key nhóm: {conflict_key_cols_list}")
    print(f"→ Cột kiểm tra xung đột: {conflict_check_col}")
    print(f"→ Giữ dòng max khi xung đột: {'BẬT' if keep_max_on_conflict else 'TẮT'}")
    
    # ... (code đọc file và gộp sheets giữ nguyên)
    
    try:
        shutil.copy(file_path, save_path)
    except IOError as e:
        raise IOError(f"Không thể sao chép file: {e}")

    print(f"--- (Tool 1) Đang đọc và gộp {len(selected_sheet_names)} sheet (KHÔNG ĐỌC TIÊU ĐỀ)... ---")
    all_dfs = []
    with warnings.catch_warnings(record=True):
        warnings.simplefilter("always")
        
        if file_path.lower().endswith('.csv'):
             raise ValueError("Chức năng 1 không hỗ trợ file CSV. Chỉ hỗ trợ file Excel.")

        for sheet_name in selected_sheet_names:
            print(f"Đang đọc sheet: {sheet_name}")
            try:
                df_sheet = pd.read_excel(file_path, sheet_name=sheet_name, header=None) 
                df_sheet['Sheet_Nguon'] = sheet_name
                all_dfs.append(df_sheet)
            except Exception as e:
                raise ValueError(f"Không thể đọc được sheet '{sheet_name}'. Lỗi: {e}")
    
    if not all_dfs:
        raise ValueError("Không đọc được sheet nào cả.")
        
    df_goc = pd.concat(all_dfs, ignore_index=True)
    print(f"-> Đã gộp xong. Tổng cộng có {len(df_goc)} dòng.")

    conflict_key_indices = []
    for col_letter in conflict_key_cols_list:
        idx = column_index_from_string(col_letter) - 1
        conflict_key_indices.append(idx)
    
    conflict_check_idx = column_index_from_string(conflict_check_col) - 1

    print("Đang chạy Bước 1: (Đã bỏ qua Lọc nhiễu 1 theo yêu cầu).")
    df_loc1 = df_goc.copy()

    key_cols_display = ','.join(conflict_key_cols_list)
    print(f"Đang chạy Bước 2: Lọc nhiễu (Logic tuần tự với key [{key_cols_display}] và kiểm tra [{conflict_check_col}])...")
    
    try:
        if df_loc1.shape[1] <= max(conflict_key_indices + [conflict_check_idx]):
            raise ValueError(f"Lỗi Lọc 2.1: File không đủ cột.")

        group_cols_names = conflict_key_indices
        conflict_col_name = conflict_check_idx
        
    except Exception as e:
        raise ValueError(f"Lỗi Lọc 2.1: {e}")
    
    # ⭐⭐⭐ BƯỚC 2.1 & 2.1.1 MỚI ⭐⭐⭐
    if keep_max_on_conflict:
        print(f"-> Logic 2.1.1 (MỚI): Khi xung đột, GIỮ 1 DÒNG có [{conflict_check_col}] LỚN NHẤT.")
    else:
        print(f"-> Logic 2.1: Nhóm theo [{key_cols_display}]. Xóa nhóm nếu [{conflict_check_col}] có nhiều giá trị khác nhau.")
    
    # ⭐ TẠO CỘT TẠM ĐỂ CHUẨN HÓA - KHÔNG GHI ĐÈ GỐC
    df_temp = df_loc1.copy()
    for col in group_cols_names:
        col_name_standardized = f'__STD_{col}__'
        df_temp[col_name_standardized] = _standardize_key(df_temp[col].astype(str))
    
    # Chuẩn hóa cột kiểm tra (để nhóm)
    std_conflict_col = f'__STD_{conflict_col_name}__'
    df_temp[std_conflict_col] = _standardize_key(df_temp[conflict_col_name].astype(str))
    
    # Sử dụng cột đã chuẩn hóa để nhóm
    std_group_cols = [f'__STD_{col}__' for col in group_cols_names]

    # Kiểm tra xung đột
    conflict_groups = df_temp.groupby(std_group_cols)[std_conflict_col].nunique()
    
    # ⭐ PHÂN NHÁNH LOGIC
    if keep_max_on_conflict:
        # ⭐⭐⭐ LOGIC MỚI: GIỮ DÒNG GIÁ TRỊ LỚN NHẤT ⭐⭐⭐
        print("   🔧 Đang xử lý các nhóm xung đột...")
        
        # Làm sạch cột kiểm tra để lấy giá trị số
        df_temp[f'__NUMERIC_{conflict_col_name}__'] = df_temp[conflict_col_name].apply(_clean_numeric_value)
        
        # Hàm helper để lấy dòng có giá trị max
        def get_max_row(group):
            # Nếu không xung đột (chỉ 1 giá trị duy nhất) → giữ dòng đầu tiên
            if group[std_conflict_col].nunique() == 1:
                return group.iloc[[0]]
            
            # Nếu xung đột → tìm dòng có giá trị số lớn nhất
            numeric_col = f'__NUMERIC_{conflict_col_name}__'
            
            # Lọc các dòng có giá trị số hợp lệ
            valid_rows = group[group[numeric_col].notna()]
            
            if len(valid_rows) == 0:
                # Không có giá trị số hợp lệ → giữ dòng đầu tiên
                return group.iloc[[0]]
            
            # Tìm giá trị max
            max_value = valid_rows[numeric_col].max()
            max_rows = valid_rows[valid_rows[numeric_col] == max_value]
            
            # Nếu có nhiều dòng cùng giá trị max → giữ dòng đầu tiên
            return max_rows.iloc[[0]]
        
        # Áp dụng cho từng nhóm
        df_filtered = df_temp.groupby(std_group_cols, as_index=False, group_keys=False).apply(get_max_row)
        
        # ⭐ LẤY LẠI DỮ LIỆU GỐC (không có cột tạm)
        df_loc_conflict_free = df_loc1.loc[df_filtered.index].copy()
        
        num_groups_total = len(conflict_groups)
        num_groups_conflict = (conflict_groups > 1).sum()
        print(f"   → Tổng số nhóm: {num_groups_total}")
        print(f"   → Nhóm có xung đột: {num_groups_conflict} (đã giữ 1 dòng giá trị max)")
        print(f"   → Nhóm không xung đột: {num_groups_total - num_groups_conflict}")
        
    else:
        # ⭐ LOGIC CŨ: XÓA CẢ NHÓM KHI XUNG ĐỘT
        non_conflict_group_keys = conflict_groups[conflict_groups == 1].index.tolist()

        df_loc_conflict_free = df_loc1[0:0].copy()

        if non_conflict_group_keys:
            valid_key_set = set(' | '.join(map(str, key_tuple)) if isinstance(key_tuple, tuple) else str(key_tuple) for key_tuple in non_conflict_group_keys)
            df_temp['__TEMP_KEY_1__'] = df_temp[std_group_cols].astype(str).agg(' | '.join, axis=1)
            df_loc_conflict_free = df_loc1[df_temp['__TEMP_KEY_1__'].isin(valid_key_set)].copy()
    
    print(f"-> Bước 2.1 hoàn tất: {len(df_loc_conflict_free)} dòng được giữ lại.")
    
    # ... (Bước 2.2 giữ nguyên)
    
    print(f"Đang chạy Bước 2.2: Lọc nhiễu (Xóa trùng lặp [{key_cols_display},{conflict_check_col}])...")
    
    if not df_loc_conflict_free.empty:
        try:
            all_dedup_cols = conflict_key_indices + [conflict_check_idx]
        except Exception as e:
            raise ValueError(f"Lỗi Lọc 2.2: {e}")

        # ⭐ Tạo cột tạm để so sánh trùng lặp
        df_temp2 = df_loc_conflict_free.copy()
        for col in all_dedup_cols:
            col_name_std = f'__STD_{col}__'
            df_temp2[col_name_std] = _standardize_key(df_temp2[col].astype(str))
        
        std_dedup_cols = [f'__STD_{col}__' for col in all_dedup_cols]
        df_temp2['__DEDUP_KEY__'] = df_temp2[std_dedup_cols].astype(str).agg('|'.join, axis=1)
        
        # Lọc trùng lặp dựa trên key đã chuẩn hóa
        df_temp2_dedup = df_temp2.drop_duplicates(subset=['__DEDUP_KEY__'], keep='first')
        
        # ⭐ LẤY LẠI DỮ LIỆU GỐC (không có cột tạm)
        df_loc2 = df_loc_conflict_free.loc[df_temp2_dedup.index].copy()
    else:
        df_loc2 = df_loc_conflict_free.copy()
    
    print(f"-> Bước 2.2 hoàn tất: {len(df_loc2)} dòng được giữ lại.")
    
    sheet_loc_nhieu_name = f'LocNhieu_{key_cols_display.replace(",","")}-{conflict_check_col}_Seq'

    # ... (phần ghi file giữ nguyên)
    
    print("Đang ghi dữ liệu ra file...")
    with pd.ExcelWriter(save_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        df_goc.to_excel(writer, sheet_name='TongHop_Goc', index=False, header=False)
        df_loc2.to_excel(writer, sheet_name=sheet_loc_nhieu_name, index=False, header=False)
    
    print("Đang định dạng file...")
    wb = openpyxl.load_workbook(save_path)
    number_format = '#,##0'
    align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )
    
    if 'TongHop_Goc' in wb: _apply_styles_to_sheet(wb['TongHop_Goc'], number_format, align, border)
    if sheet_loc_nhieu_name in wb: _apply_styles_to_sheet(wb[sheet_loc_nhieu_name], number_format, align, border)

    for s_name in selected_sheet_names:
        if s_name in wb.sheetnames and s_name not in ['TongHop_Goc', sheet_loc_nhieu_name]: 
            del wb[s_name]

    wb.save(save_path)
    
    # ⭐ CẬP NHẬT THÔNG BÁO KẾT QUẢ
    logic_description = ""
    if keep_max_on_conflict:
        logic_description = (
            "   - Bước 2.1.1 (MỚI): Khi xung đột (Trùng [Key Nhóm] nhưng khác [Cột Kiểm Tra]):\n"
            "     → GIỮ 1 DÒNG có giá trị LỚN NHẤT ở Cột Kiểm Tra.\n"
        )
    else:
        logic_description = (
            "   - Bước 2.1: Xóa nhóm xung đột (Trùng [Key Nhóm] nhưng khác [Cột Kiểm Tra]).\n"
        )
    
    return (
        f"✅ Hoàn tất! Đã gộp {len(selected_sheet_names)} sheet và LỌC dữ liệu:\n{save_path}\n\n"
        f"1. Sheet 'TongHop_Goc': Dữ liệu gốc (Đã thêm cột 'Sheet_Nguon').\n"
        f"2. Sheet '{sheet_loc_nhieu_name}': Dữ liệu đã lọc.\n\n"
        f"⭐ LOGIC LỌC (Key tùy chọn):\n"
        f"   - Cột Key nhóm: [{key_cols_display}]\n"
        f"   - Cột kiểm tra xung đột: [{conflict_check_col}]\n"
        f"{logic_description}"
        f"   - Bước 2.2: Xóa trùng lặp (Trùng [{key_cols_display},{conflict_check_col}] - giữ 1 dòng).\n"
        f"   - ⭐ Dữ liệu GIỮ NGUYÊN giá trị gốc (chỉ chuẩn hóa khi so sánh)."
    )

# =============================================================================
# KHU VỰC 2: LOGIC CHỨC NĂNG 2 - TÍNH AVG (CHỈ TÍNH AVG)
# =============================================================================

def logic_2_tinh_avg(file_path, selected_sheet_names, save_path, 
                     key_cols_str, value_col_str):
    """
    Chức năng 2: Tính AVG với KEY ĐỘNG
    - Gộp các sheet đã chọn thành sheet Tổng Hợp
    - Tạo key động từ các cột người dùng nhập (VD: B,G,J,L)
    - Thêm cột Sheet_Nguon
    - Tính AVG theo: Key + Sheet_Nguon
    - Xuất 2 sheets: TongHop_GocAVG + AVG_KetQua
    """
    
    try:
        shutil.copy(file_path, save_path)
    except IOError as e:
        raise IOError(f"Không thể sao chép file: {e}")

    print(f"\n{'='*60}")
    print(f"TOOL 2: TÍNH AVG VỚI KEY ĐỘNG")
    print(f"{'='*60}")
    
    # ⭐ PARSE KEY ĐỘNG
    key_cols_list = [col.strip().upper() for col in key_cols_str.split(',')]
    value_col = value_col_str.strip().upper()
    
    print(f"→ Cột Key: {key_cols_list}")
    print(f"→ Cột giá trị: {value_col}")
    print(f"→ Số sheet: {len(selected_sheet_names)}\n")
    
    if file_path.lower().endswith('.csv'):
        raise ValueError("Chức năng 2 không hỗ trợ file CSV.")

    # ⭐ BƯỚC 1: ĐỌC VÀ GỘP TẤT CẢ SHEETS
    print(f"📖 BƯỚC 1: Đọc và gộp sheets...")
    all_dfs = []
    
    with warnings.catch_warnings(record=True):
        warnings.simplefilter("always")
        
        for sheet_name in selected_sheet_names:
            print(f"  → Đang đọc: '{sheet_name}'")
            try:
                df_sheet = pd.read_excel(file_path, sheet_name=sheet_name, header=0, dtype=str)
                df_sheet['Sheet_Nguon'] = sheet_name
                all_dfs.append(df_sheet)
                print(f"    ✓ {len(df_sheet)} dòng")
            except Exception as e:
                raise ValueError(f"Không thể đọc sheet '{sheet_name}': {e}")
    
    if not all_dfs:
        raise ValueError("Không đọc được sheet nào!")
        
    df_tonghop = pd.concat(all_dfs, ignore_index=True)
    print(f"\n✓ Đã gộp: {len(df_tonghop)} dòng từ {len(selected_sheet_names)} sheet")
    
    # ⭐ BƯỚC 2: XÁC ĐỊNH CÁC CỘT KEY VÀ GIÁ TRỊ
    print(f"\n📋 BƯỚC 2: Xác định cột...")
    
    try:
        # Lấy index và tên cột cho các cột key
        key_indices = []
        key_col_names = []
        for key_col_letter in key_cols_list:
            idx = column_index_from_string(key_col_letter) - 1
            key_indices.append(idx)
            key_col_names.append(df_tonghop.columns[idx])
        
        # Lấy index và tên cột giá trị
        value_col_idx = column_index_from_string(value_col) - 1
        value_col_name = df_tonghop.columns[value_col_idx]
        
        print(f"  ✓ Cột Key:")
        for i, (letter, name) in enumerate(zip(key_cols_list, key_col_names), 1):
            print(f"    {i}. {letter} → '{name}'")
        print(f"  ✓ Cột giá trị: {value_col} → '{value_col_name}'")
        
    except Exception as e:
        raise ValueError(f"Lỗi xác định cột: {e}\nKiểm tra lại tên cột!")
    
    # Kiểm tra đủ cột
    max_idx_needed = max(key_indices + [value_col_idx])
    if df_tonghop.shape[1] <= max_idx_needed:
        raise ValueError(
            f"Sheet không đủ cột!\n"
            f"  • Cần: ít nhất {max_idx_needed + 1} cột\n"
            f"  • Có: {df_tonghop.shape[1]} cột"
        )
    
    # ⭐ BƯỚC 3: TẠO KEY ĐỘNG
    print(f"\n🔑 BƯỚC 3: Tạo key động...")
    df_calc = df_tonghop.copy()
    
    # Chuyển các cột key thành string
    for col_name in key_col_names:
        df_calc[col_name] = df_calc[col_name].astype(str)
    
    # Tạo key ghép
    key_display = '+'.join(key_cols_list)
    df_calc['ID_Nhom_KiemTra'] = df_calc[key_col_names].astype(str).agg(' | '.join, axis=1)
    print(f"  ✓ Key: {key_display}")
    print(f"  ✓ Mẫu key: '{df_calc['ID_Nhom_KiemTra'].iloc[0]}'")
    
    # ⭐ BƯỚC 4: LÀM SẠCH GIÁ TRỊ
    print(f"\n🧹 BƯỚC 4: Làm sạch cột '{value_col_name}'...")
    
    # Debug: Xem mẫu trước khi làm sạch
    print(f"  📋 Mẫu TRƯỚC khi làm sạch (5 dòng):")
    for i in range(min(5, len(df_calc))):
        val = df_calc.iloc[i][value_col_name]
        print(f"    Dòng {i+1}: '{val}' ({type(val).__name__})")
    
    df_calc[value_col_name] = df_calc[value_col_name].apply(_clean_numeric_value)
    
    # Đếm giá trị hợp lệ
    valid_count = df_calc[value_col_name].notna().sum()
    invalid_count = df_calc[value_col_name].isna().sum()
    print(f"  ✓ Giá trị hợp lệ: {valid_count}")
    print(f"  ✓ Giá trị không hợp lệ: {invalid_count}")
    
    if valid_count == 0:
        raise ValueError(
            f"⚠️ KHÔNG CÓ GIÁ TRỊ HỢP LỆ NÀO!\n"
            f"Cột '{value_col_name}' có thể không chứa số."
        )
    
    # Debug: Xem mẫu sau khi làm sạch
    print(f"  📋 Mẫu SAU khi làm sạch (5 dòng):")
    for i in range(min(5, len(df_calc))):
        val = df_calc[value_col_name]
        if pd.notna(df_calc.iloc[i][value_col_name]):
            print(f"    Dòng {i+1}: {df_calc.iloc[i][value_col_name]:,.0f}")
        else:
            print(f"    Dòng {i+1}: NaN")
    
    # ⭐ BƯỚC 5: TÍNH AVG THEO KEY + SHEET_NGUON
    print(f"\n📊 BƯỚC 5: Tính AVG theo [Key + Sheet_Nguon]...")
    
    if not df_calc.empty:
        # Tính AVG - Nhóm theo Key + Sheet_Nguon
        df_agg = df_calc.groupby(['ID_Nhom_KiemTra', 'Sheet_Nguon'], as_index=False).agg(
            Gia_TB=(value_col_name, lambda x: x.dropna().mean()),
            So_Mau=(value_col_name, lambda x: x.notna().sum())
        )
        
        print(f"  ✓ Số nhóm: {len(df_agg)}")
        
        # Debug: Hiển thị 5 kết quả đầu
        print(f"\n  🎯 KẾT QUẢ AVG (5 nhóm đầu):")
        for i in range(min(5, len(df_agg))):
            row = df_agg.iloc[i]
            print(f"    {i+1}. Key: {row['ID_Nhom_KiemTra'][:50]}...")
            print(f"       Sheet: {row['Sheet_Nguon']}")
            print(f"       AVG: {row['Gia_TB']:,.2f} (từ {row['So_Mau']} mẫu)")
        
        # Lấy thông tin đại diện từ dòng đầu tiên của mỗi nhóm
        df_representative = df_calc.drop_duplicates(
            subset=['ID_Nhom_KiemTra', 'Sheet_Nguon'], 
            keep='first'
        )
        
        # Merge kết quả AVG với thông tin đại diện
        df_final_avg = pd.merge(
            df_representative,
            df_agg[['ID_Nhom_KiemTra', 'Sheet_Nguon', 'Gia_TB', 'So_Mau']],
            on=['ID_Nhom_KiemTra', 'Sheet_Nguon'],
            how='left'
        )
        
        # Đổi tên cột
        df_final_avg = df_final_avg.rename(columns={
            'Gia_TB': f'Giá TB ({value_col})',
            'So_Mau': 'Số Mẫu Tính AVG'
        })
    else:
        df_final_avg = pd.DataFrame()
    
    print(f"\n✓ Hoàn tất tính toán!")
    
    # ⭐ BƯỚC 6: XUẤT FILE
    print(f"\n💾 BƯỚC 6: Ghi file...")
    
    sheet_tonghop_name = 'TongHop_GocAVG'
    sheet_avg_name = f'AVG_{key_display}_TheoSheet'
    
    with pd.ExcelWriter(save_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
        # Sheet 1: Tổng hợp gốc
        df_calc.to_excel(writer, sheet_name=sheet_tonghop_name, index=False)
        print(f"  ✓ Sheet '{sheet_tonghop_name}' ({len(df_calc)} dòng)")
        
        # Sheet 2: Kết quả AVG
        df_final_avg.to_excel(writer, sheet_name=sheet_avg_name, index=False)
        print(f"  ✓ Sheet '{sheet_avg_name}' ({len(df_final_avg)} dòng)")
    
    # ⭐ BƯỚC 7: ĐỊNH DẠNG
    print(f"\n🎨 BƯỚC 7: Định dạng...")
    wb = openpyxl.load_workbook(save_path)
    
    number_format = '#,##0'
    align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )
    
    if sheet_tonghop_name in wb:
        _apply_styles_to_sheet(wb[sheet_tonghop_name], number_format, align, border)
    
    if sheet_avg_name in wb:
        _apply_styles_to_sheet(wb[sheet_avg_name], number_format, align, border)
    
    # Xóa sheets nguồn
    for s_name in selected_sheet_names:
        if s_name in wb.sheetnames and s_name not in [sheet_tonghop_name, sheet_avg_name]:
            del wb[s_name]
    
    wb.save(save_path)
    print(f"  ✓ Hoàn tất!")
    
    print(f"\n{'='*60}")
    print(f"✅ HOÀN THÀNH!")
    print(f"{'='*60}\n")
    
    # ⭐ THÔNG BÁO KẾT QUẢ
    return (
        f"✅ Hoàn tất! Đã tính AVG từ {len(selected_sheet_names)} sheet:\n{save_path}\n\n"
        f"📊 ĐÃ TẠO 2 SHEETS:\n\n"
        f"1️⃣ Sheet '{sheet_tonghop_name}' ({len(df_calc)} dòng)\n"
        f"   • Tổng hợp TẤT CẢ dữ liệu từ {len(selected_sheet_names)} sheets\n"
        f"   • Có cột 'ID_Nhom_KiemTra' (Key = {key_display})\n"
        f"   • Có cột 'Sheet_Nguon' để biết nguồn gốc\n\n"
        f"2️⃣ Sheet '{sheet_avg_name}' ({len(df_final_avg)} dòng)\n"
        f"   • Kết quả AVG theo: Key + Sheet_Nguon\n"
        f"   • Cột 'Giá TB ({value_col})' = Trung bình\n"
        f"   • Cột 'Số Mẫu Tính AVG' = Số giá trị hợp lệ\n\n"
        f"📋 THỐNG KÊ:\n"
        f"   • Tổng dòng gộp: {len(df_calc)}\n"
        f"   • Giá trị hợp lệ: {valid_count}\n"
        f"   • Giá trị không hợp lệ: {invalid_count}\n"
        f"   • Số nhóm AVG: {len(df_final_avg)}\n\n"
        f"🔑 CẤU HÌNH:\n"
        f"   • Key: {key_display} (tùy chỉnh)\n"
        f"   • Cột giá trị: {value_col}\n"
        f"   • Nhóm theo: Key + Sheet_Nguon"
    )

# =============================================================================
# KHU VỰC 3: LOGIC CHỨC NĂNG 3 - LINK GIÁ (2 CỘT KEY)
# =============================================================================

# =============================================================================
# THAY THẾ TOÀN BỘ HÀM logic_3_link_gia_gdt BẰNG CODE NÀY
# =============================================================================

def logic_3_link_gia_gdt(file_path, save_path,
                         selected_s1_names,
                         s1_key_cols_str,  
                         s1_pivot_col_1_str, s1_pivot_col_2_str, s1_pivot_col_3_str,
                         s1_value_cols_list,
                         selected_s2_names,
                         s2_key_cols_str,  
                         s2_start_cell_str,
                         selected_pivot_values):
    """
    Chức năng 3: Link giá GDT (TÙY CHỌN NHIỀU CỘT KEY, NHIỀU SHEET ĐÍCH)
    """
    
    # ⭐ PARSE NHIỀU CỘT KEY
    s1_key_cols_list = [col.strip().upper() for col in s1_key_cols_str.split(',')]
    s2_key_cols_list = [col.strip().upper() for col in s2_key_cols_str.split(',')]
    
    # Kiểm tra số lượng key phải khớp
    if len(s1_key_cols_list) != len(s2_key_cols_list):
        raise ValueError(f"Số lượng cột Key Nguồn ({len(s1_key_cols_list)}) phải bằng số lượng cột Key Đích ({len(s2_key_cols_list)}).")
    
    num_keys = len(s1_key_cols_list)
    print(f"→ Đang sử dụng {num_keys} cột key: Nguồn={s1_key_cols_list}, Đích={s2_key_cols_list}")
    
    # ⭐ BƯỚC 1: ĐỌC VÀ TẠO MAP TỪ CÁC SHEET NGUỒN
    lookup_map_by_sheet = {}

    for s1_name in selected_s1_names:
        print(f"\nĐang đọc và chuẩn hóa Nguồn: {s1_name}...")
        df_source = pd.read_excel(file_path, sheet_name=s1_name, dtype=str)
        
        # Lấy NHIỀU CỘT KEY NGUỒN
        s1_key_indices = []
        s1_key_col_names = []
        for key_col_str in s1_key_cols_list:
            idx = column_index_from_string(key_col_str) - 1
            s1_key_indices.append(idx)
            s1_key_col_names.append(df_source.columns[idx])
        
        # Lấy cột pivot
        s1_pivot_col_1_idx = column_index_from_string(s1_pivot_col_1_str) - 1
        s1_pivot_col_2_idx = column_index_from_string(s1_pivot_col_2_str) - 1
        s1_pivot_col_3_idx = column_index_from_string(s1_pivot_col_3_str) - 1

        pivot1 = df_source.columns[s1_pivot_col_1_idx]
        pivot2 = df_source.columns[s1_pivot_col_2_idx]
        pivot3 = df_source.columns[s1_pivot_col_3_idx]

        # Chuẩn hóa NHIỀU CỘT KEY
        for key_col_name in s1_key_col_names:
            df_source[key_col_name] = _standardize_key(df_source[key_col_name])
        
        # Chuẩn hóa pivot
        df_source[pivot1] = _standardize_key(df_source[pivot1])
        df_source[pivot2] = _standardize_key(df_source[pivot2])
        df_source[pivot3] = _standardize_key(df_source[pivot3])

        # Tạo map: key_combined|p1|p2|p3 -> {v_col: formula}
        sheet_map = {}
        for index, row in df_source.iterrows():
            # TẠO KEY GHÉP TỪ NHIỀU CỘT
            key_values = []
            all_valid = True
            for key_col_name in s1_key_col_names:
                key_val = row[key_col_name]
                if pd.isna(key_val):
                    all_valid = False
                    break
                key_values.append(key_val)
            
            p1_std = row[pivot1]
            p2_std = row[pivot2]
            p3_std = row[pivot3]

            if not all_valid or pd.isna(p1_std) or pd.isna(p2_std) or pd.isna(p3_std):
                continue
            
            # KEY GHÉP: key1|key2|key3|...|p1|p2|p3
            key_std_combined = '|'.join(key_values)
            key = f"{key_std_combined}|{p1_std}|{p2_std}|{p3_std}"
            
            if key not in sheet_map:
                sheet_map[key] = {}
                for v_col_str in s1_value_cols_list:
                    link_location = f"\"#'{s1_name}'!${v_col_str}${index+2}\""
                    friendly_name = f"'{s1_name}'!${v_col_str}${index+2}"
                    formula = f"=HYPERLINK({link_location}, {friendly_name})"
                    sheet_map[key][v_col_str] = formula
                    
        lookup_map_by_sheet[s1_name] = sheet_map
        print(f"  ✓ Đã tạo Map với {len(sheet_map)} khóa ({num_keys} cột key)")

    # ⭐ BƯỚC 2: XỬ LÝ NHIỀU SHEET ĐÍCH
    wb = openpyxl.load_workbook(save_path)
    
    # Kiểm tra tất cả sheet đích tồn tại
    for s2_name in selected_s2_names:
        if s2_name not in wb.sheetnames:
            raise ValueError(f"Không tìm thấy Sheet Đích '{s2_name}' trong file.")
    
    total_formulas_written = 0
    hyperlink_style = Font(color="0563C1", underline="single")
    
    # VÒNG LẶP XỬ LÝ TỪNG SHEET ĐÍCH
    for s2_name in selected_s2_names:
        print(f"\n{'='*60}")
        print(f"Đang xử lý Sheet Đích: {s2_name}")
        print(f"{'='*60}")
        ws_dest = wb[s2_name]

        # Parse ô bắt đầu
        start_col_letter = re.match(r"([A-Z]+)", s2_start_cell_str).group(1)
        start_row_num = int(re.search(r"(\d+)", s2_start_cell_str).group(1))
        start_col_idx = column_index_from_string(start_col_letter)
        data_row_start = start_row_num + 1
        
        # Lấy NHIỀU CỘT KEY ĐÍCH
        s2_key_indices = []
        for key_col_str in s2_key_cols_list:
            idx = column_index_from_string(key_col_str)
            s2_key_indices.append(idx)

        # Parse pivot criteria
        pivot_criteria_pairs = []
        for pivot_value_header in selected_pivot_values:
            parts = pivot_value_header.split(' | ')
            if len(parts) == 3: 
                crit1_std = parts[0].strip()
                crit2_std = parts[1].strip()
                crit3_std = parts[2].strip()
                pivot_criteria_pairs.append((pivot_value_header, crit1_std, crit2_std, crit3_std))

        if not pivot_criteria_pairs:
            raise ValueError("Không có tiêu đề pivot hợp lệ.")
        
        # Sắp xếp pivot
        pivot_criteria_pairs.sort(key=lambda x: (x[2], x[1], x[3]))

        current_start_col_idx = start_col_idx

        # XỬ LÝ TỪNG SHEET NGUỒN
        for s1_name in selected_s1_names:
            sheet_map = lookup_map_by_sheet[s1_name]
            available_keys = set(sheet_map.keys())

            # Lọc pivot có trong sheet nguồn này
            filtered_pivot_pairs = [
                (header, j_std, l_std, z_std) for (header, j_std, l_std, z_std) in pivot_criteria_pairs
                if any(key.endswith(f"|{j_std}|{l_std}|{z_std}") for key in available_keys)
            ]

            if not filtered_pivot_pairs:
                print(f"  ⚠ Sheet '{s1_name}' không có cặp J|L|Z nào khớp. Bỏ qua.")
                continue

            # XỬ LÝ TỪNG CỘT GIÁ TRỊ
            for v_col_str in s1_value_cols_list:
                print(f"  → Đang xử lý block: {v_col_str} từ {s1_name}")

                # Ghi header
                for i, (original_header, crit1, crit2, crit3) in enumerate(filtered_pivot_pairs): 
                    col_idx = current_start_col_idx + i
                    header_cell = ws_dest.cell(row=start_row_num, column=col_idx)
                    header_cell.value = f"{v_col_str} | {original_header} | {s1_name}"
                    header_cell.font = Font(bold=True)

                # Ghi data từng dòng
                for row_idx in range(data_row_start, ws_dest.max_row + 1):
                    # ĐỌC NHIỀU Ô KEY TỪ SHEET ĐÍCH
                    key_raw_values = []
                    all_valid = True
                    
                    for s2_key_idx in s2_key_indices:
                        cell = ws_dest.cell(row=row_idx, column=s2_key_idx)
                        key_raw = str(cell.value)
                        
                        if cell.value is None or key_raw.strip() == "":
                            all_valid = False
                            break
                        
                        key_raw_values.append(key_raw)
                    
                    if not all_valid:
                        continue

                    # CHUẨN HÓA NHIỀU KEY
                    key_std_values = []
                    for key_raw in key_raw_values:
                        key_std = _standardize_single_string(key_raw)
                        if pd.isna(key_std):
                            all_valid = False
                            break
                        key_std_values.append(key_std)
                    
                    if not all_valid:
                        continue
                    
                    # TẠO KEY GHÉP ĐÍCH
                    key_s2_std_combined = '|'.join(key_std_values)

                    # TÌM VÀ GHI FORMULA CHO MỖI PIVOT
                    for i, (original_header, crit1_std, crit2_std, crit3_std) in enumerate(filtered_pivot_pairs): 
                        lookup_key = f"{key_s2_std_combined}|{crit1_std}|{crit2_std}|{crit3_std}"
                        
                        formula_to_write = ""
                        if lookup_key in sheet_map and v_col_str in sheet_map[lookup_key]:
                            formula_to_write = sheet_map[lookup_key][v_col_str]

                        col_idx = current_start_col_idx + i
                        dest_cell = ws_dest.cell(row=row_idx, column=col_idx)
                        
                        if formula_to_write.startswith("="):
                            dest_cell.value = formula_to_write
                            dest_cell.font = hyperlink_style
                        else:
                            dest_cell.value = None
                            dest_cell.font = Font() 
                            
                        dest_cell.number_format = '#,##0'
                        total_formulas_written += 1
                
                current_start_col_idx += len(filtered_pivot_pairs)
                print(f"    ✓ Block tiếp theo từ cột: {get_column_letter(current_start_col_idx)}")
        
    # LƯU FILE
    print(f"\n💾 Đang lưu file...")
    wb.save(save_path)
    print(f"  ✓ Hoàn tất!")

    return (f"✅ Hoàn tất! Đã link giá từ {len(selected_s1_names)} sheet nguồn vào {len(selected_s2_names)} sheet đích.\n"
            f"Số cột key sử dụng: {num_keys} (Nguồn: {','.join(s1_key_cols_list)} | Đích: {','.join(s2_key_cols_list)})\n"
            f"Các sheet đích: {', '.join(selected_s2_names)}\n"
            f"Đã ghi tổng cộng {total_formulas_written} công thức HYPERLINK.\n"
            f"Các cột mới bắt đầu từ: {s2_start_cell_str}\n"
            f"File lưu tại: {save_path}")

    for s1_name in selected_s1_names:
        print(f"Đang đọc và chuẩn hóa Nguồn (Tool 3): {s1_name}...")
        df_source = pd.read_excel(file_path, sheet_name=s1_name, dtype=str)
        
        s1_key_col_1_idx = column_index_from_string(s1_key_col_1_str) - 1
        s1_key_col_2_idx = column_index_from_string(s1_key_col_2_str) - 1
        
        s1_pivot_col_1_idx = column_index_from_string(s1_pivot_col_1_str) - 1
        s1_pivot_col_2_idx = column_index_from_string(s1_pivot_col_2_str) - 1
        s1_pivot_col_3_idx = column_index_from_string(s1_pivot_col_3_str) - 1

        s1_key_col_1 = df_source.columns[s1_key_col_1_idx]
        s1_key_col_2 = df_source.columns[s1_key_col_2_idx]
        
        pivot1 = df_source.columns[s1_pivot_col_1_idx]
        pivot2 = df_source.columns[s1_pivot_col_2_idx]
        pivot3 = df_source.columns[s1_pivot_col_3_idx] 

        df_source[s1_key_col_1] = _standardize_key(df_source[s1_key_col_1])
        df_source[s1_key_col_2] = _standardize_key(df_source[s1_key_col_2])
        
        df_source[pivot1] = _standardize_key(df_source[pivot1])
        df_source[pivot2] = _standardize_key(df_source[pivot2])
        df_source[pivot3] = _standardize_key(df_source[pivot3]) 

        sheet_map = {}
        for index, row in df_source.iterrows():
            key1_std = row[s1_key_col_1]
            key2_std = row[s1_key_col_2]
            
            p1_std = row[pivot1]
            p2_std = row[pivot2]
            p3_std = row[pivot3] 

            if pd.isna(key1_std) or pd.isna(key2_std) or pd.isna(p1_std) or pd.isna(p2_std) or pd.isna(p3_std):
                continue
            
            key_std_combined = f"{key1_std}|{key2_std}"
            key = f"{key_std_combined}|{p1_std}|{p2_std}|{p3_std}"
            
            if key not in sheet_map:
                sheet_map[key] = {}
                for v_col_str in s1_value_cols_list:
                    link_location = f"\"#'{s1_name}'!${v_col_str}${index+2}\""
                    friendly_name = f"'{s1_name}'!${v_col_str}${index+2}"
                    formula = f"=HYPERLINK({link_location}, {friendly_name})"
                    sheet_map[key][v_col_str] = formula
                    
        lookup_map_by_sheet[s1_name] = sheet_map
        print(f"-> Đã tạo Map chuẩn hóa cho {s1_name} với {len(sheet_map)} khóa.")

    # ⭐ XỬ LÝ NHIỀU SHEET ĐÍCH
    wb = openpyxl.load_workbook(save_path)
    
    # Kiểm tra tất cả sheet đích tồn tại
    for s2_name in selected_s2_names:
        if s2_name not in wb.sheetnames:
            raise ValueError(f"Không tìm thấy Sheet Đích '{s2_name}' trong file.")
    
    total_formulas_written = 0
    hyperlink_style = Font(color="0563C1", underline="single")
    
    # ⭐ VÒNG LẶP XỬ LÝ TỪNG SHEET ĐÍCH
    for s2_name in selected_s2_names:
        print(f"\n=== Đang xử lý Sheet Đích: {s2_name} ===")
        ws_dest = wb[s2_name]

        start_col_letter = re.match(r"([A-Z]+)", s2_start_cell_str).group(1)
        start_row_num = int(re.search(r"(\d+)", s2_start_cell_str).group(1))
        start_col_idx = column_index_from_string(start_col_letter)
        data_row_start = start_row_num + 1
        
        s2_key_col_1_idx = column_index_from_string(s2_key_col_1_str)
        s2_key_col_2_idx = column_index_from_string(s2_key_col_2_str)

        pivot_criteria_pairs = []
        for pivot_value_header in selected_pivot_values:
            parts = pivot_value_header.split(' | ')
            if len(parts) == 3: 
                crit1_std = parts[0].strip()
                crit2_std = parts[1].strip()
                crit3_std = parts[2].strip()
                pivot_criteria_pairs.append((pivot_value_header, crit1_std, crit2_std, crit3_std))

        if not pivot_criteria_pairs:
            raise ValueError("Không có tiêu đề pivot hợp lệ.")
        
        pivot_criteria_pairs.sort(key=lambda x: (x[2], x[1], x[3]))

        current_start_col_idx = start_col_idx

        for s1_name in selected_s1_names:
            sheet_map = lookup_map_by_sheet[s1_name]
            available_keys = set(sheet_map.keys())

            filtered_pivot_pairs = [
                (header, j_std, l_std, z_std) for (header, j_std, l_std, z_std) in pivot_criteria_pairs
                if any(key.endswith(f"|{j_std}|{l_std}|{z_std}") for key in available_keys)
            ]

            if not filtered_pivot_pairs:
                print(f"⚠ Sheet '{s1_name}' không có cặp J|L|Z nào khớp. Bỏ qua.")
                continue

            for v_col_str in s1_value_cols_list:
                print(f"Đang xử lý block: {v_col_str} từ sheet {s1_name} -> {s2_name}")

                for i, (original_header, crit1, crit2, crit3) in enumerate(filtered_pivot_pairs): 
                    col_idx = current_start_col_idx + i
                    header_cell = ws_dest.cell(row=start_row_num, column=col_idx)
                    header_cell.value = f"{v_col_str} | {original_header} | {s1_name}"
                    header_cell.font = Font(bold=True)

                for row_idx in range(data_row_start, ws_dest.max_row + 1):
                    key_cell_1 = ws_dest.cell(row=row_idx, column=s2_key_col_1_idx)
                    key_cell_2 = ws_dest.cell(row=row_idx, column=s2_key_col_2_idx)
                    
                    key_s2_raw_1 = str(key_cell_1.value)
                    key_s2_raw_2 = str(key_cell_2.value)

                    if (key_cell_1.value is None or key_s2_raw_1.strip() == "" or
                        key_cell_2.value is None or key_s2_raw_2.strip() == ""):
                        continue

                    key_s2_std_1 = _standardize_single_string(key_s2_raw_1) 
                    key_s2_std_2 = _standardize_single_string(key_s2_raw_2) 

                    if pd.isna(key_s2_std_1) or pd.isna(key_s2_std_2):
                        continue
                    
                    key_s2_std_combined = f"{key_s2_std_1}|{key_s2_std_2}"

                    for i, (original_header, crit1_std, crit2_std, crit3_std) in enumerate(filtered_pivot_pairs): 
                        lookup_key = f"{key_s2_std_combined}|{crit1_std}|{crit2_std}|{crit3_std}"
                        
                        formula_to_write = ""
                        if lookup_key in sheet_map and v_col_str in sheet_map[lookup_key]:
                            formula_to_write = sheet_map[lookup_key][v_col_str]

                        col_idx = current_start_col_idx + i
                        dest_cell = ws_dest.cell(row=row_idx, column=col_idx)
                        
                        if formula_to_write.startswith("="):
                            dest_cell.value = formula_to_write
                            dest_cell.font = hyperlink_style
                        else:
                            dest_cell.value = None
                            dest_cell.font = Font() 
                            
                        dest_cell.number_format = '#,##0'
                        total_formulas_written += 1
                
                current_start_col_idx += len(filtered_pivot_pairs)
                print(f"→ Block tiếp theo sẽ bắt đầu từ cột: {get_column_letter(current_start_col_idx)}")
        
    wb.save(save_path)

    return (f"✅ Hoàn tất! Đã link giá từ {len(selected_s1_names)} sheet nguồn vào {len(selected_s2_names)} sheet đích.\n"
            f"Các sheet đích: {', '.join(selected_s2_names)}\n"
            f"Đã ghi tổng cộng {total_formulas_written} công thức HYPERLINK (đã chuẩn hóa 2 cột key).\n"
            f"Các cột mới bắt đầu từ: {s2_start_cell_str}\n"
            f"File lưu tại: {save_path}")

# =============================================================================
# KHU VỰC 6: LOGIC CHỨC NĂNG 6 - KIỂM TRA KHỚP KEY
# =============================================================================

def logic_6_check_key_match(file_path, save_path,
                           selected_s1_names,
                           s1_key_cols_str,
                           selected_s2_names,
                           s2_key_cols_str,
                           status_col_letter):
    """
    Chức năng 6: Kiểm tra khớp key giữa sheet nguồn và đích
    - So sánh key từ nhiều cột (tùy chọn)
    - Ghi trạng thái trực tiếp vào sheet nguồn
    - Không tạo sheet mới
    """
    
    print(f"\n{'='*60}")
    print(f"TOOL 6: KIỂM TRA KHỚP KEY")
    print(f"{'='*60}")
    
    # Parse nhiều cột key
    s1_key_cols_list = [col.strip().upper() for col in s1_key_cols_str.split(',')]
    s2_key_cols_list = [col.strip().upper() for col in s2_key_cols_str.split(',')]
    
    if len(s1_key_cols_list) != len(s2_key_cols_list):
        raise ValueError(f"Số lượng cột Key Nguồn ({len(s1_key_cols_list)}) phải bằng Key Đích ({len(s2_key_cols_list)}).")
    
    num_keys = len(s1_key_cols_list)
    print(f"→ Sử dụng {num_keys} cột key: Nguồn={s1_key_cols_list}, Đích={s2_key_cols_list}")
    
    try:
        shutil.copy(file_path, save_path)
    except IOError as e:
        raise IOError(f"Không thể sao chép file: {e}")
    
    # BƯỚC 1: Đọc và tạo tập hợp key từ các sheet đích
    print(f"\n📖 BƯỚC 1: Đọc key từ {len(selected_s2_names)} sheet đích...")
    all_dest_keys = set()
    
    for s2_name in selected_s2_names:
        print(f"  → Đang đọc: '{s2_name}'")
        try:
            df_dest = pd.read_excel(file_path, sheet_name=s2_name, dtype=str)
            
            # Lấy nhiều cột key đích
            s2_key_col_names = []
            for key_col_str in s2_key_cols_list:
                idx = column_index_from_string(key_col_str) - 1
                s2_key_col_names.append(df_dest.columns[idx])
            
            # Chuẩn hóa nhiều cột key
            for key_col_name in s2_key_col_names:
                df_dest[f'__STD_{key_col_name}__'] = _standardize_key(df_dest[key_col_name])
            
            # Tạo key ghép
            std_key_cols = [f'__STD_{col}__' for col in s2_key_col_names]
            df_dest['__COMBINED_KEY__'] = df_dest[std_key_cols].astype(str).agg('|'.join, axis=1)
            
            # Thêm vào tập hợp
            valid_keys = df_dest['__COMBINED_KEY__'].dropna()
            all_dest_keys.update(valid_keys.unique())
            
            print(f"    ✓ Đã lấy {len(valid_keys.unique())} key duy nhất")
            
        except Exception as e:
            print(f"    ⚠ Lỗi khi đọc '{s2_name}': {e}")
            continue
    
    print(f"\n✓ Tổng cộng {len(all_dest_keys)} key duy nhất từ các sheet đích")
    
    # BƯỚC 2: Kiểm tra và ghi trạng thái vào từng sheet nguồn
    print(f"\n🔍 BƯỚC 2: Kiểm tra khớp và ghi trạng thái...")
    wb = openpyxl.load_workbook(save_path)
    
    total_rows_processed = 0
    total_matched = 0
    total_unmatched = 0
    
    for s1_name in selected_s1_names:
        print(f"\n  → Đang xử lý sheet: '{s1_name}'")
        
        if s1_name not in wb.sheetnames:
            print(f"    ⚠ Sheet '{s1_name}' không tồn tại, bỏ qua.")
            continue
        
        ws = wb[s1_name]
        
        # Đọc DataFrame để chuẩn hóa
        df_source = pd.read_excel(file_path, sheet_name=s1_name, dtype=str)
        
        # Lấy nhiều cột key nguồn
        s1_key_col_names = []
        for key_col_str in s1_key_cols_list:
            idx = column_index_from_string(key_col_str) - 1
            s1_key_col_names.append(df_source.columns[idx])
        
        # Chuẩn hóa nhiều cột key
        for key_col_name in s1_key_col_names:
            df_source[f'__STD_{key_col_name}__'] = _standardize_key(df_source[key_col_name])
        
        # Tạo key ghép
        std_key_cols = [f'__STD_{col}__' for col in s1_key_col_names]
        df_source['__COMBINED_KEY__'] = df_source[std_key_cols].astype(str).agg('|'.join, axis=1)
        
        # Xác định cột ghi trạng thái
        status_col_idx = column_index_from_string(status_col_letter)
        
        # Ghi header
        header_cell = ws.cell(row=1, column=status_col_idx)
        header_cell.value = f"Trạng thái Link ({','.join(s1_key_cols_list)})"
        header_cell.font = Font(bold=True, color="FFFFFF")
        header_cell.fill = openpyxl.styles.PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        
        # Kiểm tra và ghi trạng thái cho từng dòng
        matched = 0
        unmatched = 0
        
        for row_idx in range(2, ws.max_row + 1):
            # Lấy key ghép từ DataFrame (index = row_idx - 2)
            df_idx = row_idx - 2
            
            if df_idx >= len(df_source):
                break
            
            combined_key = df_source.iloc[df_idx]['__COMBINED_KEY__']
            
            # Kiểm tra key có trong tập đích không
            status_cell = ws.cell(row=row_idx, column=status_col_idx)
            
            if pd.isna(combined_key) or combined_key.strip() == "":
                status_cell.value = "Thiếu key"
                status_cell.font = Font(color="999999")
                status_cell.fill = openpyxl.styles.PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
            elif combined_key in all_dest_keys:
                status_cell.value = "✓ Khớp"
                status_cell.font = Font(color="008000", bold=True)
                status_cell.fill = openpyxl.styles.PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                matched += 1
            else:
                status_cell.value = "✗ Không link được"
                status_cell.font = Font(color="FF0000", bold=True)
                status_cell.fill = openpyxl.styles.PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
                unmatched += 1
            
            status_cell.alignment = Alignment(horizontal='center', vertical='center')
        
        rows_processed = ws.max_row - 1
        total_rows_processed += rows_processed
        total_matched += matched
        total_unmatched += unmatched
        
        print(f"    ✓ Đã xử lý {rows_processed} dòng:")
        print(f"      • Khớp: {matched}")
        print(f"      • Không khớp: {unmatched}")
    
    # Lưu file
    print(f"\n💾 Đang lưu file...")
    wb.save(save_path)
    print(f"  ✓ Hoàn tất!")
    
    print(f"\n{'='*60}")
    print(f"✅ HOÀN THÀNH!")
    print(f"{'='*60}\n")
    
    return (
        f"✅ Hoàn tất! Đã kiểm tra khớp key từ {len(selected_s1_names)} sheet nguồn với {len(selected_s2_names)} sheet đích.\n\n"
        f"📊 THỐNG KÊ:\n"
        f"   • Tổng dòng xử lý: {total_rows_processed}\n"
        f"   • ✓ Khớp: {total_matched}\n"
        f"   • ✗ Không khớp: {total_unmatched}\n"
        f"   • Tỷ lệ khớp: {total_matched/max(total_rows_processed,1)*100:.1f}%\n\n"
        f"🔑 CẤU HÌNH:\n"
        f"   • Số cột key: {num_keys}\n"
        f"   • Key nguồn: {','.join(s1_key_cols_list)}\n"
        f"   • Key đích: {','.join(s2_key_cols_list)}\n"
        f"   • Cột trạng thái: {status_col_letter}\n\n"
        f"📝 GHI CHÚ:\n"
        f"   • Đã ghi trạng thái trực tiếp vào cột {status_col_letter} của các sheet nguồn\n"
        f"   • Màu xanh: Khớp | Màu đỏ: Không khớp | Màu xám: Thiếu key\n\n"
        f"File lưu tại:\n{save_path}"
    )

# =============================================================================
# KHU VỰC 4: GIAO DIỆN TKINTER
# =============================================================================

class ToolTongHopApp(tk.Tk):
    
    def __init__(self):
        super().__init__()
        self.title("Tool Tổng Hợp 6 Chức Năng (Lọc + AVG + Link + Random + So Sánh + Kiểm tra Key)")
        self.geometry("900x800")
        
        self.sheet_names = []
        self.pivot_values = []
        
        # Frame chính với thanh cuộn
        outer_frame = ttk.Frame(self)
        outer_frame.pack(fill=tk.BOTH, expand=True)
        
        canvas = tk.Canvas(outer_frame)
        scrollbar = ttk.Scrollbar(outer_frame, orient=tk.VERTICAL, command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.main_frame = ttk.Frame(canvas, padding="10")
        self.main_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=self.main_frame, anchor="nw")
        
        # --- Khung chọn File chung ---
        self.input_file_var = tk.StringVar()
        file_frame = ttk.LabelFrame(self.main_frame, text="Bước 1: Chọn File Excel", padding="10")
        file_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(file_frame, text="File:").pack(side=tk.LEFT, padx=(0, 5))
        ttk.Entry(file_frame, textvariable=self.input_file_var, state="readonly").pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        ttk.Button(file_frame, text="Chọn...", width=8, command=self.browse_file).pack(side=tk.LEFT, padx=5)
        ttk.Button(file_frame, text="Quét Sheets", width=10, command=self.scan_sheets).pack(side=tk.LEFT)

        # --- Khung chọn chức năng ---
        self.function_var = tk.StringVar(value="tool1")
        function_frame = ttk.LabelFrame(self.main_frame, text="Bước 2: Chọn Chức Năng", padding="10")
        function_frame.pack(fill=tk.X, pady=5)
        
        ttk.Radiobutton(function_frame, text="Chức năng 1: LỌC DỮ LIỆU (Chỉ lọc, không tính AVG)", 
                       variable=self.function_var, value="tool1", command=self.switch_function).pack(anchor=tk.W, pady=2)
        ttk.Radiobutton(function_frame, text="Chức năng 2: TÍNH AVG (Giả định dữ liệu đã lọc sẵn)", 
                       variable=self.function_var, value="tool2", command=self.switch_function).pack(anchor=tk.W, pady=2)
        ttk.Radiobutton(function_frame, text="Chức năng 3: LINK GIÁ GDT (2 cột Key)", 
                       variable=self.function_var, value="tool3", command=self.switch_function).pack(anchor=tk.W, pady=2)
        ttk.Radiobutton(function_frame, text="Chức năng 4: RANDOM GIÁ THEO TRUNG BÌNH (Key AA, Giá TB từ AB)", 
                       variable=self.function_var, value="tool4", command=self.switch_function).pack(anchor=tk.W, pady=2)
        ttk.Radiobutton(function_frame, text="Chức năng 5: LỌC & SO SÁNH GIÁ (Nguồn vs Đích - Nhiều Key)", 
                       variable=self.function_var, value="tool5", command=self.switch_function).pack(anchor=tk.W, pady=2)
        ttk.Radiobutton(function_frame, text="Chức năng 6: Kiểm tra Khớp Key (Ghi trạng thái vào sheet nguồn)", 
                       variable=self.function_var, value="tool6", command=self.switch_function).pack(anchor=tk.W, pady=2)
        # --- Khung cài đặt (nội dung động) ---
        self.settings_frame = ttk.LabelFrame(self.main_frame, text="Bước 3: Cài đặt", padding="10")
        self.settings_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        # --- Nút chạy (TẠO TRƯỚC) ---
        self.run_button = ttk.Button(self.main_frame, text="BẮT ĐẦU CHẠY", command=self.run_processing, padding=10)
        self.run_button.pack(fill=tk.X, pady=10)
        
        # Tạo các frame cho từng tool
        self.create_tool_1_frame()
        self.create_tool_2_frame()
        self.create_tool_3_frame()
        self.create_tool_4_frame()
        self.create_tool_5_frame()  # ⭐ THÊM TOOL 5
        self.create_tool_6_frame()  # ⭐ THÊM TOOL 6
        # Hiển thị tool 1 mặc định
        self.switch_function()

    def create_tool_1_frame(self):
        """Tạo frame cho Tool 1 - Lọc dữ liệu (TÙY CHỌN KEY)"""
        self.frame_tool1 = ttk.Frame(self.settings_frame, padding="10")
        
        # ⭐ KHUNG CẤU HÌNH KEY LỌC
        config_frame = ttk.LabelFrame(self.frame_tool1, text="Cấu hình Key Lọc", padding=10)
        config_frame.pack(fill=tk.X, pady=5)
        
        # Cột Key nhóm
        key_group_frame = ttk.Frame(config_frame)
        key_group_frame.pack(fill=tk.X, pady=2)
        ttk.Label(key_group_frame, text="Cột Key Nhóm (VD: B,Q,R):").pack(side=tk.LEFT, padx=5)
        self.tool1_conflict_keys = ttk.Entry(key_group_frame, width=20)
        self.tool1_conflict_keys.pack(side=tk.LEFT, padx=5)
        self.tool1_conflict_keys.insert(0, "B,Q,R")
        
        # Cột kiểm tra xung đột
        check_col_frame = ttk.Frame(config_frame)
        check_col_frame.pack(fill=tk.X, pady=2)
        ttk.Label(check_col_frame, text="Cột Kiểm Tra Xung Đột (VD: L):").pack(side=tk.LEFT, padx=5)
        self.tool1_check_col = ttk.Entry(check_col_frame, width=10)
        self.tool1_check_col.pack(side=tk.LEFT, padx=5)
        self.tool1_check_col.insert(0, "L")
        
        ttk.Label(check_col_frame, text="ℹ️ Xóa nhóm nếu Key Nhóm trùng nhưng cột này khác nhau", 
                 foreground="blue").pack(side=tk.LEFT, padx=10)
        
        # ⭐ MỚI: CHECKBOX TÙY CHỌN GIỮ DÒNG GIÁ TRỊ LỚN NHẤT
        keep_max_frame = ttk.Frame(config_frame)
        keep_max_frame.pack(fill=tk.X, pady=5)
        
        self.tool1_keep_max_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(keep_max_frame, 
                       text="🔧 Bước 2.1.1: Khi xung đột, GIỮ 1 DÒNG có giá trị LỚN NHẤT (thay vì xóa cả nhóm)", 
                       variable=self.tool1_keep_max_var).pack(anchor='w', padx=5)
        
        ttk.Label(keep_max_frame, 
                 text="   ⚠️ Chỉ áp dụng nếu Cột Kiểm Tra chứa GIÁ TRỊ SỐ (VD: giá, diện tích...)", 
                 foreground="red", font=('', 8)).pack(anchor='w', padx=5)
        
        # Danh sách sheet
        ttk.Label(self.frame_tool1, text="\nChọn Sheets để lọc:", font=('', 10, 'bold')).pack(anchor='w', padx=5, pady=(10,5))
        
        self.tool1_select_all_var = tk.BooleanVar()
        ttk.Checkbutton(self.frame_tool1, text="Chọn/Bỏ chọn Tất Cả Sheets", 
                       variable=self.tool1_select_all_var, 
                       command=lambda: self._toggle_select_all_listbox(self.tool1_sheet_listbox, self.tool1_select_all_var)).pack(anchor='w', padx=5)

        list_frame = ttk.Frame(self.frame_tool1)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        list_scroll = ttk.Scrollbar(list_frame, orient=tk.VERTICAL)
        self.tool1_sheet_listbox = tk.Listbox(list_frame, selectmode=tk.EXTENDED, yscrollcommand=list_scroll.set, height=6, exportselection=False)
        list_scroll.config(command=self.tool1_sheet_listbox.yview)
        self.tool1_sheet_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        list_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        ttk.Label(self.frame_tool1, text="\n📋 MÔ TẢ CHỨC NĂNG 1:\n"
                               "• GỘP các sheet đã chọn (không đọc tiêu đề).\n"
                               "• LỌC NHIỄU theo logic tuần tự 2 bước (TÙY CHỌN KEY):\n"
                               "  - Bước 2.1: Xóa nhóm xung đột (Trùng [Key Nhóm] nhưng khác [Cột Kiểm Tra]).\n"
                               "  - Bước 2.1.1 (TÙY CHỌN): Hoặc giữ 1 dòng có giá trị LỚN NHẤT.\n"
                               "  - Bước 2.2: Xóa trùng lặp (Trùng [Key Nhóm + Cột Kiểm Tra] - giữ 1 dòng).\n"
                               "• Xuất 2 sheet: 'TongHop_Goc' và sheet lọc với tên động.\n"
                               "• KHÔNG tính AVG trong chức năng này.", 
                     justify=tk.LEFT, padding=5).pack(fill=tk.X, pady=10)

    def create_tool_2_frame(self):
        """Tạo frame cho Tool 2 - Tính AVG (KEY ĐỘNG)"""
        self.frame_tool2 = ttk.Frame(self.settings_frame, padding="10")
        
        # ⭐ KHUNG CẤU HÌNH KEY ĐỘNG
        config_frame = ttk.LabelFrame(self.frame_tool2, text="Cấu hình Key & Cột giá trị", padding=10)
        config_frame.pack(fill=tk.X, pady=5)
        
        # Cột Key
        key_frame = ttk.Frame(config_frame)
        key_frame.pack(fill=tk.X, pady=2)
        ttk.Label(key_frame, text="Cột Key (VD: B,G,J,L):").pack(side=tk.LEFT, padx=5)
        self.tool2_key_cols = ttk.Entry(key_frame, width=20)
        self.tool2_key_cols.pack(side=tk.LEFT, padx=5)
        self.tool2_key_cols.insert(0, "B,G,J,L")
        
        ttk.Label(key_frame, text="ℹ️ Có thể nhập nhiều cột, cách nhau bởi dấu phẩy", 
                 foreground="blue").pack(side=tk.LEFT, padx=10)
        
        # Cột giá trị
        value_frame = ttk.Frame(config_frame)
        value_frame.pack(fill=tk.X, pady=2)
        ttk.Label(value_frame, text="Cột Giá Trị (VD: Y):").pack(side=tk.LEFT, padx=5)
        self.tool2_value_col = ttk.Entry(value_frame, width=10)
        self.tool2_value_col.pack(side=tk.LEFT, padx=5)
        self.tool2_value_col.insert(0, "Y")
        
        ttk.Label(value_frame, text="← Cột để tính AVG", 
                 foreground="blue").pack(side=tk.LEFT, padx=10)
        
        # Danh sách sheets
        ttk.Label(self.frame_tool2, text="\nChọn Sheets để gộp và tính AVG:", font=('', 10, 'bold')).pack(anchor='w', padx=5, pady=(10,5))
        
        self.tool2_select_all_var = tk.BooleanVar()
        ttk.Checkbutton(self.frame_tool2, text="Chọn/Bỏ chọn Tất Cả Sheets", 
                       variable=self.tool2_select_all_var, 
                       command=lambda: self._toggle_select_all_listbox(self.tool2_sheet_listbox, self.tool2_select_all_var)).pack(anchor='w', padx=5)

        list_frame = ttk.Frame(self.frame_tool2)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        list_scroll = ttk.Scrollbar(list_frame, orient=tk.VERTICAL)
        self.tool2_sheet_listbox = tk.Listbox(list_frame, selectmode=tk.EXTENDED, yscrollcommand=list_scroll.set, height=6, exportselection=False)
        list_scroll.config(command=self.tool2_sheet_listbox.yview)
        self.tool2_sheet_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        list_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        ttk.Label(self.frame_tool2, text="\n📊 MÔ TẢ CHỨC NĂNG 2:\n"
                               "• GỘP tất cả sheets đã chọn → Sheet 'TongHop_GocAVG'\n"
                               "• TẠO KEY ĐỘNG từ các cột bạn nhập (VD: B,G,J,L)\n"
                               "• THÊM cột 'Sheet_Nguon' để biết nguồn gốc\n"
                               "• TÍNH AVG theo: Key + Sheet_Nguon\n"
                               "• Xuất 2 sheets:\n"
                               "  1. 'TongHop_GocAVG': Dữ liệu gộp có Key\n"
                               "  2. 'AVG_[Key]_TheoSheet': Kết quả AVG\n\n"
                               "⭐ KEY ĐỘNG: Bạn tự nhập cột key (không cố định B+G+J+L)\n"
                               "⭐ TÍNH RIÊNG: AVG tính riêng cho từng sheet nguồn", 
                     justify=tk.LEFT, padding=5).pack(fill=tk.X, pady=10)

    def create_tool_3_frame(self):
        """Tạo frame cho Tool 3 - Link giá"""
        self.frame_tool3 = ttk.Frame(self.settings_frame, padding="10")
        
        # A. Cài đặt chung
        settings_frame = ttk.LabelFrame(self.frame_tool3, text="A. Cài đặt Chung", padding=10)
        settings_frame.pack(fill=tk.X, pady=5)
        
        # ⭐ KHUNG KEY (TÙY CHỌN NHIỀU CỘT)
        keys_frame = ttk.LabelFrame(settings_frame, text="Cấu hình Key (Có thể nhập nhiều cột, cách nhau bởi dấu phẩy)", padding=10)
        keys_frame.pack(fill=tk.X, pady=5)
        
        # Key Nguồn
        key_source_frame = ttk.Frame(keys_frame)
        key_source_frame.pack(fill=tk.X, pady=2)
        
        ttk.Label(key_source_frame, text="Cột Key Nguồn (VD: F,G hoặc F,G,H):").pack(side=tk.LEFT, padx=5)
        self.tool3_s1_keys = ttk.Entry(key_source_frame, width=20)
        self.tool3_s1_keys.pack(side=tk.LEFT, padx=5)
        self.tool3_s1_keys.insert(0, "F,G")
        
        ttk.Label(key_source_frame, text="ℹ️ Số cột key phải khớp với Key Đích", foreground="blue").pack(side=tk.LEFT, padx=10)
        
        # Key Đích
        key_dest_frame = ttk.Frame(keys_frame)
        key_dest_frame.pack(fill=tk.X, pady=2)
        
        ttk.Label(key_dest_frame, text="Cột Key Đích (VD: B,C hoặc B,C,D):").pack(side=tk.LEFT, padx=5)
        self.tool3_s2_keys = ttk.Entry(key_dest_frame, width=20)
        self.tool3_s2_keys.pack(side=tk.LEFT, padx=5)
        self.tool3_s2_keys.insert(0, "B,C")
        
        # Pivot columns
        pivot_frame = ttk.Frame(settings_frame)
        pivot_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(pivot_frame, text="Pivot 1:").grid(row=0, column=0, sticky=tk.W, padx=5)
        self.tool3_pivot1 = ttk.Entry(pivot_frame, width=5)
        self.tool3_pivot1.grid(row=0, column=1, padx=5)
        self.tool3_pivot1.insert(0, "J")
        
        ttk.Label(pivot_frame, text="Pivot 2:").grid(row=0, column=2, sticky=tk.W, padx=5)
        self.tool3_pivot2 = ttk.Entry(pivot_frame, width=5)
        self.tool3_pivot2.grid(row=0, column=3, padx=5)
        self.tool3_pivot2.insert(0, "L")
        
        ttk.Label(pivot_frame, text="Pivot 3:").grid(row=0, column=4, sticky=tk.W, padx=5)
        self.tool3_pivot3 = ttk.Entry(pivot_frame, width=5)
        self.tool3_pivot3.grid(row=0, column=5, padx=5)
        self.tool3_pivot3.insert(0, "Z")
        
        # Other settings
        other_frame = ttk.Frame(settings_frame)
        other_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(other_frame, text="Cột Giá Trị:").grid(row=0, column=0, sticky=tk.W, padx=5)
        self.tool3_value_cols = ttk.Entry(other_frame, width=10)
        self.tool3_value_cols.grid(row=0, column=1, padx=5)
        self.tool3_value_cols.insert(0, "Y, Z")
        
        ttk.Label(other_frame, text="Ô Bắt Đầu:").grid(row=0, column=2, sticky=tk.W, padx=5)
        self.tool3_start_cell = ttk.Entry(other_frame, width=5)
        self.tool3_start_cell.grid(row=0, column=3, padx=5)
        self.tool3_start_cell.insert(0, "F9")
        
        # B. Sheet nguồn
        s1_frame = ttk.LabelFrame(self.frame_tool3, text="B. Sheets Nguồn", padding=10)
        s1_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        self.tool3_s1_select_all_var = tk.BooleanVar()
        ttk.Checkbutton(s1_frame, text="Chọn/Bỏ chọn Tất Cả", 
                       variable=self.tool3_s1_select_all_var, 
                       command=lambda: self._toggle_select_all_listbox(self.tool3_s1_listbox, self.tool3_s1_select_all_var)).pack(anchor='w', padx=5)
        
        s1_list_frame = ttk.Frame(s1_frame)
        s1_list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        s1_scroll = ttk.Scrollbar(s1_list_frame, orient=tk.VERTICAL)
        self.tool3_s1_listbox = tk.Listbox(s1_list_frame, selectmode=tk.EXTENDED, yscrollcommand=s1_scroll.set, height=5, exportselection=False)
        s1_scroll.config(command=self.tool3_s1_listbox.yview)
        self.tool3_s1_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        s1_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        # C. Sheet đích & Pivot
        s2_pivot_frame = ttk.Frame(self.frame_tool3)
        s2_pivot_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # ⭐ Sheet đích - THAY ĐỔI THÀNH LISTBOX
        s2_frame = ttk.LabelFrame(s2_pivot_frame, text="C. Chọn Sheets Đích (Có thể chọn nhiều)", padding=10)
        s2_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))
        
        self.tool3_s2_select_all_var = tk.BooleanVar()
        ttk.Checkbutton(s2_frame, text="Chọn/Bỏ chọn Tất Cả", 
                       variable=self.tool3_s2_select_all_var, 
                       command=lambda: self._toggle_select_all_listbox(self.tool3_s2_listbox, self.tool3_s2_select_all_var)).pack(anchor='w', padx=5)
        
        s2_list_frame = ttk.Frame(s2_frame)
        s2_list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        s2_scroll = ttk.Scrollbar(s2_list_frame, orient=tk.VERTICAL)
        self.tool3_s2_listbox = tk.Listbox(s2_list_frame, selectmode=tk.EXTENDED, yscrollcommand=s2_scroll.set, height=5, exportselection=False)
        s2_scroll.config(command=self.tool3_s2_listbox.yview)
        self.tool3_s2_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        s2_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Pivot
        pivot_list_frame = ttk.LabelFrame(s2_pivot_frame, text="D. Quét & Chọn Pivot", padding=10)
        pivot_list_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(5, 0))
        
        ttk.Button(pivot_list_frame, text="Quét Pivot (J+L+Z)", command=self.scan_pivot_tool3).pack(fill=tk.X, padx=5, pady=5)
        
        pivot_scroll_frame = ttk.Frame(pivot_list_frame)
        pivot_scroll_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        pivot_scroll = ttk.Scrollbar(pivot_scroll_frame, orient=tk.VERTICAL)
        self.tool3_pivot_listbox = tk.Listbox(pivot_scroll_frame, selectmode=tk.EXTENDED, yscrollcommand=pivot_scroll.set, height=5, exportselection=False)
        pivot_scroll.config(command=self.tool3_pivot_listbox.yview)
        self.tool3_pivot_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        pivot_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tool3_pivot_select_all_var = tk.BooleanVar()
        ttk.Checkbutton(pivot_list_frame, text="Chọn/Bỏ chọn Tất Cả Pivot", 
                       variable=self.tool3_pivot_select_all_var, 
                       command=lambda: self._toggle_select_all_listbox(self.tool3_pivot_listbox, self.tool3_pivot_select_all_var)).pack(anchor='w', padx=5)

    def create_tool_4_frame(self):
        """Tạo frame cho Tool 4 - Random giá (Logic Mới)"""
        self.frame_tool4 = ttk.Frame(self.settings_frame, padding="10")
        
        # Khung cấu hình
        config_frame = ttk.LabelFrame(self.frame_tool4, text="Cấu hình Random (Header Nguồn ↔ Data Vị trí Đích)", padding=10)
        config_frame.pack(fill=tk.X, pady=5)
        
        # Sheet
        sheet_frame = ttk.Frame(config_frame)
        sheet_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(sheet_frame, text="Sheet Nguồn:").grid(row=0, column=0, sticky=tk.W, padx=5)
        self.tool4_source_sheet = ttk.Combobox(sheet_frame, values=[], width=25, state="readonly")
        self.tool4_source_sheet.grid(row=0, column=1, padx=5, sticky="ew")
        
        ttk.Label(sheet_frame, text="Sheet Đích:").grid(row=0, column=2, sticky=tk.W, padx=5)
        self.tool4_dest_sheet = ttk.Combobox(sheet_frame, values=[], width=25, state="readonly")
        self.tool4_dest_sheet.grid(row=0, column=3, padx=5, sticky="ew")
        
        sheet_frame.columnconfigure(1, weight=1)
        sheet_frame.columnconfigure(3, weight=1)
        
        ttk.Separator(config_frame, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=8)
        
        # Key Cố Định
        fixed_key_frame = ttk.LabelFrame(config_frame, text="1️⃣ Key Cố Định", padding=10)
        fixed_key_frame.pack(fill=tk.X, pady=5)
        
        fixed_row = ttk.Frame(fixed_key_frame)
        fixed_row.pack(fill=tk.X, pady=2)
        
        ttk.Label(fixed_row, text="Key Nguồn (VD: B,R):").grid(row=0, column=0, sticky=tk.W, padx=5)
        self.tool4_source_fixed_key = ttk.Entry(fixed_row, width=20)
        self.tool4_source_fixed_key.grid(row=0, column=1, padx=5)
        self.tool4_source_fixed_key.insert(0, "B,R")
        
        ttk.Label(fixed_row, text=" ↔ ").grid(row=0, column=2, padx=5)
        
        ttk.Label(fixed_row, text="Key Đích (VD: G,B):").grid(row=0, column=3, sticky=tk.W, padx=5)
        self.tool4_dest_fixed_key = ttk.Entry(fixed_row, width=20)
        self.tool4_dest_fixed_key.grid(row=0, column=4, padx=5)
        self.tool4_dest_fixed_key.insert(0, "G,B")
        
        # Cấu hình Vị trí & Giá
        loc_frame = ttk.LabelFrame(config_frame, text="2️⃣ Cấu hình Vị Trí & Giá", padding=10)
        loc_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(loc_frame, text="[NGUỒN] Cột chứa Giá (Tiêu đề = Tên vị trí):", foreground="darkblue").grid(row=0, column=0, columnspan=4, sticky="w", padx=5)
        self.tool4_source_location_cols = ttk.Entry(loc_frame, width=40)
        self.tool4_source_location_cols.grid(row=1, column=0, columnspan=4, sticky="ew", padx=5, pady=(0,10))
        self.tool4_source_location_cols.insert(0, "E,F,G,H")
        
        ttk.Label(loc_frame, text="[ĐÍCH] Cột Tên Vị Trí (VD: J):").grid(row=2, column=0, sticky="w", padx=5)
        self.tool4_dest_location_col = ttk.Entry(loc_frame, width=10)
        self.tool4_dest_location_col.grid(row=2, column=1, sticky="w", padx=5)
        self.tool4_dest_location_col.insert(0, "J")
        
        ttk.Label(loc_frame, text="Cột Giá Random (VD: Y):").grid(row=2, column=2, sticky="w", padx=5)
        self.tool4_dest_price_col = ttk.Entry(loc_frame, width=10)
        self.tool4_dest_price_col.grid(row=2, column=3, sticky="w", padx=5)
        self.tool4_dest_price_col.insert(0, "Y")

        # ⭐ MỚI: Cột đánh dấu X
        ttk.Label(loc_frame, text="Cột đánh dấu X (>30%):").grid(row=3, column=0, sticky="w", padx=5, pady=(10,0))
        self.tool4_check_col = ttk.Entry(loc_frame, width=10)
        self.tool4_check_col.grid(row=3, column=1, sticky="w", padx=5, pady=(10,0))
        self.tool4_check_col.insert(0, "AB") # Mặc định AB
        
        ttk.Label(loc_frame, text="(Ghi đè dấu x vào cột này)", foreground="gray").grid(row=3, column=2, columnspan=2, sticky="w", padx=5, pady=(10,0))

        loc_frame.columnconfigure(1, weight=1)

        option_frame = ttk.Frame(config_frame)
        option_frame.pack(fill=tk.X, pady=10)
        self.tool4_round_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(option_frame, text="Làm tròn số (hàng nghìn)", variable=self.tool4_round_var).pack(side=tk.LEFT, padx=5)

    def create_tool_5_frame(self):
        """Tạo frame cho Tool 5 - Lọc & So sánh giá (TÙY CHỌN NHIỀU KEY)"""
        self.frame_tool5 = ttk.Frame(self.settings_frame, padding="10")
        
        # --- KHUNG 0: LỌC NHIỄU ---
        noise_frame = ttk.LabelFrame(self.frame_tool5, text="A. Bước 0: Lọc Nhiễu Sheet Nguồn (Tùy chọn)", padding=10)
        noise_frame.pack(fill=tk.X, pady=5)
        
        self.tool5_noise_filter_var = tk.BooleanVar(value=False)
        self.tool5_noise_filter_check = ttk.Checkbutton(noise_frame, 
            text="Bật lọc nhiễu", 
            variable=self.tool5_noise_filter_var,
            command=self._toggle_tool5_noise_filter)
        self.tool5_noise_filter_check.grid(row=0, column=0, columnspan=2, sticky="w", padx=5)

        self.tool5_noise_key_label = ttk.Label(noise_frame, text="Cột Key Lọc Nhiễu (VD: R hoặc B,Q,R):")
        self.tool5_noise_key_label.grid(row=1, column=0, sticky=tk.W, padx=5, pady=2)
        self.tool5_s1_noise_key = ttk.Entry(noise_frame, width=20)
        self.tool5_s1_noise_key.grid(row=1, column=1, sticky="ew", pady=2)
        self.tool5_s1_noise_key.insert(0, "R")
        
        self.tool5_noise_val_label = ttk.Label(noise_frame, text="Các Cột Giá trị (VD: G,H,I,J,K,L):")
        self.tool5_noise_val_label.grid(row=2, column=0, sticky=tk.W, padx=5, pady=2)
        self.tool5_s1_noise_values = ttk.Entry(noise_frame, width=20) 
        self.tool5_s1_noise_values.grid(row=2, column=1, sticky="ew", pady=2)
        self.tool5_s1_noise_values.insert(0, "G,H,I,J,K,L")
        
        noise_frame.columnconfigure(1, weight=1)
        
        # --- KHUNG 1: CHỌN SHEET & KEY ---
        sheets_frame = ttk.LabelFrame(self.frame_tool5, text="B. Bước 1: Cài đặt Sheet & Key (Có thể nhiều cột key)", padding=10)
        sheets_frame.pack(fill=tk.X, pady=5)
        sheets_frame.columnconfigure(1, weight=1)
        sheets_frame.columnconfigure(3, weight=1)

        ttk.Label(sheets_frame, text="Sheet Nguồn:").grid(row=0, column=0, sticky=tk.W, padx=5)
        self.tool5_s1_name = ttk.Combobox(sheets_frame, values=[], width=20, state="readonly")
        self.tool5_s1_name.grid(row=0, column=1, sticky="ew")
        
        ttk.Label(sheets_frame, text="Sheet Đích:").grid(row=1, column=0, sticky=tk.W, padx=5)
        self.tool5_s2_name = ttk.Combobox(sheets_frame, values=[], width=20, state="readonly")
        self.tool5_s2_name.grid(row=1, column=1, sticky="ew")
        
        ttk.Label(sheets_frame, text="Cột Key Nguồn (VD: G hoặc F,G):").grid(row=0, column=2, sticky=tk.W, padx=(10,5))
        self.tool5_s1_key = ttk.Entry(sheets_frame, width=15)
        self.tool5_s1_key.grid(row=0, column=3, sticky="ew")
        self.tool5_s1_key.insert(0, "G")
        
        ttk.Label(sheets_frame, text="Cột Key Đích (VD: B hoặc B,C):").grid(row=1, column=2, sticky=tk.W, padx=(10,5))
        self.tool5_s2_key = ttk.Entry(sheets_frame, width=15)
        self.tool5_s2_key.grid(row=1, column=3, sticky="ew")
        self.tool5_s2_key.insert(0, "B")
        
        ttk.Label(sheets_frame, text="ℹ️ Số cột key Nguồn phải bằng Đích", foreground="blue").grid(row=2, column=0, columnspan=4, sticky=tk.W, padx=5)

        # --- KHUNG 2: SO SÁNH GIÁ ---
        compare_frame = ttk.LabelFrame(self.frame_tool5, text="C. Bước 2: Cài đặt So Sánh Giá (So Sánh Động)", padding=10)
        compare_frame.pack(fill=tk.X, pady=5)
        compare_frame.columnconfigure(1, weight=1)
        compare_frame.columnconfigure(3, weight=1)
        
        ttk.Label(compare_frame, text="Cột Giá Nguồn (VD: Y):").grid(row=0, column=0, columnspan=2, sticky=tk.W, padx=5, pady=2)
        self.tool5_s1_price_col = ttk.Entry(compare_frame, width=5)
        self.tool5_s1_price_col.grid(row=0, column=2, sticky=tk.W, pady=2, padx=5)
        self.tool5_s1_price_col.insert(0, "Y")

        ttk.Separator(compare_frame, orient=tk.HORIZONTAL).grid(row=1, column=0, columnspan=4, sticky="ew", pady=5)

        # Map 1
        ttk.Label(compare_frame, text="Nếu Cột J bằng:").grid(row=2, column=0, sticky=tk.W, padx=5, pady=2)
        self.tool5_s1_vt1_val = ttk.Entry(compare_frame, width=15)
        self.tool5_s1_vt1_val.grid(row=2, column=1, sticky="ew", pady=2)
        self.tool5_s1_vt1_val.insert(0, "vị trí 1")
        ttk.Label(compare_frame, text="-> So với Cột Đích:").grid(row=2, column=2, sticky=tk.W, padx=(10,5), pady=2)
        self.tool5_s2_vt1_col = ttk.Entry(compare_frame, width=5)
        self.tool5_s2_vt1_col.grid(row=2, column=3, sticky="ew", pady=2, padx=5)
        self.tool5_s2_vt1_col.insert(0, "E")

        # Map 2
        ttk.Label(compare_frame, text="Nếu Cột J bằng:").grid(row=3, column=0, sticky=tk.W, padx=5, pady=2)
        self.tool5_s1_vt2_val = ttk.Entry(compare_frame, width=15)
        self.tool5_s1_vt2_val.grid(row=3, column=1, sticky="ew", pady=2)
        self.tool5_s1_vt2_val.insert(0, "vị trí 2")
        ttk.Label(compare_frame, text="-> So với Cột Đích:").grid(row=3, column=2, sticky=tk.W, padx=(10,5), pady=2)
        self.tool5_s2_vt2_col = ttk.Entry(compare_frame, width=5)
        self.tool5_s2_vt2_col.grid(row=3, column=3, sticky="ew", pady=2, padx=5)
        self.tool5_s2_vt2_col.insert(0, "F")
        
        # Map 3
        ttk.Label(compare_frame, text="Nếu Cột J bằng:").grid(row=4, column=0, sticky=tk.W, padx=5, pady=2)
        self.tool5_s1_vt3_val = ttk.Entry(compare_frame, width=15)
        self.tool5_s1_vt3_val.grid(row=4, column=1, sticky="ew", pady=2)
        self.tool5_s1_vt3_val.insert(0, "vị trí 3")
        ttk.Label(compare_frame, text="-> So với Cột Đích:").grid(row=4, column=2, sticky=tk.W, padx=(10,5), pady=2)
        self.tool5_s2_vt3_col = ttk.Entry(compare_frame, width=5)
        self.tool5_s2_vt3_col.grid(row=4, column=3, sticky="ew", pady=2, padx=5)
        self.tool5_s2_vt3_col.insert(0, "G")
        
        # Map 4
        ttk.Label(compare_frame, text="Nếu Cột J bằng:").grid(row=5, column=0, sticky=tk.W, padx=5, pady=2)
        self.tool5_s1_vt4_val = ttk.Entry(compare_frame, width=15)
        self.tool5_s1_vt4_val.grid(row=5, column=1, sticky="ew", pady=2)
        self.tool5_s1_vt4_val.insert(0, "vị trí 4")
        ttk.Label(compare_frame, text="-> So với Cột Đích:").grid(row=5, column=2, sticky=tk.W, padx=(10,5), pady=2)
        self.tool5_s2_vt4_col = ttk.Entry(compare_frame, width=5)
        self.tool5_s2_vt4_col.grid(row=5, column=3, sticky="ew", pady=2, padx=5)
        self.tool5_s2_vt4_col.insert(0, "H")

        # --- KHUNG 3: LỌC J/L ---
        filter_frame = ttk.LabelFrame(self.frame_tool5, text="D. Bước 3: Cài đặt Lọc Sheet Nguồn (Chọn nhiều)", padding=10)
        filter_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        filter_frame.columnconfigure(0, weight=1) 
        filter_frame.columnconfigure(1, weight=1) 
        filter_frame.rowconfigure(2, weight=1) 

        # Cột Lọc 1 (J)
        j_frame = ttk.Frame(filter_frame)
        j_frame.grid(row=0, column=0, pady=5, sticky="ew")
        ttk.Label(j_frame, text="Cột Lọc 1 (VD: J):").pack(side=tk.LEFT, padx=5) 
        self.tool5_s1_pivot_col1 = ttk.Entry(j_frame, width=5)
        self.tool5_s1_pivot_col1.pack(side=tk.LEFT, padx=5)
        self.tool5_s1_pivot_col1.insert(0, "J")
        self.tool5_scan_j_button = ttk.Button(j_frame, text="Quét Cột 1", command=self._scan_j_tool5) 
        self.tool5_scan_j_button.pack(side=tk.LEFT, padx=5)
        
        # Cột Lọc 2 (L)
        l_frame = ttk.Frame(filter_frame)
        l_frame.grid(row=0, column=1, pady=5, sticky="ew")
        ttk.Label(l_frame, text="Cột Lọc 2 (VD: L):").pack(side=tk.LEFT, padx=5) 
        self.tool5_s1_pivot_col2 = ttk.Entry(l_frame, width=5)
        self.tool5_s1_pivot_col2.pack(side=tk.LEFT, padx=5)
        self.tool5_s1_pivot_col2.insert(0, "L")
        self.tool5_scan_l_button = ttk.Button(l_frame, text="Quét Cột 2", command=self._scan_l_tool5) 
        self.tool5_scan_l_button.pack(side=tk.LEFT, padx=5)
        
        # Checkbox "Chọn Tất Cả" (J)
        self.tool5_select_all_j_var = tk.BooleanVar()
        ttk.Checkbutton(filter_frame, text="Tất Cả (Lọc 1)", variable=self.tool5_select_all_j_var, 
                        command=lambda: self._toggle_select_all_listbox(self.tool5_j_listbox, self.tool5_select_all_j_var)).grid(row=1, column=0, sticky='w', padx=5)

        # Checkbox "Chọn Tất Cả" (L)
        self.tool5_select_all_l_var = tk.BooleanVar()
        ttk.Checkbutton(filter_frame, text="Tất Cả (Lọc 2)", variable=self.tool5_select_all_l_var,
                        command=lambda: self._toggle_select_all_listbox(self.tool5_l_listbox, self.tool5_select_all_l_var)).grid(row=1, column=1, sticky='w', padx=5)

        # ListBox J (cuộn)
        list_frame_j = ttk.Frame(filter_frame)
        list_frame_j.grid(row=2, column=0, sticky='nsew', padx=5, pady=5)
        list_frame_j.columnconfigure(0, weight=1)
        list_frame_j.rowconfigure(0, weight=1)
        list_scroll_j = ttk.Scrollbar(list_frame_j, orient=tk.VERTICAL)
        self.tool5_j_listbox = tk.Listbox(list_frame_j, selectmode=tk.EXTENDED, yscrollcommand=list_scroll_j.set, height=6, exportselection=False)
        list_scroll_j.config(command=self.tool5_j_listbox.yview)
        self.tool5_j_listbox.grid(row=0, column=0, sticky='nsew')
        list_scroll_j.grid(row=0, column=1, sticky='ns')

        # ListBox L (cuộn)
        list_frame_l = ttk.Frame(filter_frame)
        list_frame_l.grid(row=2, column=1, sticky='nsew', padx=5, pady=5)
        list_frame_l.columnconfigure(0, weight=1)
        list_frame_l.rowconfigure(0, weight=1)
        list_scroll_l = ttk.Scrollbar(list_frame_l, orient=tk.VERTICAL)
        self.tool5_l_listbox = tk.Listbox(list_frame_l, selectmode=tk.EXTENDED, yscrollcommand=list_scroll_l.set, height=6, exportselection=False)
        list_scroll_l.config(command=self.tool5_l_listbox.yview)
        self.tool5_l_listbox.grid(row=0, column=0, sticky='nsew')
        list_scroll_l.grid(row=0, column=1, sticky='ns')
        
        # Mô tả
        ttk.Label(self.frame_tool5, text="\n📊 MÔ TẢ CHỨC NĂNG 5:\n"
                               "• Lọc nhiễu tùy chọn (NHIỀU CỘT KEY động).\n"
                               "• Lọc Sheet Nguồn theo 2 cột Pivot (J, L).\n"
                               "• So sánh GIÁ ĐỘNG: Giá Nguồn vs Giá Đích (theo giá trị J).\n"
                               "• ⭐ LOGIC SO SÁNH MỚI:\n"
                               "  - 'Chon': Giá >= Benchmark VÀ Giá <= 2x Benchmark (không vượt 100%)\n"
                               "  - 'Nhieu': Giá < Benchmark HOẶC Giá > 2x Benchmark (cao hơn 100%)\n"
                               "• Sắp xếp theo thứ tự chuẩn (từ Sheet Đích).\n"
                               "• HỖ TRỢ NHIỀU CỘT KEY (VD: 1 key hoặc 2-3 key).\n"
                               "• ⭐ GIỮ NGUYÊN giá trị gốc, chỉ chuẩn hóa khi so sánh.", 
                     justify=tk.LEFT, padding=5).pack(fill=tk.X, pady=10)

    def create_tool_6_frame(self):
        """Tạo frame cho Tool 6 - Kiểm tra khớp key"""
        self.frame_tool6 = ttk.Frame(self.settings_frame, padding="10")
        
        # A. Cấu hình Key
        keys_frame = ttk.LabelFrame(self.frame_tool6, text="A. Cấu hình Key (Có thể nhiều cột, cách nhau bởi dấu phẩy)", padding=10)
        keys_frame.pack(fill=tk.X, pady=5)
        
        # Key Nguồn
        key_source_frame = ttk.Frame(keys_frame)
        key_source_frame.pack(fill=tk.X, pady=2)
        
        ttk.Label(key_source_frame, text="Cột Key Nguồn (VD: F,G hoặc F,G,H):").pack(side=tk.LEFT, padx=5)
        self.tool6_s1_keys = ttk.Entry(key_source_frame, width=20)
        self.tool6_s1_keys.pack(side=tk.LEFT, padx=5)
        self.tool6_s1_keys.insert(0, "F,G")
        
        ttk.Label(key_source_frame, text="ℹ️ Số cột key phải khớp với Key Đích", foreground="blue").pack(side=tk.LEFT, padx=10)
        
        # Key Đích
        key_dest_frame = ttk.Frame(keys_frame)
        key_dest_frame.pack(fill=tk.X, pady=2)
        
        ttk.Label(key_dest_frame, text="Cột Key Đích (VD: B,C hoặc B,C,D):").pack(side=tk.LEFT, padx=5)
        self.tool6_s2_keys = ttk.Entry(key_dest_frame, width=20)
        self.tool6_s2_keys.pack(side=tk.LEFT, padx=5)
        self.tool6_s2_keys.insert(0, "B,C")
        
        # Cột trạng thái
        status_frame = ttk.Frame(keys_frame)
        status_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(status_frame, text="Cột Ghi Trạng Thái (VD: AA):").pack(side=tk.LEFT, padx=5)
        self.tool6_status_col = ttk.Entry(status_frame, width=10)
        self.tool6_status_col.pack(side=tk.LEFT, padx=5)
        self.tool6_status_col.insert(0, "AA")
        
        ttk.Label(status_frame, text="← Trạng thái sẽ được ghi vào cột này của sheet nguồn", 
                 foreground="blue").pack(side=tk.LEFT, padx=10)
        
        # B. Sheet nguồn
        s1_frame = ttk.LabelFrame(self.frame_tool6, text="B. Sheets Nguồn (Sẽ được ghi trạng thái)", padding=10)
        s1_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        self.tool6_s1_select_all_var = tk.BooleanVar()
        ttk.Checkbutton(s1_frame, text="Chọn/Bỏ chọn Tất Cả", 
                       variable=self.tool6_s1_select_all_var, 
                       command=lambda: self._toggle_select_all_listbox(self.tool6_s1_listbox, self.tool6_s1_select_all_var)).pack(anchor='w', padx=5)
        
        s1_list_frame = ttk.Frame(s1_frame)
        s1_list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        s1_scroll = ttk.Scrollbar(s1_list_frame, orient=tk.VERTICAL)
        self.tool6_s1_listbox = tk.Listbox(s1_list_frame, selectmode=tk.EXTENDED, yscrollcommand=s1_scroll.set, height=5, exportselection=False)
        s1_scroll.config(command=self.tool6_s1_listbox.yview)
        self.tool6_s1_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        s1_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        # C. Sheet đích
        s2_frame = ttk.LabelFrame(self.frame_tool6, text="C. Sheets Đích (Lấy key để so sánh)", padding=10)
        s2_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        self.tool6_s2_select_all_var = tk.BooleanVar()
        ttk.Checkbutton(s2_frame, text="Chọn/Bỏ chọn Tất Cả", 
                       variable=self.tool6_s2_select_all_var, 
                       command=lambda: self._toggle_select_all_listbox(self.tool6_s2_listbox, self.tool6_s2_select_all_var)).pack(anchor='w', padx=5)
        
        s2_list_frame = ttk.Frame(s2_frame)
        s2_list_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        s2_scroll = ttk.Scrollbar(s2_list_frame, orient=tk.VERTICAL)
        self.tool6_s2_listbox = tk.Listbox(s2_list_frame, selectmode=tk.EXTENDED, yscrollcommand=s2_scroll.set, height=5, exportselection=False)
        s2_scroll.config(command=self.tool6_s2_listbox.yview)
        self.tool6_s2_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        s2_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Mô tả
        ttk.Label(self.frame_tool6, text="\n🔍 MÔ TẢ CHỨC NĂNG 6:\n"
                               "• Kiểm tra key từ sheet nguồn có khớp với sheet đích không.\n"
                               "• Hỗ trợ NHIỀU CỘT KEY (VD: 1 key hoặc 2-3 key).\n"
                               "• Ghi trạng thái TRỰC TIẾP vào cột chỉ định của sheet nguồn:\n"
                               "  - '✓ Khớp' (màu xanh): Key tìm thấy trong sheet đích\n"
                               "  - '✗ Không link được' (màu đỏ): Key KHÔNG tìm thấy\n"
                               "  - 'Thiếu key' (màu xám): Dòng không có key\n"
                               "• KHÔNG tạo sheet mới, chỉ thêm cột trạng thái.\n"
                               "• Chuẩn hóa key trước khi so sánh (giống Tool 3).\n\n"
                               "📌 VÍ DỤ SỬ DỤNG:\n"
                               "  1. Chọn sheet nguồn: 'BangGia_2024'\n"
                               "  2. Chọn sheet đích: 'ThiTruong_HCM', 'ThiTruong_HN'\n"
                               "  3. Cấu hình key: F,G (nguồn) vs B,C (đích)\n"
                               "  4. Cột trạng thái: AA\n"
                               "  → Kết quả: Cột AA của sheet 'BangGia_2024' sẽ hiển thị\n"
                               "    trạng thái khớp cho từng dòng.", 
                     justify=tk.LEFT, padding=5).pack(fill=tk.X, pady=10)
        # Tắt các ô lọc nhiễu ban đầu
        self._toggle_tool5_noise_filter()

    def _toggle_tool5_noise_filter(self):
        """Bật/tắt các ô nhập Cột Lọc Nhiễu"""
        if self.tool5_noise_filter_var.get():
            self.tool5_noise_key_label.config(state=tk.NORMAL)
            self.tool5_s1_noise_key.config(state=tk.NORMAL)
            self.tool5_noise_val_label.config(state=tk.NORMAL)
            self.tool5_s1_noise_values.config(state=tk.NORMAL)
        else:
            self.tool5_noise_key_label.config(state=tk.DISABLED)
            self.tool5_s1_noise_key.config(state=tk.DISABLED)
            self.tool5_noise_val_label.config(state=tk.DISABLED)
            self.tool5_s1_noise_values.config(state=tk.DISABLED)

    def _scan_j_tool5(self):
        """Quét các giá trị duy nhất từ Cột Lọc 1 (J)"""
        self._scan_single_column_tool5(
            col_str_getter=self.tool5_s1_pivot_col1.get,
            target_listbox=self.tool5_j_listbox,
            col_name_for_msg="Lọc 1 (J)" 
        )

    def _scan_l_tool5(self):
        """Quét các giá trị duy nhất từ Cột Lọc 2 (L)"""
        self._scan_single_column_tool5(
            col_str_getter=self.tool5_s1_pivot_col2.get,
            target_listbox=self.tool5_l_listbox,
            col_name_for_msg="Lọc 2 (L)" 
        )

    def _scan_single_column_tool5(self, col_str_getter, target_listbox, col_name_for_msg):
        """Hàm helper chung để quét 1 cột cho Tool 5"""
        file_path = self.input_file_var.get()
        s1_name = self.tool5_s1_name.get()
        col_str = col_str_getter().upper()
        
        if not all([file_path, s1_name, col_str]):
            messagebox.showwarning("Thiếu thông tin", f"Vui lòng chọn File, Sheet Nguồn, và nhập Cột {col_name_for_msg}.")
            return

        try:
            self.run_button.config(state=tk.DISABLED, text="⏳ Đang quét...")
            self.main_frame.update_idletasks()
            
            if file_path.lower().endswith('.csv'):
                df_scan = pd.read_csv(file_path, header=0, dtype=str)
            else:
                df_scan = pd.read_excel(file_path, sheet_name=s1_name, header=0, dtype=str)
            
            col_idx = column_index_from_string(col_str) - 1
            col_name = df_scan.columns[col_idx]
            
            s = _standardize_key(df_scan[col_name])
            unique_values = s.dropna().unique()
            unique_values.sort()
            
            values_list = [str(v) for v in unique_values]
            
            target_listbox.delete(0, tk.END)
            for val in values_list:
                target_listbox.insert(tk.END, val)
            
            messagebox.showinfo("Quét xong", f"Đã tìm thấy {len(values_list)} giá trị duy nhất từ Cột {col_str}.")

        except Exception as e:
            messagebox.showerror(f"Lỗi Quét Cột {col_str}", f"Không thể đọc Cột {col_str}:\n{e}")
        finally:
            self.run_button.config(state=tk.NORMAL, text="BẮT ĐẦU CHẠY")

    def browse_file(self):
        path = filedialog.askopenfilename(
            title="Chọn file Excel",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if path:
            self.input_file_var.set(path)
            self.sheet_names = []
            self.update_sheet_combos()
            self.scan_sheets()
            
    def scan_sheets(self):
        file_path = self.input_file_var.get()
        if not file_path or not os.path.exists(file_path):
            messagebox.showwarning("Thiếu File", "Vui lòng chọn file trước khi quét.")
            return
        
        if file_path.lower().endswith('.csv'):
             messagebox.showerror("Lỗi File", "Không hỗ trợ file CSV. Vui lòng chọn file .xlsx hoặc .xls.")
             self.input_file_var.set("")
             return

        try:
            xls = pd.ExcelFile(file_path)
            self.sheet_names = xls.sheet_names
            
            self.update_sheet_combos()
            if len(self.sheet_names) > 0:
                messagebox.showinfo("Quét thành công", f"Đã tìm thấy {len(self.sheet_names)} sheet.")
            else:
                messagebox.showwarning("Không tìm thấy sheet", "File có vẻ không có sheet nào.")
            
        except Exception as e:
            messagebox.showerror("Lỗi Đọc File", f"Không thể đọc tên sheet từ file:\n{e}")
            self.sheet_names = []
            self.update_sheet_combos()
            
    def update_sheet_combos(self):
        """Cập nhật danh sách sheet cho tất cả các tool"""
        # Tool 1
        self.tool1_sheet_listbox.delete(0, tk.END)
        for s_name in self.sheet_names:
            self.tool1_sheet_listbox.insert(tk.END, s_name)
            
        # Tool 2
        self.tool2_sheet_listbox.delete(0, tk.END)
        for s_name in self.sheet_names:
            self.tool2_sheet_listbox.insert(tk.END, s_name)
            
        # Tool 3
        self.tool3_s1_listbox.delete(0, tk.END)
        for s_name in self.sheet_names:
            self.tool3_s1_listbox.insert(tk.END, s_name)
        
        # ⭐ CẬP NHẬT: Tool 3 - Sheet đích cũng dùng listbox
        self.tool3_s2_listbox.delete(0, tk.END)
        for s_name in self.sheet_names:
            self.tool3_s2_listbox.insert(tk.END, s_name)
        
        # ⭐ Tool 4
        self.tool4_source_sheet['values'] = self.sheet_names
        self.tool4_dest_sheet['values'] = self.sheet_names
        if self.sheet_names:
            self.tool4_source_sheet.set(self.sheet_names[0])
            if len(self.sheet_names) > 1:
                self.tool4_dest_sheet.set(self.sheet_names[1])
            else:
                self.tool4_dest_sheet.set(self.sheet_names[0])
        
        # ⭐ Tool 5
        self.tool5_s1_name['values'] = self.sheet_names
        self.tool5_s2_name['values'] = self.sheet_names
        if self.sheet_names: 
            self.tool5_s1_name.set(self.sheet_names[0])
            if len(self.sheet_names) > 1: 
                self.tool5_s2_name.set(self.sheet_names[1])
            else: 
                self.tool5_s2_name.set(self.sheet_names[0])
        # ⭐ Tool 6
        self.tool6_s1_listbox.delete(0, tk.END)
        for s_name in self.sheet_names:
            self.tool6_s1_listbox.insert(tk.END, s_name)

        self.tool6_s2_listbox.delete(0, tk.END)
        for s_name in self.sheet_names:
            self.tool6_s2_listbox.insert(tk.END, s_name)

    def _toggle_select_all_listbox(self, listbox_widget, checkbutton_var):
        """Helper: Chọn/Bỏ chọn tất cả item trong ListBox"""
        if checkbutton_var.get():
            listbox_widget.select_set(0, tk.END)
        else:
            listbox_widget.select_clear(0, tk.END)
    
    def switch_function(self):
        """Chuyển đổi giữa các chức năng"""
        # Ẩn tất cả các frame
        self.frame_tool1.pack_forget()
        self.frame_tool2.pack_forget()
        self.frame_tool3.pack_forget()
        self.frame_tool4.pack_forget()
        self.frame_tool5.pack_forget()  # ⭐ THÊM
        
        # Hiển thị frame tương ứng
        selected = self.function_var.get()
        if selected == "tool1":
            self.frame_tool1.pack(fill=tk.BOTH, expand=True)
            self.run_button.config(text="BẮT ĐẦU CHẠY - LỌC DỮ LIỆU")
        elif selected == "tool2":
            self.frame_tool2.pack(fill=tk.BOTH, expand=True)
            self.run_button.config(text="BẮT ĐẦU CHẠY - TÍNH AVG")
        elif selected == "tool3":
            self.frame_tool3.pack(fill=tk.BOTH, expand=True)
            self.run_button.config(text="BẮT ĐẦU CHẠY - LINK GIÁ")
        elif selected == "tool4":
            self.frame_tool4.pack(fill=tk.BOTH, expand=True)
            self.run_button.config(text="BẮT ĐẦU CHẠY - RANDOM GIÁ")
        elif selected == "tool5":
            self.frame_tool5.pack(fill=tk.BOTH, expand=True)
            self.run_button.config(text="BẮT ĐẦU CHẠY - SO SÁNH GIÁ")
        elif selected == "tool6":
            self.frame_tool6.pack(fill=tk.BOTH, expand=True)
            self.run_button.config(text="BẮT ĐẦU CHẠY - KIỂM TRA KEY")
    
    def scan_pivot_tool3(self):
        """Quét pivot cho Tool 3"""
        input_path = self.input_file_var.get()
        if not input_path:
            messagebox.showerror("Lỗi", "Vui lòng chọn file Excel trước.")
            return

        selected_indices = self.tool3_s1_listbox.curselection()
        if not selected_indices:
            messagebox.showerror("Lỗi", "Vui lòng chọn ít nhất một Sheet Nguồn.")
            return
        selected_sheets = [self.tool3_s1_listbox.get(i) for i in selected_indices]
        
        pivot1_str = self.tool3_pivot1.get().upper()
        pivot2_str = self.tool3_pivot2.get().upper()
        pivot3_str = self.tool3_pivot3.get().upper()
        
        if not (pivot1_str and pivot2_str and pivot3_str):
            messagebox.showerror("Lỗi", "Vui lòng nhập đủ 3 Cột Pivot.")
            return
            
        try:
            pivot1_idx = column_index_from_string(pivot1_str) - 1
            pivot2_idx = column_index_from_string(pivot2_str) - 1
            pivot3_idx = column_index_from_string(pivot3_str) - 1
        except ValueError:
            messagebox.showerror("Lỗi", "Tên Cột Pivot không hợp lệ.")
            return

        try:
            all_pivot_pairs = set()
            
            for s_name in selected_sheets:
                df = pd.read_excel(input_path, sheet_name=s_name, dtype=str)
                
                try:
                    p1_name = df.columns[pivot1_idx]
                    p2_name = df.columns[pivot2_idx]
                    p3_name = df.columns[pivot3_idx]
                except IndexError:
                    continue
                
                df[p1_name] = _standardize_key(df[p1_name])
                df[p2_name] = _standardize_key(df[p2_name])
                df[p3_name] = _standardize_key(df[p3_name])

                for v1, v2, v3 in zip(df[p1_name], df[p2_name], df[p3_name]):
                    if pd.notna(v1) and pd.notna(v2) and pd.notna(v3):
                        v = f"{v1} | {v2} | {v3}"
                        if v.strip().replace('|', '').replace(' ', '').replace('nan', '').strip():
                            all_pivot_pairs.add(v)

            unique_values = sorted(list(all_pivot_pairs))
            self.pivot_values = [str(v) for v in unique_values]
            
            self.tool3_pivot_listbox.delete(0, tk.END)
            for val in self.pivot_values:
                self.tool3_pivot_listbox.insert(tk.END, val)
            
            messagebox.showinfo("Quét xong", f"Đã tìm thấy {len(self.pivot_values)} nhóm giá trị.")
        
        except Exception as e:
            messagebox.showerror("Lỗi khi quét", f"Đã xảy ra lỗi: {e}")
    
    def run_processing(self):
        input_path = self.input_file_var.get()
        
        if not input_path or not os.path.exists(input_path):
            messagebox.showerror("Lỗi", "Vui lòng chọn một file Excel hợp lệ.")
            return

        output_path = ""
        selected_func = self.function_var.get()
        
        try:
            self.run_button.config(state=tk.DISABLED, text="⏳ Đang xử lý...")
            self.main_frame.update_idletasks()

            if selected_func == "tool1":
                # Tool 1: Lọc dữ liệu (TÙY CHỌN KEY)
                selected_indices = self.tool1_sheet_listbox.curselection()
                if not selected_indices:
                    raise ValueError("Vui lòng chọn ít nhất một sheet.")
                selected_sheets = [self.tool1_sheet_listbox.get(i) for i in selected_indices]
                
                # ⭐ LẤY CẤU HÌNH KEY
                conflict_keys_str = self.tool1_conflict_keys.get().upper()
                check_col_str = self.tool1_check_col.get().upper()
                keep_max = self.tool1_keep_max_var.get()  # ⭐ THÊM DÒNG NÀY
                
                if not conflict_keys_str or not check_col_str:
                    raise ValueError("Vui lòng nhập đầy đủ 'Cột Key Nhóm' và 'Cột Kiểm Tra Xung Đột'.")

                base, ext = os.path.splitext(os.path.basename(input_path))
                output_path = filedialog.asksaveasfilename(
                    title="Lưu file kết quả (Lọc Dữ Liệu)",
                    initialfile=f"{base}_LOC_DULIEU.xlsx",
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")]
                )
                if not output_path: raise OperationCanceledError("Người dùng đã hủy.")
                
                result_msg = logic_1_loc_du_lieu(input_path, selected_sheets, output_path,
                                                 conflict_keys_str, check_col_str,
                                                 keep_max)  # ⭐ THÊM THAM SỐ
                messagebox.showinfo("✅ Hoàn thành", result_msg)

            elif selected_func == "tool2":
                # Tool 2: Tính AVG với key động
                selected_indices = self.tool2_sheet_listbox.curselection()
                if not selected_indices:
                    raise ValueError("Vui lòng chọn ít nhất một sheet.")
                selected_sheets = [self.tool2_sheet_listbox.get(i) for i in selected_indices]
                
                # ⭐ LẤY CẤU HÌNH KEY ĐỘNG
                key_cols_str = self.tool2_key_cols.get().upper().strip()
                value_col_str = self.tool2_value_col.get().upper().strip()
                
                if not key_cols_str or not value_col_str:
                    raise ValueError("Vui lòng nhập đầy đủ 'Cột Key' và 'Cột Giá Trị'.")

                base, ext = os.path.splitext(os.path.basename(input_path))
                key_display = key_cols_str.replace(',', '')
                output_path = filedialog.asksaveasfilename(
                    title="Lưu file kết quả (Tính AVG)",
                    initialfile=f"{base}_AVG_{key_display}.xlsx",
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")]
                )
                if not output_path: raise OperationCanceledError("Người dùng đã hủy.")
                
                result_msg = logic_2_tinh_avg(input_path, selected_sheets, output_path,
                                              key_cols_str, value_col_str)
                messagebox.showinfo("✅ Hoàn thành", result_msg)
            elif selected_func == "tool3":
                # Tool 3: Link giá
                selected_s1_indices = self.tool3_s1_listbox.curselection()
                if not selected_s1_indices:
                    raise ValueError("Vui lòng chọn ít nhất một Sheet Nguồn.")
                selected_s1_sheets = [self.tool3_s1_listbox.get(i) for i in selected_s1_indices]
                
                # ⭐ THAY ĐỔI: Lấy nhiều sheet đích
                selected_s2_indices = self.tool3_s2_listbox.curselection()
                if not selected_s2_indices:
                    raise ValueError("Vui lòng chọn ít nhất một Sheet Đích.")
                selected_s2_sheets = [self.tool3_s2_listbox.get(i) for i in selected_s2_indices]

                value_cols_str = self.tool3_value_cols.get().upper()
                if not value_cols_str:
                    raise ValueError("Vui lòng nhập Cột Giá Trị.")
                value_cols_list = [col.strip() for col in value_cols_str.split(',')]

                selected_pivot_indices = self.tool3_pivot_listbox.curselection()
                if not selected_pivot_indices:
                     raise ValueError("Vui lòng chọn ít nhất một giá trị Pivot.\n(Hãy bấm 'Quét Pivot' trước.)")
                selected_pivot_values = [self.tool3_pivot_listbox.get(i) for i in selected_pivot_indices]

                base, ext = os.path.splitext(os.path.basename(input_path))
                output_path = filedialog.asksaveasfilename(
                    title="Lưu file kết quả (Link Giá GDT)",
                    initialfile=f"{base}_LINKED_GDT_2KEY.xlsx",
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")]
                )
                if not output_path: raise OperationCanceledError("Người dùng đã hủy.")
                shutil.copy(input_path, output_path)

                result_msg = logic_3_link_gia_gdt(
                    file_path=input_path, 
                    save_path=output_path,
                    selected_s1_names=selected_s1_sheets,
                    s1_key_cols_str=self.tool3_s1_keys.get().upper(),  # ⭐ THAY ĐỔI: Chuỗi nhiều key
                    s1_pivot_col_1_str=self.tool3_pivot1.get().upper(),
                    s1_pivot_col_2_str=self.tool3_pivot2.get().upper(),
                    s1_pivot_col_3_str=self.tool3_pivot3.get().upper(),
                    s1_value_cols_list=value_cols_list,
                    selected_s2_names=selected_s2_sheets,
                    s2_key_cols_str=self.tool3_s2_keys.get().upper(),  # ⭐ THAY ĐỔI: Chuỗi nhiều key
                    s2_start_cell_str=self.tool3_start_cell.get().upper(),
                    selected_pivot_values=selected_pivot_values
                )
                messagebox.showinfo("✅ Hoàn thành", result_msg)

            elif selected_func == "tool4":
                # Tool 4
                source_sheet = self.tool4_source_sheet.get()
                dest_sheet = self.tool4_dest_sheet.get()
                
                if not source_sheet or not dest_sheet:
                    raise ValueError("Vui lòng chọn Sheet Nguồn và Sheet Đích.")
                
                source_fixed_key = self.tool4_source_fixed_key.get().upper()
                dest_fixed_key = self.tool4_dest_fixed_key.get().upper()
                source_val_cols = self.tool4_source_location_cols.get().upper()
                
                dest_loc_col = self.tool4_dest_location_col.get().upper()
                dest_price_col = self.tool4_dest_price_col.get().upper()
                
                # ⭐ Lấy cột đánh dấu
                check_col = self.tool4_check_col.get().upper()
                
                if not all([source_fixed_key, dest_fixed_key, source_val_cols, dest_loc_col, dest_price_col, check_col]):
                    raise ValueError("Vui lòng nhập đầy đủ các cột cấu hình.")
                
                round_to_thousand = self.tool4_round_var.get()
                
                base, ext = os.path.splitext(os.path.basename(input_path))
                output_path = filedialog.asksaveasfilename(
                    title="Lưu file kết quả (Random Giá)",
                    initialfile=f"{base}_RANDOM_AB.xlsx",
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")]
                )
                if not output_path: raise OperationCanceledError("Người dùng đã hủy.")
                
                result_msg = logic_4_random_gia_theo_trung_binh(
                    file_path=input_path,
                    save_path=output_path,
                    source_sheet_name=source_sheet,
                    dest_sheet_name=dest_sheet,
                    source_fixed_keys_str=source_fixed_key,
                    dest_fixed_keys_str=dest_fixed_key,
                    source_value_cols_str=source_val_cols,
                    dest_location_col_str=dest_loc_col,
                    dest_price_col_str=dest_price_col,
                    check_col_str=check_col, # ⭐ Truyền vào
                    round_to_thousand=round_to_thousand
                )
                messagebox.showinfo("✅ Hoàn thành", result_msg)

            elif selected_func == "tool5":
                # Tool 5: Lọc & So sánh giá
                # Lấy giá trị từ các ListBox J và L
                selected_j_indices = self.tool5_j_listbox.curselection()
                selected_l_indices = self.tool5_l_listbox.curselection()

                if not selected_j_indices:
                    raise ValueError("Vui lòng chọn ít nhất một mục ở 'Cột Lọc 1'.")
                if not selected_l_indices:
                    raise ValueError("Vui lòng chọn ít nhất một mục ở 'Cột Lọc 2'.")
                
                selected_j_list = [self.tool5_j_listbox.get(i) for i in selected_j_indices]
                selected_l_list = [self.tool5_l_listbox.get(i) for i in selected_l_indices]
                
                # Lấy các giá trị từ khung so sánh
                s1_price_col = self.tool5_s1_price_col.get().upper().strip()
                
                s1_vt1_val = self.tool5_s1_vt1_val.get().strip()
                s2_vt1_col = self.tool5_s2_vt1_col.get().upper().strip()
                
                s1_vt2_val = self.tool5_s1_vt2_val.get().strip()
                s2_vt2_col = self.tool5_s2_vt2_col.get().upper().strip()
                
                s1_vt3_val = self.tool5_s1_vt3_val.get().strip()
                s2_vt3_col = self.tool5_s2_vt3_col.get().upper().strip()
                
                s1_vt4_val = self.tool5_s1_vt4_val.get().strip()
                s2_vt4_col = self.tool5_s2_vt4_col.get().upper().strip()
                
                if not s1_price_col:
                    raise ValueError("Vui lòng nhập 'Cột Giá Nguồn (VD: Y)'.")
                if not all([s1_vt1_val, s2_vt1_col, s1_vt2_val, s2_vt2_col, 
                            s1_vt3_val, s2_vt3_col, s1_vt4_val, s2_vt4_col]):
                    raise ValueError("Vui lòng điền đầy đủ 4 dòng 'Map' trong 'C. Cài đặt So Sánh Giá'.")

                # Lấy giá trị từ khung Lọc Nhiễu
                do_noise_filter = self.tool5_noise_filter_var.get()
                noise_key_col = self.tool5_s1_noise_key.get().upper().strip()
                noise_val_cols = self.tool5_s1_noise_values.get().upper().strip()

                if do_noise_filter and not all([noise_key_col, noise_val_cols]):
                    raise ValueError("Đã bật lọc nhiễu, vui lòng nhập Cột Key và Các Cột Giá trị cho Bước 0.")

                base, ext = os.path.splitext(os.path.basename(input_path))
                output_path = filedialog.asksaveasfilename(
                    title="Lưu file kết quả (Lọc & So Sánh Giá)",
                    initialfile=f"{base}_Chon_va_Nhieu.xlsx", 
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")]
                )
                if not output_path: raise OperationCanceledError("Người dùng đã hủy.")

                result_msg = logic_5_filter_and_sort(
                    file_path=input_path,
                    save_path=output_path,
                    
                    do_noise_filter=do_noise_filter,
                    s1_noise_key_cols_str=noise_key_col,
                    s1_noise_value_cols_str=noise_val_cols,
                    
                    s1_name=self.tool5_s1_name.get(),
                    s1_key_cols_str=self.tool5_s1_key.get().upper(),
                    s1_price_col_str=s1_price_col, 
                    s1_pivot_col_1_str=self.tool5_s1_pivot_col1.get().upper(),
                    s1_pivot_col_2_str=self.tool5_s1_pivot_col2.get().upper(),
                    
                    s2_name=self.tool5_s2_name.get(),
                    s2_key_cols_str=self.tool5_s2_key.get().upper(),
                    
                    s2_vt1_col_str=s2_vt1_col, s1_vt1_val_str=s1_vt1_val,
                    s2_vt2_col_str=s2_vt2_col, s1_vt2_val_str=s1_vt2_val,
                    s2_vt3_col_str=s2_vt3_col, s1_vt3_val_str=s1_vt3_val,
                    s2_vt4_col_str=s2_vt4_col, s1_vt4_val_str=s1_vt4_val,
                    
                    selected_j_values_list=selected_j_list, 
                    selected_l_values_list=selected_l_list  
                )
                messagebox.showinfo("✅ Hoàn thành", result_msg)
            elif selected_func == "tool6":
                # Tool 6: Kiểm tra khớp key
                selected_s1_indices = self.tool6_s1_listbox.curselection()
                if not selected_s1_indices:
                    raise ValueError("Vui lòng chọn ít nhất một Sheet Nguồn.")
                selected_s1_sheets = [self.tool6_s1_listbox.get(i) for i in selected_s1_indices]
                
                selected_s2_indices = self.tool6_s2_listbox.curselection()
                if not selected_s2_indices:
                    raise ValueError("Vui lòng chọn ít nhất một Sheet Đích.")
                selected_s2_sheets = [self.tool6_s2_listbox.get(i) for i in selected_s2_indices]
                
                s1_keys_str = self.tool6_s1_keys.get().upper().strip()
                s2_keys_str = self.tool6_s2_keys.get().upper().strip()
                status_col = self.tool6_status_col.get().upper().strip()
                
                if not all([s1_keys_str, s2_keys_str, status_col]):
                    raise ValueError("Vui lòng nhập đầy đủ 'Cột Key Nguồn', 'Cột Key Đích' và 'Cột Ghi Trạng Thái'.")
                
                base, ext = os.path.splitext(os.path.basename(input_path))
                output_path = filedialog.asksaveasfilename(
                    title="Lưu file kết quả (Kiểm tra Key)",
                    initialfile=f"{base}_CHECK_KEY.xlsx",
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")]
                )
                if not output_path: raise OperationCanceledError("Người dùng đã hủy.")
                
                result_msg = logic_6_check_key_match(
                    file_path=input_path,
                    save_path=output_path,
                    selected_s1_names=selected_s1_sheets,
                    s1_key_cols_str=s1_keys_str,
                    selected_s2_names=selected_s2_sheets,
                    s2_key_cols_str=s2_keys_str,
                    status_col_letter=status_col
                )
                messagebox.showinfo("✅ Hoàn thành", result_msg)
        except OperationCanceledError:
            print("Người dùng đã hủy lưu file.")
        except Exception as e:
            messagebox.showerror("❌ Đã xảy ra lỗi", f"Đã xảy ra lỗi trong quá trình xử lý:\n\n{e}\n\n(Kiểm tra lại tên Cột, Sheet và các dòng cài đặt.)")
            if output_path and os.path.exists(output_path):
                 try:
                     os.remove(output_path)
                 except:
                     pass
        finally:
            self.switch_function()  # Khôi phục text nút
            self.run_button.config(state=tk.NORMAL)

class OperationCanceledError(Exception):
    """Lỗi tùy chỉnh khi người dùng bấm Hủy (Cancel)"""
    pass

if __name__ == "__main__":
    app = ToolTongHopApp()
    app.mainloop()
