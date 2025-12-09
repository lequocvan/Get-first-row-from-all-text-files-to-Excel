import glob
import os
import pathlib
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

# Giới hạn dòng tối đa của Excel (1,048,576 dòng)
EXCEL_MAX_ROWS = 1048576

def setup_worksheet_header(worksheet, sheet_index):
    """Thiết lập tiêu đề cột và tên sheet."""
    worksheet.title = f"DongDauTien_Sheet_{sheet_index}"
    worksheet['A1'] = "Duong Dan Tuong Doi (Ten File)"
    worksheet['B1'] = "Gia Tri Dong Dau Tien"
    worksheet['C1'] = "Duong Dan Tuyet Doi"

def auto_fit_columns(worksheet):
    """
    Tự động điều chỉnh độ rộng cột dựa trên nội dung (tối ưu hiệu suất).
    """
    for col in worksheet.columns:
        max_length = 0
        column = col[0].column_letter
        for cell in col:
            try:
                # Giới hạn 1000 dòng để tối ưu hiệu suất
                if cell.row > 1000:
                    break
                
                cell_value = str(cell.value)
                if len(cell_value) > max_length:
                    max_length = len(cell_value)
            except:
                pass
        
        # Thiết lập độ rộng, giới hạn tối đa
        adjusted_width = (max_length + 2) 
        if adjusted_width > 120: adjusted_width = 120 
        elif adjusted_width < 10: adjusted_width = 10 
        
        worksheet.column_dimensions[column].width = adjusted_width

def extract_first_line_to_excel(directory_path='.', output_filename='KetQua_DongDauTien_BigData.xlsx'):
    """
    Trích xuất dòng đầu tiên từ tất cả các file .txt (hoặc .TXT) và ghi vào file Excel.
    Tự động tạo sheet mới khi số dòng vượt quá giới hạn Excel.
    """
    
    # Khởi tạo Workbook và Sheet đầu tiên
    wb = Workbook()
    sheet_count = 1
    ws = wb.active
    setup_worksheet_header(ws, sheet_count)
    
    # Khởi tạo chỉ số dòng (bắt đầu từ dòng 2 sau tiêu đề)
    row_num = 2 
    
    # --- TÌM KIẾM FILE ĐỆ QUY VÀ CASE-INSENSITIVE ---
    search_path = pathlib.Path(directory_path)
    all_txt_files = list(search_path.glob('**/*.txt'))
    all_txt_files.extend(list(search_path.glob('**/*.TXT')))
    all_txt_files = sorted(
        list(set(all_txt_files)), 
        key=lambda p: p.name
    )
    # ------------------------------------------
    
    print(f"Bắt đầu xử lý {len(all_txt_files)} file trong thư mục: {search_path.resolve()}")
    print("-" * 50)
    
    # Lặp qua tất cả các file đã thu thập
    for file_path in all_txt_files:
        first_line_content = ""
        
        # --- KIỂM TRA GIỚI HẠN DÒNG VÀ TẠO SHEET MỚI ---
        # Kiểm tra nếu dòng hiện tại đã vượt quá giới hạn Excel
        if row_num > EXCEL_MAX_ROWS:
            print(f"⚠️ Đã đạt giới hạn dòng ({EXCEL_MAX_ROWS}) của Sheet {sheet_count}. Đang chuyển sang Sheet mới...")
            # 1. Tự động điều chỉnh độ rộng cho sheet cũ
            auto_fit_columns(ws) 
            
            # 2. Tạo sheet mới
            sheet_count += 1
            ws = wb.create_sheet()
            setup_worksheet_header(ws, sheet_count)
            
            # 3. Đặt lại chỉ số dòng
            row_num = 2 
        # --------------------------------------------------
            
        try:
            # Mở file để đọc ('r') với encoding UTF-8
            with open(file_path, 'r', encoding='utf-8') as file:
                first_line_content = file.readline().strip() 
                
            # Ghi dữ liệu vào Excel
            ws[f'A{row_num}'] = str(file_path.relative_to(search_path)) 
            ws[f'B{row_num}'] = first_line_content
            ws[f'C{row_num}'] = str(file_path.resolve())
            
            print(f"Đã xử lý (Sheet {sheet_count}, Dòng {row_num}): {file_path.relative_to(search_path)}")
            
            row_num += 1
            
        except Exception as e:
            # Xử lý nếu có lỗi khi đọc file
            error_message = f"LỖI ĐỌC FILE: {e}"
            ws[f'A{row_num}'] = str(file_path.relative_to(search_path))
            ws[f'B{row_num}'] = error_message
            ws[f'C{row_num}'] = str(file_path.resolve())
            row_num += 1
            print(f"❌ (Sheet {sheet_count}, Dòng {row_num}): {error_message}")


    # Tự động điều chỉnh độ rộng cột cho sheet cuối cùng
    auto_fit_columns(ws) 
    
    # Lưu file Excel
    try:
        print("-" * 50)
        print(f"Lưu {sheet_count} sheet vào file: {output_filename}")
        wb.save(output_filename)
        print(f"✅ HOÀN TẤT! Kết quả đã được lưu vào file: {pathlib.Path(output_filename).resolve()}")
    except Exception as e:
        print(f"❌ LỖI KHÔNG LƯU ĐƯỢC FILE EXCEL: {e}")

# Chạy hàm
if __name__ == "__main__":
    # Đảm bảo bạn đã cài đặt thư viện openpyxl: pip install openpyxl
    # Giả sử chưa cần đến hàng chục hoặc hàng trăm sheet Excel; nếu vượt thì phải dùng Big Data Solutions:
    # (1) Lưu dữ liệu dưới dạng file CSV hoặc Parquet. Các file này không có giới hạn dòng và dễ dàng được đọc bởi các công cụ phân tích
    # (2) Chuyển dữ liệu vào một hệ quản trị cơ sở dữ liệu (như PostgreSQL, SQLite, MySQL) hoặc sử dụng các công cụ xử lý dữ liệu lớn như Pandas trong Python
    extract_first_line_to_excel(directory_path='.', output_filename='KetQua_DongDauTien_BigData.xlsx')
