import os
import pandas as pd
from mailmerge import MailMerge
from tkinter import filedialog, Tk, Toplevel, Label, Radiobutton, Button, StringVar, messagebox


def generate_filled_docs(template_path, excel_path, sheet_name, output_folder):
    """
    Điền dữ liệu từ file Excel vào template Word và tạo ra các file kết quả.
    """
    # --- 1. Kiểm tra file và thiết lập thư mục ---
    if not os.path.exists(template_path):
        messagebox.showerror("Lỗi", f"Không tìm thấy file template:\n{template_path}")
        return
    if not os.path.exists(excel_path):
        messagebox.showerror("Lỗi", f"Không tìm thấy file Excel:\n{excel_path}")
        return

    os.makedirs(output_folder, exist_ok=True)
    
    # --- 2. Đọc dữ liệu từ Excel ---
    try:
        df = pd.read_excel(excel_path, sheet_name=sheet_name, dtype={'Số BB VPHC': str})
        df = df.astype(str)
        df.columns = df.columns.str.replace(' ', '_', regex=False)
    except Exception as e:
        messagebox.showerror("Lỗi đọc Excel", f"Không thể đọc sheet '{sheet_name}'.\nLý do: {e}")
        return
    
    # --- 3. Vòng lặp tạo file Word ---
    print(f"👍 Tìm thấy {len(df)} hàng dữ liệu. Bắt đầu xử lý...")
    try:
        for index, row in df.iterrows():
            document = MailMerge(template_path)
            data_dict = row.to_dict()
            document.merge(**data_dict)
            unique_identifier = row.get('Họ_tên_người_bị_xử_phạt', f'Row_{index + 2}')
            output_path = os.path.join(output_folder, f"Filled_{unique_identifier}.docx")
            document.write(output_path)
            print(f"📄 Đã tạo: {output_path}") 
    except Exception as e:
        messagebox.showerror("Lỗi khi tạo file Word", f"Đã xảy ra lỗi trong quá trình xử lý.\nLý do: {e}")
        return
        
    messagebox.showinfo("Thành công!", f"Đã tạo xong {len(df)} file trong thư mục:\n{os.path.abspath(output_folder)}")
    print("\n🎉 Hoàn thành!")

def select_sheet_gui(sheet_list):
    """
    Tạo một cửa sổ pop-up với các radio button để người dùng chọn sheet.
    """
    selection = None
    
    win = Toplevel()
    win.title("Chọn Sheet")
    
    Label(win, text="File Excel có nhiều sheet. Vui lòng chọn một sheet để sử dụng:").pack(padx=20, pady=10)
    
    selected_sheet = StringVar(value=sheet_list[0])
    
    for sheet in sheet_list:
        Radiobutton(win, text=sheet, variable=selected_sheet, value=sheet).pack(anchor="w", padx=20)
        
    def on_select():
        nonlocal selection
        selection = selected_sheet.get()
        win.destroy()

    Button(win, text="Chọn", command=on_select).pack(pady=10)
    
    win.wait_window()
    
    return selection

def main_gui():
    root = Tk()
    root.withdraw()

    messagebox.showinfo("Bắt đầu", "Chào mừng bạn! Vui lòng chọn file template Word (.docx) để bắt đầu.")
    
    template_path = filedialog.askopenfilename(
        title="Bước 1: Chọn file template Word (.docx)",
        filetypes=[("Word Documents", "*.docx")]
    )
    if not template_path:
        print("Người dùng đã hủy. Chương trình kết thúc.")
        return

    messagebox.showinfo("Bước tiếp theo", "Tuyệt vời! Bây giờ hãy chọn file dữ liệu Excel (.xlsx).")
    
    excel_path = filedialog.askopenfilename(
        title="Bước 2: Chọn file dữ liệu Excel (.xlsx)",
        filetypes=[("Excel Files", "*.xlsx *.xls")]
    )
    if not excel_path:
        print("Người dùng đã hủy. Chương trình kết thúc.")
        return

    messagebox.showinfo("Bước cuối cùng", "Bây giờ, hãy chọn thư mục để lưu các file kết quả.")
    
    output_folder = filedialog.askdirectory(
        title="Bước 3: Chọn thư mục để lưu file"
    )
    if not output_folder:
        print("Người dùng đã hủy. Chương trình kết thúc.")
        return

    try:
        xls = pd.ExcelFile(excel_path)
        sheet_names = xls.sheet_names
        
        sheet_to_use = None
        if len(sheet_names) == 0:
            messagebox.showerror("Lỗi", "File Excel không có sheet nào!")
            return
        elif len(sheet_names) == 1:
            sheet_to_use = sheet_names[0]
            print(f"Tự động chọn sheet duy nhất: '{sheet_to_use}'")
        else:
            sheet_to_use = select_sheet_gui(sheet_names)

        if not sheet_to_use:
            print("Người dùng đã hủy chọn sheet. Chương trình kết thúc.")
            return

        generate_filled_docs(template_path, excel_path, sheet_to_use, output_folder)

    except Exception as e:
        messagebox.showerror("Lỗi nghiêm trọng", f"Không thể xử lý file Excel.\nLý do: {e}")

if __name__ == '__main__':
    main_gui()