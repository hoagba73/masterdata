import tkinter as tk
from tkinter import filedialog, messagebox
import os
import sys
from pathlib import Path
from datetime import datetime
import colorama
from colorama import Fore, Style

# Initialize colorama
colorama.init()

# Thêm đường dẫn gốc để import
sys.path.append(os.path.dirname(os.path.abspath(__file__)))

from tool_suco.suco_builder import process_suco_file, extract_incidents_from_file, write_incidents_to_excel

def print_banner():
    print(f"\n{Fore.CYAN}{'='*60}")
    print(f"{Fore.YELLOW}🚀 TOOL TẠO DỮ LIỆU SỰ CỐ MXLOADER - VER 1.0{Fore.CYAN}")
    print(f"{'='*60}{Style.RESET_ALL}\n")

def run_app():
    print_banner()

    root = tk.Tk()
    root.withdraw()
    
    # 1. Chọn file Input
    input_files = filedialog.askopenfilenames(
        title="Chọn File(s) Dữ Liệu Sự Cố (Input)",
        filetypes=[("Excel files", "*.xlsx *.xls")]
    )
    if not input_files:
        print(f"{Fore.RED}❌ Đã hủy chọn file.{Style.RESET_ALL}")
        return
        
    print(f"{Fore.GREEN}✓ Đã chọn {len(input_files)} file(s).{Style.RESET_ALL}")

    # 2 & 3. Giao diện cấu hình (SiteID & WONUM)
    import tkinter.ttk as ttk
    from tkinter import font as tkfont
    
    config_result = {"site_id": "NBF_2R", "start_wonum": None}
    
    config_win = tk.Toplevel(root)
    config_win.title("Cấu hình Tool Sự Cố")
    config_win.geometry("350x230")
    config_win.attributes('-topmost', True)
    config_win.resizable(False, False)
    
    # Style
    style = ttk.Style(config_win)
    if 'clam' in style.theme_names():
        style.theme_use('clam')
    
    main_frame = ttk.Frame(config_win, padding="20 20 20 20")
    main_frame.pack(fill=tk.BOTH, expand=True)
    
    # Title
    title_font = tkfont.Font(family="Helvetica", size=11, weight="bold")
    ttk.Label(main_frame, text="Nhập thông số khởi tạo:", font=title_font).pack(anchor=tk.W, pady=(0, 15))
    
    # WONUM input
    input_frame = ttk.Frame(main_frame)
    input_frame.pack(fill=tk.X, pady=5)
    ttk.Label(input_frame, text="WONUM bắt đầu:").pack(side=tk.LEFT)
    wonum_entry = ttk.Entry(input_frame, width=15)
    wonum_entry.pack(side=tk.RIGHT)
    wonum_entry.focus()
    
    # SITEID select
    site_frame = ttk.Frame(main_frame)
    site_frame.pack(fill=tk.X, pady=15)
    ttk.Label(site_frame, text="Chọn SITEID:").pack(side=tk.LEFT)
    site_var = tk.StringVar(value="NBF_2R")
    site_combo = ttk.Combobox(site_frame, textvariable=site_var, values=["NBF_2R", "PTF_2R"], state="readonly", width=12)
    site_combo.pack(side=tk.RIGHT)
    
    def on_submit(event=None):
        val = wonum_entry.get().strip()
        if not val or not val.isdigit():
            messagebox.showerror("Lỗi", "Vui lòng nhập WONUM là một số hợp lệ!", parent=config_win)
            wonum_entry.focus()
            return
        config_result["start_wonum"] = int(val)
        config_result["site_id"] = site_var.get()
        config_win.destroy()
        
    def on_cancel():
        config_win.destroy()
        
    config_win.bind('<Return>', on_submit)
        
    btn_frame = ttk.Frame(main_frame)
    btn_frame.pack(fill=tk.X, pady=(10, 0))
    ttk.Button(btn_frame, text="Bắt đầu Xử lý", command=on_submit).pack(side=tk.RIGHT, padx=(5,0))
    ttk.Button(btn_frame, text="Hủy", command=on_cancel).pack(side=tk.RIGHT)
    
    config_win.wait_window()
    
    if config_result["start_wonum"] is None:
        print(f"{Fore.RED}❌ Cấu hình bị hủy.{Style.RESET_ALL}")
        return
        
    site_id = config_result["site_id"]
    start_wonum = config_result["start_wonum"]
    
    print(f"{Fore.GREEN}✓ SITEID:{Style.RESET_ALL} {site_id}")
    print(f"{Fore.GREEN}✓ WONUM bắt đầu:{Style.RESET_ALL} {start_wonum}")

    # 4. Xác định template và thư mục output
    base_dir = os.path.dirname(os.path.abspath(__file__))
    template_file = os.path.join(base_dir, "tool_suco", "Template  Sự Cố output.xlsx")
    
    if not os.path.exists(template_file):
        print(f"{Fore.RED}❌ Lỗi: Không tìm thấy file template tại {template_file}{Style.RESET_ALL}")
        return

    output_dir = r"D:\data chạy tool\output sự cố"
    os.makedirs(output_dir, exist_ok=True)
    
    # 5. Xử lý
    print(f"\n{Fore.YELLOW}Đang xử lý dữ liệu... Vui lòng đợi!{Style.RESET_ALL}")
    
    total_files_processed = 0
    all_incidents = []
    
    for input_file in input_files:
        try:
            base_name = os.path.splitext(os.path.basename(input_file))[0]
            print(f"\n⏳ Đang quét: {base_name}...")
            inc = extract_incidents_from_file(input_file)
            all_incidents.extend(inc)
            print(f"   {Fore.GREEN}✓ Tìm thấy {len(inc)} sự cố.{Style.RESET_ALL}")
            total_files_processed += 1
            
        except Exception as e:
            print(f"   {Fore.RED}❌ LỖI FILE NÀY:{Style.RESET_ALL} {str(e)}")
            import traceback
            traceback.print_exc()

    print(f"\n{Fore.GREEN}{'='*60}")
    print(f"🎉 HOÀN THÀNH QUÉT DỮ LIỆU! Đã đọc thành công {total_files_processed}/{len(input_files)} file.")
    
    total_created = len(all_incidents)
    if total_created > 0:
        last_wonum = start_wonum + total_created - 1
        final_filename = f"tổng hợp sự cố WONUM từ {start_wonum}-{last_wonum}.xlsx"
        final_output_file = os.path.join(output_dir, final_filename)
        
        print(f"\n⏳ Đang xuất file tổng hợp: {final_filename} ...")
        write_incidents_to_excel(all_incidents, template_file, final_output_file, start_wonum, site_id)
        
        print(f"🎉 THÀNH CÔNG! Đã tạo xong {total_created} Ticket/WO Sự Cố.")
        print(f"📁 File kết quả được lưu tại: {final_output_file}")
        print(f"{'='*60}{Style.RESET_ALL}")
        messagebox.showinfo("Thành công", f"Đã gộp chung {total_files_processed} file.\nTạo ra tổng cộng {total_created} WO.\n\nFile tổng được lưu tại:\n{final_output_file}")
    else:
        print(f"⚠ KHÔNG CÓ DỮ LIỆU SỰ CỐ NÀO ĐƯỢC TẠO.")
        print(f"{'='*60}{Style.RESET_ALL}")
        messagebox.showinfo("Thành công", "Đã quét xong nhưng không có dữ liệu sự cố nào hợp lệ.")

if __name__ == "__main__":
    run_app()
