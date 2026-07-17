"""CLI script to run WO builder with a GUI popup for user input and cancellation."""
import argparse
import sys
import threading
import tkinter as tk
from tkinter import messagebox, ttk, filedialog
from pathlib import Path


def main():
    parser = argparse.ArgumentParser(description="Tạo các sheet Import WO, KQBD từ file Excel đã có PM.")
    parser.add_argument("input_file", type=str, nargs='?', help="Đường dẫn đến file Excel đầu vào")
    parser.add_argument("-o", "--output", type=str, help="Đường dẫn file đầu ra")
    args = parser.parse_args()

    root = tk.Tk()
    root.withdraw()

    input_file = args.input_file
    if not input_file:
        input_file = filedialog.askopenfilename(
            title="Chọn file Excel đã làm đến PM",
            filetypes=[("Excel files", "*.xlsx *.xlsm")]
        )
        if not input_file:
            root.destroy()
            print("Đã hủy chọn file.")
            sys.exit(0)

    input_path = Path(input_file)
    if not input_path.exists():
        root.destroy()
        print(f"Lỗi: Không tìm thấy file {input_path}")
        sys.exit(1)

    # Popup nhập WONUM và SITEID
    result = {}
    dialog = tk.Toplevel(root)
    dialog.title("Thông tin WONUM và SITEID")
    dialog.geometry("380x220")
    dialog.resizable(False, False)
    dialog.lift()
    dialog.attributes('-topmost', True)
    dialog.focus_force()

    tk.Label(dialog, text="Nhập WONUM bắt đầu:", font=("Arial", 11)).pack(pady=(18, 4))
    wonum_var = tk.StringVar()
    wonum_entry = ttk.Entry(dialog, textvariable=wonum_var, width=25, font=("Arial", 11))
    wonum_entry.pack(pady=4)
    wonum_entry.focus()

    tk.Label(dialog, text="Chọn SITEID:", font=("Arial", 11)).pack(pady=(10, 4))
    site_var = tk.StringVar()
    site_combo = ttk.Combobox(dialog, textvariable=site_var,
                               values=["NBF_2R", "PTF_2R"],
                               state="readonly", width=23, font=("Arial", 11))
    site_combo.pack(pady=4)

    def on_submit():
        wn = wonum_var.get().strip()
        if not wn or not wn.isdigit():
            messagebox.showerror("Lỗi", "Vui lòng điền WONUM (chỉ nhập số, VD: 100000)", parent=dialog)
            return
        if not site_var.get().strip():
            messagebox.showerror("Lỗi", "Vui lòng chọn SITEID", parent=dialog)
            return
        result['wonum'] = int(wn)
        result['siteid'] = site_var.get()
        dialog.destroy()

    def on_cancel_input():
        dialog.destroy()

    btn_frame = ttk.Frame(dialog)
    btn_frame.pack(pady=16)
    ttk.Button(btn_frame, text="✅ Xác nhận", command=on_submit).pack(side=tk.LEFT, padx=12)
    ttk.Button(btn_frame, text="❌ Hủy", command=on_cancel_input).pack(side=tk.LEFT, padx=12)

    dialog.protocol("WM_DELETE_WINDOW", on_cancel_input)
    root.wait_window(dialog)

    if not result:
        root.destroy()
        print("Đã hủy thao tác.")
        sys.exit(0)

    wonum = result['wonum']
    siteid = result['siteid']

    # Đặt tên output tránh trùng
    if args.output:
        output_path = Path(args.output)
    else:
        base_name = input_path.stem
        if base_name.endswith("_Final"):
            base_name = base_name[:-6]
        out_dir = Path(r"D:\data chạy tool\output kiểm định")
        out_dir.mkdir(parents=True, exist_ok=True)
        output_path = out_dir / f"{base_name}_KQBD kiểm định_final{input_path.suffix}"
        counter = 1
        while output_path.exists():
            output_path = out_dir / f"{base_name}_KQBD kiểm định_final({counter}){input_path.suffix}"
            counter += 1

    print(f"WONUM bắt đầu : {wonum}")
    print(f"SITEID         : {siteid}")
    print(f"File output    : {output_path}")

    # Bước 3: Tạo cửa sổ tiến trình có nút Hủy
    prog_win = tk.Toplevel(root)
    prog_win.title("Đang xử lý dữ liệu...")
    prog_win.geometry("400x180")
    prog_win.resizable(False, False)
    prog_win.lift()
    prog_win.attributes('-topmost', True)

    tk.Label(prog_win, text="Đang tạo file kết quả bảo dưỡng...", font=("Arial", 12, "bold")).pack(pady=(18, 8))
    lbl_status = tk.Label(prog_win, text="Đang bắt đầu...", font=("Arial", 10), fg="#555555")
    lbl_status.pack(pady=4)

    pbar = ttk.Progressbar(prog_win, mode='indeterminate', length=320)
    pbar.pack(pady=10)
    pbar.start(15)

    cancelled_flag = False

    def on_cancel_process():
        nonlocal cancelled_flag
        if messagebox.askyesno("Xác nhận hủy", "Bạn có chắc chắn muốn hủy tiến trình này không?", parent=prog_win):
            cancelled_flag = True
            lbl_status.config(text="Đang dừng tiến trình...", fg="red")
            btn_cancel_prog.config(state="disabled")

    btn_cancel_prog = ttk.Button(prog_win, text="❌ Hủy tiến trình", command=on_cancel_process)
    btn_cancel_prog.pack(pady=8)
    prog_win.protocol("WM_DELETE_WINDOW", on_cancel_process)

    def is_cancelled():
        return cancelled_flag

    def on_progress(msg: str):
        root.after(0, lambda: lbl_status.config(text=msg))

    def run_worker():
        try:
            from pipeline.kiemdinh_builder import process_wo_sheets
            wo_count = process_wo_sheets(
                input_path, output_path, wonum, siteid,
                progress_callback=on_progress,
                cancel_check=is_cancelled
            )
            
            final_output_path = output_path
            if wo_count > 0:
                last_wonum = wonum + wo_count - 1
                new_name = f"{output_path.stem} WO từ {wonum}-{last_wonum}{output_path.suffix}"
                final_output_path = output_path.with_name(new_name)
                if output_path.exists():
                    output_path.rename(final_output_path)
                    
            root.after(0, lambda: finish_success(final_output_path))
        except InterruptedError:
            root.after(0, lambda: finish_cancelled())
        except Exception as e:
            import traceback
            err_msg = traceback.format_exc()
            e_str = str(e)
            root.after(0, lambda: finish_error(e_str, err_msg))

    def finish_success(final_path):
        pbar.stop()
        prog_win.destroy()
        root.destroy()
        print(f"\n✅ Thành công! File đã lưu tại: {final_path}")

    def finish_cancelled():
        pbar.stop()
        prog_win.destroy()
        root.destroy()
        if output_path.exists():
            try:
                output_path.unlink()
            except Exception:
                pass
        print("\n❌ Tiến trình đã bị hủy bởi người dùng.")

    def finish_error(err_str, tb_str):
        pbar.stop()
        prog_win.destroy()
        messagebox.showerror("Lỗi xử lý", f"Đã xảy ra lỗi:\n{err_str}", parent=root)
        root.destroy()
        print(f"\n❌ Lỗi khi xử lý file: {err_str}\n{tb_str}")
        sys.exit(1)

    thread = threading.Thread(target=run_worker, daemon=True)
    thread.start()

    root.mainloop()


if __name__ == "__main__":
    main()
