"""
generate_hangmuc.py
UI cho Tool Hạng Mục — chọn input, nhập tham số, chạy builder.
Phiên bản tối ưu: ghi log theo batch, tránh bind_all, dùng queue để giao tiếp thread.
"""
import sys
import os
import threading
import queue
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path

# Thêm thư mục gốc vào sys.path
_THIS_DIR = Path(__file__).parent
_ROOT_DIR = _THIS_DIR.parent
sys.path.insert(0, str(_ROOT_DIR))

from Tool_hangmuc.hangmuc_builder import process_hangmuc


# ─── Constants ────────────────────────────────────────────────────────────────
APP_TITLE  = 'Tool Hạng Mục (Steps 1–44)'
APP_WIDTH  = 760
APP_HEIGHT = 640

SITE_OPTIONS = ['PTF_2R', 'NBF_2R']

BG       = '#1a1a2e'
PANEL_BG = '#16213e'
CARD_BG  = '#0f3460'
ACCENT   = '#e94560'
TEXT     = '#eaeaea'
SUBTEXT  = '#a0a8c0'
ENTRY_BG = '#243060'
BTN_ADD  = '#2979ff'
BTN_RM   = '#e53935'

# Batch log: chỉ flush UI tối đa 15 lần/giây
LOG_FLUSH_MS = 67


def _btn(parent, text, command, color=ACCENT, width=None):
    kw = dict(bg=color, fg='white', font=('Segoe UI', 10, 'bold'),
              relief='flat', cursor='hand2', command=command,
              padx=10, pady=5, bd=0, activebackground=color,
              activeforeground='white')
    if width:
        kw['width'] = width
    return tk.Button(parent, text=text, **kw)


def _label(parent, text, size=10, bold=False, color=TEXT):
    font = ('Segoe UI', size, 'bold' if bold else 'normal')
    return tk.Label(parent, text=text, bg=PANEL_BG, fg=color, font=font)


# ─── Main Application ─────────────────────────────────────────────────────────
class HangMucApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.configure(bg=BG)
        self.geometry(f'{APP_WIDTH}x{APP_HEIGHT}')
        self.resizable(True, True)
        self.minsize(660, 560)

        # State
        self._input_paths: list[str] = []
        self._cancel_flag = threading.Event()
        self._running = False

        # Log queue để ghi batch, tránh flood UI
        self._log_queue: queue.Queue[str] = queue.Queue()
        self._log_flush_id = None

        self._build_ui()
        self._start_log_flusher()

    # ── UI construction ──────────────────────────────────────────────────────
    def _build_ui(self):
        # Header
        hdr = tk.Frame(self, bg=BG, pady=10)
        hdr.pack(fill='x')
        tk.Label(hdr, text='📋  Tool Hạng Mục', bg=BG, fg=ACCENT,
                 font=('Segoe UI', 16, 'bold')).pack()
        tk.Label(hdr, text='Tạo MxLoader file (8 sheets) từ raw checklist Excel',
                 bg=BG, fg=SUBTEXT, font=('Segoe UI', 9)).pack()

        # Scrollable main area
        outer = tk.Frame(self, bg=BG)
        outer.pack(fill='both', expand=True)

        canvas = tk.Canvas(outer, bg=BG, highlightthickness=0)
        sb = ttk.Scrollbar(outer, orient='vertical', command=canvas.yview)
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side='right', fill='y')
        canvas.pack(side='left', fill='both', expand=True)

        inner = tk.Frame(canvas, bg=BG)
        win_id = canvas.create_window((0, 0), window=inner, anchor='nw')

        def _on_resize(event):
            canvas.itemconfig(win_id, width=event.width)
        canvas.bind('<Configure>', _on_resize)

        def _on_frame_change(event):
            canvas.configure(scrollregion=canvas.bbox('all'))
        inner.bind('<Configure>', _on_frame_change)

        # Chỉ bind mousewheel trên canvas, không bind_all
        def _wheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), 'units')
        canvas.bind('<MouseWheel>', _wheel)
        inner.bind('<MouseWheel>', _wheel)

        self._canvas = canvas
        self._inner = inner

        self._build_section_input(inner)
        self._build_section_params(inner)
        self._build_section_output(inner)
        self._build_section_log(inner)

    def _section_frame(self, parent, title: str) -> tk.Frame:
        outer = tk.Frame(parent, bg=BG, padx=14, pady=5)
        outer.pack(fill='x')
        tk.Label(outer, text=title, bg=BG, fg=ACCENT,
                 font=('Segoe UI', 10, 'bold')).pack(anchor='w')
        frame = tk.Frame(outer, bg=PANEL_BG, pady=8, padx=10, relief='flat', bd=0)
        frame.pack(fill='x', pady=(3, 0))
        return frame

    # ── Section 1: Input ─────────────────────────────────────────────────────
    def _build_section_input(self, parent):
        frm = self._section_frame(parent, '1.  Dữ liệu đầu vào')

        btns = tk.Frame(frm, bg=PANEL_BG)
        btns.pack(fill='x')
        _btn(btns, '+ Thêm Folder', self._add_folder, color=BTN_ADD).pack(side='left', padx=3)
        _btn(btns, '+ Thêm File(s)', self._add_files, color=BTN_ADD).pack(side='left', padx=3)
        _btn(btns, '✖ Xóa đã chọn', self._remove_selected, color=BTN_RM).pack(side='left', padx=3)
        _btn(btns, '🗑 Xóa tất cả', self._clear_inputs, color=BTN_RM).pack(side='left', padx=3)

        list_frm = tk.Frame(frm, bg=PANEL_BG)
        list_frm.pack(fill='x', pady=(6, 0))
        lb_sb = tk.Scrollbar(list_frm, bg=PANEL_BG)
        lb_sb.pack(side='right', fill='y')
        self._lb = tk.Listbox(list_frm, height=7, bg=ENTRY_BG, fg=TEXT,
                              font=('Consolas', 9), selectmode='extended',
                              yscrollcommand=lb_sb.set, relief='flat',
                              selectbackground=CARD_BG, selectforeground=ACCENT,
                              borderwidth=0, activestyle='none')
        self._lb.pack(fill='x', expand=True)
        lb_sb.config(command=self._lb.yview)

        self._lbl_count = _label(frm, '0 paths được chọn', size=9, color=SUBTEXT)
        self._lbl_count.pack(anchor='w', pady=(3, 0))

    def _add_folder(self):
        folder = filedialog.askdirectory(title='Chọn folder chứa file raw')
        if folder and folder not in self._input_paths:
            self._input_paths.append(folder)
            self._refresh_list()

    def _add_files(self):
        files = filedialog.askopenfilenames(
            title='Chọn file(s) raw input',
            filetypes=[('Excel files', '*.xlsx'), ('All files', '*.*')]
        )
        for f in files:
            if f not in self._input_paths:
                self._input_paths.append(f)
        self._refresh_list()

    def _remove_selected(self):
        for i in reversed(list(self._lb.curselection())):
            del self._input_paths[i]
        self._refresh_list()

    def _clear_inputs(self):
        self._input_paths.clear()
        self._refresh_list()

    def _refresh_list(self):
        self._lb.delete(0, 'end')
        for p in self._input_paths:
            icon = '📁' if os.path.isdir(p) else '📄'
            self._lb.insert('end', f'{icon}  {p}')
        n = len(self._input_paths)
        self._lbl_count.config(text=f'{n} path{"s" if n != 1 else ""} được chọn')

    # ── Section 2: Parameters ────────────────────────────────────────────────
    def _build_section_params(self, parent):
        frm = self._section_frame(parent, '2.  Tham số')

        grid = tk.Frame(frm, bg=PANEL_BG)
        grid.pack(fill='x')
        grid.columnconfigure(1, weight=1)

        def row(label, widget, r):
            _label(grid, label, size=10).grid(row=r, column=0, sticky='w',
                                               padx=(0, 10), pady=4)
            widget.grid(row=r, column=1, sticky='ew', pady=4)

        self._var_inspform = tk.StringVar(value='')
        e_insp = tk.Entry(grid, textvariable=self._var_inspform,
                          bg=ENTRY_BG, fg=TEXT, insertbackground=TEXT,
                          font=('Segoe UI', 10), relief='flat', bd=4)
        row('INSPFORMNUM bắt đầu:', e_insp, 0)

        self._var_site = tk.StringVar(value=SITE_OPTIONS[0])
        site_frm = tk.Frame(grid, bg=PANEL_BG)
        for opt in SITE_OPTIONS:
            tk.Radiobutton(site_frm, text=opt, variable=self._var_site, value=opt,
                           bg=PANEL_BG, fg=TEXT, selectcolor=CARD_BG,
                           activebackground=PANEL_BG, activeforeground=TEXT,
                           font=('Segoe UI', 10)).pack(side='left', padx=6)
        tk.Entry(site_frm, textvariable=self._var_site, width=10,
                 bg=ENTRY_BG, fg=TEXT, insertbackground=TEXT,
                 font=('Segoe UI', 10), relief='flat', bd=4).pack(side='left', padx=6)
        row('SITEID:', site_frm, 1)

        self._var_outname = tk.StringVar(value='')
        e_out = tk.Entry(grid, textvariable=self._var_outname,
                         bg=ENTRY_BG, fg=TEXT, insertbackground=TEXT,
                         font=('Segoe UI', 10), relief='flat', bd=4)
        row('Tên file output (.xlsx):', e_out, 2)

    # ── Section 3: Output folder ─────────────────────────────────────────────
    def _build_section_output(self, parent):
        frm = self._section_frame(parent, '3.  Thư mục lưu kết quả')

        row_frm = tk.Frame(frm, bg=PANEL_BG)
        row_frm.pack(fill='x')

        self._var_outdir = tk.StringVar(value=r'D:\data chạy tool\output hạng mục')
        tk.Entry(row_frm, textvariable=self._var_outdir, width=50,
                 bg=ENTRY_BG, fg=TEXT, insertbackground=TEXT,
                 font=('Segoe UI', 10), relief='flat', bd=4).pack(side='left', padx=(0, 6))
        _btn(row_frm, 'Chọn...', self._pick_outdir, color=BTN_ADD).pack(side='left')

        run_frm = tk.Frame(frm, bg=PANEL_BG)
        run_frm.pack(fill='x', pady=(12, 0))
        self._btn_run = _btn(run_frm, '▶  Chạy Tool', self._run, color=ACCENT, width=20)
        self._btn_run.pack(side='left')
        self._btn_cancel = _btn(run_frm, '■  Dừng', self._cancel, color='#555', width=8)
        self._btn_cancel.pack(side='left', padx=6)
        self._btn_cancel.config(state='disabled')

        self._progress_var = tk.StringVar(value='Sẵn sàng')
        self._lbl_status = tk.Label(run_frm, textvariable=self._progress_var,
                                    bg=PANEL_BG, fg=SUBTEXT,
                                    font=('Segoe UI', 9, 'italic'))
        self._lbl_status.pack(side='left', padx=10)

    def _pick_outdir(self):
        folder = filedialog.askdirectory(title='Chọn thư mục lưu kết quả')
        if folder:
            self._var_outdir.set(folder)

    # ── Section 4: Log ───────────────────────────────────────────────────────
    def _build_section_log(self, parent):
        frm = self._section_frame(parent, '4.  Log')

        self._log = tk.Text(frm, height=9, bg='#0d1117', fg='#58a6ff',
                            font=('Consolas', 9), state='disabled',
                            relief='flat', bd=0, wrap='word',
                            insertbackground=TEXT)
        self._log.pack(fill='x')

        _btn(frm, '🗑 Xóa log', self._clear_log, color='#333', width=10).pack(
            anchor='w', pady=(5, 0))

    # ── Batch log flusher ────────────────────────────────────────────────────
    def _start_log_flusher(self):
        """Flush log queue vào Text widget theo batch để tránh UI lag."""
        def flush():
            lines = []
            try:
                while True:
                    lines.append(self._log_queue.get_nowait())
            except queue.Empty:
                pass
            if lines:
                self._log.config(state='normal')
                self._log.insert('end', '\n'.join(lines) + '\n')
                # Giới hạn log tối đa 500 dòng để tránh tốn RAM
                total_lines = int(self._log.index('end-1c').split('.')[0])
                if total_lines > 500:
                    self._log.delete('1.0', f'{total_lines - 400}.0')
                self._log.see('end')
                self._log.config(state='disabled')
            self._log_flush_id = self.after(LOG_FLUSH_MS, flush)
        self._log_flush_id = self.after(LOG_FLUSH_MS, flush)

    def _log_write(self, msg: str):
        """Ghi vào queue (an toàn từ thread nào cũng được)."""
        self._log_queue.put(msg)

    def _clear_log(self):
        self._log.config(state='normal')
        self._log.delete('1.0', 'end')
        self._log.config(state='disabled')

    # ── Validation & Run ─────────────────────────────────────────────────────
    def _validate(self) -> bool:
        if not self._input_paths:
            messagebox.showerror('Thiếu input', 'Vui lòng chọn ít nhất 1 folder hoặc file input.')
            return False
        try:
            n = int(self._var_inspform.get().strip())
            if n <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror('INSPFORMNUM không hợp lệ',
                                 'INSPFORMNUM phải là số nguyên dương (ví dụ: 71164).')
            return False
        if not self._var_site.get().strip():
            messagebox.showerror('SITEID trống', 'Vui lòng nhập SITEID.')
            return False
        if not self._var_outname.get().strip():
            messagebox.showerror('Tên file trống', 'Vui lòng nhập tên file output.')
            return False
        if not self._var_outdir.get().strip():
            messagebox.showerror('Chưa chọn thư mục', 'Vui lòng chọn thư mục lưu kết quả.')
            return False
        return True

    def _run(self):
        if self._running or not self._validate():
            return

        outname = self._var_outname.get().strip()
        if not outname.lower().endswith('.xlsx'):
            outname += '.xlsx'
        output_path = str(Path(self._var_outdir.get().strip()) / outname)

        self._cancel_flag.clear()
        self._running = True
        self._btn_run.config(state='disabled')
        self._btn_cancel.config(state='normal')
        self._progress_var.set('⏳ Đang chạy...')

        self._log_write(f'=== {APP_TITLE} ===')
        self._log_write(f'INSPFORMNUM: {self._var_inspform.get().strip()}')
        self._log_write(f'SITEID: {self._var_site.get().strip()}')
        self._log_write(f'Output: {output_path}')
        self._log_write('')

        def worker():
            try:
                n_forms = process_hangmuc(
                    input_paths=self._input_paths,
                    output_path=output_path,
                    start_inspformnum=int(self._var_inspform.get().strip()),
                    site_id=self._var_site.get().strip(),
                    progress_callback=self._log_write,   # Trực tiếp vào queue, không qua after()
                    cancel_check=self._cancel_flag.is_set,
                )
                self.after(0, self._on_success, output_path, n_forms)
            except InterruptedError:
                self.after(0, self._on_cancelled)
            except Exception as e:
                self.after(0, self._on_error, str(e))

        threading.Thread(target=worker, daemon=True).start()

    def _cancel(self):
        self._cancel_flag.set()
        self._progress_var.set('Đang dừng...')

    def _on_success(self, output_path: str, n_forms: int):
        self._running = False
        self._btn_run.config(state='normal')
        self._btn_cancel.config(state='disabled')
        self._progress_var.set('✅ Hoàn tất!')
        self._lbl_status.config(fg='#4caf50')
        self._log_write(f'\n✅ Tạo thành công {n_forms} inspection forms.')
        self._log_write(f'   File: {output_path}')
        messagebox.showinfo('Hoàn tất!',
                            f'Tạo thành công {n_forms} inspection forms.\n\nFile: {output_path}')

    def _on_cancelled(self):
        self._running = False
        self._btn_run.config(state='normal')
        self._btn_cancel.config(state='disabled')
        self._progress_var.set('Đã dừng.')
        self._lbl_status.config(fg='#ff9800')
        self._log_write('\n⚠ Đã dừng theo yêu cầu.')

    def _on_error(self, msg: str):
        self._running = False
        self._btn_run.config(state='normal')
        self._btn_cancel.config(state='disabled')
        self._progress_var.set('❌ Lỗi!')
        self._lbl_status.config(fg='#e94560')
        self._log_write(f'\n❌ Lỗi: {msg}')
        messagebox.showerror('Lỗi', msg)

    def destroy(self):
        if self._log_flush_id:
            self.after_cancel(self._log_flush_id)
        super().destroy()


if __name__ == '__main__':
    app = HangMucApp()
    app.mainloop()
