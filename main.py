import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import csv
import os
import subprocess
import sys

try:
    import openpyxl
except ImportError:
    import subprocess as _sp
    _sp.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl

SEP_COL = "구분자"
ROW_BG_NORMAL   = "white"
ROW_BG_SELECTED = "#cce4ff"


class CSVMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("CSV 병합기")
        self.root.resizable(False, False)

        # files: [{"path": str, "sep_var": StringVar, "frame": Frame}]
        self.files = []
        self.base_headers = []
        self.selected_idx = None

        self._build_ui()

    # ──────────────────────────────────────────
    # UI 구성
    # ──────────────────────────────────────────
    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}

        # ── 파일 목록 프레임 ──
        list_frame = tk.LabelFrame(self.root, text="CSV 파일 목록", font=("맑은 고딕", 10, "bold"))
        list_frame.grid(row=0, column=0, columnspan=2, sticky="nsew", **pad)

        # 컬럼 헤더 행
        col_header = tk.Frame(list_frame, bg="#d0d0d0")
        col_header.pack(fill=tk.X, padx=4, pady=(4, 0))
        tk.Label(col_header, text="파일명", bg="#d0d0d0", anchor="w",
                 font=("맑은 고딕", 9, "bold"), width=45).pack(side=tk.LEFT, padx=(4, 0))
        tk.Label(col_header, text="구분자", bg="#d0d0d0", anchor="w",
                 font=("맑은 고딕", 9, "bold"), width=14).pack(side=tk.LEFT, padx=(4, 4))

        # Canvas + Scrollbar
        canvas_wrap = tk.Frame(list_frame)
        canvas_wrap.pack(fill=tk.BOTH, expand=True, padx=4, pady=(0, 4))

        self.canvas = tk.Canvas(canvas_wrap, height=200, bg=ROW_BG_NORMAL, highlightthickness=0)
        sb = ttk.Scrollbar(canvas_wrap, orient=tk.VERTICAL, command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.rows_frame = tk.Frame(self.canvas, bg=ROW_BG_NORMAL)
        self._canvas_win = self.canvas.create_window((0, 0), window=self.rows_frame, anchor="nw")

        self.rows_frame.bind("<Configure>", self._on_rows_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)

        # ── 버튼 행 ──
        btn_frame = tk.Frame(self.root)
        btn_frame.grid(row=1, column=0, columnspan=2, pady=(0, 4))

        tk.Button(btn_frame, text="파일 추가",   width=10, command=self._add_files).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_frame, text="파일 제거",   width=10, command=self._remove_file).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_frame, text="▲ 위로",      width=10, command=self._move_up).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_frame, text="▼ 아래로",    width=10, command=self._move_down).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_frame, text="전체 초기화", width=10, command=self._clear_all).pack(side=tk.LEFT, padx=4)

        # ── 기준 헤더 표시 ──
        header_frame = tk.LabelFrame(self.root, text="기준 헤더 (첫 번째 파일 기준, 구분자 열 자동 추가)",
                                     font=("맑은 고딕", 9))
        header_frame.grid(row=2, column=0, columnspan=2, sticky="ew", padx=8, pady=2)

        self.header_label = tk.Label(header_frame, text="(아직 파일이 없습니다)",
                                     font=("Consolas", 8), fg="gray", anchor="w",
                                     wraplength=500, justify=tk.LEFT)
        self.header_label.pack(fill=tk.X, padx=6, pady=4)

        # ── 저장 경로 ──
        save_frame = tk.Frame(self.root)
        save_frame.grid(row=3, column=0, columnspan=2, sticky="ew", padx=8, pady=4)

        tk.Label(save_frame, text="저장 경로:").pack(side=tk.LEFT)
        self.save_path_var = tk.StringVar(value="저장할 파일 경로를 선택하세요")
        tk.Entry(save_frame, textvariable=self.save_path_var, width=44,
                 state="readonly", font=("Consolas", 8)).pack(side=tk.LEFT, padx=4)
        tk.Button(save_frame, text="찾아보기", command=self._select_save_path).pack(side=tk.LEFT)

        # ── 옵션 ──
        option_frame = tk.Frame(self.root)
        option_frame.grid(row=4, column=0, columnspan=2, sticky="w", padx=8)

        self.auto_open_var = tk.BooleanVar(value=True)
        tk.Checkbutton(option_frame, text="완료 후 파일 자동 열기",
                       variable=self.auto_open_var).pack(side=tk.LEFT)

        # ── 병합 실행 버튼 ──
        tk.Button(self.root, text="병합 실행", width=16, height=2,
                  bg="#4a90d9", fg="white", font=("맑은 고딕", 10, "bold"),
                  command=self._merge).grid(row=5, column=0, columnspan=2, pady=8)

        # ── 상태 메시지 ──
        self.status_var = tk.StringVar(value="파일을 추가한 후 병합을 실행하세요.")
        tk.Label(self.root, textvariable=self.status_var, font=("맑은 고딕", 9),
                 fg="#555", anchor="w").grid(row=6, column=0, columnspan=2,
                                             sticky="ew", padx=8, pady=(0, 8))

        self.root.columnconfigure(0, weight=1)

    def _on_rows_configure(self, _event=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event):
        self.canvas.itemconfig(self._canvas_win, width=event.width)

    # ──────────────────────────────────────────
    # 행 렌더링
    # ──────────────────────────────────────────
    def _render_row(self, idx):
        """idx번째 파일에 대응하는 행 위젯을 생성하고 files에 저장."""
        entry = self.files[idx]
        bg = ROW_BG_SELECTED if idx == self.selected_idx else ROW_BG_NORMAL

        row_frame = tk.Frame(self.rows_frame, bg=bg, pady=2)
        row_frame.pack(fill=tk.X)

        name_lbl = tk.Label(row_frame, text=os.path.basename(entry["path"]),
                             bg=bg, anchor="w", width=45, font=("Consolas", 9),
                             cursor="arrow")
        name_lbl.pack(side=tk.LEFT, padx=(4, 0))

        sep_entry = tk.Entry(row_frame, textvariable=entry["sep_var"],
                             width=14, font=("맑은 고딕", 9))
        sep_entry.pack(side=tk.LEFT, padx=4)

        # 클릭 시 해당 행 선택
        for widget in (row_frame, name_lbl):
            widget.bind("<Button-1>", lambda _e, i=idx: self._select(i))

        entry["frame"] = row_frame
        entry["name_lbl"] = name_lbl

    def _rebuild_rows(self):
        """rows_frame 전체를 다시 그린다."""
        for widget in self.rows_frame.winfo_children():
            widget.destroy()
        for i in range(len(self.files)):
            self.files[i]["frame"] = None
            self._render_row(i)

    def _select(self, idx):
        if self.selected_idx == idx:
            return
        # 이전 선택 해제
        if self.selected_idx is not None and self.selected_idx < len(self.files):
            prev = self.files[self.selected_idx]
            if prev.get("frame"):
                prev["frame"].config(bg=ROW_BG_NORMAL)
                prev["name_lbl"].config(bg=ROW_BG_NORMAL)
        self.selected_idx = idx
        entry = self.files[idx]
        if entry.get("frame"):
            entry["frame"].config(bg=ROW_BG_SELECTED)
            entry["name_lbl"].config(bg=ROW_BG_SELECTED)

    # ──────────────────────────────────────────
    # 파일 관련 동작
    # ──────────────────────────────────────────
    def _add_files(self):
        paths = filedialog.askopenfilenames(
            title="CSV 파일 선택",
            filetypes=[("CSV 파일", "*.csv"), ("모든 파일", "*.*")]
        )
        if not paths:
            return

        existing_paths = {f["path"] for f in self.files}
        added = 0
        for path in paths:
            if path in existing_paths:
                continue

            if not self.base_headers:
                headers = self._read_headers(path)
                if headers is None:
                    messagebox.showerror("오류", f"헤더를 읽을 수 없습니다:\n{path}")
                    continue
                self.base_headers = headers
                self._update_header_label()

            self.files.append({"path": path, "sep_var": tk.StringVar(), "frame": None})
            self._render_row(len(self.files) - 1)
            added += 1

        if added:
            self._set_status(f"{added}개 파일 추가됨. 총 {len(self.files)}개.")

    def _remove_file(self):
        if self.selected_idx is None:
            messagebox.showinfo("안내", "제거할 파일을 먼저 클릭해서 선택하세요.")
            return
        idx = self.selected_idx
        self.files.pop(idx)
        self.selected_idx = None

        if not self.files:
            self.base_headers = []
            self._update_header_label()
        elif idx >= len(self.files):
            self.selected_idx = len(self.files) - 1

        self._rebuild_rows()
        self._set_status(f"파일 제거됨. 총 {len(self.files)}개.")

    def _move_up(self):
        if self.selected_idx is None or self.selected_idx == 0:
            return
        idx = self.selected_idx
        self.files[idx - 1], self.files[idx] = self.files[idx], self.files[idx - 1]
        self.selected_idx = idx - 1
        self._rebuild_rows()

    def _move_down(self):
        if self.selected_idx is None or self.selected_idx == len(self.files) - 1:
            return
        idx = self.selected_idx
        self.files[idx], self.files[idx + 1] = self.files[idx + 1], self.files[idx]
        self.selected_idx = idx + 1
        self._rebuild_rows()

    def _clear_all(self):
        self.files.clear()
        self.selected_idx = None
        self.base_headers = []
        for widget in self.rows_frame.winfo_children():
            widget.destroy()
        self._update_header_label()
        self._set_status("초기화되었습니다.")

    def _select_save_path(self):
        path = filedialog.asksaveasfilename(
            title="저장할 파일 선택",
            defaultextension=".xlsx",
            filetypes=[("Excel 파일", "*.xlsx")]
        )
        if path:
            self.save_path_var.set(path)

    # ──────────────────────────────────────────
    # 병합 실행
    # ──────────────────────────────────────────
    def _merge(self):
        if not self.files:
            messagebox.showwarning("경고", "병합할 파일이 없습니다.")
            return

        save_path = self.save_path_var.get()
        if not save_path or save_path == "저장할 파일 경로를 선택하세요":
            messagebox.showwarning("경고", "저장 경로를 선택해주세요.")
            return

        # 헤더 검증
        mismatched = []
        for f in self.files:
            headers = self._read_headers(f["path"])
            if headers != self.base_headers:
                mismatched.append(os.path.basename(f["path"]))

        if mismatched:
            files_str = "\n".join(f"  • {f}" for f in mismatched)
            messagebox.showerror(
                "헤더 불일치 - 병합 차단",
                f"아래 파일의 헤더가 기준과 다릅니다.\n병합이 차단되었습니다.\n\n{files_str}"
            )
            return

        # 병합 및 Excel 저장
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "병합 결과"

            # 헤더: 기준 헤더 + 구분자 열
            ws.append(self.base_headers + [SEP_COL])

            total_rows = 0
            for f in self.files:
                sep_value = f["sep_var"].get()
                with open(f["path"], newline="", encoding="utf-8") as fp:
                    reader = csv.DictReader(fp)
                    for row in reader:
                        ws.append([row.get(h, "") for h in self.base_headers] + [sep_value])
                        total_rows += 1

            wb.save(save_path)

        except Exception as e:
            messagebox.showerror("저장 오류", f"파일 저장 중 오류가 발생했습니다:\n{e}")
            return

        self._set_status(f"완료! 총 {total_rows}행 병합 → {os.path.basename(save_path)}")
        messagebox.showinfo("완료", f"병합이 완료되었습니다.\n총 {total_rows}행이 저장되었습니다.")

        if self.auto_open_var.get():
            self._open_file(save_path)

    # ──────────────────────────────────────────
    # 유틸리티
    # ──────────────────────────────────────────
    def _read_headers(self, path):
        try:
            with open(path, newline="", encoding="utf-8") as f:
                reader = csv.reader(f)
                return next(reader)
        except Exception:
            return None

    def _update_header_label(self):
        if self.base_headers:
            cols = self.base_headers + [SEP_COL]
            self.header_label.config(text=", ".join(cols), fg="#222")
        else:
            self.header_label.config(text="(아직 파일이 없습니다)", fg="gray")

    def _set_status(self, msg):
        self.status_var.set(msg)

    def _open_file(self, path):
        try:
            if sys.platform == "win32":
                os.startfile(path)
            elif sys.platform == "darwin":
                subprocess.call(["open", path])
            else:
                subprocess.call(["xdg-open", path])
        except Exception:
            pass


if __name__ == "__main__":
    root = tk.Tk()
    app = CSVMergerApp(root)
    root.mainloop()
