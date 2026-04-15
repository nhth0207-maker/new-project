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


class CSVMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("CSV 병합기")
        self.root.resizable(False, False)

        self.files = []          # 파일 경로 목록
        self.base_headers = []   # 기준 헤더 (첫 번째 파일 기준)

        self._build_ui()

    # ──────────────────────────────────────────
    # UI 구성
    # ──────────────────────────────────────────
    def _build_ui(self):
        pad = {"padx": 8, "pady": 4}

        # ── 파일 목록 프레임 ──
        list_frame = tk.LabelFrame(self.root, text="CSV 파일 목록", font=("맑은 고딕", 10, "bold"))
        list_frame.grid(row=0, column=0, columnspan=2, sticky="nsew", **pad)

        self.listbox = tk.Listbox(list_frame, width=60, height=10, selectmode=tk.SINGLE,
                                  font=("Consolas", 9))
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(4, 0), pady=4)

        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, padx=(0, 4), pady=4)
        self.listbox.config(yscrollcommand=scrollbar.set)

        # ── 버튼 행 ──
        btn_frame = tk.Frame(self.root)
        btn_frame.grid(row=1, column=0, columnspan=2, pady=(0, 4))

        tk.Button(btn_frame, text="파일 추가", width=10, command=self._add_files).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_frame, text="파일 제거", width=10, command=self._remove_file).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_frame, text="▲ 위로",   width=10, command=self._move_up).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_frame, text="▼ 아래로", width=10, command=self._move_down).pack(side=tk.LEFT, padx=4)
        tk.Button(btn_frame, text="전체 초기화", width=10, command=self._clear_all).pack(side=tk.LEFT, padx=4)

        # ── 기준 헤더 표시 ──
        header_frame = tk.LabelFrame(self.root, text="기준 헤더 (첫 번째 파일 기준)", font=("맑은 고딕", 9))
        header_frame.grid(row=2, column=0, columnspan=2, sticky="ew", padx=8, pady=2)

        self.header_label = tk.Label(header_frame, text="(아직 파일이 없습니다)",
                                     font=("Consolas", 8), fg="gray", anchor="w",
                                     wraplength=480, justify=tk.LEFT)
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
        self.merge_btn = tk.Button(self.root, text="병합 실행", width=16, height=2,
                                   bg="#4a90d9", fg="white", font=("맑은 고딕", 10, "bold"),
                                   command=self._merge)
        self.merge_btn.grid(row=5, column=0, columnspan=2, pady=8)

        # ── 상태 메시지 ──
        self.status_var = tk.StringVar(value="파일을 추가한 후 병합을 실행하세요.")
        tk.Label(self.root, textvariable=self.status_var, font=("맑은 고딕", 9),
                 fg="#555", anchor="w").grid(row=6, column=0, columnspan=2,
                                              sticky="ew", padx=8, pady=(0, 8))

        self.root.columnconfigure(0, weight=1)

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

        added = 0
        for path in paths:
            if path in self.files:
                continue  # 중복 파일 무시

            if not self.base_headers:
                # 첫 번째 파일 → 기준 헤더 설정
                headers = self._read_headers(path)
                if headers is None:
                    messagebox.showerror("오류", f"헤더를 읽을 수 없습니다:\n{path}")
                    continue
                self.base_headers = headers
                self._update_header_label()

            self.files.append(path)
            self.listbox.insert(tk.END, os.path.basename(path))
            added += 1

        if added:
            self._set_status(f"{added}개 파일 추가됨. 총 {len(self.files)}개.")

    def _remove_file(self):
        sel = self.listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        self.files.pop(idx)
        self.listbox.delete(idx)

        if not self.files:
            self.base_headers = []
            self._update_header_label()

        self._set_status(f"파일 제거됨. 총 {len(self.files)}개.")

    def _move_up(self):
        sel = self.listbox.curselection()
        if not sel or sel[0] == 0:
            return
        idx = sel[0]
        self.files[idx - 1], self.files[idx] = self.files[idx], self.files[idx - 1]
        name = self.listbox.get(idx)
        self.listbox.delete(idx)
        self.listbox.insert(idx - 1, name)
        self.listbox.selection_set(idx - 1)

    def _move_down(self):
        sel = self.listbox.curselection()
        if not sel or sel[0] == len(self.files) - 1:
            return
        idx = sel[0]
        self.files[idx], self.files[idx + 1] = self.files[idx + 1], self.files[idx]
        name = self.listbox.get(idx)
        self.listbox.delete(idx)
        self.listbox.insert(idx + 1, name)
        self.listbox.selection_set(idx + 1)

    def _clear_all(self):
        self.files.clear()
        self.listbox.delete(0, tk.END)
        self.base_headers = []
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
        for path in self.files:
            headers = self._read_headers(path)
            if headers != self.base_headers:
                mismatched.append(os.path.basename(path))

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

            # 헤더 행 작성
            ws.append(self.base_headers)

            total_rows = 0
            for path in self.files:
                with open(path, newline="", encoding="utf-8") as f:
                    reader = csv.DictReader(f)
                    for row in reader:
                        ws.append([row.get(h, "") for h in self.base_headers])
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
            text = ", ".join(self.base_headers)
            self.header_label.config(text=text, fg="#222")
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
