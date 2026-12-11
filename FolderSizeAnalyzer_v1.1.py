import os
import sys
import threading
import subprocess
import ctypes
from ctypes import wintypes
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

def format_size(size_bytes):
    """숫자 바이트 용량을 사람이 읽기 쉬운 단위(B, KB, MB, GB, TB)로 변환"""
    if size_bytes <= 0:
        return "0 B"
    units = ["B", "KB", "MB", "GB", "TB", "PB"]
    i = 0
    size = float(size_bytes)
    while size >= 1024 and i < len(units) - 1:
        size /= 1024
        i += 1
    if i == 0:
        return f"{int(size)} B"
    return f"{size:.2f} {units[i]}"


def get_dir_info(dir_path, stop_event=None):
    """
    지정한 폴더의 총 용량, 파일 개수, 하위 폴더 개수를 재귀적으로 계산.
    """
    total_size = 0
    file_count = 0
    dir_count = 0

    try:
        with os.scandir(dir_path) as it:
            for entry in it:
                if stop_event and stop_event.is_set():
                    break
                try:
                    # 심볼릭 링크/정션 포인트는 순환 참조 방지를 위해 스킵
                    if entry.is_symlink():
                        continue
                    if entry.is_dir(follow_symlinks=False):
                        dir_count += 1
                        sub_size, sub_files, sub_dirs = get_dir_info(entry.path, stop_event)
                        total_size += sub_size
                        file_count += sub_files
                        dir_count += sub_dirs
                    elif entry.is_file(follow_symlinks=False):
                        file_count += 1
                        total_size += entry.stat().st_size
                except (PermissionError, OSError):
                    continue
    except (PermissionError, OSError):
        pass

    return total_size, file_count, dir_count


class _SHFILEOPSTRUCTW(ctypes.Structure):
    _fields_ = [
        ("hwnd", wintypes.HWND),
        ("wFunc", wintypes.UINT),
        ("pFrom", wintypes.LPCWSTR),
        ("pTo", wintypes.LPCWSTR),
        ("fFlags", ctypes.c_uint16),
        ("fAnyOperationsAborted", wintypes.BOOL),
        ("hNameMappings", ctypes.c_void_p),
        ("lpszProgressTitle", wintypes.LPCWSTR),
    ]


def send_to_recycle_bin(path):
    """지정한 파일/폴더를 완전 삭제 대신 윈도우 휴지통으로 이동"""
    FO_DELETE = 3
    FOF_ALLOWUNDO = 0x40
    FOF_NOCONFIRMATION = 0x10
    FOF_SILENT = 0x4

    # pFrom은 널 문자로 끝나는 문자열 목록이며 마지막에 널 문자가 하나 더 필요함
    p_from = os.path.abspath(path) + "\0"

    op = _SHFILEOPSTRUCTW()
    op.hwnd = None
    op.wFunc = FO_DELETE
    op.pFrom = p_from
    op.pTo = None
    op.fFlags = FOF_ALLOWUNDO | FOF_NOCONFIRMATION | FOF_SILENT
    op.fAnyOperationsAborted = False

    result = ctypes.windll.shell32.SHFileOperationW(ctypes.byref(op))
    if result != 0:
        raise OSError(f"삭제 작업에 실패했습니다. (코드: {result})")
    if op.fAnyOperationsAborted:
        raise OSError("삭제 작업이 취소되었습니다.")


class DirectorySizeApp:
    def __init__(self, root):
        self.root = root
        self.root.title("FolderSize v1.1 by Earlln.com")
        self.root.geometry("980x640")
        self.root.minsize(750, 450)

        # Windows 테마 모던화 설정
        self.style = ttk.Style()
        if "vista" in self.style.theme_names():
            self.style.theme_use("vista")
        elif "clam" in self.style.theme_names():
            self.style.theme_use("clam")

        # 상태 변수
        self.current_path = ""
        self.path_history = []
        self.current_items = []  # list of dict: {name, path, is_dir, size_bytes, file_count, dir_count}
        self.total_folder_size = 0
        
        self.sort_col = "size_bytes"
        self.sort_descending = True

        self.scan_thread = None
        self.stop_scan_event = threading.Event()

        self._create_widgets()

    def _create_widgets(self):
        # Top Frame: 버튼 및 경로 표시 영역
        top_frame = ttk.Frame(self.root, padding=10)
        top_frame.pack(fill=tk.X, side=tk.TOP)

        self.btn_select = ttk.Button(top_frame, text="📁 폴더 선택", command=self.select_directory)
        self.btn_select.pack(side=tk.LEFT, padx=(0, 5))

        self.btn_up = ttk.Button(top_frame, text="⬆ 상위 폴더", command=self.go_up, state=tk.DISABLED)
        self.btn_up.pack(side=tk.LEFT, padx=(0, 5))

        self.btn_refresh = ttk.Button(top_frame, text="🔄 새로고침", command=self.refresh, state=tk.DISABLED)
        self.btn_refresh.pack(side=tk.LEFT, padx=(0, 5))

        self.btn_open_loc = ttk.Button(top_frame, text="📂 파일 위치 열기", command=self.open_selected_location)
        self.btn_open_loc.pack(side=tk.LEFT, padx=(0, 10))

        ttk.Label(top_frame, text="경로:").pack(side=tk.LEFT, padx=(0, 5))
        
        self.entry_path = ttk.Entry(top_frame)
        self.entry_path.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        self.entry_path.bind("<Return>", lambda e: self.navigate_to_entry_path())

        self.btn_go = ttk.Button(top_frame, text="이동", command=self.navigate_to_entry_path)
        self.btn_go.pack(side=tk.LEFT)

        # Middle Frame: Treeview 테이블 영역
        mid_frame = ttk.Frame(self.root, padding=(10, 0, 10, 0))
        mid_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("name", "size", "percentage", "files", "subdirs", "type")
        self.tree = ttk.Treeview(mid_frame, columns=columns, show="headings", selectmode="browse")

        # 컬럼 헤더 설정
        self.tree.heading("name", text="이름 ▲▼", command=lambda: self.sort_by("name"))
        self.tree.heading("size", text="용량 ▲▼", command=lambda: self.sort_by("size_bytes"))
        self.tree.heading("percentage", text="점유율 ▲▼", command=lambda: self.sort_by("percentage"))
        self.tree.heading("files", text="파일 수 ▲▼", command=lambda: self.sort_by("file_count"))
        self.tree.heading("subdirs", text="하위 폴더 수 ▲▼", command=lambda: self.sort_by("dir_count"))
        self.tree.heading("type", text="유형 ▲▼", command=lambda: self.sort_by("is_dir"))

        # 컬럼 너비 및 정렬 설정
        self.tree.column("name", width=300, anchor=tk.W)
        self.tree.column("size", width=120, anchor=tk.E)
        self.tree.column("percentage", width=160, anchor=tk.W)
        self.tree.column("files", width=90, anchor=tk.E)
        self.tree.column("subdirs", width=110, anchor=tk.E)
        self.tree.column("type", width=80, anchor=tk.CENTER)

        # 스크롤바
        vsb = ttk.Scrollbar(mid_frame, orient=tk.VERTICAL, command=self.tree.yview)
        hsb = ttk.Scrollbar(mid_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        mid_frame.grid_rowconfigure(0, weight=1)
        mid_frame.grid_columnconfigure(0, weight=1)

        # 더블 클릭 / 엔터 키 이벤트 (더블클릭시 해당 폴더 탐색)
        self.tree.bind("<Double-1>", self.on_double_click)
        self.tree.bind("<Return>", self.on_double_click)
        self.tree.bind("<Delete>", lambda e: self.delete_selected_item())

        # Backspace 키로 상위 폴더 이동 (경로 입력창에 포커스가 있을 때는 제외)
        self.root.bind("<BackSpace>", self._on_backspace_key)

        # 마우스 우클릭 팝업 메뉴 설정
        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="📂 파일 위치 열기", command=self.open_selected_location)
        self.context_menu.add_command(label="📁 하위 폴더로 이동", command=self.explore_selected_folder)
        self.context_menu.add_command(label="⬆ 상위 폴더로 이동", command=self.go_up)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="📋 경로 복사", command=self.copy_selected_path)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="🗑 삭제", command=self.delete_selected_item)
        self.tree.bind("<Button-3>", self.show_context_menu)

        # Bottom Frame: 프로그래스바 및 상태 표시
        bottom_frame = ttk.Frame(self.root, padding=10)
        bottom_frame.pack(fill=tk.X, side=tk.BOTTOM)

        self.lbl_status = ttk.Label(bottom_frame, text="폴더를 선택해주세요.", anchor=tk.W)
        self.lbl_status.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.progress = ttk.Progressbar(bottom_frame, mode="indeterminate", length=200)
        self.progress.pack(side=tk.RIGHT, padx=(10, 0))

        # 팁 안내 레이블
        tip_frame = ttk.Frame(self.root, padding=(10, 0, 10, 5))
        tip_frame.pack(fill=tk.X, side=tk.BOTTOM)
        ttk.Label(
            tip_frame,
            text="💡 Tip: 폴더 더블클릭시 이동, Backspace 키로 상위 폴더 이동, Delete 키/우클릭으로 선택 항목을 휴지통으로 삭제할 수 있습니다.",
            foreground="#555555",
            font=("Malformed", 9)
        ).pack(side=tk.LEFT)

    def select_directory(self):
        dir_selected = filedialog.askdirectory(title="분석할 폴더 선택")
        if dir_selected:
            self.load_directory(os.path.abspath(dir_selected))

    def navigate_to_entry_path(self):
        path = self.entry_path.get().strip()
        if os.path.exists(path) and os.path.isdir(path):
            self.load_directory(os.path.abspath(path))
        else:
            messagebox.showerror("오류", "유효한 폴더 경로가 아닙니다.")

    def go_up(self):
        if not self.current_path:
            return
        parent_dir = os.path.dirname(self.current_path)
        if parent_dir and os.path.exists(parent_dir) and parent_dir != self.current_path:
            self.load_directory(parent_dir)

    def _on_backspace_key(self, event):
        # 경로 입력창 편집 중에는 일반 Backspace 동작을 유지
        if self.root.focus_get() is self.entry_path:
            return
        self.go_up()

    def refresh(self):
        if self.current_path and os.path.exists(self.current_path):
            self.load_directory(self.current_path)

    def load_directory(self, target_path):
        # 기존 스캔 중이면 중지 요청
        if self.scan_thread and self.scan_thread.is_alive():
            self.stop_scan_event.set()

        self.current_path = target_path
        self.entry_path.delete(0, tk.END)
        self.entry_path.insert(0, target_path)

        # 상위 폴더 버튼 상태 업데이트
        parent_dir = os.path.dirname(target_path)
        if parent_dir and parent_dir != target_path:
            self.btn_up.config(state=tk.NORMAL)
        else:
            self.btn_up.config(state=tk.DISABLED)

        self.btn_refresh.config(state=tk.NORMAL)

        # UI 초기화 및 로딩 상태
        for item in self.tree.get_children():
            self.tree.delete(item)

        self.lbl_status.config(text=f"스캔 중...: {target_path}")
        self.progress.start(10)
        self.btn_select.config(state=tk.DISABLED)
        self.btn_go.config(state=tk.DISABLED)

        # 백그라운드 쓰레드로 폴더 탐색 진행
        self.stop_scan_event.clear()
        self.scan_thread = threading.Thread(target=self._scan_directory_thread, args=(target_path,), daemon=True)
        self.scan_thread.start()

    def _scan_directory_thread(self, target_path):
        items = []
        total_size = 0

        try:
            entries = list(os.scandir(target_path))
        except (PermissionError, OSError) as e:
            self.root.after(0, self._on_scan_error, str(e))
            return

        for entry in entries:
            if self.stop_scan_event.is_set():
                return

            try:
                if entry.is_symlink():
                    continue

                if entry.is_dir(follow_symlinks=False):
                    size, f_count, d_count = get_dir_info(entry.path, self.stop_scan_event)
                    if self.stop_scan_event.is_set():
                        return
                    items.append({
                        "name": entry.name,
                        "path": entry.path,
                        "is_dir": True,
                        "size_bytes": size,
                        "file_count": f_count,
                        "dir_count": d_count
                    })
                    total_size += size
                elif entry.is_file(follow_symlinks=False):
                    f_size = entry.stat().st_size
                    items.append({
                        "name": entry.name,
                        "path": entry.path,
                        "is_dir": False,
                        "size_bytes": f_size,
                        "file_count": 1,
                        "dir_count": 0
                    })
                    total_size += f_size
            except (PermissionError, OSError):
                continue

        if not self.stop_scan_event.is_set():
            self.root.after(0, self._on_scan_complete, items, total_size)

    def _on_scan_error(self, err_msg):
        self.progress.stop()
        self.btn_select.config(state=tk.NORMAL)
        self.btn_go.config(state=tk.NORMAL)
        self.lbl_status.config(text="폴더 접근 권한이 없거나 오류가 발생했습니다.")
        messagebox.showerror("접근 오류", f"폴더를 열 수 없습니다:\n{err_msg}")

    def _on_scan_complete(self, items, total_size):
        self.progress.stop()
        self.btn_select.config(state=tk.NORMAL)
        self.btn_go.config(state=tk.NORMAL)

        self.current_items = items
        self.total_folder_size = total_size

        # 기본 정렬 적용 및 UI 바인딩
        self.sort_and_display()

        formatted_total = format_size(total_size)
        item_count = len(items)
        self.lbl_status.config(text=f"완료 - 총 {item_count}개 항목 (전체 용량: {formatted_total})")

    def sort_by(self, col_name):
        if self.sort_col == col_name:
            self.sort_descending = not self.sort_descending
        else:
            self.sort_col = col_name
            # 용량, 점유율, 파일수, 하위폴더수는 기본 내림차순, 이름/유형은 기본 오름차순
            if col_name in ("size_bytes", "percentage", "file_count", "dir_count"):
                self.sort_descending = True
            else:
                self.sort_descending = False

        self.sort_and_display()

    def sort_and_display(self):
        if not self.current_items:
            return

        # 점유율 계산 정보 주입
        for item in self.current_items:
            if self.total_folder_size > 0:
                item["percentage"] = (item["size_bytes"] / self.total_folder_size) * 100
            else:
                item["percentage"] = 0.0

        # 정렬
        def get_sort_key(item):
            val = item.get(self.sort_col, "")
            if isinstance(val, str):
                return val.lower()
            return val

        self.current_items.sort(key=get_sort_key, reverse=self.sort_descending)

        # 트리뷰 갱신
        for child in self.tree.get_children():
            self.tree.delete(child)

        for item in self.current_items:
            is_dir = item["is_dir"]
            icon = "📁 " if is_dir else "📄 "
            display_name = icon + item["name"]
            size_str = format_size(item["size_bytes"])
            pct = item["percentage"]
            
            # 시각적 프로그래스바 텍스트 생성 (예: ████░░░░ 45.2%)
            bar_len = 8
            filled = int(round(bar_len * (pct / 100)))
            bar_str = "█" * filled + "░" * (bar_len - filled)
            pct_str = f"{bar_str} {pct:.1f}%"

            files_str = str(item["file_count"]) if is_dir else "-"
            dirs_str = str(item["dir_count"]) if is_dir else "-"
            type_str = "폴더" if is_dir else "파일"

            self.tree.insert(
                "",
                tk.END,
                values=(display_name, size_str, pct_str, files_str, dirs_str, type_str),
                tags=(item["path"],)
            )

    def on_double_click(self, event):
        selected_item = self.tree.selection()
        if not selected_item:
            return

        item_tags = self.tree.item(selected_item[0], "tags")
        if item_tags:
            target_path = item_tags[0]
            if os.path.isdir(target_path):
                self.load_directory(target_path)

    def show_context_menu(self, event):
        item_id = self.tree.identify_row(event.y)
        if item_id:
            self.tree.selection_set(item_id)
            self.context_menu.post(event.x_root, event.y_root)

    def open_selected_location(self):
        selected_item = self.tree.selection()
        if selected_item:
            item_tags = self.tree.item(selected_item[0], "tags")
            if item_tags:
                self._open_in_explorer(item_tags[0])
                return
        if self.current_path and os.path.exists(self.current_path):
            self._open_in_explorer(self.current_path)

    def explore_selected_folder(self):
        selected_item = self.tree.selection()
        if not selected_item:
            return
        item_tags = self.tree.item(selected_item[0], "tags")
        if item_tags:
            target_path = item_tags[0]
            if os.path.isdir(target_path):
                self.load_directory(target_path)

    def copy_selected_path(self):
        selected_item = self.tree.selection()
        path = ""
        if selected_item:
            item_tags = self.tree.item(selected_item[0], "tags")
            if item_tags:
                path = item_tags[0]
        elif self.current_path:
            path = self.current_path

        if path:
            self.root.clipboard_clear()
            self.root.clipboard_append(path)
            self.lbl_status.config(text=f"클립보드에 경로가 복사되었습니다: {path}")

    def delete_selected_item(self):
        selected_item = self.tree.selection()
        if not selected_item:
            return

        item_tags = self.tree.item(selected_item[0], "tags")
        if not item_tags:
            return

        target_path = item_tags[0]
        if not os.path.exists(target_path):
            messagebox.showerror("오류", "선택한 항목이 존재하지 않습니다.")
            return

        name = os.path.basename(target_path)
        kind = "폴더" if os.path.isdir(target_path) else "파일"
        confirm = messagebox.askyesno(
            "삭제 확인",
            f"'{name}' {kind}을(를) 휴지통으로 삭제하시겠습니까?"
        )
        if not confirm:
            return

        try:
            send_to_recycle_bin(target_path)
        except Exception as e:
            messagebox.showerror("삭제 오류", f"삭제할 수 없습니다:\n{e}")
            return

        self.lbl_status.config(text=f"삭제 완료: {target_path}")
        self.refresh()

    def _open_in_explorer(self, path):
        if not os.path.exists(path):
            messagebox.showerror("오류", "선택한 경로가 존재하지 않습니다.")
            return

        norm_path = os.path.normpath(path)
        try:
            # 윈도우 탐색기에서 해당 항목 위치를 열고 하이라이트 표시 (/select, 옵션 사용)
            subprocess.run(f'explorer /select,"{norm_path}"', shell=True)
        except Exception as e:
            messagebox.showerror("오류", f"탐색기를 열 수 없습니다:\n{e}")


def main():
    root = tk.Tk()
    app = DirectorySizeApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
