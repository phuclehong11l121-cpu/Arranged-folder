#!/usr/bin/env python3
"""
organize_downloads.py
Tự động dọn dẹp và phân loại các file trong thư mục Downloads theo loại định dạng.
Hỗ trợ giao diện đồ họa (Tkinter GUI) tiếng Việt và chế độ dòng lệnh (CLI / Task Scheduler),
xử lý trùng tên an toàn, chế độ Chạy thử (Dry-run) và ghi lịch sử log.txt.
"""

from __future__ import annotations

import argparse
import ctypes
import os
import platform
import shutil
import subprocess
import sys
import threading
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from uuid import UUID

# Cấu hình danh mục và phần mở rộng tương ứng (viết thường)
CATEGORIES: dict[str, set[str]] = {
    "Hinh_Anh": {".jpg", ".jpeg", ".png", ".gif", ".webp", ".svg"},
    "Tai_Lieu": {".pdf", ".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx", ".txt", ".csv"},
    "Video_AmThanh": {".mp4", ".mkv", ".mov", ".mp3", ".wav"},
    "File_Nen": {".zip", ".rar", ".7z", ".tar", ".gz"},
    "Bo_Cai_Dat": {".exe", ".msi", ".dmg", ".pkg"},
}

OTHER_CATEGORY = "Khac"
ALL_CATEGORY_ORDER = (*CATEGORIES.keys(), OTHER_CATEGORY)
ALL_CATEGORY_FOLDERS = set(ALL_CATEGORY_ORDER)

# Các phần mở rộng file đang tải dở cần bỏ qua
INCOMPLETE_EXTENSIONS = {".crdownload", ".part"}

# Các file hệ thống / file log cần bỏ qua
SYSTEM_IGNORED_FILES = {"desktop.ini", ".ds_store", "thumbs.db", "log.txt"}


@dataclass
class MoveResult:
    src: Path
    dest: Path
    category: str
    renamed: bool
    status: str  # "dry-run" | "moved" | "error"
    message: str = ""


@dataclass
class RunResult:
    dry_run: bool
    downloads_dir: Path
    log_path: Path
    items: list[MoveResult] = field(default_factory=list)
    skipped: list[tuple[Path, str]] = field(default_factory=list)
    category_counts: Counter[str] = field(default_factory=Counter)
    moved_count: int = 0
    renamed_count: int = 0
    errors: list[tuple[Path, str]] = field(default_factory=list)
    log_written: bool = False
    log_error: str = ""


def configure_console_utf8() -> None:
    """Đảm bảo in tiếng Việt và tên file Unicode không bị lỗi mã hóa trên Windows."""
    for stream in (sys.stdout, sys.stderr):
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def get_self_paths() -> set[Path]:
    """Lấy đường dẫn của chính file script hoặc file .exe đóng gói để tránh tự di chuyển."""
    paths: set[Path] = set()
    try:
        paths.add(Path(__file__).resolve())
    except Exception:
        pass
    if getattr(sys, "frozen", False):
        try:
            paths.add(Path(sys.executable).resolve())
        except Exception:
            pass
    return paths


def get_downloads_dir() -> Path:
    """Tự động nhận diện đường dẫn thư mục Downloads hiện tại của hệ điều hành."""
    system = platform.system()

    if system == "Windows":
        try:
            folder_id_bytes = UUID("{374DE290-123F-4565-9164-39C4925E467B}").bytes_le
            folder_id_buf = ctypes.create_string_buffer(folder_id_bytes, 16)
            path_ptr = ctypes.c_void_p()

            shell32 = ctypes.windll.shell32
            ole32 = ctypes.windll.ole32

            shell32.SHGetKnownFolderPath.argtypes = [
                ctypes.c_void_p,
                ctypes.c_uint32,
                ctypes.c_void_p,
                ctypes.POINTER(ctypes.c_void_p),
            ]
            shell32.SHGetKnownFolderPath.restype = ctypes.c_long
            ole32.CoTaskMemFree.argtypes = [ctypes.c_void_p]
            ole32.CoTaskMemFree.restype = None

            result = shell32.SHGetKnownFolderPath(
                folder_id_buf,
                0,
                None,
                ctypes.byref(path_ptr),
            )
            if result == 0 and path_ptr.value:
                try:
                    downloads_path = Path(ctypes.wstring_at(path_ptr.value))
                finally:
                    ole32.CoTaskMemFree(path_ptr)
                if downloads_path.exists():
                    return downloads_path
        except Exception:
            pass

    return Path.home() / "Downloads"


def get_category(file_path: Path) -> str:
    """Xác định thư mục phân loại dựa trên phần mở rộng của file."""
    ext = file_path.suffix.lower()
    for category, extensions in CATEGORIES.items():
        if ext in extensions:
            return category
    return OTHER_CATEGORY


def normalize_path_key(path: Path) -> str:
    """Chuẩn hóa key so sánh đường dẫn (không phân biệt hoa/thường trên Windows & macOS)."""
    path_str = str(path)
    if platform.system() in ("Windows", "Darwin"):
        return path_str.lower()
    return path_str


def resolve_unique_path(dest_dir: Path, filename: str, reserved_paths: set[str]) -> Path:
    """
    Tạo đường dẫn đích không bị trùng lặp.
    Nếu đã tồn tại file cùng tên, tự động thêm ' (1)', ' (2)', ... trước phần mở rộng.
    """
    candidate = dest_dir / filename
    if not candidate.exists() and normalize_path_key(candidate) not in reserved_paths:
        reserved_paths.add(normalize_path_key(candidate))
        return candidate

    stem = candidate.stem
    suffix = candidate.suffix
    counter = 1

    while True:
        new_name = f"{stem} ({counter}){suffix}"
        new_candidate = dest_dir / new_name
        key = normalize_path_key(new_candidate)
        if not new_candidate.exists() and key not in reserved_paths:
            reserved_paths.add(key)
            return new_candidate
        counter += 1


def scan_downloads(
    downloads_dir: Path,
    self_paths: set[Path],
    log_path: Path,
) -> tuple[list[tuple[Path, Path, str]], list[tuple[Path, str]]]:
    """
    Quét thư mục mục tiêu và lập kế hoạch di chuyển.
    Trả về:
      - plan: danh sách (file_nguồn, file_đích, tên_danh_mục)
      - skipped: danh sách (đường_dẫn, lý_do_bỏ_qua)
    """
    plan: list[tuple[Path, Path, str]] = []
    skipped: list[tuple[Path, str]] = []
    reserved_paths: set[str] = set()

    resolved_log = log_path.resolve()
    entries = sorted(downloads_dir.iterdir(), key=lambda p: p.name.lower())

    for entry in entries:
        if entry.is_dir():
            if entry.name in ALL_CATEGORY_FOLDERS:
                skipped.append((entry, "Thư mục phân loại"))
            else:
                skipped.append((entry, "Thư mục khác"))
            continue

        try:
            resolved_entry = entry.resolve()
            if resolved_entry in self_paths:
                skipped.append((entry, "File chương trình"))
                continue
            if resolved_entry == resolved_log:
                skipped.append((entry, "File log"))
                continue
        except OSError:
            pass

        if entry.name.lower() in SYSTEM_IGNORED_FILES:
            skipped.append((entry, "File hệ thống/log"))
            continue

        if entry.suffix.lower() in INCOMPLETE_EXTENSIONS:
            skipped.append((entry, f"File đang tải dở ({entry.suffix})"))
            continue

        if not entry.is_file():
            skipped.append((entry, "Không phải file thông thường"))
            continue

        category = get_category(entry)
        dest_dir = downloads_dir / category
        dest_path = resolve_unique_path(dest_dir, entry.name, reserved_paths)
        plan.append((entry, dest_path, category))

    return plan, skipped


def write_log(log_path: Path, log_lines: list[str]) -> None:
    """Ghi nối tiếp lịch sử di chuyển file vào file log.txt."""
    if not log_lines:
        return
    with log_path.open("a", encoding="utf-8") as f:
        for line in log_lines:
            f.write(line + "\n")


def run_organization(
    plan: list[tuple[Path, Path, str]],
    skipped: list[tuple[Path, str]],
    downloads_dir: Path,
    log_path: Path,
    dry_run: bool,
) -> RunResult:
    """Thực thi (hoặc mô phỏng) kế hoạch phân loại và trả về kết quả có cấu trúc."""
    result = RunResult(
        dry_run=dry_run,
        downloads_dir=downloads_dir,
        log_path=log_path,
        skipped=skipped,
    )
    log_entries: list[str] = []

    for src, dest, category in plan:
        is_renamed = dest.name != src.name
        rename_note = " [ĐỔI TÊN TRÁNH TRÙNG]" if is_renamed else ""

        if dry_run:
            result.items.append(
                MoveResult(
                    src=src,
                    dest=dest,
                    category=category,
                    renamed=is_renamed,
                    status="dry-run",
                    message="Đổi tên tránh trùng" if is_renamed else "Sẽ di chuyển",
                )
            )
            result.category_counts[category] += 1
            if is_renamed:
                result.renamed_count += 1
        else:
            try:
                dest.parent.mkdir(parents=True, exist_ok=True)
                actual_dest = dest
                if actual_dest.exists():
                    actual_dest = resolve_unique_path(dest.parent, src.name, set())
                    is_renamed = actual_dest.name != src.name
                    rename_note = " [ĐỔI TÊN TRÁNH TRÙNG]" if is_renamed else ""

                shutil.move(str(src), str(actual_dest))
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                log_entries.append(
                    f"[{timestamp}] MOVED: {src} -> {actual_dest}{rename_note}"
                )
                result.items.append(
                    MoveResult(
                        src=src,
                        dest=actual_dest,
                        category=category,
                        renamed=is_renamed,
                        status="moved",
                        message="Đã chuyển (đổi tên)" if is_renamed else "Đã chuyển",
                    )
                )
                result.category_counts[category] += 1
                result.moved_count += 1
                if is_renamed:
                    result.renamed_count += 1
            except OSError as exc:
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                err_msg = str(exc)
                result.errors.append((src, err_msg))
                log_entries.append(
                    f"[{timestamp}] ERROR: {src} -> {dest} | {err_msg}"
                )
                result.items.append(
                    MoveResult(
                        src=src,
                        dest=dest,
                        category=category,
                        renamed=is_renamed,
                        status="error",
                        message=f"Lỗi: {err_msg}",
                    )
                )

    if not dry_run and log_entries:
        try:
            write_log(log_path, log_entries)
            result.log_written = True
        except OSError as exc:
            result.log_error = str(exc)

    return result


# ============================================================================
# CHẾ ĐỘ DÒNG LỆNH (CLI)
# ============================================================================

def prompt_execution_mode() -> str:
    """Hỏi người dùng chọn chế độ Chạy thử (Dry-run) hoặc Chạy thật trên terminal."""
    print("\nChọn chế độ thực thi:")
    print("  [1] Chạy thử (Dry-run) - Chỉ liệt kê các file sẽ di chuyển, không sửa đổi dữ liệu")
    print("  [2] Chạy thật          - Tiến hành tạo thư mục, di chuyển file và ghi log.txt")
    print("  [0] Thoát")

    while True:
        try:
            choice = input("\nNhập lựa chọn của bạn (1/2/0): ").strip()
        except EOFError:
            print("\nKhông nhận được dữ liệu đầu vào. Mặc định chuyển sang chế độ Chạy thử (Dry-run).")
            return "dry-run"

        if choice == "1":
            return "dry-run"
        if choice == "2":
            return "execute"
        if choice == "0":
            return "exit"
        print("Lựa chọn không hợp lệ. Vui lòng nhập 1, 2 hoặc 0.")


def print_cli_report(result: RunResult) -> int:
    """In báo cáo chi tiết ra terminal cho chế độ CLI."""
    mode_label = "CHẠY THỬ (DRY-RUN)" if result.dry_run else "CHẠY THẬT (EXECUTE)"
    print("\n" + "=" * 72)
    print(f"KẾT QUẢ {mode_label}")
    print(f"Thư mục nguồn : {result.downloads_dir}")
    print(f"File log      : {result.log_path}")
    print("=" * 72)

    if not result.items:
        print("\nKhông có file nào cần di chuyển trong thư mục mục tiêu.")
    else:
        print(f"\nTìm thấy {len(result.items)} file cần phân loại:\n")
        for item in result.items:
            rename_note = " [ĐỔI TÊN TRÁNH TRÙNG]" if item.renamed else ""
            if item.status == "dry-run":
                print(f"  [DRY-RUN] {item.src.name}  -->  {item.category}/{item.dest.name}{rename_note}")
            elif item.status == "moved":
                print(f"  [OK]      {item.src.name}  -->  {item.category}/{item.dest.name}{rename_note}")
            else:
                print(f"  [LỖI]     {item.src.name}  -->  {item.message}")

    if result.log_error:
        print(f"\n[CẢNH BÁO] Không thể ghi file log ({result.log_path}): {result.log_error}")

    print("\n" + "-" * 72)
    print("TÓM TẮT PHÂN LOẠI:")
    for cat in ALL_CATEGORY_ORDER:
        count = result.category_counts.get(cat, 0)
        if count > 0:
            print(f"  - {cat:<15}: {count} file")

    if result.dry_run:
        print(f"\nTổng file dự kiến di chuyển : {len(result.items)}")
        print(f"Số file sẽ tự động đổi tên  : {result.renamed_count}")
        print(f"Số mục bỏ qua               : {len(result.skipped)}")
        print("Lưu ý: Chế độ Dry-run KHÔNG di chuyển file và KHÔNG ghi đè dữ liệu.")
    else:
        print(f"\nTổng file đã di chuyển      : {result.moved_count}/{len(result.items)}")
        print(f"Số file đã tự động đổi tên  : {result.renamed_count}")
        print(f"Số mục bỏ qua               : {len(result.skipped)}")
        print(f"Số lỗi xảy ra               : {len(result.errors)}")
        if result.log_written:
            print(f"Đã ghi lịch sử di chuyển vào: {result.log_path}")

    if result.skipped:
        skipped_summary = Counter(reason for _, reason in result.skipped)
        print("\nChi tiết các mục đã bỏ qua:")
        for reason, count in skipped_summary.items():
            print(f"  - {reason}: {count}")

    print("-" * 72)
    return 1 if result.errors else 0


def run_cli(args: argparse.Namespace) -> int:
    configure_console_utf8()

    downloads_dir = args.path.expanduser().resolve() if args.path else get_downloads_dir()
    if not downloads_dir.exists() or not downloads_dir.is_dir():
        print(f"[LỖI] Không tìm thấy thư mục hợp lệ: {downloads_dir}")
        return 1

    log_path = args.log.expanduser().resolve() if args.log else (downloads_dir / "log.txt")
    self_paths = get_self_paths()

    print(f"Hệ điều hành    : {platform.system()} {platform.release()}")
    print(f"Thư mục mục tiêu: {downloads_dir}")

    if args.dry_run:
        mode = "dry-run"
    elif args.execute:
        mode = "execute"
    else:
        mode = prompt_execution_mode()

    if mode == "exit":
        print("Đã hủy thao tác.")
        return 0

    try:
        plan, skipped = scan_downloads(downloads_dir, self_paths, log_path)
    except PermissionError as exc:
        print(f"[LỖI] Không có quyền truy cập thư mục: {exc}")
        return 1
    except OSError as exc:
        print(f"[LỖI] Lỗi khi quét thư mục: {exc}")
        return 1

    result = run_organization(
        plan=plan,
        skipped=skipped,
        downloads_dir=downloads_dir,
        log_path=log_path,
        dry_run=(mode == "dry-run"),
    )
    return print_cli_report(result)


# ============================================================================
# CHẾ ĐỘ GIAO DIỆN ĐỒ HỌA (TKINTER GUI)
# ============================================================================

def enable_windows_dpi_awareness() -> None:
    """Kích hoạt chế độ nét cao (High-DPI) trên Windows để chữ và bảng hiển thị sắc nét."""
    if platform.system() != "Windows":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def open_path_in_os(target: Path) -> None:
    """Mở thư mục hoặc file bằng ứng dụng mặc định của hệ điều hành."""
    system = platform.system()
    if system == "Windows":
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif system == "Darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


def launch_gui(initial_dir: Path | None = None, custom_log: Path | None = None) -> int:
    enable_windows_dpi_awareness()

    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    class DownloadsOrganizerGUI:
        def __init__(self, root: tk.Tk) -> None:
            self.root = root
            self.root.title("Dọn Dẹp & Phân Loại Thư Mục Downloads")
            self.root.geometry("980x650")
            self.root.minsize(780, 520)
            self.root.configure(bg="#F3F5F8")

            self.custom_log = custom_log
            self.self_paths = get_self_paths()
            self.last_result: RunResult | None = None
            self.is_busy = False

            default_dir = initial_dir.expanduser().resolve() if initial_dir else get_downloads_dir()
            self.dir_var = tk.StringVar(value=str(default_dir))
            self.filter_var = tk.StringVar(value="Tất cả")
            self.status_var = tk.StringVar(
                value="Sẵn sàng. Nhấn 'Chạy thử' để xem trước danh sách file sẽ di chuyển."
            )
            self.summary_var = tk.StringVar(value="Chưa quét thư mục.")

            self._setup_styles()
            self._build_ui()
            self._center_window()

        def _center_window(self) -> None:
            self.root.update_idletasks()
            w = self.root.winfo_width()
            h = self.root.winfo_height()
            sw = self.root.winfo_screenwidth()
            sh = self.root.winfo_screenheight()
            x = max(0, (sw - w) // 2)
            y = max(0, (sh - h) // 2)
            self.root.geometry(f"{w}x{h}+{x}+{y}")

        def _setup_styles(self) -> None:
            style = ttk.Style(self.root)
            try:
                style.theme_use("clam")
            except tk.TclError:
                pass

            base_font = ("Segoe UI", 10)
            bold_font = ("Segoe UI", 10, "bold")

            style.configure("TFrame", background="#F3F5F8")
            style.configure("Card.TFrame", background="#FFFFFF")
            style.configure("TLabel", background="#F3F5F8", foreground="#1F2937", font=base_font)
            style.configure("Card.TLabel", background="#FFFFFF", foreground="#1F2937", font=base_font)
            style.configure("Title.TLabel", background="#F3F5F8", foreground="#111827", font=("Segoe UI", 15, "bold"))
            style.configure("Subtitle.TLabel", background="#F3F5F8", foreground="#4B5563", font=("Segoe UI", 9))
            style.configure("Summary.TLabel", background="#FFFFFF", foreground="#1F2937", font=("Segoe UI", 9, "bold"))

            style.configure(
                "TEntry",
                fieldbackground="#FFFFFF",
                foreground="#111827",
                bordercolor="#D1D5DB",
                lightcolor="#D1D5DB",
                darkcolor="#D1D5DB",
                padding=(8, 6),
                font=base_font,
            )

            style.configure(
                "Secondary.TButton",
                background="#E5E7EB",
                foreground="#111827",
                font=bold_font,
                padding=(12, 7),
                borderwidth=0,
            )
            style.map(
                "Secondary.TButton",
                background=[("active", "#D1D5DB"), ("disabled", "#F3F4F6")],
                foreground=[("disabled", "#9CA3AF")],
            )

            style.configure(
                "DryRun.TButton",
                background="#2563EB",
                foreground="#FFFFFF",
                font=bold_font,
                padding=(16, 8),
                borderwidth=0,
            )
            style.map(
                "DryRun.TButton",
                background=[("active", "#1D4ED8"), ("disabled", "#93C5FD")],
                foreground=[("disabled", "#EFF6FF")],
            )

            style.configure(
                "Execute.TButton",
                background="#16A34A",
                foreground="#FFFFFF",
                font=bold_font,
                padding=(16, 8),
                borderwidth=0,
            )
            style.map(
                "Execute.TButton",
                background=[("active", "#15803D"), ("disabled", "#86EFAC")],
                foreground=[("disabled", "#F0FDF4")],
            )

            style.configure(
                "Treeview",
                background="#FFFFFF",
                fieldbackground="#FFFFFF",
                foreground="#111827",
                rowheight=28,
                font=("Segoe UI", 9),
                borderwidth=0,
            )
            style.configure(
                "Treeview.Heading",
                background="#E5E7EB",
                foreground="#111827",
                font=("Segoe UI", 9, "bold"),
                padding=(8, 6),
                borderwidth=0,
            )
            style.map(
                "Treeview",
                background=[("selected", "#DBEAFE")],
                foreground=[("selected", "#1E3A8A")],
            )

        def _build_ui(self) -> None:
            container = ttk.Frame(self.root, padding=16)
            container.pack(fill=tk.BOTH, expand=True)

            # Tiêu đề
            header = ttk.Frame(container)
            header.pack(fill=tk.X, pady=(0, 12))
            ttk.Label(header, text="Dọn Dẹp & Phân Loại Thư Mục Downloads", style="Title.TLabel").pack(anchor=tk.W)
            ttk.Label(
                header,
                text="Phân loại tự động vào Hinh_Anh, Tai_Lieu, Video_AmThanh, File_Nen, Bo_Cai_Dat, Khac — không ghi đè file trùng tên.",
                style="Subtitle.TLabel",
            ).pack(anchor=tk.W, pady=(2, 0))

            # Khu vực chọn thư mục
            folder_card = ttk.Frame(container, style="Card.TFrame", padding=12)
            folder_card.pack(fill=tk.X, pady=(0, 10))

            ttk.Label(folder_card, text="Thư mục mục tiêu:", style="Card.TLabel").pack(side=tk.LEFT, padx=(0, 8))
            self.dir_entry = ttk.Entry(folder_card, textvariable=self.dir_var)
            self.dir_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))

            self.btn_browse = ttk.Button(
                folder_card,
                text="Chọn thư mục",
                style="Secondary.TButton",
                command=self.on_select_folder,
            )
            self.btn_browse.pack(side=tk.LEFT, padx=(0, 6))

            self.btn_open_dir = ttk.Button(
                folder_card,
                text="Mở thư mục",
                style="Secondary.TButton",
                command=self.on_open_folder,
            )
            self.btn_open_dir.pack(side=tk.LEFT)

            # Thanh nút thao tác & bộ lọc
            action_bar = ttk.Frame(container)
            action_bar.pack(fill=tk.X, pady=(0, 10))

            self.btn_dry_run = ttk.Button(
                action_bar,
                text="Chạy thử",
                style="DryRun.TButton",
                command=self.on_dry_run,
            )
            self.btn_dry_run.pack(side=tk.LEFT, padx=(0, 8))

            self.btn_execute = ttk.Button(
                action_bar,
                text="Dọn dẹp ngay",
                style="Execute.TButton",
                command=self.on_execute,
            )
            self.btn_execute.pack(side=tk.LEFT, padx=(0, 8))

            self.btn_open_log = ttk.Button(
                action_bar,
                text="Xem log.txt",
                style="Secondary.TButton",
                command=self.on_open_log,
            )
            self.btn_open_log.pack(side=tk.LEFT)

            # Bộ lọc danh mục bên phải
            filter_frame = ttk.Frame(action_bar)
            filter_frame.pack(side=tk.RIGHT)
            ttk.Label(filter_frame, text="Lọc danh mục:").pack(side=tk.LEFT, padx=(0, 6))
            self.filter_combo = ttk.Combobox(
                filter_frame,
                textvariable=self.filter_var,
                values=("Tất cả", *ALL_CATEGORY_ORDER),
                state="readonly",
                width=16,
            )
            self.filter_combo.pack(side=tk.LEFT)
            self.filter_combo.bind("<<ComboboxSelected>>", lambda _e: self._refresh_table())

            # Thanh tóm tắt kết quả
            summary_card = ttk.Frame(container, style="Card.TFrame", padding=(12, 8))
            summary_card.pack(fill=tk.X, pady=(0, 10))
            ttk.Label(summary_card, textvariable=self.summary_var, style="Summary.TLabel").pack(anchor=tk.W)

            # Bảng hiển thị kết quả
            table_card = ttk.Frame(container, style="Card.TFrame", padding=6)
            table_card.pack(fill=tk.BOTH, expand=True)

            columns = ("stt", "src_name", "category", "dest_name", "status")
            self.tree = ttk.Treeview(table_card, columns=columns, show="headings", selectmode="browse")

            self.tree.heading("stt", text="#")
            self.tree.heading("src_name", text="Tên file gốc")
            self.tree.heading("category", text="Thư mục đích")
            self.tree.heading("dest_name", text="Tên sau khi chuyển")
            self.tree.heading("status", text="Trạng thái")

            self.tree.column("stt", width=48, minwidth=40, anchor=tk.CENTER, stretch=False)
            self.tree.column("src_name", width=290, minwidth=160, anchor=tk.W)
            self.tree.column("category", width=130, minwidth=100, anchor=tk.CENTER, stretch=False)
            self.tree.column("dest_name", width=290, minwidth=160, anchor=tk.W)
            self.tree.column("status", width=165, minwidth=120, anchor=tk.CENTER, stretch=False)

            self.tree.tag_configure("dry_run_even", background="#FFFFFF")
            self.tree.tag_configure("dry_run_odd", background="#F8FAFC")
            self.tree.tag_configure("moved", background="#ECFDF5", foreground="#065F46")
            self.tree.tag_configure("renamed", background="#FEF3C7", foreground="#92400E")
            self.tree.tag_configure("error", background="#FEE2E2", foreground="#991B1B")

            v_scroll = ttk.Scrollbar(table_card, orient=tk.VERTICAL, command=self.tree.yview)
            h_scroll = ttk.Scrollbar(table_card, orient=tk.HORIZONTAL, command=self.tree.xview)
            self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

            self.tree.grid(row=0, column=0, sticky="nsew")
            v_scroll.grid(row=0, column=1, sticky="ns")
            h_scroll.grid(row=1, column=0, sticky="ew")
            table_card.rowconfigure(0, weight=1)
            table_card.columnconfigure(0, weight=1)

            # Thanh trạng thái dưới cùng
            status_bar = ttk.Frame(container, padding=(0, 8, 0, 0))
            status_bar.pack(fill=tk.X)
            ttk.Label(status_bar, textvariable=self.status_var, style="Subtitle.TLabel").pack(side=tk.LEFT)

        def _get_target_paths(self) -> tuple[Path, Path] | None:
            raw_path = self.dir_var.get().strip()
            if not raw_path:
                messagebox.showwarning("Thiếu đường dẫn", "Vui lòng chọn thư mục cần dọn dẹp.")
                return None
            target_dir = Path(raw_path).expanduser()
            if not target_dir.exists() or not target_dir.is_dir():
                messagebox.showerror("Thư mục không hợp lệ", f"Không tìm thấy thư mục:\n{target_dir}")
                return None
            resolved_dir = target_dir.resolve()
            log_path = self.custom_log.expanduser().resolve() if self.custom_log else (resolved_dir / "log.txt")
            return resolved_dir, log_path

        def _set_busy(self, busy: bool, message: str = "") -> None:
            self.is_busy = busy
            state = tk.DISABLED if busy else tk.NORMAL
            for btn in (self.btn_browse, self.btn_open_dir, self.btn_dry_run, self.btn_execute, self.btn_open_log):
                btn.configure(state=state)
            self.dir_entry.configure(state=tk.DISABLED if busy else tk.NORMAL)
            if message:
                self.status_var.set(message)

        def on_select_folder(self) -> None:
            current = self.dir_var.get().strip()
            initial = current if current and Path(current).is_dir() else str(get_downloads_dir())
            selected = filedialog.askdirectory(
                initialdir=initial,
                title="Chọn thư mục cần dọn dẹp và phân loại",
            )
            if selected:
                self.dir_var.set(str(Path(selected)))
                self.status_var.set("Đã đổi thư mục. Nhấn 'Chạy thử' để xem trước danh sách file.")

        def on_open_folder(self) -> None:
            paths = self._get_target_paths()
            if not paths:
                return
            try:
                open_path_in_os(paths[0])
            except Exception as exc:
                messagebox.showerror("Lỗi", f"Không thể mở thư mục:\n{exc}")

        def on_open_log(self) -> None:
            paths = self._get_target_paths()
            if not paths:
                return
            log_path = paths[1]
            if not log_path.exists():
                messagebox.showinfo(
                    "Chưa có file log",
                    f"Chưa tìm thấy file lịch sử tại:\n{log_path}\n\nFile log.txt sẽ được tạo sau lần 'Dọn dẹp ngay' có file di chuyển.",
                )
                return
            try:
                open_path_in_os(log_path)
            except Exception as exc:
                messagebox.showerror("Lỗi", f"Không thể mở file log:\n{exc}")

        def on_dry_run(self) -> None:
            if self.is_busy:
                return
            paths = self._get_target_paths()
            if not paths:
                return
            target_dir, log_path = paths
            self._start_worker(target_dir, log_path, dry_run=True)

        def on_execute(self) -> None:
            if self.is_busy:
                return
            paths = self._get_target_paths()
            if not paths:
                return
            target_dir, log_path = paths

            try:
                plan, skipped = scan_downloads(target_dir, self.self_paths, log_path)
            except PermissionError as exc:
                messagebox.showerror("Không có quyền truy cập", f"Không thể đọc thư mục:\n{exc}")
                return
            except OSError as exc:
                messagebox.showerror("Lỗi đọc thư mục", f"Đã xảy ra lỗi khi quét thư mục:\n{exc}")
                return

            if not plan:
                empty_res = RunResult(
                    dry_run=False,
                    downloads_dir=target_dir,
                    log_path=log_path,
                    skipped=skipped,
                )
                self._apply_result(empty_res)
                messagebox.showinfo(
                    "Thư mục đã gọn gàng",
                    "Không có file nào cần di chuyển trong thư mục đã chọn.",
                )
                return

            rename_preview = sum(1 for src, dest, _ in plan if dest.name != src.name)
            confirm_text = (
                f"Bạn có chắc chắn muốn dọn dẹp thư mục:\n{target_dir}\n\n"
                f"• Số file sẽ di chuyển: {len(plan)}\n"
                f"• Số file tự động đổi tên tránh trùng: {rename_preview}\n"
                f"• Số mục bỏ qua (thư mục, file đang tải, hệ thống): {len(skipped)}\n\n"
                f"Lịch sử sẽ được ghi vào: {log_path}"
            )
            if not messagebox.askyesno("Xác nhận dọn dẹp ngay", confirm_text):
                return

            self._start_worker(target_dir, log_path, dry_run=False, precomputed=(plan, skipped))

        def _start_worker(
            self,
            target_dir: Path,
            log_path: Path,
            dry_run: bool,
            precomputed: tuple[list[tuple[Path, Path, str]], list[tuple[Path, str]]] | None = None,
        ) -> None:
            label = "Đang chạy thử (quét thư mục)..." if dry_run else "Đang phân loại và di chuyển file..."
            self._set_busy(True, label)

            def worker() -> None:
                try:
                    if precomputed is None:
                        plan, skipped = scan_downloads(target_dir, self.self_paths, log_path)
                    else:
                        plan, skipped = precomputed
                    result = run_organization(
                        plan=plan,
                        skipped=skipped,
                        downloads_dir=target_dir,
                        log_path=log_path,
                        dry_run=dry_run,
                    )
                    self.root.after(0, lambda: self._on_worker_done(result))
                except Exception as exc:
                    err = str(exc)
                    self.root.after(0, lambda: self._on_worker_error(err))

            threading.Thread(target=worker, daemon=True).start()

        def _on_worker_error(self, err_msg: str) -> None:
            self._set_busy(False, f"Lỗi: {err_msg}")
            messagebox.showerror("Đã xảy ra lỗi", err_msg)

        def _on_worker_done(self, result: RunResult) -> None:
            self._set_busy(False)
            self._apply_result(result)
            if not result.dry_run:
                if result.errors:
                    messagebox.showwarning(
                        "Hoàn tất kèm lỗi",
                        f"Đã di chuyển {result.moved_count}/{len(result.items)} file.\n"
                        f"Có {len(result.errors)} file gặp lỗi (xem chi tiết trong bảng).",
                    )
                else:
                    messagebox.showinfo(
                        "Dọn dẹp hoàn tất",
                        f"Đã phân loại thành công {result.moved_count} file!\n"
                        f"Đổi tên tránh trùng: {result.renamed_count} file.\n"
                        f"Lịch sử đã được ghi vào:\n{result.log_path}",
                    )

        def _apply_result(self, result: RunResult) -> None:
            self.last_result = result
            self.filter_var.set("Tất cả")
            self._refresh_table()

            cat_parts = [
                f"{cat}: {result.category_counts[cat]}"
                for cat in ALL_CATEGORY_ORDER
                if result.category_counts.get(cat, 0) > 0
            ]
            cat_text = " | ".join(cat_parts) if cat_parts else "Không có file cần di chuyển"

            if result.dry_run:
                self.summary_var.set(
                    f"[CHẠY THỬ] Dự kiến: {len(result.items)} file  •  "
                    f"Đổi tên tránh trùng: {result.renamed_count}  •  "
                    f"Bỏ qua: {len(result.skipped)}   ||   {cat_text}"
                )
                self.status_var.set(
                    f"Hoàn tất chạy thử lúc {datetime.now().strftime('%H:%M:%S')} — Không có dữ liệu nào bị thay đổi."
                )
            else:
                self.summary_var.set(
                    f"[DỌN DẸP XONG] Đã chuyển: {result.moved_count}/{len(result.items)} file  •  "
                    f"Đổi tên: {result.renamed_count}  •  "
                    f"Bỏ qua: {len(result.skipped)}  •  "
                    f"Lỗi: {len(result.errors)}   ||   {cat_text}"
                )
                log_note = f"Đã ghi log vào {result.log_path}" if result.log_written else "Không phát sinh log mới"
                if result.log_error:
                    log_note = f"Cảnh báo lỗi ghi log: {result.log_error}"
                self.status_var.set(f"Hoàn tất lúc {datetime.now().strftime('%H:%M:%S')} — {log_note}")

        def _refresh_table(self) -> None:
            for row_id in self.tree.get_children():
                self.tree.delete(row_id)

            if self.last_result is None:
                return

            selected_cat = self.filter_var.get()
            items = self.last_result.items
            if selected_cat != "Tất cả":
                items = [item for item in items if item.category == selected_cat]

            for idx, item in enumerate(items, start=1):
                if item.status == "error":
                    tag = "error"
                elif item.renamed:
                    tag = "renamed"
                elif item.status == "moved":
                    tag = "moved"
                else:
                    tag = "dry_run_even" if idx % 2 == 0 else "dry_run_odd"

                self.tree.insert(
                    "",
                    tk.END,
                    values=(idx, item.src.name, item.category, item.dest.name, item.message),
                    tags=(tag,),
                )

    root = tk.Tk()
    DownloadsOrganizerGUI(root)
    root.mainloop()
    return 0


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Tự động dọn dẹp và phân loại thư mục Downloads (hỗ trợ cả GUI và CLI)."
    )
    mode_group = parser.add_mutually_exclusive_group()
    mode_group.add_argument(
        "--dry-run",
        action="store_true",
        help="Chạy thử ở chế độ dòng lệnh (không mở GUI, không thay đổi file).",
    )
    mode_group.add_argument(
        "--execute",
        action="store_true",
        help="Chạy thật ở chế độ dòng lệnh (không mở GUI, dùng cho tự động hóa / Task Scheduler).",
    )
    mode_group.add_argument(
        "--cli",
        action="store_true",
        help="Mở menu hỏi đáp trên dòng lệnh thay vì giao diện đồ họa.",
    )
    parser.add_argument(
        "--path",
        type=Path,
        default=None,
        help="Đường dẫn thư mục tùy chọn (mặc định tự động nhận diện thư mục Downloads).",
    )
    parser.add_argument(
        "--log",
        type=Path,
        default=None,
        help="Đường dẫn file log (mặc định: <Downloads>/log.txt).",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if args.dry_run or args.execute or args.cli:
        return run_cli(args)
    return launch_gui(initial_dir=args.path, custom_log=args.log)


if __name__ == "__main__":
    sys.exit(main())
