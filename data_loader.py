"""
data_loader.py
Load và parse SO_TAY_KTV.xlsx và Chinh_sach_moi.xlsx bằng openpyxl.

Cơ chế tự động reload:
  - get_file_mtime()      : mtime của SO_TAY_KTV.xlsx  (dùng cho DATA chính).
  - get_csm_mtime()       : mtime của Chinh_sach_moi.xlsx.
  - get_combined_mtime()  : max của cả 2 — dùng để watch cả 2 file cùng lúc.
  - load_data(mtime)      : cache theo mtime SO_TAY_KTV.xlsx.
  - load_chinh_sach_moi(mtime): cache theo mtime Chinh_sach_moi.xlsx.
"""

import os
import openpyxl
import streamlit as st

_BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ── Đường dẫn SO_TAY_KTV.xlsx ────────────────────────────────────────────────
_SOTAY_PATHS = (
    os.path.join(_BASE_DIR, "SO_TAY_KTV.xlsx"),
    os.path.join(_BASE_DIR, "tailieu", "SO_TAY_KTV.xlsx"),
)

# ── Đường dẫn Chinh_sach_moi.xlsx ────────────────────────────────────────────
# Đặt file vào cùng thư mục tailieu/ hoặc thư mục gốc.
_CSM_PATHS = (
    os.path.join(_BASE_DIR, "Chinh_sach_moi.xlsx"),
    os.path.join(_BASE_DIR, "tailieu", "Chinh_sach_moi.xlsx"),
)

_REQUIRED_COLS = frozenset({"ten", "buoc"})
_DEFAULT_FOLDER = "Quy trình"
_DEFAULT_CSM_FOLDER = "Chính sách mới"


# ── Helpers tìm file ──────────────────────────────────────────────────────────

def _find_sotay() -> str:
    for path in _SOTAY_PATHS:
        if os.path.isfile(path):
            return path
    raise FileNotFoundError(f"Không tìm thấy SO_TAY_KTV.xlsx trong: {_SOTAY_PATHS}")


def _find_csm() -> str | None:
    """Trả về đường dẫn Chinh_sach_moi.xlsx, hoặc None nếu chưa có file."""
    for path in _CSM_PATHS:
        if os.path.isfile(path):
            return path
    return None


# ── mtime helpers ─────────────────────────────────────────────────────────────

def get_file_mtime() -> float:
    """mtime của SO_TAY_KTV.xlsx. Trả về 0.0 nếu không tìm thấy."""
    try:
        return os.path.getmtime(_find_sotay())
    except FileNotFoundError:
        return 0.0


def get_csm_mtime() -> float:
    """mtime của Chinh_sach_moi.xlsx. Trả về 0.0 nếu chưa có file."""
    path = _find_csm()
    return os.path.getmtime(path) if path else 0.0


def get_combined_mtime() -> float:
    """max(mtime SO_TAY, mtime CSM) — dùng để watch cả 2 file cùng lúc."""
    return max(get_file_mtime(), get_csm_mtime())


# ── Parse chung: đọc 1 worksheet → list[dict] ────────────────────────────────

def _parse_worksheet(ws, default_folder: str) -> list[dict]:
    """
    Đọc worksheet có header row, trả về list[dict(ten, buoc, folder)].
    Chấp nhận tên cột linh hoạt (không phân biệt hoa/thường, strip khoảng trắng):
      - Cột tiêu đề : 'ten'
      - Cột nội dung: 'buoc' hoặc 'nội dung' hoặc 'noi dung'
      - Cột folder  : 'folder' hoặc 'foder' (typo trong file gốc)
    """
    raw_headers = [
        str(cell.value).strip() if cell.value is not None else ""
        for cell in next(ws.iter_rows(max_row=1))
    ]
    headers = [h.lower() for h in raw_headers]

    # Tìm index cột tiêu đề — chấp nhận 'ten' hoặc 'tên' (có dấu)
    ten_idx: int | None = None
    for candidate in ("ten", "tên"):
        if candidate in headers:
            ten_idx = headers.index(candidate)
            break

    # Tìm index cột nội dung — chấp nhận nhiều biến thể tên cột
    buoc_idx: int | None = None
    for candidate in ("buoc", "nội dung", "noi dung", "noidung", "nộidung"):
        if candidate in headers:
            buoc_idx = headers.index(candidate)
            break

    if ten_idx is None or buoc_idx is None:
        raise ValueError(
            f"Thiếu cột bắt buộc. Headers tìm thấy: {raw_headers}. "
            "Cần cột 'ten' và ('buoc' hoặc 'Nội Dung')."
        )

    # Tìm index cột folder (chấp nhận typo 'foder')
    folder_idx: int | None = None
    for candidate in ("folder", "foder"):
        if candidate in headers:
            folder_idx = headers.index(candidate)
            break

    def _val(row, idx: int) -> str:
        try:
            v = row[idx].value
        except IndexError:
            return ""
        return str(v).strip() if v is not None else ""

    rows = []
    for row in ws.iter_rows(min_row=2):
        ten  = _val(row, ten_idx)
        buoc = _val(row, buoc_idx)
        if not ten and not buoc:
            continue
        folder = (_val(row, folder_idx) if folder_idx is not None else "") or default_folder
        rows.append({"ten": ten, "buoc": buoc, "folder": folder})

    return rows


# ── Load SO_TAY_KTV.xlsx ──────────────────────────────────────────────────────

@st.cache_data(show_spinner="⏳ Đang tải dữ liệu...")
def load_data(_file_mtime: float) -> list[dict]:
    """
    Đọc SO_TAY_KTV.xlsx → list[dict(ten, buoc, folder)].
    Cache theo _file_mtime; tự làm mới khi file thay đổi.
    """
    file_path = _find_sotay()
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    try:
        rows = _parse_worksheet(wb.active, _DEFAULT_FOLDER)
    finally:
        wb.close()
    return rows


# ── Load Chinh_sach_moi.xlsx ──────────────────────────────────────────────────

@st.cache_data(show_spinner="⏳ Đang tải chính sách mới...")
def load_chinh_sach_moi(_file_mtime: float) -> list[dict]:
    """
    Đọc Chinh_sach_moi.xlsx → list[dict(ten, buoc, folder)].
    Cache theo _file_mtime; tự làm mới khi file thay đổi.
    Trả về list rỗng nếu file chưa tồn tại.
    """
    path = _find_csm()
    if path is None:
        return []
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        rows = _parse_worksheet(wb.active, _DEFAULT_CSM_FOLDER)
    finally:
        wb.close()
    return rows