import os
import re
import shutil
import tempfile
import uuid
from typing import Dict, List, Optional, Tuple

try:
    import openpyxl
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

try:
    import pythoncom
    import win32com.client
    WIN32COM_AVAILABLE = True
except ImportError:
    WIN32COM_AVAILABLE = False


EXCEL_EXTENSIONS = {".xlsx", ".xls", ".xlsm"}
_INVALID_FILENAME_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def is_excel_file(filepath: str) -> bool:
    """Kiểm tra file có phải định dạng Excel được hỗ trợ hay không."""
    if not filepath:
        return False
    ext = os.path.splitext(filepath)[1].lower()
    return ext in EXCEL_EXTENSIONS


def sanitize_filename_part(name: str, max_len: int = 70, default: str = "Sheet") -> str:
    """Làm sạch tên file/sheet để hợp lệ với hệ thống tệp Windows."""
    cleaned = _INVALID_FILENAME_CHARS_RE.sub("_", str(name or ""))
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" .")
    if not cleaned:
        cleaned = default
    if len(cleaned) > max_len:
        cleaned = cleaned[:max_len].rstrip(" .")
    return cleaned or default


def get_excel_sheet_names(filepath: str) -> List[str]:
    """Lấy danh sách tên sheet của file Excel (.xlsx, .xlsm, .xls)."""
    if not filepath or not os.path.isfile(filepath):
        return []

    ext = os.path.splitext(filepath)[1].lower()
    if ext not in EXCEL_EXTENSIONS:
        return []

    # Ưu tiên openpyxl cho .xlsx/.xlsm vì tốc độ rất nhanh và không cần mở Excel
    if ext in {".xlsx", ".xlsm"} and OPENPYXL_AVAILABLE:
        wb = None
        try:
            wb = openpyxl.load_workbook(filepath, read_only=True)
            return list(wb.sheetnames)
        except Exception:
            pass
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

    # Fallback sang Excel COM (hỗ trợ cả .xls và file đặc biệt)
    if WIN32COM_AVAILABLE:
        excel = None
        wb = None
        com_initialized = False
        try:
            pythoncom.CoInitialize()
            com_initialized = True
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            wb = excel.Workbooks.Open(Filename=os.path.abspath(filepath), ReadOnly=True, UpdateLinks=0)
            return [str(sheet.Name) for sheet in wb.Sheets]
        except Exception:
            pass
        finally:
            if wb is not None:
                try:
                    wb.Close(False)
                except Exception:
                    pass
                del wb
            if excel is not None:
                try:
                    excel.Quit()
                except Exception:
                    pass
                del excel
            if com_initialized:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    return []


def get_excel_sheet_count(filepath: str) -> int:
    """Trả về số lượng sheet trong file Excel (tối thiểu 1)."""
    names = get_excel_sheet_names(filepath)
    return max(1, len(names)) if names else 1


def _build_output_paths(filepath: str, sheet_names: List[str], output_dir: str) -> List[Tuple[str, str]]:
    """Tạo danh sách (sheet_name, output_filepath) không trùng lặp."""
    orig_stem = sanitize_filename_part(os.path.splitext(os.path.basename(filepath))[0], max_len=65, default="Excel")
    used_names = set()
    mappings: List[Tuple[str, str]] = []

    for idx, sheet_name in enumerate(sheet_names, start=1):
        base_sheet = sanitize_filename_part(sheet_name, max_len=55, default=f"Sheet{idx}")
        candidate = base_sheet
        dup = 2
        while candidate.lower() in used_names:
            candidate = f"{base_sheet} ({dup})"
            dup += 1
        used_names.add(candidate.lower())

        out_name = f"{orig_stem} - {candidate}.xlsx"
        mappings.append((sheet_name, os.path.join(output_dir, out_name)))

    return mappings


def _split_via_excel_com(abs_path: str, output_dir: str) -> Tuple[bool, List[Dict], str]:
    """Tách từng sheet bằng Microsoft Excel COM Automation để giữ nguyên 100% định dạng, biểu đồ và PageSetup."""
    if not WIN32COM_AVAILABLE:
        return False, [], "win32com không khả dụng"

    excel = None
    wb = None
    com_initialized = False
    try:
        pythoncom.CoInitialize()
        com_initialized = True
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        try:
            excel.ScreenUpdating = False
            excel.AskToUpdateLinks = False
        except Exception:
            pass

        wb = excel.Workbooks.Open(Filename=abs_path, ReadOnly=True, UpdateLinks=0)
        sheet_names = [str(wb.Sheets(i).Name) for i in range(1, wb.Sheets.Count + 1)]
        total = len(sheet_names)
        if total <= 1:
            return False, [], "File Excel chỉ có 1 sheet, không cần tách."

        mappings = _build_output_paths(abs_path, sheet_names, output_dir)
        results: List[Dict] = []

        for idx, (sheet_name, out_path) in enumerate(mappings, start=1):
            ws = wb.Sheets(idx)
            # Đảm bảo sheet hiển thị trước khi copy sang workbook mới (tránh lỗi với sheet ẩn)
            try:
                if ws.Visible != -1:  # xlSheetVisible = -1
                    ws.Visible = -1
            except Exception:
                pass

            new_wb = None
            try:
                ws.Copy()
                new_wb = excel.ActiveWorkbook
                try:
                    new_wb.Sheets(1).Visible = -1
                except Exception:
                    pass
                # FileFormat=51 -> xlOpenXMLWorkbook (.xlsx)
                new_wb.SaveAs(os.path.abspath(out_path), FileFormat=51)
            finally:
                if new_wb is not None:
                    try:
                        new_wb.Close(False)
                    except Exception:
                        pass
                    del new_wb

            results.append({
                "filepath": out_path,
                "sheet_name": sheet_name,
                "index": idx,
                "total": total,
            })

        return True, results, f"Đã tách thành công {total} sheet bằng Excel."
    except Exception as e:
        return False, [], f"Lỗi Excel COM: {e}"
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass
            del wb
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
            del excel
        if com_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass


def _split_via_openpyxl(abs_path: str, output_dir: str) -> Tuple[bool, List[Dict], str]:
    """Tách từng sheet bằng openpyxl (hỗ trợ .xlsx/.xlsm khi không có Excel COM)."""
    if not OPENPYXL_AVAILABLE:
        return False, [], "Thư viện openpyxl không khả dụng"

    ext = os.path.splitext(abs_path)[1].lower()
    if ext not in {".xlsx", ".xlsm"}:
        return False, [], f"Định dạng {ext} cần Microsoft Excel để tách sheet."

    wb_ro = None
    wb_cached = None
    try:
        wb_ro = openpyxl.load_workbook(abs_path, read_only=True)
        sheet_names = list(wb_ro.sheetnames)
        wb_ro.close()
        wb_ro = None

        total = len(sheet_names)
        if total <= 1:
            return False, [], "File Excel chỉ có 1 sheet, không cần tách."

        # Đọc sẵn giá trị đã tính (cached value) để giữ giá trị nếu có công thức tham chiếu chéo giữa các sheet
        cached_values: Dict[str, Dict[str, object]] = {}
        try:
            wb_cached = openpyxl.load_workbook(abs_path, data_only=True, read_only=True)
            for sname in sheet_names:
                if sname in wb_cached.sheetnames:
                    ws_c = wb_cached[sname]
                    sheet_cache = {}
                    for row in ws_c.iter_rows():
                        for cell in row:
                            if cell.value is not None:
                                sheet_cache[cell.coordinate] = cell.value
                    cached_values[sname] = sheet_cache
            wb_cached.close()
            wb_cached = None
        except Exception:
            cached_values = {}

        mappings = _build_output_paths(abs_path, sheet_names, output_dir)
        results: List[Dict] = []

        for idx, (sheet_name, out_path) in enumerate(mappings, start=1):
            wb = openpyxl.load_workbook(abs_path)
            try:
                target_ws = wb[sheet_name]
                sheet_cache = cached_values.get(sheet_name, {})

                # Thay thế công thức tham chiếu sang sheet khác bằng giá trị đã lưu để tránh lỗi #REF!
                if sheet_cache:
                    for row in target_ws.iter_rows():
                        for cell in row:
                            val = cell.value
                            if isinstance(val, str) and val.startswith("=") and "!" in val:
                                if cell.coordinate in sheet_cache:
                                    cell.value = sheet_cache[cell.coordinate]

                for other_name in list(wb.sheetnames):
                    if other_name != sheet_name:
                        del wb[other_name]

                # Dọn defined names trỏ tới sheet đã bị xóa (giữ lại defined names cục bộ của sheet hiện tại)
                try:
                    for dn_name in list(wb.defined_names.keys()):
                        dn = wb.defined_names[dn_name]
                        attr_text = getattr(dn, "attr_text", "") or ""
                        if "!" in attr_text and sheet_name not in attr_text:
                            del wb.defined_names[dn_name]
                except Exception:
                    pass

                target_ws.sheet_state = "visible"
                wb.active = 0
                wb.save(out_path)
            finally:
                wb.close()

            results.append({
                "filepath": out_path,
                "sheet_name": sheet_name,
                "index": idx,
                "total": total,
            })

        return True, results, f"Đã tách thành công {total} sheet bằng openpyxl."
    except Exception as e:
        return False, [], f"Lỗi khi tách sheet bằng openpyxl: {e}"
    finally:
        if wb_ro is not None:
            try:
                wb_ro.close()
            except Exception:
                pass
        if wb_cached is not None:
            try:
                wb_cached.close()
            except Exception:
                pass


def split_excel_sheets(filepath: str, output_dir: Optional[str] = None) -> Tuple[bool, List[Dict], str]:
    """
    Tách 1 file Excel nhiều sheet thành các file Excel riêng biệt (mỗi file 1 sheet).
    Trả về (success, list_of_sheet_dicts, message).
    """
    if not filepath or not os.path.isfile(filepath):
        return False, [], f"File không tồn tại: {filepath}"

    if not is_excel_file(filepath):
        return False, [], "File được chọn không phải định dạng Excel (.xlsx, .xls, .xlsm)."

    abs_path = os.path.abspath(filepath)
    created_temp_dir = False
    if not output_dir:
        output_dir = os.path.join(tempfile.gettempdir(), "pyprint_split_sheets", uuid.uuid4().hex[:10])
        created_temp_dir = True
    os.makedirs(output_dir, exist_ok=True)

    # Ưu tiên Excel COM (bảo toàn 100% chart, format, công thức, PageSetup, hỗ trợ cả .xls)
    ok, results, msg = _split_via_excel_com(abs_path, output_dir)
    if ok:
        return True, results, msg

    # Nếu không có/lỗi COM và là .xlsx/.xlsm thì fallback sang openpyxl
    ext = os.path.splitext(abs_path)[1].lower()
    if ext in {".xlsx", ".xlsm"} and "chỉ có 1 sheet" not in msg.lower():
        ok_py, results_py, msg_py = _split_via_openpyxl(abs_path, output_dir)
        if ok_py:
            return True, results_py, msg_py
        msg = msg_py

    if created_temp_dir and os.path.isdir(output_dir):
        try:
            shutil.rmtree(output_dir, ignore_errors=True)
        except Exception:
            pass

    return False, [], msg
