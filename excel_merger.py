import datetime
import io
import os
import re
import shutil
import tempfile
import uuid
from copy import copy
from typing import Dict, List, Optional, Sequence, Set, Tuple, Union

from excel_splitter import (
    EXCEL_EXTENSIONS,
    OPENPYXL_AVAILABLE,
    WIN32COM_AVAILABLE,
    get_excel_sheet_names,
    is_excel_file,
    sanitize_filename_part,
)

if OPENPYXL_AVAILABLE:
    import openpyxl
    from openpyxl.drawing.image import Image as OpenpyxlImage
    from openpyxl.utils import get_column_letter

if WIN32COM_AVAILABLE:
    import pythoncom
    import win32com.client


_INVALID_SHEET_CHARS_RE = re.compile(r'[:\\/?*\[\]\x00-\x1f]')
_MAX_SHEET_NAME_LEN = 31


def sanitize_sheet_name(name: str, used_lower: Optional[Set[str]] = None, fallback: str = "Sheet") -> str:
    """
    Làm sạch và đảm bảo tên sheet hợp lệ với Microsoft Excel:
    - Tối đa 31 ký tự.
    - Không chứa ký tự : \\ / ? * [ ] và dấu nháy đơn ở đầu/cuối.
    - Không trùng tên 'History' (tên dành riêng của Excel).
    - Đảm bảo không trùng (không phân biệt hoa/thường) với tập used_lower.
    """
    cleaned = _INVALID_SHEET_CHARS_RE.sub("_", str(name or ""))
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" '")
    if not cleaned or cleaned.lower() == "history":
        cleaned = fallback

    base = cleaned[:_MAX_SHEET_NAME_LEN].rstrip(" '") or fallback
    if base.lower() == "history":
        base = fallback

    if used_lower is None:
        return base

    candidate = base
    dup = 2
    while candidate.lower() in used_lower or candidate.lower() == "history":
        suffix = f" ({dup})"
        max_base = _MAX_SHEET_NAME_LEN - len(suffix)
        trimmed = base[:max_base].rstrip(" '") or fallback[:max_base]
        candidate = f"{trimmed}{suffix}"
        dup += 1

    used_lower.add(candidate.lower())
    return candidate


def inspect_excel_source(filepath: str) -> Dict:
    """Đọc thông tin cơ bản (tên file, danh sách sheet) của 1 file Excel."""
    abs_path = os.path.abspath(filepath)
    sheet_names = get_excel_sheet_names(abs_path)
    if not sheet_names:
        sheet_names = ["Sheet1"]
    return {
        "filepath": abs_path,
        "filename": os.path.basename(abs_path),
        "sheet_names": sheet_names,
        "sheet_count": len(sheet_names),
    }


def suggest_merged_filename(filepaths: Sequence[str]) -> str:
    """Gợi ý tên file gộp thông minh dựa trên danh sách file nguồn."""
    if not filepaths:
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M")
        return f"Gop_Sheets_{ts}.xlsx"

    stems = [os.path.splitext(os.path.basename(p))[0] for p in filepaths if p]
    # Nếu các file được tách theo dạng "<Prefix> - <Sheet>" -> dùng "<Prefix> - Gop_Sheets.xlsx"
    prefixes = []
    for s in stems:
        if " - " in s:
            prefixes.append(s.split(" - ", 1)[0].strip())
    if prefixes and len(prefixes) == len(stems) and len({p.lower() for p in prefixes}) == 1 and prefixes[0]:
        safe_prefix = sanitize_filename_part(prefixes[0], max_len=55, default="Excel")
        return f"{safe_prefix} - Gop_Sheets.xlsx"

    if stems:
        first_stem = sanitize_filename_part(stems[0], max_len=40, default="Excel")
        return f"{first_stem}_va_{len(stems) - 1}_file_Gop.xlsx" if len(stems) > 1 else f"{first_stem}_Gop.xlsx"

    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    return f"Gop_Sheets_{ts}.xlsx"


def _normalize_sources(
    sources: Sequence[Union[str, Dict]],
    naming_mode: str = "sheet_name",
) -> Tuple[List[Dict], List[str], str]:
    """
    Chuẩn hóa danh sách nguồn gộp thành danh sách item có đầy đủ đường dẫn và tên sheet đích duy nhất.
    Trả về (normalized_items, planned_all_sheet_names, error_msg).
    """
    if not sources or len(sources) < 2:
        return [], [], "Cần ít nhất 2 file Excel để gộp thành 1 file nhiều sheet."

    normalized: List[Dict] = []
    used_lower: Set[str] = set()
    planned_all_names: List[str] = []

    for src in sources:
        if isinstance(src, str):
            fp = src
            custom_sheet_names = None
        else:
            fp = src.get("filepath", "")
            custom_sheet_names = src.get("target_sheet_names")
            if custom_sheet_names is None and src.get("target_sheet_name"):
                custom_sheet_names = [src.get("target_sheet_name")]

        if not fp or not os.path.isfile(fp):
            return [], [], f"File không tồn tại: {fp}"
        if not is_excel_file(fp):
            return [], [], f"File không phải định dạng Excel (.xlsx, .xls, .xlsm): {os.path.basename(fp)}"

        abs_fp = os.path.abspath(fp)
        orig_sheets = get_excel_sheet_names(abs_fp)
        if not orig_sheets:
            orig_sheets = ["Sheet1"]

        stem = os.path.splitext(os.path.basename(abs_fp))[0]
        target_names: List[str] = []

        for idx, orig_name in enumerate(orig_sheets):
            if custom_sheet_names and idx < len(custom_sheet_names) and str(custom_sheet_names[idx]).strip():
                raw_target = str(custom_sheet_names[idx]).strip()
            elif naming_mode == "filename":
                raw_target = stem if len(orig_sheets) == 1 else f"{stem}_{orig_name}"
            else:
                raw_target = orig_name

            final_name = sanitize_sheet_name(raw_target, used_lower=used_lower, fallback=f"Sheet{len(planned_all_names) + 1}")
            target_names.append(final_name)
            planned_all_names.append(final_name)

        normalized.append({
            "filepath": abs_fp,
            "filename": os.path.basename(abs_fp),
            "orig_sheet_names": orig_sheets,
            "target_sheet_names": target_names,
        })

    return normalized, planned_all_names, ""


def _resolve_output_destination(
    output_path: Optional[str],
    normalized_sources: List[Dict],
) -> Tuple[str, bool, str]:
    """
    Xác định đường dẫn xuất file cuối cùng và đường dẫn tạm ghi an toàn.
    Trả về (final_output_path, is_temp_dir, temp_dir_if_created).
    """
    if output_path:
        final_path = os.path.abspath(output_path)
        root, ext = os.path.splitext(final_path)
        if ext.lower() != ".xlsx":
            final_path = f"{root}.xlsx" if ext else f"{final_path}.xlsx"
        os.makedirs(os.path.dirname(final_path), exist_ok=True)
        return final_path, False, ""

    temp_dir = os.path.join(tempfile.gettempdir(), "pyprint_merged_sheets", uuid.uuid4().hex[:10])
    os.makedirs(temp_dir, exist_ok=True)
    suggested_name = suggest_merged_filename([s["filepath"] for s in normalized_sources])
    final_path = os.path.join(temp_dir, suggested_name)
    return final_path, True, temp_dir


def _merge_via_excel_com(
    normalized_sources: List[Dict],
    final_output_path: str,
) -> Tuple[bool, List[str], str]:
    """Gộp nhiều file Excel bằng Microsoft Excel COM Automation (bảo toàn 100% format, chart, công thức, PageSetup)."""
    if not WIN32COM_AVAILABLE:
        return False, [], "win32com không khả dụng"

    excel = None
    dest_wb = None
    com_initialized = False
    staging_path = os.path.join(
        tempfile.gettempdir(),
        f"pyprint_merge_stage_{uuid.uuid4().hex[:10]}.xlsx",
    )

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

        dest_wb = excel.Workbooks.Add()
        initial_sheets = [dest_wb.Sheets(i) for i in range(1, dest_wb.Sheets.Count + 1)]
        planned_names: List[str] = []

        for src in normalized_sources:
            src_wb = None
            try:
                src_wb = excel.Workbooks.Open(Filename=src["filepath"], ReadOnly=True, UpdateLinks=0)
                src_count = src_wb.Sheets.Count
                targets = src["target_sheet_names"]

                for i in range(1, src_count + 1):
                    src_ws = src_wb.Sheets(i)
                    try:
                        if src_ws.Visible != -1:
                            src_ws.Visible = -1
                    except Exception:
                        pass

                    last_sheet = dest_wb.Sheets(dest_wb.Sheets.Count)
                    src_ws.Copy(After=last_sheet)
                    copied_ws = dest_wb.Sheets(dest_wb.Sheets.Count)
                    try:
                        copied_ws.Visible = -1
                    except Exception:
                        pass

                    target_name = targets[i - 1] if i - 1 < len(targets) else sanitize_sheet_name(
                        str(src_ws.Name),
                        used_lower={n.lower() for n in planned_names},
                        fallback=f"Sheet{len(planned_names) + 1}",
                    )
                    planned_names.append(target_name)
            finally:
                if src_wb is not None:
                    try:
                        src_wb.Close(False)
                    except Exception:
                        pass
                    del src_wb

        # Xóa các sheet trống mặc định của workbook mới sau khi đã copy xong toàn bộ sheet nguồn
        for init_sh in initial_sheets:
            try:
                if dest_wb.Sheets.Count > len(planned_names):
                    init_sh.Delete()
            except Exception:
                pass

        # Đổi tên theo 2 lượt qua tên tạm để tránh xung đột chéo khi đổi tên theo thứ tự
        temp_prefix = f"__m{uuid.uuid4().hex[:6]}_"
        total_copied = dest_wb.Sheets.Count
        for idx in range(1, total_copied + 1):
            dest_wb.Sheets(idx).Name = f"{temp_prefix}{idx}"

        final_names: List[str] = []
        used_final_lower: Set[str] = set()
        for idx in range(1, total_copied + 1):
            desired = planned_names[idx - 1] if idx - 1 < len(planned_names) else f"Sheet{idx}"
            safe_final = sanitize_sheet_name(desired, used_lower=used_final_lower, fallback=f"Sheet{idx}")
            dest_wb.Sheets(idx).Name = safe_final
            final_names.append(safe_final)

        try:
            dest_wb.Sheets(1).Activate()
        except Exception:
            pass

        # FileFormat=51 -> xlOpenXMLWorkbook (.xlsx)
        dest_wb.SaveAs(os.path.abspath(staging_path), FileFormat=51)
        dest_wb.Close(False)
        dest_wb = None

        os.replace(staging_path, final_output_path)
        return True, final_names, f"Đã gộp thành công {len(final_names)} sheet từ {len(normalized_sources)} file bằng Excel."
    except Exception as e:
        return False, [], f"Lỗi Excel COM khi gộp file: {e}"
    finally:
        if os.path.isfile(staging_path):
            try:
                os.remove(staging_path)
            except Exception:
                pass
        if dest_wb is not None:
            try:
                dest_wb.Close(False)
            except Exception:
                pass
            del dest_wb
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


def _copy_openpyxl_worksheet(src_ws, dest_ws):
    """Sao chép nội dung, định dạng, chiều rộng cột/hàng, ô gộp, PageSetup và hình ảnh giữa 2 workbook openpyxl."""
    # Thuộc tính trang & hiển thị
    try:
        dest_ws.sheet_format.defaultRowHeight = src_ws.sheet_format.defaultRowHeight
        dest_ws.sheet_format.defaultColWidth = src_ws.sheet_format.defaultColWidth
    except Exception:
        pass

    try:
        if src_ws.sheet_properties.tabColor is not None:
            dest_ws.sheet_properties.tabColor = copy(src_ws.sheet_properties.tabColor)
        dest_ws.sheet_properties.pageSetUpPr.fitToPage = src_ws.sheet_properties.pageSetUpPr.fitToPage
    except Exception:
        pass

    try:
        if src_ws.views.sheetView and dest_ws.views.sheetView:
            dest_ws.views.sheetView[0].showGridLines = src_ws.views.sheetView[0].showGridLines
        dest_ws.freeze_panes = src_ws.freeze_panes
    except Exception:
        pass

    # Sao chép từng ô (giá trị, kiểu, style, hyperlink, comment)
    for row in src_ws.iter_rows():
        for src_cell in row:
            dest_cell = dest_ws.cell(row=src_cell.row, column=src_cell.column, value=src_cell.value)
            if src_cell.has_style:
                dest_cell.font = copy(src_cell.font)
                dest_cell.fill = copy(src_cell.fill)
                dest_cell.border = copy(src_cell.border)
                dest_cell.alignment = copy(src_cell.alignment)
                dest_cell.number_format = src_cell.number_format
                dest_cell.protection = copy(src_cell.protection)
            if src_cell.hyperlink is not None:
                try:
                    dest_cell.hyperlink = copy(src_cell.hyperlink)
                except Exception:
                    pass
            if src_cell.comment is not None:
                try:
                    dest_cell.comment = copy(src_cell.comment)
                except Exception:
                    pass

    # Sao chép kích thước hàng & cột
    for r_idx, r_dim in src_ws.row_dimensions.items():
        try:
            d_dim = dest_ws.row_dimensions[r_idx]
            if r_dim.height is not None:
                d_dim.height = r_dim.height
            d_dim.hidden = r_dim.hidden
            d_dim.outlineLevel = r_dim.outlineLevel
        except Exception:
            pass

    for col_key, c_dim in src_ws.column_dimensions.items():
        try:
            d_dim = dest_ws.column_dimensions[col_key]
            if c_dim.width is not None:
                d_dim.width = c_dim.width
            d_dim.hidden = c_dim.hidden
            d_dim.bestFit = c_dim.bestFit
            d_dim.customWidth = c_dim.customWidth
            d_dim.outlineLevel = c_dim.outlineLevel
        except Exception:
            pass

    # Sao chép các vùng ô gộp (merged cells)
    for merged_range in src_ws.merged_cells.ranges:
        try:
            dest_ws.merge_cells(str(merged_range))
        except Exception:
            pass

    # Sao chép cấu hình in (PageSetup, lề, vùng in, tiêu đề lặp lại)
    try:
        dest_ws.page_setup.orientation = src_ws.page_setup.orientation
        dest_ws.page_setup.paperSize = src_ws.page_setup.paperSize
        dest_ws.page_setup.fitToWidth = src_ws.page_setup.fitToWidth
        dest_ws.page_setup.fitToHeight = src_ws.page_setup.fitToHeight
        dest_ws.page_setup.scale = src_ws.page_setup.scale
        dest_ws.page_setup.pageOrder = src_ws.page_setup.pageOrder
        dest_ws.page_margins = copy(src_ws.page_margins)
        dest_ws.print_options = copy(src_ws.print_options)
        if src_ws.print_area:
            dest_ws.print_area = src_ws.print_area
        if src_ws.print_title_rows:
            dest_ws.print_title_rows = src_ws.print_title_rows
        if src_ws.print_title_cols:
            dest_ws.print_title_cols = src_ws.print_title_cols
    except Exception:
        pass

    # Sao chép hình ảnh nhúng (nếu có)
    for img in getattr(src_ws, "_images", []):
        try:
            img_bytes = img._data()
            new_img = OpenpyxlImage(io.BytesIO(img_bytes))
            new_img.width = img.width
            new_img.height = img.height
            new_img.anchor = copy(img.anchor)
            dest_ws.add_image(new_img)
        except Exception:
            pass


def _merge_via_openpyxl(
    normalized_sources: List[Dict],
    final_output_path: str,
) -> Tuple[bool, List[str], str]:
    """Gộp nhiều file Excel .xlsx/.xlsm bằng openpyxl (fallback khi không có Excel COM)."""
    if not OPENPYXL_AVAILABLE:
        return False, [], "Thư viện openpyxl không khả dụng."

    for src in normalized_sources:
        ext = os.path.splitext(src["filepath"])[1].lower()
        if ext not in {".xlsx", ".xlsm"}:
            return False, [], f"Định dạng {ext} cần Microsoft Excel để gộp sheet."

    dest_wb = openpyxl.Workbook()
    default_ws = dest_wb.active
    if default_ws is not None:
        dest_wb.remove(default_ws)
    used_final_lower: Set[str] = set()
    final_names: List[str] = []
    staging_path = os.path.join(
        tempfile.gettempdir(),
        f"pyprint_merge_py_{uuid.uuid4().hex[:10]}.xlsx",
    )

    try:
        for src in normalized_sources:
            src_wb = openpyxl.load_workbook(src["filepath"])
            try:
                targets = src["target_sheet_names"]
                for idx, src_name in enumerate(src_wb.sheetnames):
                    src_ws = src_wb[src_name]
                    desired = targets[idx] if idx < len(targets) else src_name
                    safe_name = sanitize_sheet_name(
                        desired,
                        used_lower=used_final_lower,
                        fallback=f"Sheet{len(final_names) + 1}",
                    )
                    dest_ws = dest_wb.create_sheet(title=safe_name)
                    _copy_openpyxl_worksheet(src_ws, dest_ws)
                    dest_ws.sheet_state = "visible"
                    final_names.append(safe_name)
            finally:
                src_wb.close()

        dest_wb.active = 0
        dest_wb.save(staging_path)
        os.replace(staging_path, final_output_path)
        return True, final_names, f"Đã gộp thành công {len(final_names)} sheet từ {len(normalized_sources)} file bằng openpyxl."
    except Exception as e:
        return False, [], f"Lỗi khi gộp file bằng openpyxl: {e}"
    finally:
        if os.path.isfile(staging_path):
            try:
                os.remove(staging_path)
            except Exception:
                pass
        try:
            dest_wb.close()
        except Exception:
            pass


def merge_excel_files(
    sources: Sequence[Union[str, Dict]],
    output_path: Optional[str] = None,
    naming_mode: str = "sheet_name",
) -> Tuple[bool, Dict, str]:
    """
    Gộp nhiều file Excel (thường mỗi file 1 sheet) thành 1 file Excel nhiều sheet theo đúng thứ tự.

    Args:
        sources: Danh sách đường dẫn file hoặc dict {filepath, target_sheet_name / target_sheet_names} theo đúng thứ tự.
        output_path: Đường dẫn file .xlsx xuất ra (nếu None sẽ tạo trong thư mục tạm).
        naming_mode: 'sheet_name' (giữ tên sheet gốc) hoặc 'filename' (lấy tên file làm tên sheet).

    Returns:
        (success, result_dict, message)
    """
    normalized, planned_names, err = _normalize_sources(sources, naming_mode=naming_mode)
    if err:
        return False, {}, err

    final_output_path, created_temp_dir, temp_dir = _resolve_output_destination(output_path, normalized)

    # Ưu tiên Excel COM để giữ nguyên 100% chart, công thức, format và PageSetup
    ok, final_names, msg = _merge_via_excel_com(normalized, final_output_path)
    if ok:
        actual_names = get_excel_sheet_names(final_output_path)
        if actual_names != planned_names:
            msg = (
                f"Excel chỉ ghi được {len(actual_names)} trong số {len(planned_names)} sheet dự kiến; "
                "đang thử phương án gộp thay thế."
            )
            ok = False

    if not ok:
        all_openpyxl_supported = all(
            os.path.splitext(s["filepath"])[1].lower() in {".xlsx", ".xlsm"}
            for s in normalized
        )
        if all_openpyxl_supported:
            ok_py, names_py, msg_py = _merge_via_openpyxl(normalized, final_output_path)
            if ok_py:
                actual_names = get_excel_sheet_names(final_output_path)
                if actual_names == planned_names:
                    ok, final_names, msg = True, names_py, msg_py
                else:
                    ok = False
                    msg = (
                        f"File sau khi gộp chỉ có {len(actual_names)} trong số "
                        f"{len(planned_names)} sheet dự kiến."
                    )
            else:
                msg = msg_py

    if ok and os.path.isfile(final_output_path):
        return True, {
            "filepath": final_output_path,
            "filename": os.path.basename(final_output_path),
            "sheet_names": final_names,
            "sheet_count": len(final_names),
            "source_count": len(normalized),
            "is_temp": created_temp_dir,
            "temp_dir": temp_dir,
        }, msg

    if created_temp_dir and temp_dir and os.path.isdir(temp_dir):
        shutil.rmtree(temp_dir, ignore_errors=True)

    return False, {}, msg
