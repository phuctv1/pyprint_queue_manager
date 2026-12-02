import copy
import os
import shutil
import tempfile
import uuid
import xml.etree.ElementTree as ET
import zipfile
from typing import Dict, List, Optional, Tuple

from excel_splitter import sanitize_filename_part

try:
    import pypdfium2
    PYPDFIUM_AVAILABLE = True
except ImportError:
    PYPDFIUM_AVAILABLE = False

try:
    import pythoncom
    import win32com.client
    WIN32COM_AVAILABLE = True
except ImportError:
    WIN32COM_AVAILABLE = False

try:
    import docx
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False


WORD_EXTENSIONS = {".docx", ".doc"}
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = f"{{{W_NS}}}"


def is_word_file(filepath: str) -> bool:
    """Kiểm tra file có phải định dạng Word được hỗ trợ hay không."""
    if not filepath:
        return False
    ext = os.path.splitext(filepath)[1].lower()
    return ext in WORD_EXTENSIONS


def _is_truthy_w_val(elem: ET.Element) -> bool:
    val = elem.attrib.get(f"{_W}val") or elem.attrib.get("val") or ""
    return val.lower() not in ("0", "false", "off")


def _count_docx_xml_pages(filepath: str) -> int:
    """Đọc nhanh số trang từ docProps/app.xml và các dấu ngắt trang trong word/document.xml."""
    app_pages = 1
    rendered_breaks = 0
    explicit_breaks = 0

    with zipfile.ZipFile(filepath, "r") as z:
        names = set(z.namelist())
        if "docProps/app.xml" in names:
            try:
                root = ET.fromstring(z.read("docProps/app.xml"))
                for elem in root.iter():
                    if elem.tag.endswith("Pages") and elem.text and elem.text.isdigit():
                        app_pages = max(1, int(elem.text))
                        break
            except Exception:
                pass

        if app_pages <= 1 and "word/document.xml" in names:
            try:
                doc_root = ET.fromstring(z.read("word/document.xml"))
                body = doc_root.find(f"{_W}body")
                if body is not None:
                    children = [ch for ch in body if ch.tag != f"{_W}sectPr"]
                    for idx, child in enumerate(children):
                        # Đếm lastRenderedPageBreak
                        lrpbs = child.findall(f".//{_W}lastRenderedPageBreak")
                        rendered_breaks += len(lrpbs)

                        # Đếm pageBreakBefore (bỏ qua nếu ở phần tử đầu tiên)
                        if idx > 0 and child.tag == f"{_W}p":
                            ppr = child.find(f"{_W}pPr")
                            if ppr is not None:
                                pbb = ppr.find(f"{_W}pageBreakBefore")
                                if pbb is not None and _is_truthy_w_val(pbb):
                                    explicit_breaks += 1

                        # Đếm <w:br w:type="page"/> (bỏ qua nếu nằm ở phần tử cuối cùng không có nội dung sau)
                        for br in child.findall(f".//{_W}br"):
                            br_type = br.attrib.get(f"{_W}type") or br.attrib.get("type") or ""
                            if br_type == "page":
                                if idx < len(children) - 1:
                                    explicit_breaks += 1
            except Exception:
                pass

    return max(1, app_pages, 1 + rendered_breaks, 1 + explicit_breaks)


def get_word_page_count(filepath: str) -> int:
    """Xác định số trang của file Word (.docx hoặc .doc)."""
    if not filepath or not os.path.isfile(filepath):
        return 1

    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".docx":
        try:
            return _count_docx_xml_pages(filepath)
        except Exception:
            return 1

    if ext == ".doc" and WIN32COM_AVAILABLE:
        word = None
        doc = None
        com_initialized = False
        try:
            pythoncom.CoInitialize()
            com_initialized = True
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(
                FileName=os.path.abspath(filepath),
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False,
            )
            pages = int(doc.ComputeStatistics(2))  # wdStatisticPages = 2
            return max(1, pages)
        except Exception:
            pass
        finally:
            if doc is not None:
                try:
                    doc.Close(False)
                except Exception:
                    pass
                del doc
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass
                del word
            if com_initialized:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    return 1


def _split_via_word_com_pdf(
    abs_path: str,
    output_dir: str,
    settings: Optional[Dict] = None,
) -> Tuple[bool, List[Dict], str]:
    """Xuất Word sang PDF bằng Word COM rồi tách từng trang thành file PDF 1 trang qua pypdfium2."""
    if not WIN32COM_AVAILABLE or not PYPDFIUM_AVAILABLE:
        return False, [], "Word COM hoặc pypdfium2 không khả dụng"

    word = None
    doc = None
    com_initialized = False
    temp_full_pdf = os.path.join(output_dir, f"_tmp_export_{uuid.uuid4().hex[:8]}.pdf")

    try:
        pythoncom.CoInitialize()
        com_initialized = True
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        doc = word.Documents.Open(
            FileName=abs_path,
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
        )

        # Áp dụng PageSetup nếu người dùng đã cấu hình Print Settings trước khi tách
        if settings:
            try:
                orient = str(settings.get("orientation", "")).lower()
                if "landscape" in orient:
                    doc.PageSetup.Orientation = 1  # wdOrientLandscape
                elif "portrait" in orient:
                    doc.PageSetup.Orientation = 0  # wdOrientPortrait

                paper = str(settings.get("paper_size", "")).upper()
                if "A4" in paper:
                    doc.PageSetup.PaperSize = 7
                elif "A3" in paper:
                    doc.PageSetup.PaperSize = 6
                elif "LETTER" in paper:
                    doc.PageSetup.PaperSize = 0
                elif "LEGAL" in paper:
                    doc.PageSetup.PaperSize = 4
            except Exception:
                pass

        try:
            doc.Repaginate()
        except Exception:
            pass

        doc.ExportAsFixedFormat(os.path.abspath(temp_full_pdf), 17)  # wdExportFormatPDF = 17
    except Exception as e:
        return False, [], f"Lỗi Word COM: {e}"
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
            del doc
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
            del word
        if com_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    if not os.path.isfile(temp_full_pdf) or os.path.getsize(temp_full_pdf) == 0:
        return False, [], "Không thể xuất PDF từ Microsoft Word."

    src_pdf = None
    try:
        src_pdf = pypdfium2.PdfDocument(temp_full_pdf)
        total_pages = len(src_pdf)
        if total_pages <= 1:
            return False, [], "File Word chỉ có 1 trang, không cần tách."

        orig_stem = sanitize_filename_part(
            os.path.splitext(os.path.basename(abs_path))[0],
            max_len=70,
            default="Word",
        )
        results: List[Dict] = []
        pad_width = max(2, len(str(total_pages))) if total_pages >= 10 else 1

        for idx in range(total_pages):
            page_num = idx + 1
            label = f"{page_num:0{pad_width}d}" if pad_width > 1 else str(page_num)
            out_path = os.path.join(output_dir, f"{orig_stem} - Trang {label}.pdf")

            out_pdf = pypdfium2.PdfDocument.new()
            try:
                out_pdf.import_pages(src_pdf, pages=[idx])
                out_pdf.save(out_path)
            finally:
                out_pdf.close()

            results.append({
                "filepath": out_path,
                "page_number": page_num,
                "total": total_pages,
            })

        return True, results, f"Đã tách thành công {total_pages} trang từ file Word."
    except Exception as e:
        return False, [], f"Lỗi tách trang PDF: {e}"
    finally:
        if src_pdf is not None:
            try:
                src_pdf.close()
            except Exception:
                pass
        if os.path.exists(temp_full_pdf):
            try:
                os.remove(temp_full_pdf)
            except Exception:
                pass


def _strip_page_breaks_in_element(elem):
    """Loại bỏ pageBreakBefore và các thẻ w:br[@w:type='page'] / lastRenderedPageBreak bên trong bản sao phần tử."""
    ppr = elem.find(f"{_W}pPr")
    if ppr is not None:
        pbb = ppr.find(f"{_W}pageBreakBefore")
        if pbb is not None:
            ppr.remove(pbb)

    for run in list(elem.findall(f"{_W}r")):
        for child in list(run):
            if child.tag == f"{_W}lastRenderedPageBreak":
                run.remove(child)
            elif child.tag == f"{_W}br":
                br_type = child.attrib.get(f"{_W}type") or child.attrib.get("type") or ""
                if br_type == "page":
                    run.remove(child)
        # Xóa run rỗng chỉ còn lại sau khi bỏ thẻ ngắt trang
        if len(run) == 0 or (len(run) == 1 and run[0].tag == f"{_W}rPr"):
            elem.remove(run)


def _element_has_visible_content(elem) -> bool:
    """Kiểm tra phần tử XML có chứa nội dung hiển thị (chữ, bảng, ảnh...) không."""
    if elem.tag != f"{_W}p":
        return True
    for child in elem.iter():
        if child.tag in (f"{_W}t", f"{_W}drawing", f"{_W}pict", f"{_W}object", f"{_W}sym", f"{_W}tab"):
            if child.tag == f"{_W}t" and not (child.text or ""):
                continue
            return True
    return False


def _paragraph_break_mode(p_elem) -> str:
    """
    Xác định vị trí ngắt trang trong 1 đoạn <w:p>:
    - 'before': ngắt trang trước đoạn (pageBreakBefore hoặc lastRenderedPageBreak ở đầu)
    - 'after': ngắt trang ở cuối đoạn (<w:br w:type='page'/> ở cuối)
    - 'none': không có ngắt trang
    """
    ppr = p_elem.find(f"{_W}pPr")
    if ppr is not None:
        pbb = ppr.find(f"{_W}pageBreakBefore")
        if pbb is not None and _is_truthy_w_val(pbb):
            return "before"

    has_br_page = False
    has_lrpb = False
    has_content_before_break = False
    has_content_after_break = False

    seen_break = False
    for child in p_elem:
        if child.tag == f"{_W}pPr":
            continue
        for sub in child.iter():
            is_lrpb = sub.tag == f"{_W}lastRenderedPageBreak"
            is_br = (
                sub.tag == f"{_W}br"
                and (sub.attrib.get(f"{_W}type") or sub.attrib.get("type") or "") == "page"
            )
            if is_lrpb or is_br:
                if is_lrpb:
                    has_lrpb = True
                if is_br:
                    has_br_page = True
                seen_break = True
            elif sub.tag in (f"{_W}t", f"{_W}drawing", f"{_W}pict", f"{_W}object"):
                if sub.tag == f"{_W}t" and not (sub.text or ""):
                    continue
                if seen_break:
                    has_content_after_break = True
                else:
                    has_content_before_break = True

    if has_lrpb and not has_content_before_break:
        return "before"
    if has_br_page and not has_content_after_break:
        return "after"
    if has_br_page or has_lrpb:
        return "before" if has_content_after_break and not has_content_before_break else "after"
    return "none"


def _split_via_python_docx(abs_path: str, output_dir: str) -> Tuple[bool, List[Dict], str]:
    """Fallback tách trang .docx theo dấu ngắt trang XML khi không có Word COM."""
    if not DOCX_AVAILABLE:
        return False, [], "Thư viện python-docx không khả dụng"

    ext = os.path.splitext(abs_path)[1].lower()
    if ext != ".docx":
        return False, [], f"Định dạng {ext} cần Microsoft Word để tách trang."

    try:
        src_doc = docx.Document(abs_path)
        body = src_doc.element.body
        children = [el for el in list(body) if el.tag != f"{_W}sectPr"]

        pages_elements: List[List] = [[]]
        for el in children:
            if el.tag == f"{_W}p":
                mode = _paragraph_break_mode(el)
                if mode == "before" and pages_elements[-1]:
                    pages_elements.append([])

                cloned = copy.deepcopy(el)
                _strip_page_breaks_in_element(cloned)
                if _element_has_visible_content(cloned) or mode == "none":
                    pages_elements[-1].append(cloned)

                if mode == "after":
                    pages_elements.append([])
            else:
                pages_elements[-1].append(copy.deepcopy(el))

        # Loại bỏ trang trống ở cuối (do page break ở cuối tài liệu)
        while len(pages_elements) > 1 and not any(_element_has_visible_content(e) for e in pages_elements[-1]):
            pages_elements.pop()

        total_pages = len(pages_elements)
        if total_pages <= 1:
            return False, [], "File Word chỉ có 1 trang, không cần tách."

        orig_stem = sanitize_filename_part(
            os.path.splitext(os.path.basename(abs_path))[0],
            max_len=70,
            default="Word",
        )
        pad_width = max(2, len(str(total_pages))) if total_pages >= 10 else 1
        results: List[Dict] = []

        for idx, elems in enumerate(pages_elements, start=1):
            label = f"{idx:0{pad_width}d}" if pad_width > 1 else str(idx)
            out_path = os.path.join(output_dir, f"{orig_stem} - Trang {label}.docx")

            out_doc = docx.Document(abs_path)
            out_body = out_doc.element.body
            sect_pr = out_body.find(f"{_W}sectPr")
            for existing in list(out_body):
                if existing.tag != f"{_W}sectPr":
                    out_body.remove(existing)

            for elem in elems:
                if sect_pr is not None:
                    sect_pr.addprevious(copy.deepcopy(elem))
                else:
                    out_body.append(copy.deepcopy(elem))

            out_doc.save(out_path)
            results.append({
                "filepath": out_path,
                "page_number": idx,
                "total": total_pages,
            })

        return True, results, f"Đã tách thành công {total_pages} trang (.docx)."
    except Exception as e:
        return False, [], f"Lỗi tách trang .docx: {e}"


def split_word_pages(
    filepath: str,
    output_dir: Optional[str] = None,
    settings: Optional[Dict] = None,
) -> Tuple[bool, List[Dict], str]:
    """
    Tách 1 file Word (.docx, .doc) nhiều trang thành các file riêng biệt (mỗi file 1 trang).
    Ưu tiên xuất qua Word COM + tách trang PDF để giữ nguyên 100% bố cục in;
    fallback sang python-docx cho .docx nếu Word COM không khả dụng.
    """
    if not filepath or not os.path.isfile(filepath):
        return False, [], f"File không tồn tại: {filepath}"

    if not is_word_file(filepath):
        return False, [], "File được chọn không phải định dạng Word (.docx, .doc)."

    abs_path = os.path.abspath(filepath)
    created_temp_dir = False
    if not output_dir:
        output_dir = os.path.join(tempfile.gettempdir(), "pyprint_split_pages", uuid.uuid4().hex[:10])
        created_temp_dir = True
    os.makedirs(output_dir, exist_ok=True)

    # Ưu tiên Word COM -> PDF -> Tách trang PDF bằng pypdfium2
    ok, results, msg = _split_via_word_com_pdf(abs_path, output_dir, settings=settings)
    if ok:
        return True, results, msg

    # Fallback python-docx nếu Word COM không chạy được và không phải file chỉ có 1 trang
    ext = os.path.splitext(abs_path)[1].lower()
    if ext == ".docx" and "chỉ có 1 trang" not in msg.lower():
        ok_docx, results_docx, msg_docx = _split_via_python_docx(abs_path, output_dir)
        if ok_docx:
            return True, results_docx, msg_docx
        msg = msg_docx

    if created_temp_dir and os.path.isdir(output_dir):
        try:
            shutil.rmtree(output_dir, ignore_errors=True)
        except Exception:
            pass

    return False, [], msg
