import os
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Callable, Dict, List, Optional, Set

import customtkinter as ctk

from excel_merger import (
    inspect_excel_source,
    sanitize_sheet_name,
    suggest_merged_filename,
)
from excel_splitter import is_excel_file, sanitize_filename_part


class MergeExcelDialog(ctk.CTkToplevel):
    """
    Hộp thoại sắp xếp thứ tự và cấu hình gộp nhiều file Excel (1 sheet)
    thành 1 file Excel nhiều sheet theo đúng thứ tự, hỗ trợ tải ngược về thiết bị.
    """

    def __init__(
        self,
        parent,
        initial_entries: List[Dict],
        on_confirm: Callable[[Dict], None],
    ):
        """
        Args:
            initial_entries: Danh sách dict {filepath, queue_item_id (optional)} theo đúng thứ tự ban đầu.
            on_confirm: Callback nhận payload cấu hình gộp khi người dùng xác nhận.
        """
        super().__init__(parent)
        self.parent_app = parent
        self.on_confirm = on_confirm

        self.title("🔗 Gộp Nhiều File Excel Thành 1 File Nhiều Sheet")
        self.geometry("860x600")
        self.minsize(760, 520)
        self.transient(parent)
        self.grab_set()

        # Nạp thông tin chi tiết từng file nguồn
        self._entries: List[Dict] = []
        for entry in initial_entries:
            fp = entry.get("filepath", "")
            if fp and os.path.isfile(fp) and is_excel_file(fp):
                info = inspect_excel_source(fp)
                info["queue_item_id"] = entry.get("queue_item_id")
                info["custom_sheet_name"] = None
                self._entries.append(info)

        self._naming_mode = tk.StringVar(value="sheet_name")
        self._add_to_queue_var = tk.BooleanVar(value=True)
        self._replace_sources_var = tk.BooleanVar(value=False)

        self._build_ui()
        self._refresh_tree()
        self._center_on_parent()

    def _center_on_parent(self):
        self.update_idletasks()
        px = self.parent_app.winfo_rootx()
        py = self.parent_app.winfo_rooty()
        pw = self.parent_app.winfo_width()
        ph = self.parent_app.winfo_height()
        w = self.winfo_width()
        h = self.winfo_height()
        x = max(20, px + (pw - w) // 2)
        y = max(20, py + (ph - h) // 2)
        self.geometry(f"+{x}+{y}")

    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        # Header
        header = ctk.CTkFrame(self, corner_radius=10, fg_color=("#e2e8f0", "#0f172a"))
        header.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 6))
        header.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            header,
            text="🔗 GỘP NHIỀU FILE EXCEL THÀNH 1 FILE NHIỀU SHEET",
            font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
            text_color=("#0f172a", "#38bdf8"),
        ).grid(row=0, column=0, sticky="w", padx=14, pady=(10, 2))

        ctk.CTkLabel(
            header,
            text="Sắp xếp đúng thứ tự từ trên xuống dưới (Sheet 1 → Sheet N). Nhấp đúp vào dòng để đổi tên Sheet sau khi gộp.",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=("#475569", "#94a3b8"),
        ).grid(row=1, column=0, sticky="w", padx=14, pady=(0, 10))

        # Body: Bảng thứ tự bên trái + Nút điều khiển thứ tự bên phải
        body = ctk.CTkFrame(self, corner_radius=10, fg_color=("#f8fafc", "#1e293b"))
        body.grid(row=1, column=0, sticky="nsew", padx=14, pady=6)
        body.grid_columnconfigure(0, weight=1)
        body.grid_rowconfigure(0, weight=1)

        table_frame = ctk.CTkFrame(body, fg_color="transparent")
        table_frame.grid(row=0, column=0, sticky="nsew", padx=(12, 6), pady=12)
        table_frame.grid_columnconfigure(0, weight=1)
        table_frame.grid_rowconfigure(0, weight=1)

        columns = ("order", "filename", "orig_sheet", "target_sheet", "count")
        self.tree = ttk.Treeview(
            table_frame,
            columns=columns,
            show="headings",
            selectmode="extended",
            style="Custom.Treeview",
        )
        self.tree.heading("order", text="Thứ Tự")
        self.tree.heading("filename", text="Tên File Excel")
        self.tree.heading("orig_sheet", text="Sheet Gốc")
        self.tree.heading("target_sheet", text="Tên Sheet Sau Gộp")
        self.tree.heading("count", text="Số Sheet")

        self.tree.column("order", width=65, anchor="center")
        self.tree.column("filename", width=230, anchor="w")
        self.tree.column("orig_sheet", width=140, anchor="w")
        self.tree.column("target_sheet", width=170, anchor="w")
        self.tree.column("count", width=70, anchor="center")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

        self.tree.bind("<Double-1>", lambda e: self._on_rename_sheet())

        # Nút thao tác thứ tự bên phải
        side_btns = ctk.CTkFrame(body, fg_color="transparent")
        side_btns.grid(row=0, column=1, sticky="ns", padx=(4, 12), pady=12)

        btn_specs = [
            ("⬆️ Lên", self._move_up, ("#475569", "#334155")),
            ("⬇️ Xuống", self._move_down, ("#475569", "#334155")),
            ("🔝 Lên Đầu", self._move_top, ("#475569", "#334155")),
            ("🔚 Xuống Cuối", self._move_bottom, ("#475569", "#334155")),
            ("✏️ Đổi Tên Sheet", self._on_rename_sheet, ("#0284c7", "#0369a1")),
            ("➕ Thêm File...", self._on_add_more_files, ("#2563eb", "#1d4ed8")),
            ("❌ Bỏ Khỏi DS", self._on_remove_selected, ("#b91c1c", "#991b1b")),
        ]
        for txt, cmd, color in btn_specs:
            b = ctk.CTkButton(
                side_btns,
                text=txt,
                width=128,
                height=32,
                command=cmd,
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                fg_color=color,
            )
            b.pack(fill="x", pady=4)

        # Cấu hình tên sheet & tên file xuất
        opts_card = ctk.CTkFrame(self, corner_radius=10, fg_color=("#f8fafc", "#1e293b"))
        opts_card.grid(row=2, column=0, sticky="ew", padx=14, pady=6)
        opts_card.grid_columnconfigure(1, weight=1)

        # Hàng 1: Chế độ đặt tên sheet
        ctk.CTkLabel(
            opts_card,
            text="Đặt tên các Sheet:",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
        ).grid(row=0, column=0, sticky="w", padx=(12, 8), pady=(10, 4))

        mode_box = ctk.CTkFrame(opts_card, fg_color="transparent")
        mode_box.grid(row=0, column=1, sticky="w", pady=(10, 4))

        ctk.CTkRadioButton(
            mode_box,
            text="Giữ tên sheet gốc (tự thêm số nếu trùng)",
            variable=self._naming_mode,
            value="sheet_name",
            command=self._refresh_tree,
            font=ctk.CTkFont(family="Segoe UI", size=12),
        ).pack(side="left", padx=(0, 16))

        ctk.CTkRadioButton(
            mode_box,
            text="Dùng tên file làm tên sheet",
            variable=self._naming_mode,
            value="filename",
            command=self._refresh_tree,
            font=ctk.CTkFont(family="Segoe UI", size=12),
        ).pack(side="left")

        # Hàng 2: Tên file gộp dự kiến
        ctk.CTkLabel(
            opts_card,
            text="Tên file sau gộp:",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
        ).grid(row=1, column=0, sticky="w", padx=(12, 8), pady=4)

        self.entry_output_name = ctk.CTkEntry(
            opts_card,
            height=32,
            font=ctk.CTkFont(family="Segoe UI", size=12),
        )
        self.entry_output_name.grid(row=1, column=1, sticky="ew", padx=(0, 12), pady=4)
        self.entry_output_name.insert(
            0,
            suggest_merged_filename([e["filepath"] for e in self._entries]),
        )

        # Hàng 3: Tùy chọn hàng đợi
        chk_box = ctk.CTkFrame(opts_card, fg_color="transparent")
        chk_box.grid(row=2, column=0, columnspan=2, sticky="w", padx=12, pady=(4, 10))

        self.chk_add_queue = ctk.CTkCheckBox(
            chk_box,
            text="Thêm file gộp vào hàng đợi in",
            variable=self._add_to_queue_var,
            font=ctk.CTkFont(family="Segoe UI", size=12),
        )
        self.chk_add_queue.pack(side="left", padx=(0, 20))

        self.chk_replace_sources = ctk.CTkCheckBox(
            chk_box,
            text="Thay thế các file nguồn trong hàng đợi bằng file gộp",
            variable=self._replace_sources_var,
            font=ctk.CTkFont(family="Segoe UI", size=12),
        )
        self.chk_replace_sources.pack(side="left")

        # Footer: Trạng thái + Nút Gộp
        footer = ctk.CTkFrame(self, fg_color="transparent")
        footer.grid(row=3, column=0, sticky="ew", padx=14, pady=(4, 12))
        footer.grid_columnconfigure(0, weight=1)

        self.lbl_summary = ctk.CTkLabel(
            footer,
            text="",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=("#0284c7", "#38bdf8"),
        )
        self.lbl_summary.grid(row=0, column=0, sticky="w")

        action_btns = ctk.CTkFrame(footer, fg_color="transparent")
        action_btns.grid(row=0, column=1, sticky="e")

        ctk.CTkButton(
            action_btns,
            text="Hủy",
            width=85,
            height=34,
            fg_color=("#64748b", "#475569"),
            hover_color=("#475569", "#334155"),
            command=self.destroy,
        ).pack(side="left", padx=4)

        ctk.CTkButton(
            action_btns,
            text="📋 Gộp Vào Hàng Đợi",
            width=155,
            height=34,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            fg_color=("#0d9488", "#0f766e"),
            hover_color=("#0f766e", "#115e59"),
            command=lambda: self._submit(download_immediately=False),
        ).pack(side="left", padx=4)

        ctk.CTkButton(
            action_btns,
            text="💾 Gộp & Tải Về Thiết Bị...",
            width=195,
            height=34,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            fg_color=("#059669", "#047857"),
            hover_color=("#047857", "#065f46"),
            command=lambda: self._submit(download_immediately=True),
        ).pack(side="left", padx=(4, 0))

    def _compute_preview_names(self) -> List[List[str]]:
        """Tính toán trước tên sheet duy nhất sau khi gộp theo thứ tự hiện tại."""
        used_lower: Set[str] = set()
        naming_mode = self._naming_mode.get()
        all_targets: List[List[str]] = []
        sheet_counter = 0

        for entry in self._entries:
            orig_sheets = entry["sheet_names"]
            stem = os.path.splitext(entry["filename"])[0]
            custom = entry.get("custom_sheet_name")
            targets: List[str] = []

            for idx, orig in enumerate(orig_sheets):
                sheet_counter += 1
                if custom and len(orig_sheets) == 1:
                    raw = custom
                elif naming_mode == "filename":
                    raw = stem if len(orig_sheets) == 1 else f"{stem}_{orig}"
                else:
                    raw = orig

                safe = sanitize_sheet_name(raw, used_lower=used_lower, fallback=f"Sheet{sheet_counter}")
                targets.append(safe)
            all_targets.append(targets)
        return all_targets

    def _refresh_tree(self, reselect_indices: Optional[List[int]] = None):
        if reselect_indices is None:
            reselect_indices = self._get_selected_indices()

        for row in self.tree.get_children():
            self.tree.delete(row)

        preview_targets = self._compute_preview_names()
        total_sheets = 0

        for idx, (entry, targets) in enumerate(zip(self._entries, preview_targets), start=1):
            orig_display = ", ".join(entry["sheet_names"])
            target_display = ", ".join(targets)
            cnt = entry["sheet_count"]
            total_sheets += cnt
            self.tree.insert(
                "",
                "end",
                iid=str(idx - 1),
                values=(f"#{idx}", entry["filename"], orig_display, target_display, f"{cnt}"),
            )

        self.lbl_summary.configure(
            text=f"📊 Tổng cộng: {len(self._entries)} file ➔ {total_sheets} sheet (đúng thứ tự #1 → #{len(self._entries)})"
        )

        children = self.tree.get_children()
        for r_idx in reselect_indices:
            if 0 <= r_idx < len(children):
                self.tree.selection_add(children[r_idx])
                self.tree.see(children[r_idx])

    def _get_selected_indices(self) -> List[int]:
        sel = self.tree.selection()
        all_children = list(self.tree.get_children())
        return sorted(all_children.index(s) for s in sel if s in all_children)

    def _move_up(self):
        indices = self._get_selected_indices()
        if not indices or indices[0] == 0:
            return
        i = indices[0]
        self._entries[i - 1], self._entries[i] = self._entries[i], self._entries[i - 1]
        self._refresh_tree([i - 1])

    def _move_down(self):
        indices = self._get_selected_indices()
        if not indices or indices[-1] >= len(self._entries) - 1:
            return
        i = indices[-1]
        self._entries[i], self._entries[i + 1] = self._entries[i + 1], self._entries[i]
        self._refresh_tree([i + 1])

    def _move_top(self):
        indices = self._get_selected_indices()
        if not indices or indices[0] == 0:
            return
        item = self._entries.pop(indices[0])
        self._entries.insert(0, item)
        self._refresh_tree([0])

    def _move_bottom(self):
        indices = self._get_selected_indices()
        if not indices or indices[-1] >= len(self._entries) - 1:
            return
        item = self._entries.pop(indices[-1])
        self._entries.append(item)
        self._refresh_tree([len(self._entries) - 1])

    def _on_rename_sheet(self):
        indices = self._get_selected_indices()
        if not indices:
            return
        idx = indices[0]
        entry = self._entries[idx]
        if entry["sheet_count"] > 1:
            messagebox.showinfo(
                "Thông báo",
                f"File '{entry['filename']}' có {entry['sheet_count']} sheet nên sẽ giữ tên các sheet gốc khi gộp.",
                parent=self,
            )
            return

        current_preview = self._compute_preview_names()[idx][0]
        new_name = simpledialog.askstring(
            "Đổi tên Sheet sau gộp",
            f"Nhập tên sheet cho file '{entry['filename']}' (tối đa 31 ký tự):",
            initialvalue=current_preview,
            parent=self,
        )
        if new_name is not None:
            cleaned = new_name.strip()
            entry["custom_sheet_name"] = cleaned if cleaned else None
            self._refresh_tree([idx])

    def _on_add_more_files(self):
        files = filedialog.askopenfilenames(
            parent=self,
            title="Chọn thêm file Excel muốn gộp",
            filetypes=[("Bảng tính Excel (*.xlsx;*.xls;*.xlsm)", "*.xlsx;*.xls;*.xlsm")],
        )
        if not files:
            return
        existing_paths = {os.path.abspath(e["filepath"]) for e in self._entries}
        added = 0
        for fp in files:
            abs_fp = os.path.abspath(fp)
            if abs_fp in existing_paths or not is_excel_file(abs_fp):
                continue
            info = inspect_excel_source(abs_fp)
            info["queue_item_id"] = None
            info["custom_sheet_name"] = None
            self._entries.append(info)
            existing_paths.add(abs_fp)
            added += 1
        if added:
            self._refresh_tree([len(self._entries) - 1])

    def _on_remove_selected(self):
        indices = self._get_selected_indices()
        if not indices:
            return
        for idx in sorted(indices, reverse=True):
            self._entries.pop(idx)
        self._refresh_tree([])

    def _submit(self, download_immediately: bool):
        if len(self._entries) < 2:
            messagebox.showwarning(
                "Thiếu file nguồn",
                "Cần ít nhất 2 file Excel trong danh sách để gộp thành 1 file nhiều sheet!",
                parent=self,
            )
            return

        raw_out_name = self.entry_output_name.get().strip()
        if not raw_out_name:
            raw_out_name = suggest_merged_filename([e["filepath"] for e in self._entries])
        stem, ext = os.path.splitext(raw_out_name)
        safe_stem = sanitize_filename_part(stem, max_len=90, default="Gop_Sheets")
        out_filename = f"{safe_stem}.xlsx" if ext.lower() not in {".xlsx", ".xlsm"} else f"{safe_stem}{ext.lower()}"

        output_path: Optional[str] = None
        if download_immediately:
            chosen = filedialog.asksaveasfilename(
                parent=self,
                title="Chọn nơi lưu file Excel đã gộp trên thiết bị",
                initialfile=out_filename,
                defaultextension=".xlsx",
                filetypes=[("Excel Workbook (*.xlsx)", "*.xlsx")],
            )
            if not chosen:
                return
            output_path = chosen

        preview_targets = self._compute_preview_names()
        sources = []
        queue_item_ids: List[str] = []
        for entry, targets in zip(self._entries, preview_targets):
            sources.append({
                "filepath": entry["filepath"],
                "target_sheet_names": targets,
            })
            if entry.get("queue_item_id"):
                queue_item_ids.append(entry["queue_item_id"])

        payload = {
            "sources": sources,
            "naming_mode": self._naming_mode.get(),
            "output_filename": out_filename,
            "output_path": output_path,
            "download_immediately": download_immediately,
            "add_to_queue": bool(self._add_to_queue_var.get()),
            "replace_sources": bool(self._replace_sources_var.get()),
            "source_queue_item_ids": queue_item_ids,
        }
        self.destroy()
        self.on_confirm(payload)
