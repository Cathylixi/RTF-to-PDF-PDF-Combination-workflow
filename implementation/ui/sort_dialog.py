"""Tkinter modal dialog for customising the PDF combine order.

The dialog lets the user re-order the top-level TFL categories
(``Table`` / ``Figure`` / ``Listing`` / ``Other``) and, within each
category, re-order the individual converted files.

Usage:

    dialog = SortDialog(parent, phase1_result)
    parent.wait_window(dialog.top)
    if dialog.confirmed:
        ordered = dialog.ordered_results
"""

import os
import tkinter as tk
from tkinter import ttk

from core.sorter import (
    DEFAULT_CATEGORY_ORDER,
    flatten_grouped_results,
    group_results_by_category,
)
from utils.models import ConversionResult, Phase1Result


class SortDialog:
    def __init__(self, parent: tk.Misc, phase1: Phase1Result) -> None:
        self._phase1 = phase1
        self._grouped: dict[str, list[ConversionResult]] = group_results_by_category(
            phase1.successful_results
        )
        self._category_order: list[str] = self._initial_category_order()

        self.confirmed: bool = False
        self.ordered_results: list[ConversionResult] = []

        self.top = tk.Toplevel(parent)
        self.top.title("Customize Combine Order")
        self.top.geometry("760x520")
        self.top.transient(parent)
        self.top.grab_set()
        self.top.protocol("WM_DELETE_WINDOW", self._on_cancel)

        self._build_layout()
        self._populate_category_listbox()
        if self._category_order:
            self.category_listbox.selection_set(0)
            self._on_category_select(None)

        self.top.update_idletasks()
        self._center_on_parent(parent)

    def _initial_category_order(self) -> list[str]:
        order = [cat for cat in DEFAULT_CATEGORY_ORDER if self._grouped.get(cat)]
        for cat, items in self._grouped.items():
            if cat not in order and items:
                order.append(cat)
        return order

    def _build_layout(self) -> None:
        outer = ttk.Frame(self.top, padding=12)
        outer.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            outer,
            text=(
                "Re-order TFL categories on the left, "
                "and individual files inside the selected category on the right. "
                "Click Confirm to continue, or Cancel to abort the workflow."
            ),
            wraplength=720,
            justify=tk.LEFT,
        ).pack(anchor=tk.W, pady=(0, 8))

        body = ttk.Frame(outer)
        body.pack(fill=tk.BOTH, expand=True)

        cat_frame = ttk.LabelFrame(body, text="Category order")
        cat_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=False, padx=(0, 6))

        self.category_listbox = tk.Listbox(
            cat_frame, exportselection=False, width=22, activestyle="dotbox"
        )
        self.category_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=6, pady=6)
        self.category_listbox.bind("<<ListboxSelect>>", self._on_category_select)

        cat_buttons = ttk.Frame(cat_frame)
        cat_buttons.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 6), pady=6)
        ttk.Button(cat_buttons, text="Up", width=8, command=self._move_category_up).pack(pady=2)
        ttk.Button(cat_buttons, text="Down", width=8, command=self._move_category_down).pack(pady=2)

        file_frame = ttk.LabelFrame(body, text="Files inside selected category")
        file_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.file_listbox = tk.Listbox(
            file_frame, exportselection=False, activestyle="dotbox"
        )
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=6, pady=6)

        file_scroll = ttk.Scrollbar(file_frame, orient=tk.VERTICAL, command=self.file_listbox.yview)
        file_scroll.pack(side=tk.LEFT, fill=tk.Y, pady=6)
        self.file_listbox.configure(yscrollcommand=file_scroll.set)

        file_buttons = ttk.Frame(file_frame)
        file_buttons.pack(side=tk.LEFT, fill=tk.Y, padx=(4, 6), pady=6)
        ttk.Button(file_buttons, text="Up", width=8, command=self._move_file_up).pack(pady=2)
        ttk.Button(file_buttons, text="Down", width=8, command=self._move_file_down).pack(pady=2)
        ttk.Button(file_buttons, text="Top", width=8, command=self._move_file_top).pack(pady=2)
        ttk.Button(file_buttons, text="Bottom", width=8, command=self._move_file_bottom).pack(pady=2)

        footer = ttk.Frame(outer)
        footer.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(footer, text="Cancel", command=self._on_cancel).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(footer, text="Confirm", command=self._on_confirm).pack(side=tk.RIGHT)

    def _populate_category_listbox(self) -> None:
        self.category_listbox.delete(0, tk.END)
        for cat in self._category_order:
            count = len(self._grouped.get(cat, []))
            self.category_listbox.insert(tk.END, f"{cat}  ({count})")

    def _populate_file_listbox(self, category: str) -> None:
        self.file_listbox.delete(0, tk.END)
        for result in self._grouped.get(category, []):
            base_name = os.path.splitext(os.path.basename(result.rtf_path))[0]
            title = result.title.replace("\n", " ") if result.title else ""
            display = f"{base_name}  |  {title}" if title else base_name
            self.file_listbox.insert(tk.END, display)

    def _selected_category(self) -> str | None:
        idx = self._selected_index(self.category_listbox)
        if idx is None:
            return None
        return self._category_order[idx]

    @staticmethod
    def _selected_index(listbox: tk.Listbox) -> int | None:
        selection = listbox.curselection()
        if not selection:
            return None
        return int(selection[0])

    def _on_category_select(self, _event: tk.Event | None) -> None:
        category = self._selected_category()
        if category is None:
            return
        self._populate_file_listbox(category)
        if self._grouped.get(category):
            self.file_listbox.selection_clear(0, tk.END)
            self.file_listbox.selection_set(0)

    def _move_category_up(self) -> None:
        idx = self._selected_index(self.category_listbox)
        if idx is None or idx == 0:
            return
        self._category_order[idx - 1], self._category_order[idx] = (
            self._category_order[idx],
            self._category_order[idx - 1],
        )
        self._populate_category_listbox()
        self.category_listbox.selection_set(idx - 1)
        self._on_category_select(None)

    def _move_category_down(self) -> None:
        idx = self._selected_index(self.category_listbox)
        if idx is None or idx >= len(self._category_order) - 1:
            return
        self._category_order[idx + 1], self._category_order[idx] = (
            self._category_order[idx],
            self._category_order[idx + 1],
        )
        self._populate_category_listbox()
        self.category_listbox.selection_set(idx + 1)
        self._on_category_select(None)

    def _move_file(self, new_index: int) -> None:
        category = self._selected_category()
        if category is None:
            return
        items = self._grouped.get(category, [])
        old_index = self._selected_index(self.file_listbox)
        if old_index is None or not items:
            return
        new_index = max(0, min(new_index, len(items) - 1))
        if new_index == old_index:
            return
        moved = items.pop(old_index)
        items.insert(new_index, moved)
        self._populate_file_listbox(category)
        self.file_listbox.selection_set(new_index)
        self.file_listbox.see(new_index)

    def _move_file_up(self) -> None:
        idx = self._selected_index(self.file_listbox)
        if idx is not None and idx > 0:
            self._move_file(idx - 1)

    def _move_file_down(self) -> None:
        idx = self._selected_index(self.file_listbox)
        category = self._selected_category()
        if idx is None or category is None:
            return
        items = self._grouped.get(category, [])
        if idx < len(items) - 1:
            self._move_file(idx + 1)

    def _move_file_top(self) -> None:
        idx = self._selected_index(self.file_listbox)
        if idx is not None and idx > 0:
            self._move_file(0)

    def _move_file_bottom(self) -> None:
        idx = self._selected_index(self.file_listbox)
        category = self._selected_category()
        if idx is None or category is None:
            return
        items = self._grouped.get(category, [])
        if idx < len(items) - 1:
            self._move_file(len(items) - 1)

    def _on_confirm(self) -> None:
        self.ordered_results = flatten_grouped_results(self._grouped, self._category_order)
        self.confirmed = True
        self.top.grab_release()
        self.top.destroy()

    def _on_cancel(self) -> None:
        self.confirmed = False
        self.ordered_results = []
        self.top.grab_release()
        self.top.destroy()

    def _center_on_parent(self, parent: tk.Misc) -> None:
        try:
            parent.update_idletasks()
            px = parent.winfo_rootx()
            py = parent.winfo_rooty()
            pw = parent.winfo_width()
            ph = parent.winfo_height()
        except tk.TclError:
            return
        if pw <= 1 or ph <= 1:
            return
        dw = self.top.winfo_width()
        dh = self.top.winfo_height()
        x = px + (pw - dw) // 2
        y = py + (ph - dh) // 2
        self.top.geometry(f"+{max(x, 0)}+{max(y, 0)}")
