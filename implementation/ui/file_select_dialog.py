"""Tkinter modal dialog for choosing which files to process.

Shows a scrollable checklist of files (all checked by default) with
Select All / Clear All controls and a live selected-count. Only the checked
files are returned.

Usage:

    dialog = FileSelectDialog(parent, "Select RTF files", rtf_paths)
    parent.wait_window(dialog.top)
    if dialog.confirmed:
        chosen = dialog.selected_paths
"""

import os
import tkinter as tk
from tkinter import messagebox, ttk


class FileSelectDialog:
    def __init__(
        self,
        parent: tk.Misc,
        title: str,
        paths: list[str],
        unchecked_paths: set[str] | None = None,
    ) -> None:
        self._paths: list[str] = list(paths)
        self._unchecked: set[str] = set(unchecked_paths or ())
        self._vars: list[tk.BooleanVar] = []

        self.confirmed: bool = False
        self.selected_paths: list[str] = []

        self.top = tk.Toplevel(parent)
        self.top.title(title)
        self.top.geometry("560x520")
        self.top.transient(parent)
        self.top.grab_set()
        self.top.protocol("WM_DELETE_WINDOW", self._on_cancel)

        self._build_layout(title)
        self._update_count()

        self.top.update_idletasks()
        self._center_on_parent(parent)

    def _build_layout(self, title: str) -> None:
        outer = ttk.Frame(self.top, padding=12)
        outer.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            outer,
            text=(
                "Check the files you want to include. "
                "Only checked files will be processed."
            ),
            wraplength=520,
            justify=tk.LEFT,
        ).pack(anchor=tk.W, pady=(0, 8))

        toolbar = ttk.Frame(outer)
        toolbar.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(toolbar, text="Select All", command=self._select_all).pack(side=tk.LEFT)
        ttk.Button(toolbar, text="Clear All", command=self._clear_all).pack(
            side=tk.LEFT, padx=(6, 0)
        )
        # Quick T/F/L filters: check ONLY that category (by file-name prefix) and
        # uncheck everything else, so the run combines just those files.
        ttk.Button(
            toolbar, text="Table", command=lambda: self._select_category("t")
        ).pack(side=tk.LEFT, padx=(12, 0))
        ttk.Button(
            toolbar, text="Figure", command=lambda: self._select_category("f")
        ).pack(side=tk.LEFT, padx=(6, 0))
        ttk.Button(
            toolbar, text="Listing", command=lambda: self._select_category("l")
        ).pack(side=tk.LEFT, padx=(6, 0))
        self.count_var = tk.StringVar(value="")
        ttk.Label(toolbar, textvariable=self.count_var).pack(side=tk.RIGHT)

        # Scrollable checkbutton list (Canvas + inner frame + scrollbar).
        list_frame = ttk.LabelFrame(outer, text="Files")
        list_frame.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(list_frame, highlightthickness=0)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(6, 0), pady=6)
        scroll = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=canvas.yview)
        scroll.pack(side=tk.RIGHT, fill=tk.Y, pady=6)
        canvas.configure(yscrollcommand=scroll.set)

        inner = ttk.Frame(canvas)
        inner_id = canvas.create_window((0, 0), window=inner, anchor="nw")

        def _on_inner_configure(_event: tk.Event) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _on_canvas_configure(event: tk.Event) -> None:
            canvas.itemconfigure(inner_id, width=event.width)

        inner.bind("<Configure>", _on_inner_configure)
        canvas.bind("<Configure>", _on_canvas_configure)

        def _on_mousewheel(event: tk.Event) -> None:
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        canvas.bind_all("<MouseWheel>", _on_mousewheel)
        self.top.protocol("WM_DELETE_WINDOW", self._on_cancel)

        for path in self._paths:
            already = path in self._unchecked
            var = tk.BooleanVar(value=not already)
            self._vars.append(var)
            label = os.path.basename(path)
            if already:
                label += "   (already combined)"
            ttk.Checkbutton(
                inner,
                text=label,
                variable=var,
                command=self._update_count,
            ).pack(anchor=tk.W, padx=6, pady=1)

        footer = ttk.Frame(outer)
        footer.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(footer, text="Cancel", command=self._on_cancel).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(footer, text="Confirm", command=self._on_confirm).pack(side=tk.RIGHT)

    def _select_all(self) -> None:
        for var in self._vars:
            var.set(True)
        self._update_count()

    def _clear_all(self) -> None:
        for var in self._vars:
            var.set(False)
        self._update_count()

    def _select_category(self, category: str) -> None:
        """Check ONLY the files of one TFL category and uncheck the rest.

        Category is inferred from the file name's leading letter
        (t -> Table, f -> Figure, l -> Listing), matching the usual SAS naming
        (t-14-..., f-14-..., l-16-...). Lets the user combine just Tables, just
        Figures, or just Listings in one run.
        """
        for path, var in zip(self._paths, self._vars):
            var.set(_category_of(path) == category)
        self._update_count()

    def _update_count(self) -> None:
        selected = sum(1 for var in self._vars if var.get())
        self.count_var.set(f"{selected} of {len(self._vars)} selected")

    def _on_confirm(self) -> None:
        chosen = [path for path, var in zip(self._paths, self._vars) if var.get()]
        if not chosen:
            messagebox.showwarning(
                "Notice", "Please check at least one file, or click Cancel.",
                parent=self.top,
            )
            return
        self.selected_paths = chosen
        self.confirmed = True
        self._release()

    def _on_cancel(self) -> None:
        self.confirmed = False
        self.selected_paths = []
        self._release()

    def _release(self) -> None:
        self.top.unbind_all("<MouseWheel>")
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


def _category_of(path: str) -> str:
    """Return the TFL category letter for a file, from its leading letter:
    't' (Table), 'f' (Figure), 'l' (Listing), or '' for anything else.

    Matches the usual SAS output naming (t-14-..., f-14-..., l-16-...).
    """
    name = os.path.basename(path).strip().lower()
    first = name[0] if name else ""
    return first if first in ("t", "f", "l") else ""
