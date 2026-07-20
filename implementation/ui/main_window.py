"""Tkinter main window for the SAS-TOC workflow."""

import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Any, Optional

from core.pdf_scanner import scan_pdf_folder
from core.rtf_scanner import scan_rtf_files
from core.toc_excel_writer import write_toc_excel
from core.workflow_runner import (
    add_external_pdfs,
    build_pdf_phase1,
    find_partial_resume,
    run_combine_phase,
    run_rtf_conversion_phase,
)
from ui.file_select_dialog import FileSelectDialog
from ui.sort_dialog import SortDialog
from utils.logger import get_logger
from utils.models import (
    DEFAULT_OUTPUT_FILENAME,
    CombineCancelledError,
    CombineStoppedError,
    Phase1Result,
    WorkflowResult,
)

logger = get_logger(__name__)


class MainWindow:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("SAS-TOC Workflow Tool")
        self.root.geometry("900x680")
        self.root.minsize(780, 580)

        self.folder_path_var = tk.StringVar()
        self.excel_path_var = tk.StringVar()
        self.recursive_var = tk.BooleanVar(value=False)
        self.overwrite_pdfs_var = tk.BooleanVar(value=True)
        self.create_toc_var = tk.BooleanVar(value=True)
        self.split_tfl_var = tk.BooleanVar(value=False)
        self.skip_bad_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="Ready")

        self._message_queue: "queue.Queue[tuple[str, Any]]" = queue.Queue()
        self._worker: Optional[threading.Thread] = None
        self._overwrite_output: bool = False

        self._build_layout()
        self.root.after(100, self._drain_queue)

    def _build_layout(self) -> None:
        padding = {"padx": 10, "pady": 6}

        input_frame = ttk.LabelFrame(self.root, text="1. Select Folder")
        input_frame.pack(fill="x", **padding)

        ttk.Label(input_frame, text="RTF / PDF Folder:").grid(
            row=0, column=0, sticky="w", padx=6, pady=6
        )
        self.folder_entry = ttk.Entry(
            input_frame, textvariable=self.folder_path_var, width=82
        )
        self.folder_entry.grid(row=0, column=1, sticky="ew", padx=6, pady=6)
        self.browse_folder_btn = ttk.Button(
            input_frame, text="Browse Folder...", command=self._pick_folder
        )
        self.browse_folder_btn.grid(row=0, column=2, padx=6, pady=6)

        ttk.Label(input_frame, text="Title Excel (optional):").grid(
            row=1, column=0, sticky="w", padx=6, pady=6
        )
        self.excel_entry = ttk.Entry(
            input_frame, textvariable=self.excel_path_var, width=82
        )
        self.excel_entry.grid(row=1, column=1, sticky="ew", padx=6, pady=6)
        self.browse_excel_btn = ttk.Button(
            input_frame, text="Browse Excel...", command=self._pick_excel
        )
        self.browse_excel_btn.grid(row=1, column=2, padx=6, pady=6)

        ttk.Label(
            input_frame,
            text=(
                "Excel is only used by 'Combine Existing PDFs'. "
                "Leave blank to auto-use TOC.xlsx from the folder."
            ),
            foreground="#666666",
        ).grid(row=2, column=1, sticky="w", padx=6, pady=(0, 6))

        input_frame.columnconfigure(1, weight=1)

        action_frame = ttk.LabelFrame(self.root, text="2. Options / Action")
        action_frame.pack(fill="x", **padding)

        options_row = ttk.Frame(action_frame)
        options_row.pack(fill="x", padx=6, pady=6)

        self.recursive_checkbox = ttk.Checkbutton(
            options_row,
            text="Include subfolders",
            variable=self.recursive_var,
        )
        self.recursive_checkbox.pack(side="left", padx=6)

        self.overwrite_pdfs_checkbox = ttk.Checkbutton(
            options_row,
            text="Overwrite existing PDFs",
            variable=self.overwrite_pdfs_var,
        )
        self.overwrite_pdfs_checkbox.pack(side="left", padx=6)

        self.create_toc_checkbox = ttk.Checkbutton(
            options_row,
            text="Create clickable TOC page in combined PDF",
            variable=self.create_toc_var,
        )
        self.create_toc_checkbox.pack(side="left", padx=6)

        self.split_tfl_checkbox = ttk.Checkbutton(
            options_row,
            text="Split into separate T/F/L files",
            variable=self.split_tfl_var,
        )
        self.split_tfl_checkbox.pack(side="left", padx=6)

        self.skip_bad_checkbox = ttk.Checkbutton(
            options_row,
            text="On error, skip the bad file and finish (else stop and keep a partial)",
            variable=self.skip_bad_var,
        )
        self.skip_bad_checkbox.pack(side="left", padx=6)

        button_row = ttk.Frame(action_frame)
        button_row.pack(fill="x", padx=6, pady=6)

        ttk.Label(
            button_row,
            text=f"Output file: {DEFAULT_OUTPUT_FILENAME}",
        ).pack(side="left", padx=6, pady=4)

        self.run_btn = ttk.Button(
            button_row,
            text="Run Full RTF-to-SAS-TOC Workflow",
            command=self._on_run,
        )
        self.run_btn.pack(side="left", padx=6, pady=4)

        self.run_pdf_only_btn = ttk.Button(
            button_row,
            text="Combine Existing PDFs + Add Bookmarks",
            command=self._on_run_pdf_only,
        )
        self.run_pdf_only_btn.pack(side="left", padx=6, pady=4)

        ttk.Button(button_row, text="Clear Log", command=self._clear_log).pack(
            side="left", padx=6, pady=4
        )

        log_frame = ttk.LabelFrame(self.root, text="3. Log / Progress")
        log_frame.pack(fill="both", expand=True, **padding)

        self.log_text = tk.Text(log_frame, wrap="none", height=22)
        self.log_text.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=6)
        log_scroll_y = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        log_scroll_y.pack(side="right", fill="y", pady=6)
        self.log_text.configure(yscrollcommand=log_scroll_y.set, state="disabled")

        status_bar = ttk.Frame(self.root)
        status_bar.pack(fill="x", side="bottom")
        ttk.Label(status_bar, textvariable=self.status_var, anchor="w").pack(
            fill="x", padx=12, pady=4
        )

    def _pick_folder(self) -> None:
        path = filedialog.askdirectory(title="Select RTF / PDF Folder")
        if path:
            self.folder_path_var.set(path)

    def _pick_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Title Excel (FILENAME + FINAL_TITLE)",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if path:
            self.excel_path_var.set(path)

    def _validate_inputs(self) -> bool:
        folder_path = self.folder_path_var.get().strip()
        if not folder_path:
            messagebox.showwarning("Notice", "Please select an RTF folder first.")
            return False
        if not os.path.isdir(folder_path):
            messagebox.showerror("Error", f"Folder does not exist:\n{folder_path}")
            return False
        return True

    def _on_run(self) -> None:
        if not self._validate_inputs():
            return

        folder_path = self.folder_path_var.get().strip()
        output_path = os.path.join(folder_path, DEFAULT_OUTPUT_FILENAME)
        overwrite_output = False

        if os.path.exists(output_path):
            overwrite_output = messagebox.askyesno(
                "Confirm Overwrite",
                f"{DEFAULT_OUTPUT_FILENAME} already exists in this folder.\n\n"
                "Do you want to overwrite it?",
            )
            if not overwrite_output:
                return

        confirm = messagebox.askyesno(
            "Confirm Workflow",
            "This workflow will:\n"
            "  1. Let you pick which RTF files to include.\n"
            "  2. Convert the selected RTFs to PDF using Microsoft Word.\n"
            "  3. Pop up a dialog so you can adjust the combine order.\n"
            "  4. Write TOC.xlsx with extracted titles.\n"
            "  5. Add a bookmark to each generated PDF.\n"
            "  6. Combine into one PDF (or separate T/F/L files if that option\n"
            "     is checked), each with a clickable TOC.\n\n"
            "Existing PDFs may be overwritten. Continue?",
        )
        if not confirm:
            return

        recursive = self.recursive_var.get()
        try:
            rtf_files = scan_rtf_files(folder_path, recursive=recursive)
        except Exception as exc:
            messagebox.showerror("Error", f"Failed to scan RTF files:\n{exc}")
            return
        if not rtf_files:
            messagebox.showwarning("Notice", "No RTF files found in this folder.")
            return

        selected = self._select_files("Select RTF files to convert & combine", rtf_files)
        if selected is None:
            self._log("[INFO] File selection cancelled. Workflow aborted.")
            return

        self._overwrite_output = overwrite_output
        self._start_phase1(selected)

    def _select_files(
        self,
        title: str,
        paths: list[str],
        unchecked_paths: set[str] | None = None,
    ) -> Optional[list[str]]:
        """Show the checklist dialog; return the chosen paths, or None if the
        user cancelled or selected nothing."""
        dialog = FileSelectDialog(self.root, title, paths, unchecked_paths=unchecked_paths)
        self.root.wait_window(dialog.top)
        if not dialog.confirmed or not dialog.selected_paths:
            return None
        return dialog.selected_paths

    def _start_phase1(self, rtf_files: list[str]) -> None:
        if self._worker and self._worker.is_alive():
            messagebox.showinfo(
                "Notice", "A task is already running. Please wait for it to finish."
            )
            return

        self._set_busy(True)
        self._log("=== SAS-TOC Workflow (RTF -> combined PDF) ===")
        self._log(f"[Phase 1/2] Converting {len(rtf_files)} selected RTF file(s) to PDF...")

        folder_path = self.folder_path_var.get().strip()
        recursive = self.recursive_var.get()
        overwrite_pdfs = self.overwrite_pdfs_var.get()
        create_toc = self.create_toc_var.get()
        split_by_tfl = self.split_tfl_var.get()
        skip_bad_files = self.skip_bad_var.get()
        overwrite_output = self._overwrite_output

        def worker() -> None:
            try:
                phase1 = run_rtf_conversion_phase(
                    folder_path,
                    recursive=recursive,
                    overwrite_pdfs=overwrite_pdfs,
                    overwrite_output=overwrite_output,
                    create_toc=create_toc,
                    split_by_tfl=split_by_tfl,
                    skip_bad_files=skip_bad_files,
                    rtf_files=rtf_files,
                    on_progress=self._enqueue_log,
                )
                self._enqueue("phase1_done", phase1)
            except Exception as exc:
                logger.exception("Phase 1 worker failed")
                self._enqueue_log(f"[ERROR] {exc}")
                self._enqueue("error", f"The RTF-to-PDF conversion failed:\n\n{exc}")
                self._enqueue("done", None)

        self._worker = threading.Thread(target=worker, daemon=True)
        self._worker.start()

    def _resolve_excel_path(self, folder_path: str) -> Optional[str]:
        """Return the title Excel to use for the PDF-only combine, or None.

        Order: a manually chosen Excel wins; otherwise the folder's TOC.xlsx if
        present; otherwise prompt the user to pick one.
        """
        manual = self.excel_path_var.get().strip()
        if manual:
            if not os.path.isfile(manual):
                messagebox.showerror("Error", f"Excel file not found:\n{manual}")
                return None
            return manual

        default_toc = os.path.join(folder_path, "TOC.xlsx")
        if os.path.isfile(default_toc):
            self._log(f"[INFO] Using existing title Excel: {default_toc}")
            return default_toc

        picked = filedialog.askopenfilename(
            title="No TOC.xlsx found - select a title Excel (FILENAME + FINAL_TITLE)",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
        )
        if not picked:
            messagebox.showwarning(
                "Notice",
                "No title Excel selected. Combining existing PDFs needs a "
                "FILENAME + FINAL_TITLE Excel (or a TOC.xlsx in the folder).",
            )
            return None
        return picked

    def _on_run_pdf_only(self) -> None:
        if not self._validate_inputs():
            return

        folder_path = self.folder_path_var.get().strip()

        excel_path = self._resolve_excel_path(folder_path)
        if not excel_path:
            return

        output_path = os.path.join(folder_path, DEFAULT_OUTPUT_FILENAME)
        overwrite_output = False
        if os.path.exists(output_path):
            overwrite_output = messagebox.askyesno(
                "Confirm Overwrite",
                f"{DEFAULT_OUTPUT_FILENAME} already exists in this folder.\n\n"
                "Do you want to overwrite it?",
            )
            if not overwrite_output:
                return

        confirm = messagebox.askyesno(
            "Confirm Combine Existing PDFs",
            "This will (no RTF conversion / Microsoft Word is NOT used):\n"
            "  1. Let you pick which existing PDFs to include.\n"
            "  2. Take titles from the Excel above.\n"
            "  3. Pop up a dialog so you can adjust the combine order.\n"
            "  4. Write TOC.xlsx, add a bookmark to each PDF.\n"
            "  5. Combine into one PDF (or separate T/F/L files if that option\n"
            "     is checked), each with a clickable TOC.\n\n"
            "Continue?",
        )
        if not confirm:
            return

        try:
            pdf_files = scan_pdf_folder(folder_path, output_filename=DEFAULT_OUTPUT_FILENAME)
        except Exception as exc:
            messagebox.showerror("Error", f"Failed to scan PDF files:\n{exc}")
            return
        if not pdf_files:
            messagebox.showwarning("Notice", "No PDF files found in this folder.")
            return

        # Resume: if a previous stopped run left a partial + manifest, offer to
        # continue it and auto-uncheck the files already folded into the partial.
        base_pdf = ""
        already_names: set[str] = set()
        resume = find_partial_resume(folder_path, DEFAULT_OUTPUT_FILENAME)
        if resume is not None:
            partial_path, resume_names = resume
            if messagebox.askyesno(
                "Resume Previous Combine",
                f"Found an unfinished '{os.path.basename(partial_path)}' from a "
                "previous run.\n\n"
                "Resume it? The files already combined into it will be "
                "un-checked automatically, and the rest will be appended to form "
                "one complete PDF.",
            ):
                base_pdf = partial_path
                already_names = resume_names
                overwrite_output = True  # the complete output replaces any prior one

        self._overwrite_output = overwrite_output
        self._select_and_launch_combine(
            excel_path, pdf_files, base_pdf, already_names, release_busy_on_cancel=False
        )

    def _select_and_launch_combine(
        self,
        excel_path: str,
        pdf_files: list,
        base_pdf: str,
        already_names: set,
        release_busy_on_cancel: bool,
    ) -> None:
        """Show the include-checklist (already-combined files pre-unchecked) and
        launch the PDF-only combine. Shared by the manual "Combine Existing PDFs"
        entry and the auto-resume after a stop.

        ``release_busy_on_cancel`` is True when called mid-run (the auto-resume,
        where the UI is already busy) so cancelling the checklist frees the UI;
        it is False for the manual entry, which hasn't set the busy state yet.
        """
        unchecked = {
            pdf.path for pdf in pdf_files
            if os.path.basename(pdf.path) in already_names
        }
        selected = self._select_files(
            "Select PDF files to combine",
            [pdf.path for pdf in pdf_files],
            unchecked_paths=unchecked,
        )
        if selected is None:
            self._log("[INFO] File selection cancelled. Workflow aborted.")
            if release_busy_on_cancel:
                self._set_busy(False)
            return
        self._start_pdf_only_phase1(excel_path, set(selected), base_pdf)

    def _start_pdf_only_phase1(
        self, excel_path: str, selected_pdf_paths: set, base_pdf: str = ""
    ) -> None:
        if self._worker and self._worker.is_alive():
            messagebox.showinfo(
                "Notice", "A task is already running. Please wait for it to finish."
            )
            return

        self._set_busy(True)
        self._log("=== Combine Existing PDFs (no RTF conversion) ===")
        self._log("[Phase 1/2] Scanning existing PDFs and reading titles...")

        folder_path = self.folder_path_var.get().strip()
        create_toc = self.create_toc_var.get()
        split_by_tfl = self.split_tfl_var.get()
        skip_bad_files = self.skip_bad_var.get()
        overwrite_output = self._overwrite_output

        def worker() -> None:
            try:
                phase1 = build_pdf_phase1(
                    folder_path,
                    excel_path,
                    overwrite_output=overwrite_output,
                    create_toc=create_toc,
                    split_by_tfl=split_by_tfl,
                    skip_bad_files=skip_bad_files,
                    base_pdf=base_pdf,
                    selected_pdf_paths=selected_pdf_paths,
                    on_progress=self._enqueue_log,
                )
                self._enqueue("phase1_done", phase1)
            except Exception as exc:
                logger.exception("PDF-only phase 1 worker failed")
                self._enqueue_log(f"[ERROR] {exc}")
                self._enqueue("error", f"Reading the existing PDFs failed:\n\n{exc}")
                self._enqueue("done", None)

        self._worker = threading.Thread(target=worker, daemon=True)
        self._worker.start()

    def _start_phase2(
        self,
        phase1: Phase1Result,
        ordered_results: list,
        reuse_existing_toc: bool = False,
    ) -> None:
        """Kick off phase 2 (bookmark + combine) on a background worker thread.

        ``reuse_existing_toc=True`` means the title-review pause already wrote and
        opened TOC.xlsx for the user, so run_combine_phase should read that edited
        file instead of regenerating it (which would discard the user's titles).
        """
        self._log("[Phase 2/2] Writing TOC.xlsx, bookmarks, and combined PDF...")

        def confirm_write(combined: int, total: int) -> bool:
            """Runs on the worker thread; blocks until the GUI answers the
            'create the final file?' prompt. Used so every combine (complete or
            not) is confirmed before anything is written to disk."""
            event = threading.Event()
            holder = {"answer": False}
            self._enqueue(
                "confirm_write",
                {"combined": combined, "total": total, "event": event, "holder": holder},
            )
            event.wait()
            return holder["answer"]

        def worker() -> None:
            try:
                result = run_combine_phase(
                    phase1,
                    ordered_results,
                    reuse_existing_toc=reuse_existing_toc,
                    confirm_write=confirm_write,
                    on_progress=self._enqueue_log,
                )
                self._enqueue_log(_summary_line(result))
                if result.toc_excel_path:
                    self._enqueue_log(f"TOC Excel: {result.toc_excel_path}")
                if len(result.output_paths) > 1:
                    self._enqueue_log(f"Output files ({len(result.output_paths)}):")
                    for path in result.output_paths:
                        self._enqueue_log(f"  - {path}")
                elif result.output_path:
                    self._enqueue_log(f"Output file: {result.output_path}")
                if result.skipped_files:
                    self._enqueue_log(
                        f"[WARNING] {len(result.skipped_files)} file(s) were skipped: "
                        + ", ".join(result.skipped_files)
                    )
                    self._enqueue("skipped", list(result.skipped_files))
                # Success path: release the UI.
                self._enqueue("done", None)
            except CombineCancelledError:
                # User declined the "create the final file?" prompt: nothing was
                # written. Keep the individual PDFs / TOC / any partial as-is.
                self._enqueue_log(
                    "[INFO] Cancelled - no combined file was created. Your "
                    "individual PDFs and TOC.xlsx were kept."
                )
                self._enqueue("done", None)
            except CombineStoppedError as stopped:
                # Stopped with a partial saved. Hand off to the GUI thread to ask
                # "combined X of Y - continue?". Deliberately DO NOT enqueue "done"
                # here: the combine_stopped handler owns the busy state (starting a
                # resume keeps it busy; choosing No releases it). A stray "done"
                # would wrongly unlock the UI mid-resume.
                self._enqueue(
                    "combine_stopped",
                    {
                        "combined": stopped.combined,
                        "total": stopped.total,
                        "partial_path": stopped.partial_path,
                        "stopped_file": stopped.stopped_file,
                    },
                )
            except Exception as exc:
                logger.exception("Phase 2 worker failed")
                hint = (
                    "Your PDFs and TOC.xlsx were kept (and any successful files "
                    "were saved to combined_pdf_partial.pdf). You can retry with "
                    "'Combine Existing PDFs + Add Bookmarks' without re-converting."
                )
                self._enqueue_log(f"[ERROR] {exc}")
                self._enqueue_log(f"[HINT] {hint}")
                self._enqueue("error", f"The combine step failed:\n\n{exc}\n\n{hint}")
                # Plain error path: release the UI.
                self._enqueue("done", None)

        self._worker = threading.Thread(target=worker, daemon=True)
        self._worker.start()

    def _handle_phase1_done(self, phase1: Phase1Result) -> None:
        """Runs on the GUI thread once phase 1 (conversion or PDF scan) finishes.

        This method drives the interactive "between phases" steps in order, each
        of which can abort the whole workflow:
          1. Optionally pull in existing PDFs from other folders.
          2. Sort dialog - let the user set the combine order.
          3. Title review - pause and let the user fix titles in Excel.
        Only if all of them are confirmed do we kick off phase 2 (the combine).
        Shared by both entry points (RTF workflow and Combine Existing PDFs).
        """
        self._log(
            f"[Phase 1/2] complete: rtf_total={phase1.rtf_total} "
            f"converted={phase1.rtf_converted} skipped={phase1.rtf_skipped} "
            f"failed={phase1.rtf_failed}."
        )

        # Checkpoint (RTF flow only): confirm the conversion result before
        # moving on to combine. Combine Existing PDFs has no convert step, so
        # from_conversion is False there and this is skipped.
        if phase1.from_conversion:
            failed_note = (
                f" ({phase1.rtf_failed} failed)" if phase1.rtf_failed else ""
            )
            if not messagebox.askyesno(
                "Conversion Complete",
                f"Converted {phase1.rtf_converted} of {phase1.rtf_total} RTF "
                f"file(s){failed_note}.\n\nContinue to combine?",
            ):
                self._log("[INFO] Stopped after conversion by user. Workflow aborted.")
                self._enqueue("done", None)
                return

        # Step 1: optional "add existing PDFs from another folder" prompt.
        self._add_existing_pdfs(phase1)

        # Step 2: combine-order dialog. Cancelling here aborts the workflow.
        self._log("[Phase 1/2] Opening combine-order dialog...")
        self.status_var.set("Waiting for combine order...")

        dialog = SortDialog(self.root, phase1)
        self.root.wait_window(dialog.top)

        if not dialog.confirmed or not dialog.ordered_results:
            self._log("[INFO] Combine order dialog cancelled by user. Workflow aborted.")
            self._enqueue("done", None)
            return

        # Step 3: title-review pause. Opens TOC.xlsx for hand-editing; cancelling
        # here also aborts. On confirm, phase 2 is told to reuse the edited file.
        if not self._review_titles(phase1, dialog.ordered_results):
            self._log("[INFO] Title review cancelled by user. Workflow aborted.")
            self._enqueue("done", None)
            return

        # All interactive steps confirmed -> start the combine, reusing the
        # TOC.xlsx the user just reviewed so their titles are not overwritten.
        self.status_var.set("Working...")
        self._start_phase2(phase1, dialog.ordered_results, reuse_existing_toc=True)

    def _review_titles(self, phase1: Phase1Result, ordered_results: list) -> bool:
        """Title-review pause between the sort dialog and the combine.

        Why this exists: titles are read from the Word/RTF page header, but that
        extraction sometimes fails (blank or wrong FINAL_TITLE). This step gives
        the user a chance to fix them by hand before anything is combined.

        How it works:
          1. Write TOC.xlsx now (on the GUI thread) from the ordered results.
          2. Open it in Excel so the user can edit the FINAL_TITLE column.
          3. Block on an OK/Cancel dialog until the user has saved their edits.
        Because phase 2 is later told to REUSE this same TOC.xlsx (rather than
        regenerate it), the titles saved here flow straight into the per-PDF
        bookmarks and the clickable TOC page.

        Note: only titles are meant to be edited here - the combine order is
        already fixed by the sort dialog, and editing the FILENAME column would
        break matching (that file would then be reported as missing).

        Returns True to proceed with the combine, False if the user cancelled
        (or TOC.xlsx could not be written).
        """
        self.status_var.set("Waiting for title review...")

        # 1. Write TOC.xlsx up front so the user has a file to edit. If this
        #    fails there is nothing to review, so abort.
        try:
            toc_path = write_toc_excel(phase1.folder_path, ordered_results)
        except Exception as exc:
            messagebox.showerror("Error", f"Failed to write TOC.xlsx:\n{exc}")
            return False

        # 2. Open the file in the OS default app (Excel on Windows). If it can't
        #    be opened automatically we don't fail - we just tell the user where
        #    the file is so they can open it by hand.
        self._log(f"[Phase 1/2] TOC.xlsx written for review: {toc_path}")
        try:
            os.startfile(toc_path)  # Windows: open in the default app (Excel)
        except Exception as exc:
            self._log(f"[WARNING] Could not open Excel automatically ({exc}).")
            self._log(f"[INFO] Please open and edit it manually: {toc_path}")

        # 3. Block until the user confirms. They must SAVE in Excel before
        #    clicking OK, since phase 2 re-reads the file from disk (it reads
        #    read-only, so leaving Excel open is fine). OK -> True, Cancel -> False.
        return messagebox.askokcancel(
            "Review / Edit Titles",
            "TOC.xlsx has been opened in Excel.\n\n"
            "Check the FINAL_TITLE column and fill in or fix any titles that are "
            "missing or wrong (some may be blank if they couldn't be read from "
            "the report header).\n\n"
            "Then SAVE the file (Ctrl+S) - you can leave Excel open.\n\n"
            "Click OK to combine using the saved titles, or Cancel to abort.",
        )

    def _add_existing_pdfs(self, phase1: Phase1Result) -> None:
        """Optional step between conversion and combine: let the user pull in
        already-existing PDFs (from other folders) to combine with the converted
        ones. Copies are made into the working folder; originals are untouched."""
        while True:
            if not messagebox.askyesno(
                "Add Existing PDFs",
                "Add existing PDFs from a folder to combine with these files?\n\n"
                "(They will be copied into the working folder; your original "
                "files are not modified. Their file name is used as the title.)",
            ):
                return

            folder = filedialog.askdirectory(title="Select a folder of existing PDFs")
            if not folder:
                continue

            try:
                pdf_files = scan_pdf_folder(folder, output_filename=DEFAULT_OUTPUT_FILENAME)
            except Exception as exc:
                messagebox.showerror("Error", f"Failed to scan PDF files:\n{exc}")
                continue
            if not pdf_files:
                messagebox.showwarning("Notice", "No PDF files found in that folder.")
                continue

            selected = self._select_files(
                "Select PDF files to add", [pdf.path for pdf in pdf_files]
            )
            if not selected:
                continue

            added = add_external_pdfs(phase1.folder_path, selected, on_progress=self._log)
            phase1.successful_results.extend(added)
            self._log(f"[INFO] Added {len(added)} existing PDF(s) to this run.")

    def _handle_combine_stopped(self, data: dict) -> None:
        """A stop-mode combine saved a partial - show X/Y and offer to continue.

        Runs on the GUI thread and OWNS the busy state for the stop case (the
        worker deliberately did not send "done"): choosing Yes starts a resume
        that keeps the UI busy; choosing No releases it. This is what prevents a
        stray "done" from unlocking the UI mid-resume (the race in the plan).
        """
        combined = data["combined"]
        total = data["total"]
        remaining = max(0, total - combined)
        partial = data["partial_path"]

        # Step 1: ask whether to SAVE the completed files first. (combine_pdfs
        # already wrote the partial; if the user declines we delete it again.)
        if not messagebox.askyesno(
            "Save Completed Files?",
            f"Combined {combined} of {total} file(s).\n\n"
            f"'{data['stopped_file']}' couldn't be added, so the set isn't "
            f"complete.\n\nSave the {combined} completed file(s) now, so you can "
            "continue later without redoing them?",
        ):
            manifest = os.path.splitext(partial)[0] + ".filelist.txt"
            for leftover in (partial, manifest):
                if os.path.exists(leftover):
                    try:
                        os.remove(leftover)
                    except OSError:
                        pass
            self._log("[INFO] The completed files were NOT saved (discarded).")
            self._set_busy(False)
            return
        self._log(
            f"[INFO] Saved {combined} completed file(s) to "
            f"{os.path.basename(partial)}."
        )

        # Step 2: ask whether to CONTINUE combining the rest now.
        if not messagebox.askyesno(
            "Continue Combining?",
            f"Saved {combined} of {total}. Fix or replace "
            f"'{data['stopped_file']}', then continue combining the remaining "
            f"{remaining}?\n\n"
            "(If it can't be fixed, click No and re-run with 'skip the bad file' "
            "checked - continuing without fixing it will just stop at the same "
            "file again.)\n\nContinue now?",
        ):
            self._log(
                "[INFO] Stopped. The saved partial was kept - you can resume "
                "later with 'Combine Existing PDFs + Add Bookmarks'."
            )
            self._set_busy(False)
            return
        self._begin_resume()

    def _begin_resume(self) -> None:
        """Start a resume combine from the leftover partial (with checklist).

        Reuses the existing resume machinery: detect the partial + its manifest,
        pre-uncheck the already-combined files, and combine the partial + the
        rest into one complete file. The UI stays busy throughout.
        """
        folder_path = self.folder_path_var.get().strip()
        resume = find_partial_resume(folder_path, DEFAULT_OUTPUT_FILENAME)
        if resume is None:
            self._log("[ERROR] Could not find the partial file to resume from.")
            messagebox.showerror(
                "Error", "Could not find the partial file to resume from."
            )
            self._set_busy(False)
            return
        partial_path, already_names = resume

        excel_path = self._resolve_excel_path(folder_path)
        if not excel_path:
            self._set_busy(False)
            return
        try:
            pdf_files = scan_pdf_folder(folder_path, output_filename=DEFAULT_OUTPUT_FILENAME)
        except Exception as exc:
            messagebox.showerror("Error", f"Failed to scan PDF files:\n{exc}")
            self._set_busy(False)
            return

        # Reuse the shared checklist+launch path (already-combined files start
        # unchecked). release_busy_on_cancel=True because the UI is busy from the
        # stopped run, so a cancel here must free it.
        self._overwrite_output = True  # the complete output replaces any prior one
        self._select_and_launch_combine(
            excel_path, pdf_files, partial_path, already_names,
            release_busy_on_cancel=True,
        )

    def _enqueue(self, kind: str, payload: Any) -> None:
        self._message_queue.put((kind, payload))

    def _enqueue_log(self, message: str) -> None:
        self._message_queue.put(("log", message))

    def _drain_queue(self) -> None:
        try:
            while True:
                kind, payload = self._message_queue.get_nowait()
                if kind == "log":
                    self._log(str(payload))
                elif kind == "phase1_done":
                    self._handle_phase1_done(payload)
                elif kind == "skipped":
                    messagebox.showwarning(
                        "Files Skipped",
                        "These file(s) could not be combined and were skipped:\n\n"
                        + "\n".join(payload),
                    )
                elif kind == "error":
                    messagebox.showerror("Error", str(payload))
                elif kind == "confirm_write":
                    payload["holder"]["answer"] = messagebox.askyesno(
                        "Create Combined File?",
                        f"Combined {payload['combined']} of {payload['total']} "
                        f"file(s).\n\nCreate the final {DEFAULT_OUTPUT_FILENAME} now?",
                    )
                    payload["event"].set()
                elif kind == "combine_stopped":
                    self._handle_combine_stopped(payload)
                elif kind == "done":
                    self._set_busy(False)
        except queue.Empty:
            pass
        finally:
            self.root.after(100, self._drain_queue)

    def _log(self, message: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _set_busy(self, busy: bool) -> None:
        state = "disabled" if busy else "normal"
        self.browse_folder_btn.configure(state=state)
        self.browse_excel_btn.configure(state=state)
        self.recursive_checkbox.configure(state=state)
        self.overwrite_pdfs_checkbox.configure(state=state)
        self.create_toc_checkbox.configure(state=state)
        self.split_tfl_checkbox.configure(state=state)
        self.skip_bad_checkbox.configure(state=state)
        self.run_btn.configure(state=state)
        self.run_pdf_only_btn.configure(state=state)
        self.status_var.set("Working..." if busy else "Ready")


def _summary_line(result: WorkflowResult) -> str:
    return (
        f"[Summary] rtf_total={result.rtf_total} "
        f"converted={result.rtf_converted} skipped={result.rtf_skipped} "
        f"failed={result.rtf_failed} matched={result.matched} "
        f"bookmarks_written={result.bookmarks_written} "
        f"bookmark_failures={result.bookmark_failures} "
        f"missing_pdfs={result.missing_pdfs} unmatched_pdfs={result.unmatched_pdfs} "
        f"combined_files={result.combined_files} total_pages={result.total_pages} "
        f"toc_pages={result.toc_pages} skipped={len(result.skipped_files)}"
    )


def launch() -> None:
    root = tk.Tk()
    MainWindow(root)
    root.mainloop()
