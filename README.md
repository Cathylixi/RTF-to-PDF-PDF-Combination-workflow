# SAS-TOC Workflow Tool

This project is an end-to-end desktop tool that produces a combined PDF with
bookmarks and a clickable Table of Contents page from SAS TFL outputs. The
previous RTF-to-PDF tool, the PDF bookmark tool, and the Combine PDF tool have
all been merged into this single application.

It offers two entry points:

- **Run Full RTF-to-SAS-TOC Workflow** — convert a folder of `.rtf` files to
  PDF and combine them (optionally mixing in existing PDFs).
- **Combine Existing PDFs + Add Bookmarks** — combine PDFs you already have,
  skipping the Microsoft Word conversion entirely.

The output is a single `combined_pdf.pdf`. To keep categories apart, the file
checklist has **Table / Figure / Listing** quick-select buttons — pick one and
run once per category.

For a plain-language feature overview, see [FEATURES.md](FEATURES.md).

## Functionality

### A. Run Full RTF-to-SAS-TOC Workflow

The user selects **one folder** that contains the source `.rtf` files. The
tool then runs the pipeline:

1. Scan the `.rtf` files in the folder (and optionally subfolders).
2. **Pop up the file-selection checklist.** Every scanned RTF is listed with a
   checkbox (all checked by default, with `Select All` / `Clear All`). Only the
   checked files are processed.
3. Start Microsoft Word in the background and convert each selected RTF to a PDF
   next to the original file. The TFL title is extracted from the Word header at
   the same time.
4. **Conversion checkpoint.** A prompt reports `Converted X of Y RTF file(s)
   (Z failed)` and asks whether to continue to the combine (RTF flow only).
5. **Ask whether to add existing PDFs.** Optionally pick another folder and
   check which existing PDFs to bring in. Selected PDFs are **copied into the
   working folder** (originals untouched) and take their **file name as the
   title**. You can add from more than one folder.
6. **Pop up the Customize Combine Order dialog.** All files (converted + added)
   are grouped into `Table` / `Figure` / `Listing` / `Other`. You can re-order
   the four categories on the left and re-order individual files inside the
   selected category on the right. Click `Confirm` to continue, or `Cancel` to
   abort.
7. Write `TOC.xlsx` in the same folder, using the order you just chose:

   ```text
   FILENAME           FINAL_TITLE
   ```

   `FILENAME` is the base name of the file (no extension), for example
   `t-14-01-01`. `FINAL_TITLE` is the concatenated `Table / Figure / Listing`
   title from the Word page header (or the file name, for added PDFs).
8. **Pause for title review.** `TOC.xlsx` is opened in Excel and the workflow
   waits. Fix any missing or wrong titles in the `FINAL_TITLE` column (some may
   be blank when the header couldn't be read), **save**, and click `OK`. The
   combine step then **reuses this edited `TOC.xlsx`** (it is not overwritten),
   so your titles flow into the bookmarks and the clickable TOC. You can also
   **reorder rows here** (move whole rows — `FILENAME` + `FINAL_TITLE` together);
   the combine follows the saved row order, so this Excel is the final say on
   order, and step 6 only sets the starting order. Don't edit the `FILENAME`
   column itself (that breaks matching). Click `Cancel` to abort.
9. Read the (edited) `TOC.xlsx` and match each row to a PDF.
   `TOC.xlsx` is authoritative: **every row must resolve to a PDF in the folder**.
   If any listed file is missing, the run **stops with an error** naming the
   missing files (no partial output is produced) rather than silently skipping
   them. PDFs in the folder that are not listed in `TOC.xlsx` are left out.
10. Write one top-level bookmark into each matched PDF using `FINAL_TITLE`.
11. Combine the matched PDFs in the user-defined order, preserving each PDF's
    bookmarks. **Before the combined file is written**, a confirmation shows
    `Combined X of Y - create the final combined_pdf.pdf?` (Yes writes it, No
    skips creating it); this appears for every run, including a complete
    `Y of Y`. On Yes, a clickable Table of Contents page is optionally inserted.
    The result is a single `combined_pdf.pdf`. (To keep categories apart, use the
    **Table / Figure / Listing** quick-select buttons in the file checklist to
    combine one category per run.)

### B. Combine Existing PDFs + Add Bookmarks (skip conversion)

For when the outputs already exist as PDF (for example BIMO listings) and you do
not want to re-run the Word conversion. Microsoft Word is not used at all.

1. Select the folder of existing PDFs.
2. Titles come from the folder's `TOC.xlsx` (`FILENAME` + `FINAL_TITLE`
   columns). If the folder has no `TOC.xlsx`, you're prompted to pick a title
   Excel.
3. Pick which PDFs to include from the same checklist as above.
4. Adjust the combine order, then **review/edit titles** in the `TOC.xlsx` that
   pops up in Excel (same pause as the RTF workflow, step 8 above), then
   bookmark, combine, and (optionally) build the clickable TOC.

### Combine failure handling

A checkbox — **"On error, skip the bad file and finish (else stop and keep a
partial)"** — controls what happens when a PDF can't be combined (e.g. damaged or
encrypted):

- **Skip (tick the checkbox):** the bad file is skipped and the rest are
  combined, so a single run yields a complete output missing only that file.
  Skipped files are reported in the log and a popup.
- **Stop (default):** the tool stops at the bad file and asks two questions,
  reporting **`Combined X of Y files`** and naming the file that stopped it.
  `combine_pdfs` raises a `CombineStoppedError` carrying the `combined`/`total`
  counts and the partial path:
  1. **"Save the X completed files now?"** — Yes keeps them in
     `combined_pdf_partial.pdf` (+ a `..._partial.filelist.txt` manifest); No
     deletes the partial (nothing kept).
  2. If saved, **"Continue combining the rest now?"** — Yes re-opens the
     checklist with the already-saved files auto-unchecked and continues onto
     the partial. If it stops again, the same save/continue pair reappears, so
     multiple bad files can be handled one at a time. The manifest accumulates
     the **real source names across resumes** (never the partial's own name), so
     nothing already combined is ever re-combined. No keeps the saved partial
     for a later manual resume.

Conceptually a full `Y of Y` combine is just the perfect case of `X of Y`: you
always keep what's done and only ever add what's left.

**Resuming later (manual):** rerun **Combine Existing PDFs** on the folder — the
tool detects the leftover partial and offers to resume it (same auto-unchecking),
appends the rest onto the partial to form one complete PDF, and removes the
partial and its manifest afterwards.

> Continuing only helps if the bad file can be **fixed/replaced**; otherwise use
> **Skip**, since continuing will just stop at the same file again. (The stop /
> resume interaction applies to the single combined file; **split** mode keeps
> its per-category "one bad category is skipped, the rest finish" behavior.)

(If the combine fails only because the whole set is too large to write at once,
neither the skip nor the partial rescue can help.)

## Project Structure

```text
SAS-TOC workflow/
├── README.md
├── FEATURES.md
├── SAS_TOC_Workflow_Tool/
│   ├── SAS_TOC_Workflow_Tool.exe
│   └── _internal/
└── implementation/
    ├── main.py
    ├── requirements.txt
    ├── build.bat
    ├── ui/
    │   ├── __init__.py
    │   ├── main_window.py
    │   ├── sort_dialog.py
    │   └── file_select_dialog.py
    ├── core/
    │   ├── __init__.py
    │   ├── rtf_scanner.py
    │   ├── title_extractor.py
    │   ├── word_converter.py
    │   ├── toc_excel_writer.py
    │   ├── sorter.py
    │   ├── excel_reader.py
    │   ├── pdf_scanner.py
    │   ├── matcher.py
    │   ├── bookmark_writer.py
    │   ├── pdf_combiner.py
    │   ├── toc_generator.py
    │   └── workflow_runner.py
    └── utils/
        ├── __init__.py
        ├── models.py
        └── logger.py
```

## Directly Use

Double click:

```text
SAS_TOC_Workflow_Tool/SAS_TOC_Workflow_Tool.exe
```

Then either:

- select an RTF folder and click `Run Full RTF-to-SAS-TOC Workflow`, or
- select a folder of existing PDFs and click
  `Combine Existing PDFs + Add Bookmarks`.

## Run in Development

From the `implementation` folder:

```bash
pip install -r requirements.txt
python main.py
```

## Build

From the `implementation` folder:

```bat
build.bat
```

The packaged application will be generated under:

```text
implementation/dist/SAS_TOC_Workflow_Tool
```

The ready-to-use copy is placed under:

```text
SAS_TOC_Workflow_Tool/SAS_TOC_Workflow_Tool.exe
```

## Requirements

- Windows
- Microsoft Word installed (used for RTF rendering through COM)
- Python dependencies for development: `openpyxl`, `pypdf`, `PyMuPDF`,
  `pywin32`, and `pyinstaller`

## Notes

- The RTF-to-PDF stage is single-threaded because Word COM automation is
  not reliable for concurrent conversions.
- Each Word document is closed after conversion to avoid hidden
  `WINWORD.EXE` processes.
- The TFL title is detected by reading only the Word page headers and
  keeping only paragraphs that are centered. Boilerplate such as
  `Syndax Pharmaceuticals, Inc.`, `Protocol: ...`, and `Page X of Y` is
  filtered out automatically because those lines are not centered.
- `TOC.xlsx` is always regenerated to match the most recent run.
- Only the files you selected are combined; unrelated PDFs already present in
  the folder are not merged unless you deliberately bring them in through the
  **Add existing PDFs** step or the **Combine Existing PDFs** mode.
- Added existing PDFs are **copied** into the working folder (originals are never
  modified). If a name clashes with an existing file, an `_added` suffix is used.
- Generated outputs (`combined_pdf.pdf` and any `_partial` rescue files) are
  automatically excluded when the folder is re-scanned, so they are never fed
  back into a later combine.
- The final output is `combined_pdf.pdf` in the selected folder. To keep
  categories separate, use the **Table / Figure / Listing** quick-select buttons
  in the file checklist and run once per category.
- If `combined_pdf.pdf` already exists, the tool asks for confirmation
  before overwriting it.
- The combine-order dialog appears between the RTF-to-PDF stage and the
  TOC.xlsx stage. It sets the **initial** row order of `TOC.xlsx`; you can then
  reorder rows during the title-review pause, and the combine follows the
  **saved** `TOC.xlsx` row order. Re-ordering only changes the bookmark order
  and the page order of the combined PDF; it does not regenerate any PDFs.
- Cancelling the combine-order dialog aborts the rest of the workflow.
  The PDFs that were already generated remain in the folder.
- The `Create clickable TOC page in combined PDF` checkbox is enabled by
  default and uses PyMuPDF to draw the TOC pages.
- No files are uploaded online; the conversion happens locally through
  Microsoft Word and Python libraries.
