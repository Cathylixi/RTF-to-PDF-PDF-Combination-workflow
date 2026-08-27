# SAS-TOC Workflow Tool — What It Can Do

A Windows tool that turns a folder of SAS `.rtf` outputs into **one combined
PDF** with bookmarks and a clickable table of contents.

For how to use it, see [README.md](README.md).

---

## What you can do today (in the app)

1. **Pick one folder** of `.rtf` files.
2. A window pops up so you can **tick which files to include** (all checked by
   default, with Select All / Clear All). Only the checked files are processed.
3. The tool **turns the selected RTFs into PDFs** (using Microsoft Word in the
   background) and **reads each report's title** automatically.
4. It shows **"Converted X of Y RTF files — continue to combine?"** so you can
   check the conversion count before moving on. (Only in the RTF workflow.)
5. It asks whether you want to **add existing PDFs** (from any other folder) to
   combine together with the converted ones — see below. You can skip this.
6. A window pops up so you can **arrange the order** — by group
   (Table / Figure / Listing / Other) and by individual file.
7. **It pauses and opens `TOC.xlsx` in Excel so you can review and fix the
   titles.** Some titles can't always be read from the report header (they come
   up blank or wrong), so this is your chance to type them in. Fix the
   `FINAL_TITLE` column, **save (Ctrl+S)**, then click **OK** to continue. The
   titles you save here are the ones used in the bookmarks and the table of
   contents. **You can also change the order here:** step 6 set the *initial*
   row order, but this `TOC.xlsx` is the final say — move whole rows
   (`FILENAME` + `FINAL_TITLE` together) up or down and the combined PDF follows
   the saved row order. (Don't edit the `FILENAME` column itself — that would
   break matching.)
8. The tool then:
   - adds a **bookmark** to each PDF (using your reviewed titles),
   - **combines** them, and — **before writing the file** — asks
     **"Combined X of Y — create the final `combined_pdf.pdf`?"**. Click **Yes**
     to write it (or **No** to skip creating it and keep just the individual
     PDFs + `TOC.xlsx`). This confirmation shows every time, even for a complete
     `Y of Y` run.
   - adds a **clickable table-of-contents page** at the front.

**Options:** overwrite existing PDFs, turn the table-of-contents page on/off,
and choose **skip-vs-stop on a bad file** (below). You can also combine just one
category at a time (below).

**Result:** in the same folder you get one PDF per report, a `TOC.xlsx`, and
the final `combined_pdf.pdf`.

---

## Mix converted RTFs with existing PDFs in one run

Sometimes only part of the package is RTF; the rest is already PDF (e.g. BIMO
listings). After the RTF conversion, the tool asks **"Add existing PDFs?"** — say
yes, pick a folder, and tick which PDFs to bring in (Select All available). They
join the converted files and everything is combined together, in the order you
set, into one output.

- The added PDFs are **copied into the working folder** — your original files are
  never changed.
- Their **file name is used as the bookmark title** (they didn't go through Word,
  so there's no header title to read).
- You can add from more than one folder.

---

## Combine existing PDFs (skip conversion)

There is a second button, **"Combine Existing PDFs + Add Bookmarks"**, for when
your PDFs already exist and you do **not** want to re-run the slow Word
conversion — for example to retry after a failed combine, or for BIMO listings
produced elsewhere.

It also pops up the same **tick-which-files-to-include** checklist first, then
does the bookmark + combine + table-of-contents work, but skips conversion.
Titles come from the folder's `TOC.xlsx` (two columns: `FILENAME` and
`FINAL_TITLE`) — handy right after a failed run. If the folder has no `TOC.xlsx`,
you're prompted to pick a title Excel.

Microsoft Word is not used in this mode.

---

## Combine just Tables, just Figures, or just Listings

In the file-selection window, besides **Select All** / **Clear All**, there are
three quick buttons — **Table**, **Figure**, **Listing**. Clicking one checks
**only** the files of that category and unchecks the rest (based on the file
name — `t-...` = Table, `f-...` = Figure, `l-...` = Listing).

So to get category-separated outputs, run the workflow once per category:
pick **Table** → combine → rename the output; then **Figure** → combine; then
**Listing** → combine. Each run produces a normal `combined_pdf.pdf` containing
only that category.

Why you'd want this:
- Clients sometimes need Table / Figure / Listing kept apart for cross-checking.
- Listings are often huge; doing them alone keeps that file smaller.

---

## If the combine fails partway

If a PDF can't be combined (for example a damaged or encrypted file), you choose
what happens with the checkbox **"On error, skip the bad file and finish
(else stop and keep a partial)"**:

**Stop (default):** the tool **stops at the bad file** and asks you two things,
naming the file that stopped it and showing **"Combined X of Y"** (e.g.
"Combined 6 of 10"):

1. **"Save the X completed files now?"**
   - **Yes** → the X good files are kept in `combined_pdf_partial.pdf` so you
     don't redo them.
   - **No** → they're discarded (nothing kept).
2. Then, if you saved, **"Continue combining the rest now?"**
   - **Yes** → fix or replace the bad file, then it re-opens the file checklist
     with the already-saved files **auto-unchecked**, and continues onto the
     partial to build one complete file. If it hits *another* bad file, you get
     the same save/continue pair again — so you can work through them one at a
     time, and **nothing already combined is ever redone**.
   - **No** → it keeps the saved partial (and its list) so you can resume later
     from the **Combine Existing PDFs + Add Bookmarks** button, which does the
     same auto-unchecking.

Think of it as *"combine 200 of 200"* just being the perfect case of *"combine
X of Y"* — you always keep what's done and only ever add what's left.

**Skip (tick the checkbox):** the tool **skips the bad file and keeps combining
the rest**, so one run gives you a complete `combined_pdf.pdf` (missing only the
bad file). The log and a popup list which files were skipped. Use this when a
file is genuinely unusable and you just want to leave it out — otherwise Stop's
"continue" would just halt on it again.

(Note: if the combine fails only because the whole set is too large to write at
once, neither the skip nor the partial rescue can help — that case needs a
different fix.)

---

## Not built yet (ideas)

- **Pull the program name and output name from the report footer** into the
  TOC. FDA asks for this at submission, and today it's typed in by hand —
  reading it straight from the output would remove that manual step.

---

## Good to know

- Works on Windows and needs Microsoft Word installed.
- Everything runs on your computer — nothing is uploaded.

---

## How it works, step by step

The full RTF workflow runs in two stages. **Bookmarks are not added during the
PDF conversion — they are written in a separate step later**, and the combine is
driven by `TOC.xlsx`, not by "whatever PDFs happen to be in the folder".

### Stage 1 — Convert (and read titles)

1. Scan / pick the `.rtf` files.
2. Microsoft Word turns each selected RTF into a **plain PDF**.
3. At the same time, each report's **title is read** from the Word page header.
4. A checkpoint shows **"Converted X of Y — continue to combine?"**.

At the end of Stage 1 you just have ordinary PDFs — **no bookmarks yet**.

### (In between) — Order the files, then review titles

1. A dialog lets you group the files (Table / Figure / Listing / Other) and set
   the order. This order is what everything downstream follows.
2. The tool **writes `TOC.xlsx` and opens it in Excel, then pauses.** You fix any
   missing/wrong titles in the `FINAL_TITLE` column, **save**, and click **OK**.
   You can also **fine-tune the order** here by moving whole rows — the combine
   follows the saved row order, so this Excel is the final say on order (the
   dialog in the previous step only set the starting order).

### Stage 2 — Bookmark and combine (5 sub-steps)

1. **Read the (edited) `TOC.xlsx`** back in — using the titles you just saved.
2. **Collect the PDFs** in the chosen order.
3. **Match** each `TOC.xlsx` row to a real PDF file in the folder.
4. **Write a bookmark into each matched PDF.** Each individual PDF is rewritten so
   it permanently carries **one top-level bookmark** (its title, pointing at its
   first page) — you can open any single PDF on its own and still see it.
5. **Combine** the matched PDFs (keeping every PDF's bookmark) and add the
   **clickable table-of-contents page** at the front, built from those bookmarks.

### Two things both called "TOC" — don't mix them up

- **`TOC.xlsx`** — the title spreadsheet, written before the pause so you can
  edit it.
- **The clickable TOC page** — the front page of the combined PDF, drawn last
  from the bookmarks.

### What actually gets combined

`TOC.xlsx` is the **authoritative list** — it decides what gets combined, not the
folder contents:

- **Every file named in `TOC.xlsx` must be combined.** If a row in `TOC.xlsx`
  names a PDF that **isn't in the folder, the run stops with an error** (it lists
  the missing file names) instead of quietly leaving it out.
- Files are combined **in the `TOC.xlsx` order**.
- Extra PDFs sitting in the folder that are **not listed** in `TOC.xlsx` are **not**
  merged (you'll see a `not listed in Excel` warning for them).

**In one line:** convert + read titles → order → write `TOC.xlsx` → match files →
stamp a bookmark on each PDF → combine + draw the TOC page.

*(The "Combine Existing PDFs" mode skips Stage 1 entirely and starts at Stage 2,
taking titles from the Excel you provide instead of from Word headers.)*
