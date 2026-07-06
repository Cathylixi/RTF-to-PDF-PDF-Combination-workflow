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
4. It asks whether you want to **add existing PDFs** (from any other folder) to
   combine together with the converted ones — see below. You can skip this.
5. A window pops up so you can **arrange the order** — by group
   (Table / Figure / Listing / Other) and by individual file.
6. The tool then:
   - saves a **`TOC.xlsx`** list (file name + title),
   - adds a **bookmark** to each PDF,
   - **combines** them into one `combined_pdf.pdf`,
   - and adds a **clickable table-of-contents page** at the front.

**Options:** include subfolders, overwrite existing PDFs, turn the
table-of-contents page on/off, **split into separate T/F/L files**, and choose
**skip-vs-stop on a bad file** (both below).

**Result:** in the same folder you get one PDF per report, a `TOC.xlsx`, and
the final `combined_pdf.pdf` (or the separate `combined_table/figure/listing.pdf`
files if you chose to split).

---

## Mix converted RTFs with existing PDFs in one run

Sometimes only part of the package is RTF; the rest is already PDF (e.g. BIMO
listings). After the RTF conversion, the tool asks **"Add existing PDFs?"** — say
yes, pick a folder, and tick which PDFs to bring in (Select All available). They
join the converted files and everything is combined together, in the order you
set, into one output (or split T/F/L files).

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
Titles come from an Excel (two columns: `FILENAME` and `FINAL_TITLE`):

- Leave the **Title Excel** box blank and it automatically uses the `TOC.xlsx`
  already in the folder (handy right after a failed run).
- Or click **Browse Excel...** to pick your own title list.

Microsoft Word is not used in this mode.

---

## Split into separate T / F / L files

Check **Split into separate T/F/L files** and, instead of one big
`combined_pdf.pdf`, the tool makes one file per category:
`combined_table.pdf`, `combined_figure.pdf`, `combined_listing.pdf` — each with
its own bookmarks and clickable table of contents.

It's one or the other: with this checked you get **only** the split files, and
the single `combined_pdf.pdf` is **not** produced. Leave it unchecked to get the
one combined file instead.

Why you'd want this:
- Clients sometimes need Table / Figure / Listing kept apart for cross-checking.
- Listings are often huge; splitting keeps each file smaller and easier to open.

It works for both the RTF workflow and "Combine Existing PDFs". If one category
runs into a bad file, the other categories still finish. (Anything not
recognized as T/F/L would go to `combined_other.pdf`, but that normally
shouldn't happen.)

---

## If the combine fails partway

If a PDF can't be combined (for example a damaged or encrypted file), you choose
what happens with the checkbox **"On error, skip the bad file and finish
(else stop and keep a partial)"**:

**Skip (default, most convenient):** the tool **skips the bad file and keeps
combining the rest**, so one run gives you a complete `combined_pdf.pdf` (missing
only the bad file). The log and a popup list which files were skipped.

**Stop:** the tool **stops at the bad file and keeps the ones that already
worked**, saving them to `combined_pdf_partial.pdf`. The log shows exactly which
file (e.g. "file 10 of 25") stopped it. Your individual PDFs and `TOC.xlsx` stay
intact.

**Resuming after Stop (automatic de-dup):** later click **Combine Existing PDFs +
Add Bookmarks** on that folder. The tool notices the leftover partial and offers
to **resume** it: the files already inside the partial are **auto-unchecked and
marked "(already combined)"**, so you don't have to hunt for them. It then
appends the rest onto the partial to produce one complete file, and cleans up the
partial afterwards.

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
