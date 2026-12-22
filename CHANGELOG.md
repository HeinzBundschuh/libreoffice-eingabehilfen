# Changelog

## 1.2.1 – 2026-12-22

- Update check: LibreOffice's Extension Manager now finds new versions on GitHub
  (*Check for Updates*); `update.xml` in the repository announces the current version

## 1.2.0 – 2026-12-21

- **Input mode** for Calc: right-click → *Eingabemodus ein* turns the sheet pale and leaves only the
  free (non-formula) cells of the input areas bright and writable; formulas and the rest of the sheet
  are locked by sheet protection without password. *Eingabemodus aus* restores the sheet.
  The pale layer is not printed.

## 1.1.0 – 2026-12-08

- **Writer support**: smart spacing when words are moved inside a paragraph – by drag and drop or
  cut and paste, also at the start and end of a paragraph and independent of how the words were selected
  (Writer's own smart spacing fails there, see tdf#174809); cut and paste into another paragraph
  gets the spaces right too
- Writer: context menu *Namen großschreiben* for selected text (keeps formatting, one undo step)

## 1.0.0 – 2026-12-07

First release.

- Smart spacing when words are moved inside a cell (drag and drop or cut and paste)
- Context menu *Eingaben vertauschen* for two selected cells
- Context menu *Auswahlliste (alle Einträge)…* with all texts of the sheet or of the input area
- Input areas (*Als Eingabebereich festlegen* / *Eingabebereich aufheben*) with capital first letters
  for names and places and tidy spacing
