# Eingabehilfen für LibreOffice Calc und Writer

A LibreOffice extension that makes typing and rearranging text in **Calc** and **Writer** faster. Once installed,
it works in **every** spreadsheet and text document, without macros inside the documents and without the macro
security prompt.

*Deutsche Kurzbeschreibung weiter unten.*

![Context menu on a selected range](screenshots/eingabebereich.png)

## Features

**In every Calc document**

- **Smart spacing when moving words** inside a cell: drag a word with the mouse (or cut and paste it)
  and it gets a space to its neighbours – `9 Am Graben` → drag `9` to the end → `Am Graben 9`
  (Calc itself would give ` Am Graben9`). Normal typing and typo corrections are not touched;
  only whole words that were moved are fixed.
- **Swap two entries**: select two cells with **Ctrl+click**, right-click → *Eingaben vertauschen*.
  Works for text, numbers and formulas; **Ctrl+Z** undoes it in one step.
- **Selection list of all entries**: right-click → *Auswahlliste (alle Einträge)…* shows every text of
  the sheet (not only of the current column, like Calc's built-in *Selection List*), sorted and without
  duplicates. Double-click or *OK* enters it into the selected cell(s).

**In input areas** (select a range, right-click → *Als Eingabebereich festlegen*)

- **Capital first letters for names and places**: `lehner pinkafeld` → `Lehner Pinkafeld`,
  `von der leyen` → `von der Leyen`, `McDonald` stays `McDonald` (letters are only ever made capital,
  never small). Name particles like *von, van, der, de, zu* stay small; *am, im, an, bei, zum* stay small
  inside a name (`Haus am See`) but are capitalised at the start (`Am Graben`).
  E-mail addresses and links are left alone.
- **Tidy spaces**: `Graben9` → `Graben 9`, double spaces and spaces at the start/end are removed.
- The selection list shows **only the entries of this area**.
- **Input mode** (right-click → *Eingabemodus ein*): the whole sheet turns pale and only the free cells
  of the input areas stay bright – so you see at once where new data goes. Formulas and everything
  outside the input areas are locked (sheet protection without password), **Tab** jumps from one input
  cell to the next, and the cursor starts at the first empty input cell. Right-click → *Eingabemodus aus*
  brings the sheet back to normal. The pale layer is not printed.

**In every Writer document**

- **Smart spacing when moving words** inside a paragraph – reliably, also at the start and the end of a
  paragraph and no matter how the words were selected (double-click, mouse, keyboard):
  `9 Am Graben` → drag `9` to the end → `Am Graben 9`, cut `Am` from `Graben Am` and paste it at the
  start → `Am Graben`. Writer's own smart spacing fails in these cases
  ([tdf#174809](https://bugs.documentfoundation.org/show_bug.cgi?id=174809)).
  Cut and paste into another paragraph also gets the spaces right. Normal typing, Backspace and
  Ctrl+Backspace are not touched.
- **Capital first letters for names**: select text, right-click → *Namen großschreiben*
  (`thomas mann und ursula von der leyen` → `Thomas Mann und Ursula von der Leyen`).
  Only single letters are changed, so formatting stays as it is; **Ctrl+Z** undoes it in one step.

Input areas are ordinary named ranges `Eingabebereich_1`, `Eingabebereich_2`, … (see
**Sheet › Named Ranges and Expressions › Manage**). They are saved with the document, move along when
rows or columns are inserted, and can be removed with right-click → *Eingabebereich aufheben*.

![Swapping two entries](screenshots/eingaben-vertauschen.png)
![Selection list with all entries](screenshots/auswahlliste.png)

## Requirements

- LibreOffice 7.0 or newer (tested with 24.2 and 26.8), Windows, Linux or macOS
- Python script support – included in every standard installation of LibreOffice
  (on Windows only missing if *Python script provider* was deselected in a custom installation)

No further Python modules are needed; the extension only uses the Python standard library and the
UNO modules that come with LibreOffice.

## Installation

1. Download `Eingabehilfen.oxt` from the [latest release](https://github.com/HeinzBundschuh/libreoffice-eingabehilfen/releases/latest).
2. In LibreOffice: **Tools › Extension Manager › Add…** and select the file.
3. Restart LibreOffice.

To uninstall, remove *Eingabehilfen für Calc und Writer* in the Extension Manager.

### Updates

From version 1.2.1 on, LibreOffice finds new versions by itself: **Tools › Extension Manager ›
Check for Updates** (or automatically, if LibreOffice's online update check is switched on).
Older versions do not have this yet – please install 1.2.1 once by hand.

## Notes

- In Calc the corrections happen when you confirm the cell with **Enter**, because Calc reports a change only then.
- In Writer, moves *between* paragraphs are fixed for cut and paste; dragging words with the mouse is fixed
  within one paragraph.
- Every automatic correction is a separate step and can be undone with **Ctrl+Z**.
- The menu entries are in German.

## Building

The extension is a plain zip archive of the folder `src/`:

```
python build_oxt.py
```

The whole logic is in [`src/eingabehilfen.py`](src/eingabehilfen.py).

### Publishing a new version

1. Raise the version in `src/description.xml`, add an entry to `CHANGELOG.md`, run `python build_oxt.py`.
2. Create the GitHub release and attach `Eingabehilfen.oxt` (always with exactly this file name).
3. Only then raise the version in [`update.xml`](update.xml) to the same number and push it –
   that is what tells installed copies that an update is available.

---

## Deutsch

Erweiterung für LibreOffice Calc und Writer, die Eingabe und Umstellen von Text beschleunigt:

- **Textumstellung:** In einer Zelle verschobene Wörter bekommen automatisch Leerzeichen
  (`9 Am Graben` → „9“ ans Ende ziehen → `Am Graben 9`).
- **Rechtsklick → „Eingaben vertauschen“** für zwei mit Strg+Klick markierte Zellen.
- **Rechtsklick → „Auswahlliste (alle Einträge)…“** mit allen Texten des Blatts.
- **Rechtsklick → „Als Eingabebereich festlegen“:** dort zusätzlich große Anfangsbuchstaben
  (`von der leyen` → `von der Leyen`, `McDonald` bleibt) und Leerzeichen-Korrektur; die Auswahlliste
  zeigt nur die Einträge dieses Bereichs.
- **Rechtsklick → „Eingabemodus ein“:** das Blatt wird blass, nur die freien Zellen der
  Eingabebereiche bleiben kräftig und beschreibbar, Formeln sind geschützt; „Eingabemodus aus“
  stellt alles wieder her.
- **Writer – Textumstellung:** innerhalb eines Absatzes verschobene Wörter bekommen immer die richtigen
  Leerzeichen, auch am Absatzanfang und -ende und egal, wie markiert wurde.
- **Writer – Rechtsklick → „Namen großschreiben“** für markierten Text.

Installation: `Eingabehilfen.oxt` aus dem [aktuellen Release](https://github.com/HeinzBundschuh/libreoffice-eingabehilfen/releases/latest) herunterladen → **Extras › Extension Manager › Hinzufügen…** → LibreOffice neu starten.

Updates: ab Version 1.2.1 findet LibreOffice neue Versionen selbst – **Extras › Extension Manager ›
Nach Updates suchen**. Ältere Versionen können das noch nicht; bitte einmal 1.2.1 von Hand installieren.

## License

[Mozilla Public License 2.0](LICENSE) – the same license as LibreOffice itself.
