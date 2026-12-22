# -*- coding: utf-8 -*-
"""
Eingabehilfen - LibreOffice-Erweiterung fuer Calc und Writer

In jeder Calc-Datei:
  * Textumstellung: wird in einer Zelle ein Wort verschoben (Maus oder Ausschneiden/
    Einfuegen), bekommt es Leerzeichen zu den Nachbarn: "9 Am Graben" -> "Am Graben 9".
  * Rechtsklick -> "Eingaben vertauschen" (zwei Zellen mit Strg+Klick markiert).
  * Rechtsklick -> "Auswahlliste (alle Eintraege)..." - alle Texte des Blatts bzw.
    des Eingabebereichs, alphabetisch und ohne Doppelte.

Zusaetzlich in Eingabebereichen (Rechtsklick -> "Als Eingabebereich festlegen"):
  * Grosse Anfangsbuchstaben: "lehner pinkafeld" -> "Lehner Pinkafeld",
    "von der leyen" -> "von der Leyen", "McDonald" bleibt.
  * Leerzeichen aufraeumen: "Graben9" -> "Graben 9", doppelte Leerzeichen weg.
  * Die Auswahlliste zeigt nur die Eintraege dieses Bereichs.
In jedem Writer-Dokument:
  * Textumstellung: ein innerhalb eines Absatzes verschobenes Wort bekommt immer
    genau ein Leerzeichen zu seinen Nachbarn - auch am Absatzanfang und -ende und
    egal, wie es markiert wurde ("9 Am Graben" -> "Am Graben 9").
  * Rechtsklick auf markierten Text -> "Namen grossschreiben".

Eingabemodus (Calc, Rechtsklick -> "Eingabemodus ein"/"aus"): das Blatt wird blass,
nur die Eingabezellen der Eingabebereiche bleiben kraeftig und sind als einzige
beschreibbar; Formeln sind gesperrt. Tab springt von Eingabezelle zu Eingabezelle.

Eingabebereiche sind benannte Bereiche "Eingabebereich_1", "Eingabebereich_2" ...
(sichtbar unter Blatt -> Benannte Bereiche -> Verwalten) und wandern beim Einfuegen
von Zeilen/Spalten automatisch mit.
"""
import re
import difflib
import uno
import unohelper
from com.sun.star.task import XJob, XJobExecutor
from com.sun.star.util import XChangesListener
from com.sun.star.view import XSelectionChangeListener
from com.sun.star.ui import XContextMenuInterceptor
from com.sun.star.awt import XActionListener
from com.sun.star.ui.ContextMenuInterceptorAction import EXECUTE_MODIFIED, IGNORED
from com.sun.star.table.CellContentType import EMPTY, VALUE, TEXT, FORMULA

JOB = "at.heinz.eingabehilfen.Job"
BEFEHL = "at.heinz.eingabehilfen.Befehl"
PRAEFIX = "Eingabebereich_"
MAX_ZELLEN = 5000          # groessere Aenderungen (z. B. ganze Spalte) werden uebergangen

ADELSPARTIKEL = {"von", "vom", "zu", "van", "der", "den", "de", "del", "della",
                 "di", "da", "du", "des", "la", "le", "ten", "ter"}
VERBINDUNGSWOERTER = {"am", "im", "an", "auf", "bei", "zum", "zur", "und",
                      "y", "e", "in", "ob", "unter"}


# ============================================================
#  Textregeln
# ============================================================
def gross_schreiben(text):
    if "@" in text or "://" in text:          # E-Mail-Adressen und Links nicht anfassen
        return text
    erstes = True

    def wort(m):
        nonlocal erstes
        w = m.group(0)
        am_anfang, erstes = erstes, False
        klein = w.lower()
        if klein in ADELSPARTIKEL:
            return w
        if klein in VERBINDUNGSWOERTER and not am_anfang:
            return w
        return w[0].upper() + w[1:]
    return re.sub(r"(?<!\d)[^\W\d_]+(?:'[^\W\d_]+)?", wort, text)


def aufraeumen(text):
    text = re.sub(r"[ \t]{2,}", " ", text)
    return text.strip()


def leerzeichen(text):
    text = re.sub(r"(?<=[a-zäöüß])(?=\d)", " ", text)
    text = re.sub(r"(?<=\d)(?=[A-ZÄÖÜ][a-zäöüß])", " ", text)
    return aufraeumen(text)


def verschiebung_reparieren(alt, neu):
    """Wurde ein ganzes Wort innerhalb der Zelle verschoben, bekommt es
    Leerzeichen zu seinen Nachbarn."""
    if not alt or alt == neu or sorted(alt.replace(" ", "")) != sorted(neu.replace(" ", "")):
        return neu
    ops = difflib.SequenceMatcher(None, alt, neu, autojunk=False).get_opcodes()
    weg = [alt[i1:i2].strip() for op, i1, i2, j1, j2 in ops if op in ("delete", "replace")]
    for op, i1, i2, j1, j2 in ops:
        if op not in ("insert", "replace"):
            continue
        kern = neu[j1:j2].strip()
        if not kern or kern not in weg:
            continue
        p = alt.find(kern)
        vorher = alt[p - 1] if p > 0 else " "
        nachher = alt[p + len(kern)] if p + len(kern) < len(alt) else " "
        if not (vorher.isspace() and nachher.isspace()):
            continue
        links, rechts = neu[:j1], neu[j2:]
        if links and not links[-1].isspace():
            links += " "
        if rechts and not rechts[0].isspace():
            rechts = " " + rechts
        return aufraeumen(links + kern + rechts)
    return neu


# ============================================================
#  Hilfen fuer Zellen und Bereiche
# ============================================================
def _zellen(obj, grenze=MAX_ZELLEN):
    """Einzelzellen eines Bereichs / einer Mehrfachauswahl (leer, wenn zu gross)."""
    if obj is None:
        return []
    try:
        if obj.supportsService("com.sun.star.sheet.SheetCellRanges"):
            teile = [obj.getByIndex(i) for i in range(obj.Count)]
        elif obj.supportsService("com.sun.star.sheet.SheetCellRange") or \
                obj.supportsService("com.sun.star.sheet.SheetCell"):
            teile = [obj]
        else:
            return []
    except Exception:
        return []
    anzahl = 0
    for t in teile:
        a = t.RangeAddress
        anzahl += (a.EndRow - a.StartRow + 1) * (a.EndColumn - a.StartColumn + 1)
    if anzahl > grenze:
        return []
    zellen = []
    for t in teile:
        a = t.RangeAddress
        for r in range(a.EndRow - a.StartRow + 1):
            for c in range(a.EndColumn - a.StartColumn + 1):
                zellen.append(t.getCellByPosition(c, r))
    return zellen


def _eingabebereiche(doc):
    """[(name, CellRangeAddress)] aller Eingabebereiche des Dokuments."""
    erg = []
    try:
        nr = doc.NamedRanges
        for name in nr.ElementNames:
            if name.startswith(PRAEFIX):
                try:
                    zellen = nr.getByName(name).getReferredCells()
                    if zellen is not None:
                        erg.append((name, zellen.RangeAddress))
                except Exception:
                    pass
    except Exception:
        pass
    return erg


def _im_bereich(adr, ber):
    return (adr.Sheet == ber.Sheet and ber.StartColumn <= adr.Column <= ber.EndColumn
            and ber.StartRow <= adr.Row <= ber.EndRow)


def _bereich_von(doc, zelle):
    adr = zelle.CellAddress
    for name, ber in _eingabebereiche(doc):
        if _im_bereich(adr, ber):
            return name, ber
    return None


def _texte(bereich):
    """Alle festen Texte (keine Formelergebnisse) eines Bereichs, sortiert, ohne Doppelte."""
    from com.sun.star.sheet.CellFlags import STRING
    werte = set()
    try:
        fund = bereich.queryContentCells(STRING)
        for i in range(fund.Count):
            for zeile in fund.getByIndex(i).DataArray:
                for w in zeile:
                    if isinstance(w, str) and w.strip():
                        werte.add(w.strip())
    except Exception:
        pass
    return sorted(werte, key=str.casefold)


# ============================================================
#  Merker: letzter Inhalt der Textzellen (zum Erkennen von Verschiebungen)
# ============================================================
_merker = {}            # (RuntimeUID, Blattname, Spalte, Zeile) -> Text


def _schluessel(doc, zelle):
    a = zelle.CellAddress
    return (doc.RuntimeUID, zelle.Spreadsheet.Name, a.Column, a.Row)


def _merken(doc):
    from com.sun.star.sheet.CellFlags import STRING
    uid = doc.RuntimeUID
    for blatt in doc.Sheets:
        try:
            fund = blatt.queryContentCells(STRING)
            for i in range(fund.Count):
                teil = fund.getByIndex(i)
                a = teil.RangeAddress
                if (a.EndRow - a.StartRow + 1) * (a.EndColumn - a.StartColumn + 1) > 200000:
                    continue
                for r, zeile in enumerate(teil.DataArray):
                    for c, w in enumerate(zeile):
                        if isinstance(w, str) and w:
                            _merker[(uid, blatt.Name, a.StartColumn + c, a.StartRow + r)] = w
        except Exception:
            pass


# ============================================================
#  Reaktion auf Eingaben
# ============================================================
class _Aenderungen(unohelper.Base, XChangesListener):
    def __init__(self, doc):
        self.doc = doc

    def changesOccurred(self, ereignis):
        try:
            for aenderung in ereignis.Changes:
                if aenderung.Accessor != "cell-change":
                    continue
                for z in _zellen(aenderung.ReplacedElement):
                    self._zelle(z)
        except Exception:
            pass

    def _zelle(self, z):
        doc = self.doc
        key = _schluessel(doc, z)
        if z.Type != TEXT:
            _merker.pop(key, None)
            return
        jetzt = z.String
        neu = jetzt
        alt = _merker.get(key)
        if alt is not None:
            neu = verschiebung_reparieren(alt, neu)
        if _bereich_von(doc, z):
            neu = gross_schreiben(leerzeichen(neu))
        _merker[key] = neu
        if neu != jetzt:
            z.String = neu

    def disposing(self, ereignis):
        pass


# ============================================================
#  Kontextmenue
# ============================================================
def _befehl(name):
    return "service:%s?%s" % (BEFEHL, name)


class _Kontextmenue(unohelper.Base, XContextMenuInterceptor):
    def __init__(self, doc):
        self.doc = doc

    def notifyContextMenuExecute(self, ereignis):
        try:
            auswahl = ereignis.Selection.getSelection()
            zellen = _zellen(auswahl)
            if not zellen:
                return IGNORED
            eintraege = []
            if len(zellen) == 2:
                eintraege.append(("Eingaben vertauschen", _befehl("vertauschen")))
            eintraege.append(("Auswahlliste (alle Einträge)...", _befehl("auswahl")))
            blatt = zellen[0].Spreadsheet
            if _eingabemodus_aktiv(blatt):
                eintraege.append(("Eingabemodus aus", _befehl("modus_aus")))
            else:
                if _bereiche_auf_blatt(self.doc, blatt):
                    eintraege.append(("Eingabemodus ein", _befehl("modus_an")))
                if _bereich_von(self.doc, zellen[0]):
                    eintraege.append(("Eingabebereich aufheben", _befehl("bereich_aus")))
                elif len(zellen) > 1 and not auswahl.supportsService("com.sun.star.sheet.SheetCellRanges"):
                    eintraege.append(("Als Eingabebereich festlegen", _befehl("bereich_an")))
            menue = ereignis.ActionTriggerContainer
            for i, (text, url) in enumerate(eintraege):
                e = menue.createInstance("com.sun.star.ui.ActionTrigger")
                e.setPropertyValue("Text", text)
                e.setPropertyValue("CommandURL", url)
                menue.insertByIndex(i, e)
            t = menue.createInstance("com.sun.star.ui.ActionTriggerSeparator")
            t.setPropertyValue("SeparatorType", 0)
            menue.insertByIndex(len(eintraege), t)
            return EXECUTE_MODIFIED
        except Exception:
            return IGNORED


# ============================================================
#  Eingabemodus: Blatt blass, nur die Eingabezellen sind frei
# ============================================================
MODUS_FORM = "Eingabemodus_"
BLASS_DURCHSICHT = 25          # Prozent Durchsicht der weissen Abdeckung (0 = deckend)


def _bereiche_auf_blatt(doc, blatt):
    idx = blatt.RangeAddress.Sheet
    return [b for _, b in _eingabebereiche(doc) if b.Sheet == idx]


def _modus_formen(blatt):
    dp = blatt.DrawPage
    return [dp.getByIndex(i) for i in range(dp.Count)
            if dp.getByIndex(i).Name.startswith(MODUS_FORM)]


def _eingabemodus_aktiv(blatt):
    try:
        return bool(_modus_formen(blatt))
    except Exception:
        return False


def _meldung(ctx, doc, text):
    try:
        fenster = doc.CurrentController.Frame.ContainerWindow
        from com.sun.star.awt.MessageBoxType import INFOBOX
        fenster.Toolkit.createMessageBox(fenster, INFOBOX, 1, "Eingabemodus", text).execute()
    except Exception:
        pass


def _weisses_bild(ctx):
    """1x1-Pixel weisses PNG als Grafik (Bilder lassen sich - anders als Rechtecke -
    nicht versehentlich mit Text beschreiben)."""
    import zlib, struct
    def block(art, daten):
        return (struct.pack(">I", len(daten)) + art + daten
                + struct.pack(">I", zlib.crc32(art + daten) & 0xFFFFFFFF))
    png = (b"\x89PNG\r\n\x1a\n"
           + block(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
           + block(b"IDAT", zlib.compress(b"\x00\xff\xff\xff"))
           + block(b"IEND", b""))
    smgr = ctx.ServiceManager
    strom = smgr.createInstanceWithContext("com.sun.star.io.SequenceInputStream", ctx)
    strom.initialize((uno.ByteSequence(png),))
    from com.sun.star.beans import PropertyValue
    pv = PropertyValue()
    pv.Name, pv.Value = "InputStream", strom
    return smgr.createInstanceWithContext(
        "com.sun.star.graphic.GraphicProvider", ctx).queryGraphic((pv,))


def _intervalle(zeilen_frei, von, bis):
    """Zeilen von..bis, die NICHT frei sind, als [(start, ende)]."""
    erg, start = [], None
    for r in range(von, bis + 1):
        if r in zeilen_frei:
            if start is not None:
                erg.append((start, r - 1))
                start = None
        elif start is None:
            start = r
    if start is not None:
        erg.append((start, bis))
    return erg


def eingabemodus_ein(ctx, doc):
    blatt = doc.CurrentController.ActiveSheet
    bereiche = _bereiche_auf_blatt(doc, blatt)
    if not bereiche:
        _meldung(ctx, doc, "Auf diesem Blatt gibt es keinen Eingabebereich.\n"
                           "Bereich markieren -> Rechtsklick -> Als Eingabebereich festlegen.")
        return
    if blatt.isProtected():
        _meldung(ctx, doc, "Das Blatt ist bereits geschützt.\n"
                           "Bitte zuerst den Blattschutz aufheben (Extras -> Blatt schützen).")
        return
    # freie Zellen: leer oder feste Werte in den Eingabebereichen (Formeln bleiben gesperrt)
    frei = {}                                    # Spalte -> Menge der Zeilen
    for b in bereiche:
        teil = blatt.getCellRangeByPosition(b.StartColumn, b.StartRow, b.EndColumn, b.EndRow)
        formeln = teil.FormulaArray
        for r in range(b.EndRow - b.StartRow + 1):
            for c in range(b.EndColumn - b.StartColumn + 1):
                if not str(formeln[r][c]).startswith("="):
                    frei.setdefault(b.StartColumn + c, set()).add(b.StartRow + r)
    cur = blatt.createCursor()
    cur.gotoEndOfUsedArea(False)
    ende = cur.RangeAddress
    letzte_zeile = max([ende.EndRow] + [b.EndRow for b in bereiche])
    letzte_spalte = max([ende.EndColumn] + [b.EndColumn for b in bereiche])

    um = doc.UndoManager
    um.lock()                                    # Umschalten soll nicht im Rueckgaengig landen
    try:
        # 1. Zellschutz: freie Zellen entsperren, Blatt schuetzen
        for c, zeilen in frei.items():
            for r in zeilen:
                z = blatt.getCellByPosition(c, r)
                cp = z.CellProtection
                cp.IsLocked = False
                z.CellProtection = cp
        # 2. blasse Abdeckung: weisses, halb durchsichtiges Bild ueber allem anderen
        gruppen = []                             # [(spalte_von, spalte_bis, intervalle)]
        for c in range(letzte_spalte + 1):
            iv = _intervalle(frei.get(c, set()), 0, letzte_zeile)
            if gruppen and gruppen[-1][2] == iv and gruppen[-1][1] == c - 1:
                gruppen[-1] = (gruppen[-1][0], c, iv)
            else:
                gruppen.append((c, c, iv))
        dp = blatt.DrawPage
        bild = _weisses_bild(ctx)
        n = 0
        for c1, c2, iv in gruppen:
            for r1, r2 in iv:
                links_oben = blatt.getCellByPosition(c1, r1).Position
                rechts_unten = blatt.getCellByPosition(c2, r2)
                p2, g2 = rechts_unten.Position, rechts_unten.Size
                form = doc.createInstance("com.sun.star.drawing.GraphicObjectShape")
                dp.add(form)
                form.Position = links_oben
                groesse = uno.createUnoStruct("com.sun.star.awt.Size")
                groesse.Width = p2.X + g2.Width - links_oben.X
                groesse.Height = p2.Y + g2.Height - links_oben.Y
                form.Size = groesse
                n += 1
                form.Name = MODUS_FORM + str(n)
                form.Graphic = bild
                form.Transparency = BLASS_DURCHSICHT
                form.Printable = False
                form.MoveProtect = True
                form.SizeProtect = True
        blatt.protect("")
    finally:
        um.unlock()
    # Cursor in die erste freie leere Zelle setzen
    try:
        for b in bereiche:
            for r in range(b.StartRow, b.EndRow + 1):
                z = blatt.getCellByPosition(b.StartColumn, r)
                if r in frei.get(b.StartColumn, ()) and z.Type == EMPTY:
                    doc.CurrentController.select(z)
                    return
    except Exception:
        pass


def eingabemodus_aus(doc):
    blatt = doc.CurrentController.ActiveSheet
    um = doc.UndoManager
    um.lock()
    try:
        if blatt.isProtected():
            try:
                blatt.unprotect("")
            except Exception:
                pass                             # mit Passwort geschuetzt: nicht unser Schutz
        dp = blatt.DrawPage
        for f in _modus_formen(blatt):
            dp.remove(f)
        for b in _bereiche_auf_blatt(doc, blatt):
            teil = blatt.getCellRangeByPosition(b.StartColumn, b.StartRow, b.EndColumn, b.EndRow)
            cp = teil.CellProtection
            cp.IsLocked = True
            teil.CellProtection = cp
    finally:
        um.unlock()


# ============================================================
#  Writer: Textumstellung und Namen grossschreiben
# ============================================================
def _absatz_am_cursor(doc):
    """Absatz (com.sun.star.text.Paragraph), in dem die Auswahl beginnt."""
    vc = doc.CurrentController.ViewCursor
    tc = vc.Text.createTextCursorByRange(vc.getStart())
    en = tc.createEnumeration()
    if en.hasMoreElements():
        p = en.nextElement()
        if p.supportsService("com.sun.star.text.Paragraph"):
            return p
    return None


def _absatz_aendern(doc, absatz, jetzt, neu, titel):
    """Nur die geaenderten Stellen ersetzen - Formatierungen bleiben erhalten."""
    ops = difflib.SequenceMatcher(None, jetzt, neu, autojunk=False).get_opcodes()
    um = doc.UndoManager
    um.enterUndoContext(titel)
    try:
        for op, i1, i2, j1, j2 in reversed(ops):
            if op == "equal":
                continue
            c = absatz.Text.createTextCursorByRange(absatz.getStart())
            c.goRight(i1, False)
            c.goRight(i2 - i1, True)
            c.setString(neu[j1:j2])
    finally:
        um.leaveUndoContext()


def _ganzes_wort(text, i1, i2):
    """Liegt text[i1:i2] (ohne Rand-Leerzeichen) zwischen Leerzeichen/Raendern?"""
    kern = text[i1:i2].strip()
    if not kern:
        return False
    p = text.find(kern, i1)
    vorher = text[p - 1] if p > 0 else " "
    nachher = text[p + len(kern)] if p + len(kern) < len(text) else " "
    return vorher.isspace() and nachher.isspace()


def einfuegung_auffuellen(text, j1, j2):
    """Eingefuegtes Wort text[j1:j2] bekommt ein Leerzeichen zu den Nachbarn."""
    kern = text[j1:j2].strip()
    links, rechts = text[:j1].rstrip(" ") if text[j1:j2].startswith(" ") else text[:j1], text[j2:]
    if links and not links[-1].isspace():
        links += " "
    if rechts and not rechts[0].isspace() and rechts[0] not in ".,;:!?)]}»“\"'":
        rechts = " " + rechts
    return links + kern + rechts


def _gleicher_absatz(a, b):
    try:
        return a.Text.compareRegionStarts(a, b) == 0 and a.Text.compareRegionEnds(a, b) == 0
    except Exception:
        return False


class _WriterBeobachter(unohelper.Base, XSelectionChangeListener):
    """Merkt sich den Absatz an der Auswahl und vergleicht ihn bei der naechsten
    Auswahl-Aenderung:
      * Woerter innerhalb des Absatzes umgestellt (Ziehen mit der Maus)
        -> Leerzeichen korrigieren
      * ganzes Wort ausgeschnitten -> merken; wird es spaeter eingefuegt
        (Strg+V), werden die Leerzeichen an beiden Stellen korrigiert."""
    def __init__(self, doc):
        self.doc = doc
        self.absatz = None
        self.alt = None
        self.schnitt = None          # (Absatz, Text vor dem Ausschneiden, Wort)
        self.beschaeftigt = False

    def selectionChanged(self, ereignis):
        if self.beschaeftigt:
            return
        self.beschaeftigt = True
        try:
            self._pruefen()
            self._merken()
        except Exception:
            self.absatz = None
        finally:
            self.beschaeftigt = False

    def _pruefen(self):
        if self.absatz is None or self.alt is None:
            return
        try:
            jetzt = self.absatz.getString()
        except Exception:
            self.absatz = None
            return
        alt = self.alt
        if jetzt == alt:
            return
        # 1. Umstellung innerhalb des Absatzes (Ziehen mit der Maus)
        neu = verschiebung_reparieren(alt, jetzt)
        if neu != jetzt:
            self.schnitt = None
            _absatz_aendern(self.doc, self.absatz, jetzt, neu, "Leerzeichen anpassen")
            return
        ops = [o for o in difflib.SequenceMatcher(None, alt, jetzt, autojunk=False).get_opcodes()
               if o[0] != "equal"]
        if len(ops) != 1:
            self.schnitt = None
            return
        op, i1, i2, j1, j2 = ops[0]
        # 2. ganzes Wort ausgeschnitten: merken, fuehrendes Leerzeichen entfernen
        if op == "delete" and _ganzes_wort(alt, i1, i2):
            self.schnitt = (self.absatz, alt, alt[i1:i2].strip())
            if j1 == 0:
                ziel = jetzt.lstrip(" ")                       # Leerzeichen am Absatzanfang
            elif jetzt[j1 - 1:j1 + 1] == "  ":
                ziel = jetzt[:j1] + jetzt[j1 + 1:]             # doppeltes Leerzeichen
            else:
                ziel = jetzt
            if ziel != jetzt and jetzt.strip():
                _absatz_aendern(self.doc, self.absatz, jetzt, ziel, "Leerzeichen anpassen")
            return
        # 3. das ausgeschnittene Wort wird wieder eingefuegt
        if op == "insert" and self.schnitt and jetzt[j1:j2].strip() == self.schnitt[2]:
            quelle, vorher, wort = self.schnitt
            self.schnitt = None
            if _gleicher_absatz(quelle, self.absatz):
                neu = verschiebung_reparieren(vorher, jetzt)
            else:
                neu = einfuegung_auffuellen(jetzt, j1, j2)
            if neu != jetzt:
                _absatz_aendern(self.doc, self.absatz, jetzt, neu, "Leerzeichen anpassen")
            return
        if op != "insert":
            self.schnitt = None

    def _merken(self):
        self.absatz = _absatz_am_cursor(self.doc)
        self.alt = self.absatz.getString() if self.absatz is not None else None

    def disposing(self, ereignis):
        pass


def _textbereiche(auswahl):
    """Markierte Textbereiche (ohne leere Auswahl)."""
    try:
        if not auswahl.supportsService("com.sun.star.text.TextRanges"):
            return []
        return [auswahl.getByIndex(i) for i in range(auswahl.Count)
                if auswahl.getByIndex(i).getString()]
    except Exception:
        return []


class _WriterKontextmenue(unohelper.Base, XContextMenuInterceptor):
    def notifyContextMenuExecute(self, ereignis):
        try:
            if not _textbereiche(ereignis.Selection.getSelection()):
                return IGNORED
            menue = ereignis.ActionTriggerContainer
            e = menue.createInstance("com.sun.star.ui.ActionTrigger")
            e.setPropertyValue("Text", "Namen großschreiben")
            e.setPropertyValue("CommandURL", _befehl("namen"))
            menue.insertByIndex(0, e)
            t = menue.createInstance("com.sun.star.ui.ActionTriggerSeparator")
            t.setPropertyValue("SeparatorType", 0)
            menue.insertByIndex(1, t)
            return EXECUTE_MODIFIED
        except Exception:
            return IGNORED


def _namen_grossschreiben(doc):
    """Nur einzelne Buchstaben gross machen - Formatierungen bleiben erhalten."""
    bereiche = _textbereiche(doc.CurrentController.Selection)
    if not bereiche:
        return
    um = doc.UndoManager
    um.enterUndoContext("Namen großschreiben")
    try:
        for b in bereiche:
            alt = b.getString()
            neu = gross_schreiben(alt)
            # von hinten nach vorne, damit der Anfang des Bereichs nicht verrutscht
            for i, (x, y) in reversed(list(enumerate(zip(alt, neu)))):
                if x != y:
                    c = b.Text.createTextCursorByRange(b.getStart())
                    c.goRight(i, False)
                    c.goRight(1, True)
                    c.setString(y)
    finally:
        um.leaveUndoContext()


# ============================================================
#  Einrichten je Dokument / Fenster
# ============================================================
_controller = []        # (controller, interceptor) - Referenzen festhalten
_dokumente = {}         # RuntimeUID -> (doc, listener)


def _einrichten(doc):
    if doc is None:
        return
    if doc.supportsService("com.sun.star.text.TextDocument"):
        _einrichten_writer(doc)
        return
    if not doc.supportsService("com.sun.star.sheet.SpreadsheetDocument"):
        return
    uid = doc.RuntimeUID
    if uid not in _dokumente:
        l = _Aenderungen(doc)
        doc.addChangesListener(l)
        _dokumente[uid] = (doc, l)
        _merken(doc)
    ctrl = doc.CurrentController
    if ctrl is not None and not any(c == ctrl for c, _ in _controller):
        k = _Kontextmenue(doc)
        ctrl.registerContextMenuInterceptor(k)
        _controller.append((ctrl, k))


def _einrichten_writer(doc):
    ctrl = doc.CurrentController
    if ctrl is None or any(c == ctrl for c, _ in _controller):
        return
    b = _WriterBeobachter(doc)
    ctrl.addSelectionChangeListener(b)
    k = _WriterKontextmenue()
    ctrl.registerContextMenuInterceptor(k)
    _controller.append((ctrl, (b, k)))
    try:
        b._merken()
    except Exception:
        pass


class Job(unohelper.Base, XJob):
    """Wird beim Oeffnen/Anlegen jeder Datei aufgerufen (siehe Jobs.xcu)."""
    def __init__(self, ctx):
        self.ctx = ctx

    def execute(self, argumente):
        try:
            for a in argumente:
                if a.Name == "Environment":
                    for e in a.Value:
                        if e.Name == "Model":
                            _einrichten(e.Value)
        except Exception:
            pass
        return None


# ============================================================
#  Befehle aus dem Kontextmenue
# ============================================================
class Befehl(unohelper.Base, XJobExecutor):
    def __init__(self, ctx):
        self.ctx = ctx

    def trigger(self, was):
        try:
            desktop = self.ctx.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", self.ctx)
            doc = desktop.getCurrentComponent()
            if doc is None:
                return
            if was == "namen" and doc.supportsService("com.sun.star.text.TextDocument"):
                _namen_grossschreiben(doc)
                return
            if not doc.supportsService("com.sun.star.sheet.SpreadsheetDocument"):
                return
            {"modus_an": lambda d: eingabemodus_ein(self.ctx, d),
             "modus_aus": lambda d: eingabemodus_aus(d),
             "vertauschen": self.vertauschen, "auswahl": self.auswahl,
             "bereich_an": self.bereich_an, "bereich_aus": self.bereich_aus}[was](doc)
        except Exception:
            pass

    # --- Eingaben vertauschen --------------------------------
    @staticmethod
    def _lesen(z):
        if z.Type == FORMULA:
            return ("f", z.Formula)
        if z.Type == VALUE:
            return ("v", z.Value)
        if z.Type == TEXT:
            return ("t", z.String)
        return ("e", None)

    @staticmethod
    def _schreiben(z, inhalt):
        art, wert = inhalt
        if art == "f":
            z.Formula = wert
        elif art == "v":
            z.Value = wert
        elif art == "t":
            z.String = wert
        else:
            z.setString("")

    def vertauschen(self, doc):
        zellen = _zellen(doc.CurrentController.Selection)
        if len(zellen) != 2:
            return
        a, b = zellen
        um = doc.UndoManager
        um.enterUndoContext("Eingaben vertauschen")
        try:
            ia, ib = self._lesen(a), self._lesen(b)
            self._schreiben(a, ib)
            self._schreiben(b, ia)
        finally:
            um.leaveUndoContext()
        for z in (a, b):
            key = _schluessel(doc, z)
            if z.Type == TEXT:
                _merker[key] = z.String
            else:
                _merker.pop(key, None)
        doc.CurrentController.select(a)

    # --- Auswahlliste ----------------------------------------
    def auswahl(self, doc):
        zellen = _zellen(doc.CurrentController.Selection)
        if not zellen:
            return
        ber = _bereich_von(doc, zellen[0])
        blatt = zellen[0].Spreadsheet
        if ber:
            a = ber[1]
            quelle = blatt.getCellRangeByPosition(a.StartColumn, a.StartRow, a.EndColumn, a.EndRow)
            titel = "Auswahlliste - " + ber[0]
        else:
            cur = blatt.createCursor()
            cur.gotoEndOfUsedArea(False)
            e = cur.RangeAddress
            quelle = blatt.getCellRangeByPosition(0, 0, e.EndColumn, e.EndRow)
            titel = "Auswahlliste - alle Einträge des Blatts"
        eintraege = _texte(quelle)
        if not eintraege:
            return
        wahl = self._dialog(titel, eintraege)
        if not wahl:
            return
        um = doc.UndoManager
        um.enterUndoContext("Auswahlliste")
        try:
            for z in zellen:
                z.String = wahl
                _merker[_schluessel(doc, z)] = wahl
        finally:
            um.leaveUndoContext()

    def _dialog(self, titel, eintraege):
        ctx, smgr = self.ctx, self.ctx.ServiceManager
        m = smgr.createInstanceWithContext("com.sun.star.awt.UnoControlDialogModel", ctx)
        m.Title = titel
        m.Width, m.Height = 200, 190
        lb = m.createInstance("com.sun.star.awt.UnoControlListBoxModel")
        lb.PositionX, lb.PositionY, lb.Width, lb.Height = 5, 5, 190, 158
        lb.StringItemList = tuple(eintraege)
        lb.SelectedItems = (0,)
        m.insertByName("liste", lb)
        for name, text, x, typ in (("ok", "OK", 85, 1), ("abbrechen", "Abbrechen", 143, 2)):
            b = m.createInstance("com.sun.star.awt.UnoControlButtonModel")
            b.PositionX, b.PositionY, b.Width, b.Height = x, 169, 52, 15
            b.Label, b.PushButtonType = text, typ
            b.DefaultButton = (typ == 1)
            m.insertByName(name, b)
        dlg = smgr.createInstanceWithContext("com.sun.star.awt.UnoControlDialog", ctx)
        dlg.setModel(m)
        dlg.createPeer(smgr.createInstanceWithContext("com.sun.star.awt.Toolkit", ctx), None)
        liste = dlg.getControl("liste")
        liste.addActionListener(_Doppelklick(dlg))
        ok = dlg.execute()
        wahl = liste.getSelectedItem()
        dlg.dispose()
        return wahl if ok and wahl else None

    # --- Eingabebereiche -------------------------------------
    def bereich_an(self, doc):
        auswahl = doc.CurrentController.Selection
        if not auswahl.supportsService("com.sun.star.sheet.SheetCellRange"):
            return
        nr = doc.NamedRanges
        n = 1
        while nr.hasByName(PRAEFIX + str(n)):
            n += 1
        a = auswahl.RangeAddress
        ziel = uno.createUnoStruct("com.sun.star.table.CellAddress")
        ziel.Sheet, ziel.Column, ziel.Row = a.Sheet, a.StartColumn, a.StartRow
        nr.addNewByName(PRAEFIX + str(n), auswahl.AbsoluteName, ziel, 0)
        # vorhandene Eintraege gleich mitkorrigieren
        um = doc.UndoManager
        um.enterUndoContext("Eingabebereich festlegen")
        try:
            for z in _zellen(auswahl, 200000):
                if z.Type == TEXT:
                    neu = gross_schreiben(leerzeichen(z.String))
                    if neu != z.String:
                        z.String = neu
                    _merker[_schluessel(doc, z)] = neu
        finally:
            um.leaveUndoContext()

    def bereich_aus(self, doc):
        zellen = _zellen(doc.CurrentController.Selection)
        if not zellen:
            return
        adr = zellen[0].CellAddress
        for name, ber in _eingabebereiche(doc):
            if _im_bereich(adr, ber):
                doc.NamedRanges.removeByName(name)


class _Doppelklick(unohelper.Base, XActionListener):
    def __init__(self, dlg):
        self.dlg = dlg

    def actionPerformed(self, ereignis):
        self.dlg.endDialog(1)

    def disposing(self, ereignis):
        pass


g_ImplementationHelper = unohelper.ImplementationHelper()
g_ImplementationHelper.addImplementation(Job, JOB, ("com.sun.star.task.Job",))
g_ImplementationHelper.addImplementation(Befehl, BEFEHL, ("com.sun.star.task.JobExecutor",))
