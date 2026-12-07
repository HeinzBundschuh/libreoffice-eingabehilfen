# -*- coding: utf-8 -*-
"""
Eingabehilfen - LibreOffice-Erweiterung fuer Calc
(nach dem Vorbild der Eingabefelder in CardBook)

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
    Leerzeichen zu seinen Nachbarn (wie in CardBook)."""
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
#  Einrichten je Dokument / Fenster
# ============================================================
_controller = []        # (controller, interceptor) - Referenzen festhalten
_dokumente = {}         # RuntimeUID -> (doc, listener)


def _einrichten(doc):
    if doc is None or not doc.supportsService("com.sun.star.sheet.SpreadsheetDocument"):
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
            if doc is None or not doc.supportsService("com.sun.star.sheet.SpreadsheetDocument"):
                return
            {"vertauschen": self.vertauschen, "auswahl": self.auswahl,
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
