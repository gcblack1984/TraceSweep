# -*- coding: utf-8 -*-
"""
TraceSweep
Copyright (c) 2026 Giovanni Ciccarese - Licenza MIT
https://github.com/gcblack1984/TraceSweep

Rimuove i metadati da file Word, Excel e PowerPoint in formato Office Open XML
(.docx .docm .dotx .dotm .xlsx .xlsm .xltx .xltm .pptx .pptm .potx)
e cerca, in sola lettura, testo nascosto o invisibile e firme di contenuti
generati da AI (Content Credentials C2PA, metadati IPTC/XMP, parametri di
generazione) nelle immagini incorporate o in file immagine singoli.

Il file originale non viene mai modificato: il programma crea una copia pulita
e un report con gli hash SHA-256 prima e dopo.

Lavora direttamente sulle parti XML del pacchetto, senza passare da librerie
che riscrivono il documento, così il contenuto resta identico.
"""

import datetime
import hashlib
import os
import re
import sys
import tempfile
import threading
import queue
import zipfile
from pathlib import Path
from xml.dom import minidom

APP_NOME = "TraceSweep"
APP_VERSIONE = "1.3.0"

ESTENSIONI = {".docx", ".docm", ".dotx", ".dotm",
              ".xlsx", ".xlsm", ".xltx", ".xltm",
              ".pptx", ".pptm", ".potx"}
ESTENSIONI_VECCHIE = {".doc", ".xls", ".ppt"}
ESTENSIONI_IMMAGINE = {".png", ".jpg", ".jpeg", ".webp"}
G_AI = "Watermark e firme di contenuti generati da AI"
G_INDIZI = "Indizi deboli di generazione automatica"

DATA_ZIP_FISSA = (1980, 1, 1, 0, 0, 0)
ANONIMO = b"Autore"

CORE_VUOTO = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    b'<cp:coreProperties '
    b'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
    b'xmlns:dc="http://purl.org/dc/elements/1.1/" '
    b'xmlns:dcterms="http://purl.org/dc/terms/" '
    b'xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
    b'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"></cp:coreProperties>'
)

CUSTOM_VUOTO = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    b'<Properties '
    b'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
    b'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"/>'
)

# Campi di docProps/app.xml che identificano persone, organizzazioni o percorsi
CAMPI_APP = (b"Company", b"Manager", b"Template", b"TotalTime",
             b"HyperlinkBase", b"Application", b"AppVersion")


# --------------------------------------------------------------------------
# Regole di pulizia sulle singole parti del pacchetto
# --------------------------------------------------------------------------

def _sostituisci_attr(dati, nomi_attr, valore, note, etichetta):
    """Sostituisce il valore degli attributi indicati e annota quanti erano diversi."""
    modificati = 0

    def repl(m):
        nonlocal modificati
        if m.group(2) != valore:
            modificati += 1
        return m.group(1) + b'="' + valore + b'"'

    patt = re.compile(rb'\b(' + b"|".join(nomi_attr) + rb')="([^"]*)"')
    dati = patt.sub(repl, dati)
    if modificati:
        note.append(f"{etichetta}: {modificati} valori anonimizzati")
    return dati


def _rimuovi_attr(dati, patt, note, etichetta):
    dati, n = re.subn(patt, b"", dati)
    if n:
        note.append(f"{etichetta}: {n} rimossi")
    return dati


def pulisci_core(dati, note):
    campi = re.findall(rb'<(?:dc|cp|dcterms):(\w+)\b[^>]*>([^<]+)<', dati)
    if campi:
        nomi = sorted({c[0].decode("ascii", "replace") for c in campi})
        note.append("Proprietà principali rimosse: " + ", ".join(nomi))
    return CORE_VUOTO


def pulisci_app(dati, note):
    rimossi = []
    for tag in CAMPI_APP:
        patt = re.compile(rb'<' + tag + rb'(?:\s[^>]*)?(?:/>|>.*?</' + tag + rb'>)', re.S)
        for m in patt.finditer(dati):
            if re.sub(rb'<[^>]*>', b"", m.group(0)).strip():
                rimossi.append(tag.decode())
                break
        dati = patt.sub(b"", dati)
    if rimossi:
        note.append("Proprietà estese rimosse: " + ", ".join(rimossi))
    return dati


def pulisci_custom(dati, note):
    nomi = re.findall(rb'<property\b[^>]*\bname="([^"]*)"', dati)
    if nomi:
        note.append("Proprietà personalizzate rimosse: " +
                    ", ".join(n.decode("utf-8", "replace") for n in nomi))
    return CUSTOM_VUOTO


def pulisci_autori_word(dati, note, nome):
    dati = _sostituisci_attr(dati, [b"w:author", b"w15:author", b"w15:userId"],
                             ANONIMO, note, f"{nome} autori")
    dati = _sostituisci_attr(dati, [b"w:initials"], b"A", note, f"{nome} iniziali")
    dati = _sostituisci_attr(dati, [b"w15:providerId"], b"None", note, f"{nome} account")
    dati = _rimuovi_attr(dati, rb'\s+w:date="[^"]*"', note, f"{nome} date revisioni/commenti")
    dati = _rimuovi_attr(dati, rb'\s+w16(?:du|cex):dateUtc="[^"]*"', note, f"{nome} date UTC")
    return dati


def pulisci_rsid_word(dati, note, nome):
    dati = _rimuovi_attr(dati, rb'\s+w:rsid\w*="[^"]*"', note, f"{nome} identificativi sessione")
    dati = _rimuovi_attr(dati, rb'<w:rsid\s+w:val="[^"]*"\s*/>', note, f"{nome} identificativi sessione negli stili")
    dati, n = re.subn(rb'<w:rsids>.*?</w:rsids>', b"", dati, flags=re.S)
    if n:
        note.append(f"{nome} elenco sessioni di modifica rimosso")
    return dati


def pulisci_modello_word(dati, note):
    """Nasconde il percorso del modello (es. C:\\Users\\nome\\...\\Normal.dotm)."""
    cambiati = 0

    def repl(m):
        nonlocal cambiati
        rel = m.group(0)
        if b"/attachedTemplate" not in rel:
            return rel
        nuovo = re.sub(rb'Target="[^"]*"', b'Target="Normal.dotm"', rel)
        if nuovo != rel:
            cambiati += 1
        return nuovo

    dati = re.sub(rb'<Relationship\b[^>]*/>', repl, dati)
    if cambiati:
        note.append("Percorso del modello Word rimosso")
    return dati


def pulisci_percorso_excel(dati, note):
    dati, n = re.subn(rb'(<x15ac:absPath\b[^>]*\burl=")[^"]*(")', rb'\1\2', dati)
    if n:
        note.append("Percorso di salvataggio della cartella di lavoro rimosso")
    return dati


def pulisci_autori_excel_commenti(dati, note, nome):
    n_prima = len(re.findall(rb'<author>(?!Autore<)[^<]*</author>', dati))
    dati = re.sub(rb'<author>[^<]*</author>', b'<author>' + ANONIMO + b'</author>', dati)
    if n_prima:
        note.append(f"{nome} autori commenti: {n_prima} anonimizzati")
    return dati


def pulisci_persone(dati, note, nome):
    dati = _sostituisci_attr(dati, [b"displayName", b"name", b"userId"], ANONIMO, note,
                             f"{nome} persone")
    dati = _sostituisci_attr(dati, [b"initials"], b"A", note, f"{nome} iniziali")
    dati = _sostituisci_attr(dati, [b"providerId"], b"None", note, f"{nome} account")
    return dati


def applica_regole(nome, dati, opz):
    """Restituisce (dati_puliti, note) per una singola parte del pacchetto."""
    note = []
    n = nome.lower()

    if opz["proprieta"]:
        if n == "docprops/core.xml":
            return pulisci_core(dati, note), note
        if n == "docprops/app.xml":
            return pulisci_app(dati, note), note
        if n == "docprops/custom.xml":
            return pulisci_custom(dati, note), note

    if n.startswith("word/") and n.endswith(".xml"):
        if opz["autori"]:
            dati = pulisci_autori_word(dati, note, nome)
        if opz["rsid"]:
            dati = pulisci_rsid_word(dati, note, nome)

    if opz["percorsi"]:
        if n == "word/_rels/settings.xml.rels":
            dati = pulisci_modello_word(dati, note)
        if n == "xl/workbook.xml":
            dati = pulisci_percorso_excel(dati, note)

    if opz["autori"]:
        if re.fullmatch(r"xl/comments[^/]*\.xml|xl/comments/comment\d*\.xml", n):
            dati = pulisci_autori_excel_commenti(dati, note, nome)
        elif re.fullmatch(r"xl/persons/person\d*\.xml", n) or \
                re.fullmatch(r"xl/revisions/usernames\d*\.xml", n) or \
                n in ("ppt/commentauthors.xml", "ppt/authors.xml"):
            dati = pulisci_persone(dati, note, nome)

    return dati, note


# --------------------------------------------------------------------------
# Elaborazione dei file
# --------------------------------------------------------------------------

def sha256(percorso):
    h = hashlib.sha256()
    with open(percorso, "rb") as f:
        for blocco in iter(lambda: f.read(1024 * 1024), b""):
            h.update(blocco)
    return h.hexdigest()


def nome_destinazione(src, cartella_out):
    cartella = Path(cartella_out) if cartella_out else src.parent
    base = cartella / f"{src.stem}_pulito{src.suffix}"
    i = 2
    while base.exists():
        base = cartella / f"{src.stem}_pulito_{i}{src.suffix}"
        i += 1
    return base


def pulisci_file(src, cartella_out, opz):
    """Crea la copia pulita di src. Restituisce un dizionario con l'esito."""
    src = Path(src)
    esito = {"origine": str(src), "destinazione": "", "hash_prima": "",
             "hash_dopo": "", "note": [], "errore": ""}

    if src.suffix.lower() in ESTENSIONI_VECCHIE:
        esito["errore"] = ("formato vecchio (.doc/.xls/.ppt): aprilo in Office e "
                           "salvalo come .docx/.xlsx/.pptx prima della pulizia")
        return esito
    if src.suffix.lower() in ESTENSIONI_IMMAGINE:
        esito["errore"] = "per le immagini è disponibile solo la ricerca (Cerca testo nascosto e firme AI)"
        return esito
    if src.suffix.lower() not in ESTENSIONI:
        esito["errore"] = "estensione non supportata"
        return esito

    try:
        esito["hash_prima"] = sha256(src)
        dst = nome_destinazione(src, cartella_out)
        dst.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp = tempfile.mkstemp(suffix=src.suffix, dir=str(dst.parent))
        os.close(fd)

        try:
            with zipfile.ZipFile(src) as zin, \
                    zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    dati = zin.read(info.filename)
                    nuovi, note = applica_regole(info.filename, dati, opz)

                    if nuovi is not dati and nuovi != dati:
                        # controllo che l'XML modificato sia ancora ben formato
                        minidom.parseString(nuovi)
                        esito["note"].extend(note)

                    data = DATA_ZIP_FISSA if opz["date_zip"] else info.date_time
                    zi = zipfile.ZipInfo(info.filename, date_time=data)
                    zi.compress_type = info.compress_type
                    if not opz["date_zip"]:
                        zi.external_attr = info.external_attr
                    zout.writestr(zi, nuovi)

            with zipfile.ZipFile(tmp) as verifica:
                guasto = verifica.testzip()
                if guasto:
                    raise ValueError(f"verifica archivio fallita su {guasto}")

            os.replace(tmp, dst)
        except Exception:
            if os.path.exists(tmp):
                os.remove(tmp)
            raise

        if opz["date_zip"]:
            esito["note"].append("Date interne dell'archivio azzerate")
        esito["destinazione"] = str(dst)
        esito["hash_dopo"] = sha256(dst)
        if not esito["note"]:
            esito["note"].append("Nessun metadato trovato da rimuovere")
    except zipfile.BadZipFile:
        esito["errore"] = "file protetto da password o danneggiato"
    except Exception as e:  # noqa: BLE001
        esito["errore"] = f"{type(e).__name__}: {e}"
    return esito


def scrivi_report(esiti, cartella):
    ora = datetime.datetime.now()
    percorso = Path(cartella) / f"report_pulizia_{ora:%Y%m%d_%H%M%S}.txt"
    righe = [f"{APP_NOME} {APP_VERSIONE}",
             f"Data elaborazione: {ora:%d/%m/%Y %H:%M:%S}",
             f"File elaborati: {len(esiti)}", ""]
    for e in esiti:
        righe.append(f"Originale: {e['origine']}")
        righe.append(f"SHA-256 originale: {e['hash_prima'] or '-'}")
        if e["errore"]:
            righe.append(f"ERRORE: {e['errore']}")
        else:
            righe.append(f"Copia pulita: {e['destinazione']}")
            righe.append(f"SHA-256 copia: {e['hash_dopo']}")
            righe.append("Interventi:")
            righe.extend(f"  - {n}" for n in e["note"])
        righe.append("")
    percorso.write_text("\r\n".join(righe), encoding="utf-8-sig")
    return percorso


# --------------------------------------------------------------------------
# Ricerca di testo nascosto o invisibile (sola lettura)
# --------------------------------------------------------------------------

import xml.etree.ElementTree as ET

NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"

MAX_ESTRATTO = 300
MAX_CELLE = 30

# Gruppi del report, nell'ordine in cui vengono mostrati
G_NASCOSTO = "Testo nascosto o invisibile"
G_ELIMINATO = "Testo eliminato ma ancora presente nel file"
G_UNICODE = "Caratteri Unicode invisibili"
G_OGGETTI = "Oggetti nascosti o fuori dall'area visibile"
G_NOTE = "Commenti, note e variabili (non visibili nella stampa)"
G_ESTERNI = "Riferimenti esterni, macro e file incorporati"
G_ALT = "Testo alternativo di immagini e forme"
ORDINE_GRUPPI = [G_AI, G_INDIZI, G_NASCOSTO, G_ELIMINATO, G_UNICODE, G_OGGETTI, G_NOTE, G_ESTERNI, G_ALT]

COLORI_EVIDENZIATORE = {
    "black": "000000", "blue": "0000FF", "cyan": "00FFFF", "green": "00FF00",
    "magenta": "FF00FF", "red": "FF0000", "yellow": "FFFF00", "white": "FFFFFF",
    "darkBlue": "000080", "darkCyan": "008080", "darkGreen": "008000",
    "darkMagenta": "800080", "darkRed": "800000", "darkYellow": "808000",
    "darkGray": "808080", "lightGray": "C0C0C0",
}

CARATTERI_INVISIBILI = {
    0x200B: "spazio a larghezza zero", 0x200C: "non-joiner a larghezza zero",
    0x200D: "joiner a larghezza zero", 0x200E: "marcatore sinistra-destra",
    0x200F: "marcatore destra-sinistra", 0x2060: "word joiner",
    0x2061: "funzione invisibile", 0x2062: "moltiplicazione invisibile",
    0x2063: "separatore invisibile", 0x2064: "più invisibile",
    0xFEFF: "BOM / spazio unificatore a larghezza zero", 0x180E: "separatore vocale mongolo",
    0x202A: "override direzione testo", 0x202B: "override direzione testo",
    0x202C: "override direzione testo", 0x202D: "override direzione testo",
    0x202E: "override direzione testo", 0x2066: "isolamento direzione testo",
    0x2067: "isolamento direzione testo", 0x2068: "isolamento direzione testo",
    0x2069: "isolamento direzione testo",
}


def _loc(tag):
    return tag.rsplit("}", 1)[-1]


def _estratto(testo):
    testo = re.sub(r"\s+", " ", testo).strip()
    return testo if len(testo) <= MAX_ESTRATTO else testo[:MAX_ESTRATTO] + "..."


def _rgb(valore):
    if not valore:
        return None
    v = valore.strip().lstrip("#")
    if len(v) == 8:          # ARGB di Excel
        v = v[2:]
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", v):
        return None
    return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4))


def _colori_simili(a, b, tolleranza=24):
    ca, cb = _rgb(a), _rgb(b)
    if ca is None or cb is None:
        return False
    return max(abs(x - y) for x, y in zip(ca, cb)) <= tolleranza


def _xml(z, nome):
    try:
        return ET.fromstring(z.read(nome))
    except (KeyError, ET.ParseError):
        return None


class Risultati:
    def __init__(self):
        self.voci = []

    def aggiungi(self, gruppo, dove, dettaglio, testo=""):
        self.voci.append({"gruppo": gruppo, "dove": dove, "dettaglio": dettaglio,
                          "testo": _estratto(testo) if testo else "",
                          "completo": testo[:20000] if testo else ""})


# ---- controlli comuni a tutti i formati -----------------------------------

def _controlla_unicode(z, nomi, ris):
    for nome in nomi:
        if not nome.endswith(".xml") or nome.startswith("customXml/"):
            continue
        radice = _xml(z, nome)
        if radice is None:
            continue
        testo = "".join(radice.itertext())
        conteggio = {}
        tag_nascosti = []
        selettori = 0
        for ch in testo:
            cp = ord(ch)
            if cp in CARATTERI_INVISIBILI:
                conteggio[CARATTERI_INVISIBILI[cp]] = conteggio.get(CARATTERI_INVISIBILI[cp], 0) + 1
            elif 0xE0000 <= cp <= 0xE007F:
                tag_nascosti.append(chr(cp - 0xE0000) if 0xE0020 <= cp <= 0xE007E else "")
            elif 0xE0100 <= cp <= 0xE01EF:
                selettori += 1
        for descr, n in conteggio.items():
            ris.aggiungi(G_UNICODE, nome, f"{n} x {descr}")
        if tag_nascosti:
            ris.aggiungi(G_UNICODE, nome,
                         f"{len(tag_nascosti)} caratteri Unicode TAG (testo invisibile codificato)",
                         "Testo decodificato: " + "".join(tag_nascosti))
        if selettori:
            ris.aggiungi(G_UNICODE, nome,
                         f"{selettori} selettori di variante estesi (possibile steganografia)")


def _controlla_oggetti_nascosti(z, nomi, ris):
    for nome in nomi:
        if not re.match(r"(word|xl/drawings|ppt/slides)/[^/]+\.xml$", nome):
            continue
        radice = _xml(z, nome)
        if radice is None:
            continue
        genitori = {f: p for p in radice.iter() for f in p}
        for el in radice.iter():
            if _loc(el.tag) not in ("cNvPr", "docPr"):
                continue
            descr = (el.get("descr") or "").strip()
            titolo = (el.get("title") or "").strip()
            etichetta = el.get("name") or "oggetto"
            if descr or titolo:
                ris.aggiungi(G_ALT, nome, f"{etichetta}", " | ".join(x for x in (titolo, descr) if x))
            if el.get("hidden") in ("1", "true"):
                forma = el
                for _ in range(4):
                    forma = genitori.get(forma, forma)
                testo = "".join(forma.itertext())
                ris.aggiungi(G_OGGETTI, nome, f"Oggetto nascosto: {etichetta}", testo)


def _controlla_esterni(z, nomi, ris):
    for nome in nomi:
        low = nome.lower()
        if low.endswith("vbaproject.bin"):
            ris.aggiungi(G_ESTERNI, nome, "Il file contiene macro VBA")
        elif "/embeddings/" in low:
            ris.aggiungi(G_ESTERNI, nome, "File o oggetto incorporato")
        elif low.endswith(".rels"):
            radice = _xml(z, nome)
            if radice is None:
                continue
            for rel in radice:
                if rel.get("TargetMode") != "External":
                    continue
                tipo = (rel.get("Type") or "").rsplit("/", 1)[-1]
                if tipo == "hyperlink":
                    continue
                ris.aggiungi(G_ESTERNI, nome, f"Collegamento esterno di tipo {tipo}",
                             rel.get("Target", ""))


# ---- Word -----------------------------------------------------------------

def _w(t):
    return f"{{{NS_W}}}{t}"


def _attivo(el):
    return el.get(_w("val")) not in ("0", "false", "off")


def _proprieta_run(rpr):
    p = {}
    if rpr is None:
        return p
    for c in rpr:
        t = _loc(c.tag)
        if t == "vanish":
            p["vanish"] = _attivo(c)
        elif t == "color":
            val = c.get(_w("val"))
            tema = c.get(_w("themeColor"))
            if val and val != "auto":
                p["color"] = val
            elif tema in ("background1", "light1"):
                p["color"] = "FFFFFF"
            elif val == "auto":
                p["color"] = "auto"
        elif t == "sz":
            try:
                p["sz"] = int(c.get(_w("val")))
            except (TypeError, ValueError):
                pass
        elif t == "highlight":
            p["highlight"] = COLORI_EVIDENZIATORE.get(c.get(_w("val")))
        elif t == "shd":
            fill = c.get(_w("fill"))
            if fill and fill != "auto":
                p["shd"] = fill
        elif t == "w":
            try:
                p["scala"] = int(c.get(_w("val")))
            except (TypeError, ValueError):
                pass
    return p


class StiliWord:
    def __init__(self, radice):
        self.default = {}
        self.stili = {}
        self.par_default = None
        self.cache = {}
        if radice is None:
            return
        rpr_def = radice.find(f"{_w('docDefaults')}/{_w('rPrDefault')}/{_w('rPr')}")
        self.default = _proprieta_run(rpr_def)
        for st in radice.findall(_w("style")):
            sid = st.get(_w("styleId"))
            base = st.find(_w("basedOn"))
            self.stili[sid] = (base.get(_w("val")) if base is not None else None,
                               _proprieta_run(st.find(_w("rPr"))))
            if st.get(_w("type")) == "paragraph" and st.get(_w("default")) in ("1", "true"):
                self.par_default = sid

    def props(self, sid, profondita=0):
        if not sid or sid not in self.stili or profondita > 20:
            return {}
        if sid in self.cache:
            return self.cache[sid]
        base, proprie = self.stili[sid]
        p = dict(self.props(base, profondita + 1))
        p.update(proprie)
        self.cache[sid] = p
        return p


def _analizza_parte_word(radice, nome, stili, sfondo_pagina, ris):
    trovati = {}
    contatore = [0]

    def registra(par, motivo, testo):
        chiave = (par, motivo)
        trovati[chiave] = trovati.get(chiave, "") + testo

    def visita(el, ctx):
        t = _loc(el.tag)
        if t == "tc":
            ctx = dict(ctx)
            shd = el.find(f"{_w('tcPr')}/{_w('shd')}")
            if shd is not None and shd.get(_w("fill")) not in (None, "auto"):
                ctx["cella"] = shd.get(_w("fill"))
        elif t == "p":
            ctx = dict(ctx)
            contatore[0] += 1
            ctx["par"] = contatore[0]
            ppr = el.find(_w("pPr"))
            sid = stili.par_default
            ctx["sfondo_par"] = None
            if ppr is not None:
                ps = ppr.find(_w("pStyle"))
                if ps is not None:
                    sid = ps.get(_w("val"))
                shd = ppr.find(_w("shd"))
                if shd is not None and shd.get(_w("fill")) not in (None, "auto"):
                    ctx["sfondo_par"] = shd.get(_w("fill"))
            ctx["stile_par"] = stili.props(sid)
        elif t in ("del", "moveFrom"):
            ctx = dict(ctx)
            ctx["eliminato"] = True
        elif t == "r":
            testo = ""
            for c in el:
                ct = _loc(c.tag)
                if ct in ("t", "delText"):
                    testo += c.text or ""
                elif ct == "tab":
                    testo += " "
            if testo.strip():
                rpr = el.find(_w("rPr"))
                eff = dict(stili.default)
                eff.update(ctx.get("stile_par", {}))
                if rpr is not None:
                    rs = rpr.find(_w("rStyle"))
                    if rs is not None:
                        eff.update(stili.props(rs.get(_w("val"))))
                eff.update(_proprieta_run(rpr))
                par = ctx.get("par", 0)
                if ctx.get("eliminato"):
                    registra(par, (G_ELIMINATO, "Revisione: testo eliminato"), testo)
                if eff.get("vanish"):
                    registra(par, (G_NASCOSTO, "Formattazione carattere Nascosto"), testo)
                sz = eff.get("sz")
                if sz is not None and sz <= 2:
                    registra(par, (G_NASCOSTO, f"Carattere minuscolo ({sz / 2:g} pt)"), testo)
                if eff.get("scala") is not None and eff["scala"] < 10:
                    registra(par, (G_NASCOSTO, f"Carattere compresso al {eff['scala']}%"), testo)
                colore = eff.get("color")
                if colore and colore != "auto":
                    sfondo = (eff.get("highlight") or eff.get("shd") or ctx.get("sfondo_par")
                              or ctx.get("cella") or sfondo_pagina or "FFFFFF")
                    if _colori_simili(colore, sfondo):
                        registra(par, (G_NASCOSTO,
                                       f"Colore del testo #{colore.upper()} uguale allo sfondo #{sfondo.upper()}"),
                                 testo)
        for figlio in el:
            visita(figlio, ctx)

    visita(radice, {})
    for (par, (gruppo, motivo)), testo in trovati.items():
        ris.aggiungi(gruppo, f"{nome}, paragrafo {par}", motivo, testo)


def _analizza_word(z, nomi, ris):
    stili = StiliWord(_xml(z, "word/styles.xml"))
    doc = _xml(z, "word/document.xml")
    sfondo = None
    if doc is not None:
        bg = doc.find(_w("background"))
        if bg is not None and bg.get(_w("color")) not in (None, "auto"):
            sfondo = bg.get(_w("color"))
    parti = [n for n in nomi if re.fullmatch(
        r"word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml", n)]
    for nome in parti:
        radice = doc if nome == "word/document.xml" else _xml(z, nome)
        if radice is not None:
            _analizza_parte_word(radice, nome, stili, sfondo, ris)

    commenti = _xml(z, "word/comments.xml")
    if commenti is not None:
        for c in commenti.findall(_w("comment")):
            ris.aggiungi(G_NOTE, "word/comments.xml",
                         f"Commento di {c.get(_w('author')) or 'autore sconosciuto'}",
                         " ".join(t.text or "" for t in c.iter(_w("t"))))

    impostazioni = _xml(z, "word/settings.xml")
    if impostazioni is not None:
        for v in impostazioni.iter(_w("docVar")):
            ris.aggiungi(G_NOTE, "word/settings.xml",
                         f"Variabile del documento: {v.get(_w('name'))}", v.get(_w("val"), ""))


# ---- Excel ----------------------------------------------------------------

def _s(t):
    return f"{{{NS_S}}}{t}"


def _colore_excel(el):
    if el is None:
        return None
    if el.get("rgb"):
        return el.get("rgb")[-6:]
    tema = el.get("theme")
    tinta = float(el.get("tint", "0") or 0)
    if tema == "0" and tinta > -0.1:
        return "FFFFFF"
    if tema == "1" and tinta < 0.1:
        return "000000"
    indicizzato = el.get("indexed")
    if indicizzato in ("1", "9"):
        return "FFFFFF"
    if indicizzato in ("0", "8"):
        return "000000"
    return None


def _indice_colonna(rif):
    lettere = re.match(r"[A-Z]+", rif)
    n = 0
    for ch in lettere.group(0) if lettere else "":
        n = n * 26 + ord(ch) - 64
    return n


def _analizza_excel(z, nomi, ris):
    condivise = []
    sst = _xml(z, "xl/sharedStrings.xml")
    if sst is not None:
        for si in sst.findall(_s("si")):
            condivise.append("".join(t.text or "" for t in si.iter(_s("t"))))

    formati, font, riempimenti, xf = {}, [], [], []
    stili = _xml(z, "xl/styles.xml")
    if stili is not None:
        for nf in stili.iter(_s("numFmt")):
            formati[nf.get("numFmtId")] = nf.get("formatCode", "")
        nodo = stili.find(_s("fonts"))
        for f in (nodo if nodo is not None else []):
            sz = f.find(_s("sz"))
            font.append({"colore": _colore_excel(f.find(_s("color"))),
                         "sz": float(sz.get("val")) if sz is not None and sz.get("val") else None})
        nodo = stili.find(_s("fills"))
        for f in (nodo if nodo is not None else []):
            pf = f.find(_s("patternFill"))
            colore = None
            if pf is not None and pf.get("patternType") == "solid":
                colore = _colore_excel(pf.find(_s("fgColor")))
            riempimenti.append(colore)
        nodo = stili.find(_s("cellXfs"))
        for x in (nodo if nodo is not None else []):
            xf.append((x.get("numFmtId", "0"), int(x.get("fontId", "0") or 0),
                       int(x.get("fillId", "0") or 0)))

    wb = _xml(z, "xl/workbook.xml")
    rels = _xml(z, "xl/_rels/workbook.xml.rels")
    destinazioni = {}
    if rels is not None:
        for r in rels:
            destinazioni[r.get("Id")] = r.get("Target", "")
    fogli = []
    if wb is not None:
        for sh in wb.iter(_s("sheet")):
            target = destinazioni.get(sh.get(f"{{{NS_R}}}id"), "")
            target = target.lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            fogli.append((sh.get("name"), sh.get("state", "visible"), target))
        for dn in wb.iter(_s("definedName")):
            if dn.get("hidden") in ("1", "true"):
                ris.aggiungi(G_NASCOSTO, "xl/workbook.xml",
                             f"Nome definito nascosto: {dn.get('name')}", dn.text or "")

    for nome_foglio, stato, parte in fogli:
        radice = _xml(z, parte)
        if radice is None:
            continue
        colonne_nascoste = set()
        for col in radice.iter(_s("col")):
            if col.get("hidden") in ("1", "true"):
                for i in range(int(col.get("min")), min(int(col.get("max")), 16384) + 1):
                    colonne_nascoste.add(i)
        gruppi = {}

        def segna(motivo, rif, valore):
            g = gruppi.setdefault(motivo, [0, [], []])
            g[0] += 1
            if len(g[1]) < MAX_CELLE:
                g[1].append(rif)
                g[2].append(f"{rif}={valore}")

        for riga in radice.iter(_s("row")):
            riga_nascosta = riga.get("hidden") in ("1", "true")
            for c in riga.findall(_s("c")):
                rif = c.get("r", "")
                t = c.get("t")
                v = c.find(_s("v"))
                if t == "s" and v is not None:
                    try:
                        valore = condivise[int(v.text)]
                    except (ValueError, IndexError, TypeError):
                        valore = ""
                elif t == "inlineStr":
                    valore = "".join(x.text or "" for x in c.iter(_s("t")))
                else:
                    valore = v.text if v is not None and v.text else ""
                if not str(valore).strip():
                    continue
                if stato in ("hidden", "veryHidden"):
                    segna("__foglio__", rif, valore)
                if riga_nascosta:
                    segna("Riga nascosta", rif, valore)
                if _indice_colonna(rif) in colonne_nascoste:
                    segna("Colonna nascosta", rif, valore)
                s = int(c.get("s", "0") or 0)
                if s < len(xf):
                    num_fmt, font_id, fill_id = xf[s]
                    if formati.get(num_fmt, "").strip() in (";;;", ";;;@"):
                        segna('Formato numero ";;;" che nasconde il valore', rif, valore)
                    f = font[font_id] if font_id < len(font) else {}
                    sfondo = (riempimenti[fill_id] if fill_id < len(riempimenti) else None) or "FFFFFF"
                    if f.get("colore") and _colori_simili(f["colore"], sfondo):
                        segna(f"Colore del testo #{f['colore']} uguale allo sfondo #{sfondo}", rif, valore)
                    if f.get("sz") is not None and f["sz"] <= 1:
                        segna(f"Carattere minuscolo ({f['sz']:g} pt)", rif, valore)

        dove = f"foglio \"{nome_foglio}\""
        for motivo, (n, rif, campioni) in gruppi.items():
            if motivo == "__foglio__":
                descr = ("Foglio MOLTO NASCOSTO (visibile solo da VBA)" if stato == "veryHidden"
                         else "Foglio nascosto")
                ris.aggiungi(G_NASCOSTO, dove, f"{descr}: {n} celle con dati", "; ".join(campioni))
            else:
                ris.aggiungi(G_NASCOSTO, dove, f"{motivo}: {n} celle con dati", "; ".join(campioni))
        if stato in ("hidden", "veryHidden") and "__foglio__" not in gruppi:
            ris.aggiungi(G_NASCOSTO, dove, "Foglio nascosto senza celle con dati")

    for nome in nomi:
        if re.fullmatch(r"xl/comments[^/]*\.xml|xl/comments/comment\d*\.xml", nome):
            radice = _xml(z, nome)
            if radice is None:
                continue
            for c in radice.iter(_s("comment")):
                ris.aggiungi(G_NOTE, nome, f"Nota sulla cella {c.get('ref')}",
                             "".join(t.text or "" for t in c.iter(_s("t"))))
        elif re.fullmatch(r"xl/threadedComments/[^/]+\.xml", nome):
            radice = _xml(z, nome)
            if radice is None:
                continue
            for c in radice.iter():
                if _loc(c.tag) == "threadedComment":
                    testo = "".join(x.text or "" for x in c if _loc(x.tag) == "text")
                    ris.aggiungi(G_NOTE, nome, f"Commento sulla cella {c.get('ref')}", testo)


# ---- PowerPoint -----------------------------------------------------------

def _analizza_powerpoint(z, nomi, ris):
    pres = _xml(z, "ppt/presentation.xml")
    larghezza = altezza = None
    if pres is not None:
        sz = pres.find(f"{{{NS_P}}}sldSz")
        if sz is not None:
            larghezza, altezza = int(sz.get("cx")), int(sz.get("cy"))

    def num(n):
        m = re.search(r"(\d+)\.xml$", n)
        return int(m.group(1)) if m else 0

    for nome in sorted((n for n in nomi if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)), key=num):
        radice = _xml(z, nome)
        if radice is None:
            continue
        dove = f"diapositiva {num(nome)}"
        testo_slide = " ".join(t.text or "" for t in radice.iter(f"{{{NS_A}}}t"))
        if radice.get("show") in ("0", "false") and testo_slide.strip():
            ris.aggiungi(G_NASCOSTO, dove, "Diapositiva nascosta", testo_slide)
        albero = radice.find(f"{{{NS_P}}}cSld/{{{NS_P}}}spTree")
        if albero is None or larghezza is None:
            continue
        for sp in albero:
            if _loc(sp.tag) not in ("sp", "grpSp", "graphicFrame", "pic", "cxnSp"):
                continue
            off = sp.find(f".//{{{NS_A}}}off")
            ext = sp.find(f".//{{{NS_A}}}ext")
            if off is None or ext is None:
                continue
            x, y = int(off.get("x", 0)), int(off.get("y", 0))
            cx, cy = int(ext.get("cx", 0)), int(ext.get("cy", 0))
            if x >= larghezza or y >= altezza or x + cx <= 0 or y + cy <= 0:
                testo = " ".join(t.text or "" for t in sp.iter(f"{{{NS_A}}}t"))
                if testo.strip():
                    ris.aggiungi(G_OGGETTI, dove, "Forma con testo fuori dall'area della diapositiva", testo)

    for nome in sorted((n for n in nomi if re.fullmatch(r"ppt/notesSlides/notesSlide\d+\.xml", n)), key=num):
        radice = _xml(z, nome)
        if radice is None:
            continue
        testi = []
        for sp in radice.iter(f"{{{NS_P}}}sp"):
            ph = sp.find(f".//{{{NS_P}}}ph")
            if ph is not None and ph.get("type") in ("sldNum", "sldImg", "hdr", "ftr", "dt"):
                continue
            testi.append(" ".join(t.text or "" for t in sp.iter(f"{{{NS_A}}}t")))
        testo = " ".join(testi)
        if testo.strip():
            ris.aggiungi(G_NOTE, nome, "Note del relatore", testo)

    for nome in nomi:
        if re.fullmatch(r"ppt/comments/[^/]+\.xml", nome):
            radice = _xml(z, nome)
            if radice is not None:
                for c in radice.iter():
                    if _loc(c.tag) in ("cm",):
                        ris.aggiungi(G_NOTE, nome, "Commento", " ".join(c.itertext()))


# ---- punto di ingresso ----------------------------------------------------

def analizza_file(src):
    """Cerca testo nascosto o invisibile. Il file non viene modificato."""
    src = Path(src)
    esito = {"origine": str(src), "hash": "", "voci": [], "errore": ""}
    est = src.suffix.lower()
    if est in ESTENSIONI_VECCHIE:
        esito["errore"] = "formato vecchio (.doc/.xls/.ppt): salvalo prima come .docx/.xlsx/.pptx"
        return esito
    if est not in ESTENSIONI and est not in ESTENSIONI_IMMAGINE:
        esito["errore"] = "estensione non supportata"
        return esito
    try:
        esito["hash"] = sha256(src)
        if est in ESTENSIONI_IMMAGINE:
            return analizza_solo_immagine(src, esito)
        ris = Risultati()
        with zipfile.ZipFile(src) as z:
            nomi = z.namelist()
            if any(n.startswith("word/") for n in nomi):
                _analizza_word(z, nomi, ris)
            if any(n.startswith("xl/") for n in nomi):
                _analizza_excel(z, nomi, ris)
            if any(n.startswith("ppt/") for n in nomi):
                _analizza_powerpoint(z, nomi, ris)
            _controlla_ai(z, nomi, ris)
            _controlla_unicode(z, nomi, ris)
            _controlla_oggetti_nascosti(z, nomi, ris)
            _controlla_esterni(z, nomi, ris)
        esito["voci"] = sorted(ris.voci, key=lambda v: ORDINE_GRUPPI.index(v["gruppo"]))
    except zipfile.BadZipFile:
        esito["errore"] = "file protetto da password o danneggiato"
    except Exception as e:  # noqa: BLE001
        esito["errore"] = f"{type(e).__name__}: {e}"
    return esito


def righe_analisi(esito):
    righe = [f"File: {esito['origine']}", f"SHA-256: {esito['hash'] or '-'}"]
    if esito["errore"]:
        righe.append(f"ERRORE: {esito['errore']}")
        return righe
    if not esito["voci"]:
        righe.append("Nessun testo nascosto, firma AI o elemento sospetto trovato.")
        return righe
    gruppo_corrente = None
    for v in esito["voci"]:
        if v["gruppo"] != gruppo_corrente:
            gruppo_corrente = v["gruppo"]
            n = sum(1 for x in esito["voci"] if x["gruppo"] == gruppo_corrente)
            righe.append(f"  {gruppo_corrente} ({n})")
        righe.append(f"    - {v['dove']}: {v['dettaglio']}")
        if v["testo"]:
            righe.append(f"      Testo: {v['testo']}")
    return righe


def scrivi_report_analisi(esiti, cartella):
    ora = datetime.datetime.now()
    percorso = Path(cartella) / f"report_testo_nascosto_{ora:%Y%m%d_%H%M%S}.txt"
    righe = [f"{APP_NOME} {APP_VERSIONE} - Ricerca di testo nascosto e firme AI",
             f"Data analisi: {ora:%d/%m/%Y %H:%M:%S}",
             f"File analizzati: {len(esiti)} (in sola lettura, nessuna modifica)",
             "Nota: " + NOTA_PIXEL, ""]
    for e in esiti:
        righe.extend(righe_analisi(e))
        righe.append("")
    percorso.write_text("\r\n".join(righe), encoding="utf-8-sig")
    return percorso


# --------------------------------------------------------------------------
# Watermark e firme di contenuti generati da AI (sola lettura)
# --------------------------------------------------------------------------


NOTA_PIXEL = ("I watermark invisibili inseriti nei pixel (SynthID di Google, usato anche da OpenAI, "
              "e simili) non sono leggibili offline. Per quelli: gemini.google.com (immagini Google) "
              "e openai.com/verify (immagini OpenAI).")

TIPI_ORIGINE = {
    "trainedalgorithmicmedia": "generata interamente da AI",
    "compositewithtrainedalgorithmicmedia": "composita, con parti generate da AI",
    "algorithmicmedia": "generata da un algoritmo",
    "compositesynthetic": "composita con elementi sintetici",
    "algorithmicallyenhanced": "migliorata da un algoritmo",
    "digitalcapture": "scatto fotografico",
    "minorhumanedits": "scatto con piccole modifiche",
    "screencapture": "cattura dello schermo",
}

# parola cercata (minuscolo) -> produttore
FIRME_AI = [
    ("chatgpt", "OpenAI (ChatGPT)"), ("openai", "OpenAI"), ("dall-e", "OpenAI (DALL-E)"),
    ("dall·e", "OpenAI (DALL-E)"), ("gpt-image", "OpenAI (GPT Image)"), ("gpt-4o", "OpenAI (GPT-4o)"),
    ("sora", "OpenAI (Sora)"),
    ("adobe firefly", "Adobe Firefly"), ("firefly", "Adobe Firefly"),
    ("made with google ai", "Google"), ("edited with google ai", "Google"), ("imagen", "Google (Imagen)"),
    ("gemini", "Google (Gemini)"), ("nano banana", "Google (Nano Banana)"),
    ("microsoft designer", "Microsoft Designer"), ("bing image creator", "Microsoft Bing Image Creator"),
    ("microsoft responsible ai", "Microsoft"), ("copilot", "Microsoft Copilot"),
    ("midjourney", "Midjourney"), ("stable diffusion", "Stability AI (Stable Diffusion)"),
    ("stability ai", "Stability AI"), ("comfyui", "ComfyUI (Stable Diffusion/Flux)"),
    ("novelai", "NovelAI"), ("invokeai", "InvokeAI"), ("black forest labs", "Black Forest Labs (Flux)"),
    ("leonardo.ai", "Leonardo.Ai"), ("ideogram", "Ideogram"), ("imagined with ai", "Meta AI"),
    ("meta ai", "Meta AI"), ("grok", "xAI (Grok)"), ("runway", "Runway"), ("krea", "Krea"),
]

LIBRERIE_AUTOMAZIONE = [
    ("python-docx", "python-docx"), ("openpyxl", "openpyxl"), ("python-pptx", "python-pptx"),
    ("pptxgenjs", "PptxGenJS"), ("sheetjs", "SheetJS"), ("aspose", "Aspose"), ("docx4j", "docx4j"),
    ("un-named", "libreria docx per JavaScript"), ("xlsxwriter", "XlsxWriter"),
]


def _cbor_testo(buf, pos):
    """Legge una stringa di testo CBOR a partire da pos, se c'è."""
    if pos >= len(buf):
        return None
    b = buf[pos]
    if 0x60 <= b <= 0x77:
        n, ini = b - 0x60, pos + 1
    elif b == 0x78 and pos + 1 < len(buf):
        n, ini = buf[pos + 1], pos + 2
    elif b == 0x79 and pos + 2 < len(buf):
        n, ini = int.from_bytes(buf[pos + 1:pos + 3], "big"), pos + 3
    else:
        return None
    try:
        return buf[ini:ini + n].decode("utf-8")
    except UnicodeDecodeError:
        return None


def _cbor_valore(buf, chiave):
    """Valori testuali associati a una chiave CBOR; se il valore è una mappa prende 'name'."""
    valori = []
    k = bytes([0x60 + len(chiave)]) + chiave if len(chiave) <= 23 else bytes([0x78, len(chiave)]) + chiave
    for m in re.finditer(re.escape(k), buf):
        testo = _cbor_testo(buf, m.end())
        if testo is None:
            finestra = buf[m.end():m.end() + 120]
            j = finestra.find(b"\x64name")
            if j >= 0:
                testo = _cbor_testo(buf, m.end() + j + 5)
        if testo and testo not in valori:
            valori.append(testo)
    return valori


def _der_elemento(buf, pos):
    """Ritorna (tag, inizio_contenuto, fine) di un elemento DER."""
    tag = buf[pos]
    b = buf[pos + 1]
    if b < 0x80:
        return tag, pos + 2, pos + 2 + b
    n = b & 0x7F
    lun = int.from_bytes(buf[pos + 2:pos + 2 + n], "big")
    return tag, pos + 2 + n, pos + 2 + n + lun


def _der_attributi(buf, ini, fine):
    """Legge O e CN da un Name DER."""
    nomi = {}
    for m in re.finditer(rb"\x06\x03\x55\x04([\x03\x0a])[\x0c\x13\x14\x16]([\x01-\x7f])", buf[ini:fine]):
        p = ini + m.end()
        try:
            nomi.setdefault(m.group(1)[0], buf[p:p + m.group(2)[0]].decode("utf-8"))
        except UnicodeDecodeError:
            pass
    return nomi.get(0x0A), nomi.get(0x03)


def _certificati(buf):
    """Soggetti (organizzazione, nome comune) dei certificati X.509 nel buffer, in ordine."""
    soggetti = []
    for m in re.finditer(rb"\x30\x82..\x30\x82..\xa0\x03\x02\x01\x02", buf, re.S):
        try:
            _, ini_tbs, _ = _der_elemento(buf, m.start() + 4)
            pos = ini_tbs
            campi = []
            for _ in range(6):
                tag, ini, fine = _der_elemento(buf, pos)
                campi.append((tag, ini, fine))
                pos = fine
            # versione, seriale, algoritmo, emittente, validità, soggetto
            _, ini, fine = campi[5]
            org, cn = _der_attributi(buf, ini, fine)
            if (org, cn) not in soggetti:
                soggetti.append((org, cn))
        except (IndexError, ValueError):
            continue
    return soggetti


def _blocchi_metadati(dati):
    """Restituisce (c2pa_bytes, lista_testi_metadati) da PNG, JPEG o WebP."""
    c2pa = b""
    testi = []
    if dati[:8] == b"\x89PNG\r\n\x1a\n":
        pos = 8
        while pos + 8 <= len(dati):
            lun = int.from_bytes(dati[pos:pos + 4], "big")
            tipo = dati[pos + 4:pos + 8]
            corpo = dati[pos + 8:pos + 8 + lun]
            pos += 12 + lun
            if tipo == b"caBX":
                c2pa += corpo
            elif tipo == b"tEXt":
                k, _, v = corpo.partition(b"\x00")
                testi.append((k.decode("latin-1"), v.decode("latin-1", "replace")))
            elif tipo == b"zTXt":
                k, _, v = corpo.partition(b"\x00")
                try:
                    import zlib
                    testi.append((k.decode("latin-1"), zlib.decompress(v[1:]).decode("latin-1", "replace")))
                except Exception:  # noqa: BLE001
                    pass
            elif tipo == b"iTXt":
                k, _, resto = corpo.partition(b"\x00")
                compresso = resto[:1] == b"\x01"
                resto = resto[2:]
                _, _, resto = resto.partition(b"\x00")
                _, _, testo = resto.partition(b"\x00")
                if compresso:
                    import zlib
                    try:
                        testo = zlib.decompress(testo)
                    except Exception:  # noqa: BLE001
                        testo = b""
                testi.append((k.decode("latin-1"), testo.decode("utf-8", "replace")))
            elif tipo == b"eXIf":
                testi.append(("EXIF", corpo.decode("latin-1", "replace")))
            elif tipo == b"IEND":
                break
    elif dati[:2] == b"\xff\xd8":
        pos = 2
        while pos + 4 <= len(dati) and dati[pos] == 0xFF:
            marcatore = dati[pos + 1]
            if marcatore in (0xD8, 0x01) or 0xD0 <= marcatore <= 0xD7:
                pos += 2
                continue
            if marcatore == 0xDA:
                break
            lun = int.from_bytes(dati[pos + 2:pos + 4], "big")
            corpo = dati[pos + 4:pos + 2 + lun]
            pos += 2 + lun
            if marcatore == 0xEB:                       # APP11: JUMBF / C2PA
                c2pa += corpo
            elif marcatore == 0xE1:
                if corpo.startswith(b"Exif"):
                    testi.append(("EXIF", corpo.decode("latin-1", "replace")))
                else:
                    testi.append(("XMP", corpo.decode("utf-8", "replace")))
            elif marcatore in (0xED, 0xFE):             # IPTC, commento
                testi.append(("IPTC" if marcatore == 0xED else "Commento",
                              corpo.decode("utf-8", "replace")))
    elif dati[:4] == b"RIFF" and dati[8:12] == b"WEBP":
        pos = 12
        while pos + 8 <= len(dati):
            tipo = dati[pos:pos + 4]
            lun = int.from_bytes(dati[pos + 4:pos + 8], "little")
            corpo = dati[pos + 8:pos + 8 + lun]
            pos += 8 + lun + (lun & 1)
            if tipo == b"C2PA":
                c2pa += corpo
            elif tipo in (b"XMP ", b"EXIF"):
                testi.append((tipo.decode().strip(), corpo.decode("utf-8", "replace")))
    return c2pa, testi


def _produttori(testo):
    """Produttori AI nominati nel testo, uno per azienda."""
    t = testo.lower()
    visti, aziende = [], set()
    for parola, nome in FIRME_AI:
        if re.search(r"(?<![a-z0-9])" + re.escape(parola) + r"(?![a-z0-9])", t):
            azienda = nome.split(" (")[0]
            if azienda not in aziende:
                aziende.add(azienda)
                visti.append(nome)
    return visti


def analizza_immagine(dati, dove, ris):
    """Cerca firme C2PA e metadati di generazione AI in un'immagine."""
    c2pa, testi = _blocchi_metadati(dati)

    if c2pa and b"c2pa" in c2pa:
        generatori = _cbor_valore(c2pa, b"claim_generator") + _cbor_valore(c2pa, b"claim_generator_info")
        agenti = _cbor_valore(c2pa, b"softwareAgent")
        origini = _cbor_valore(c2pa, b"digitalSourceType")
        soggetti = _certificati(c2pa)
        organizzazioni = [o for o, _ in soggetti if o]
        nomi_cert = [c for _, c in soggetti if c]
        parti = []
        if generatori:
            parti.append("generatore: " + ", ".join(generatori))
        if agenti:
            parti.append("modello/software: " + ", ".join(agenti))
        tipi = []
        for o in origini:
            chiave = o.rsplit("/", 1)[-1].lower()
            tipi.append(TIPI_ORIGINE.get(chiave, chiave))
        if tipi:
            parti.append("origine dichiarata: " + ", ".join(tipi))
        if soggetti:
            org, cn = soggetti[0]
            parti.append("firmato da: " + " / ".join(x for x in (org, cn) if x))
        produttori = _produttori(" ".join(generatori + agenti + organizzazioni[:1] + nomi_cert[:1]))
        ai = any(o.rsplit("/", 1)[-1].lower() in
                 ("trainedalgorithmicmedia", "compositewithtrainedalgorithmicmedia",
                  "algorithmicmedia", "compositesynthetic") for o in origini)
        titolo = "Content Credentials (C2PA)"
        if ai or produttori:
            titolo += " di contenuto generato o modificato da AI"
        if produttori:
            titolo += " - attribuibile a: " + ", ".join(produttori)
        ris.aggiungi(G_AI, dove, titolo,
                     "; ".join(parti) + ". Firma non verificata crittograficamente "
                     "(verifica ufficiale: contentcredentials.org/verify)")

    tutto = "\n".join(f"{k}: {v}" for k, v in testi)
    if not tutto:
        return
    origini = sorted(set(m.lower() for m in re.findall(r"digitalsourcetype/(\w+)", tutto, re.I)))
    for o in origini:
        if o in ("trainedalgorithmicmedia", "compositewithtrainedalgorithmicmedia",
                 "algorithmicmedia", "compositesynthetic"):
            ris.aggiungi(G_AI, dove, f"Metadato IPTC/XMP: immagine {TIPI_ORIGINE.get(o, o)}",
                         "Tipo di origine digitale: " + o)

    strumenti = re.findall(r'CreatorTool(?:="|>)([^"<]+)', tutto)
    credito = re.findall(r"(?:Credit|Credito)[^>]*>([^<]+)<", tutto)
    chiavi = {k.lower(): v for k, v in testi}
    if "parameters" in chiavi and re.search(r"Steps:\s*\d+", chiavi["parameters"]):
        ris.aggiungi(G_AI, dove, "Parametri di generazione di Stable Diffusion (AUTOMATIC1111/Forge)",
                     chiavi["parameters"])
    if "workflow" in chiavi or ("prompt" in chiavi and chiavi["prompt"].lstrip().startswith("{")):
        ris.aggiungi(G_AI, dove, "Flusso di lavoro di ComfyUI (Stable Diffusion/Flux) incorporato",
                     chiavi.get("prompt", chiavi.get("workflow", "")))
    if "invokeai_metadata" in chiavi or "dream" in chiavi:
        ris.aggiungi(G_AI, dove, "Metadati di InvokeAI", chiavi.get("invokeai_metadata", chiavi.get("dream", "")))

    produttori = _produttori(tutto)
    if produttori and not c2pa:
        dettagli = []
        if strumenti:
            dettagli.append("software: " + ", ".join(dict.fromkeys(strumenti)))
        if credito:
            dettagli.append("crediti: " + ", ".join(dict.fromkeys(credito)))
        ris.aggiungi(G_AI, dove, "Nei metadati compare il nome di un generatore AI: " + ", ".join(produttori),
                     "; ".join(dettagli))


def _controlla_ai(z, nomi, ris):
    immagini = [n for n in nomi if "/media/" in n.lower()
                and Path(n).suffix.lower() in ESTENSIONI_IMMAGINE]
    for nome in immagini:
        try:
            analizza_immagine(z.read(nome), nome, ris)
        except Exception as e:  # noqa: BLE001
            ris.aggiungi(G_AI, nome, f"Immagine non analizzabile: {e}")

    # programma che ha creato il documento
    librerie_viste = set()
    for parte in ("docProps/core.xml", "docProps/app.xml", "docProps/custom.xml"):
        radice = _xml(z, parte)
        if radice is None:
            continue
        for el in radice.iter():
            valore = (el.text or "").strip()
            if not valore:
                continue
            campo = _loc(el.tag)
            v = valore.lower()
            produttori = _produttori(valore)
            if produttori:
                ris.aggiungi(G_AI, parte, f"Proprietà {campo} con il nome di un servizio AI: "
                             + ", ".join(produttori), valore)
            for parola, nome in LIBRERIE_AUTOMAZIONE:
                if parola in v and nome not in librerie_viste:
                    librerie_viste.add(nome)
                    ris.aggiungi(G_INDIZI, parte,
                                 f"Documento creato da un programma con la libreria {nome}",
                                 f"{campo} = {valore}. La usano gli assistenti AI che generano file, "
                                 "ma anche molti software normali")
                    break

    # spazi stretti U+202F nel testo
    conta = 0
    for nome in nomi:
        if re.fullmatch(r"(word/document|xl/sharedStrings|ppt/slides/slide\d+)\.xml", nome):
            radice = _xml(z, nome)
            if radice is not None:
                conta += "".join(radice.itertext()).count(" ")
    if conta:
        ris.aggiungi(G_INDIZI, "testo del documento",
                     f"{conta} spazi stretti non separabili (U+202F)",
                     "Compaiono spesso nel testo copiato da ChatGPT, "
                     "ma li inseriscono anche Word e la tipografia francese")


def analizza_solo_immagine(src, esito):
    ris = Risultati()
    analizza_immagine(Path(src).read_bytes(), Path(src).name, ris)
    esito["voci"] = ris.voci
    return esito


# --------------------------------------------------------------------------
# Interfaccia grafica
# --------------------------------------------------------------------------

def _dpi_windows():
    """Evita l'interfaccia sfocata sugli schermi Windows con scala al 125-150%."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:  # noqa: BLE001
        try:
            import ctypes
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:  # noqa: BLE001
            pass


def _risorsa(nome):
    """Percorso di un file distribuito con il programma (anche dentro l'exe)."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / nome


def _apri(percorso):
    """Apre un file o una cartella con il programma predefinito."""
    try:
        if sys.platform == "win32":
            os.startfile(percorso)  # noqa: S606
        else:
            import subprocess
            subprocess.Popen(["xdg-open", str(percorso)])
    except Exception:  # noqa: BLE001
        pass


APP_AUTORE = "Giovanni Ciccarese"
DURATA_MINIMA_SPLASH = 3.0

ETICHETTA_BREVE = {
    G_AI: "Firme AI", G_INDIZI: "Indizi deboli", G_NASCOSTO: "Testo nascosto",
    G_ELIMINATO: "Testo eliminato", G_UNICODE: "Unicode invisibile",
    G_OGGETTI: "Oggetti nascosti", G_NOTE: "Commenti e note",
    G_ESTERNI: "Esterni e macro", G_ALT: "Testo alternativo",
}

COLORE_GRUPPO = {
    G_AI: "#6a1b9a",
    G_INDIZI: "#8e6aa8",
    G_NASCOSTO: "#c62828",
    G_ELIMINATO: "#d84315",
    G_UNICODE: "#d84315",
    G_OGGETTI: "#d84315",
    G_ESTERNI: "#e65100",
    G_NOTE: "#1565c0",
    G_ALT: "#616161",
}


def avvia_gui():
    import time
    import tkinter as tk
    import tkinter.font as tkfont
    from tkinter import ttk, filedialog, messagebox

    try:
        from tkinterdnd2 import TkinterDnD, DND_FILES
        BaseTk = TkinterDnD.Tk
    except Exception:  # noqa: BLE001
        TkinterDnD, DND_FILES = None, None
        BaseTk = tk.Tk

    _dpi_windows()

    # ------------------------------------------------------------------
    class Splash(tk.Toplevel):
        def __init__(self, master):
            super().__init__(master)
            self.overrideredirect(True)
            try:
                self.attributes("-topmost", True)
            except tk.TclError:
                pass
            s = self.winfo_fpixels("1i") / 96.0
            self.s = s
            L, A = int(560 * s), int(320 * s)
            x = (self.winfo_screenwidth() - L) // 2
            y = (self.winfo_screenheight() - A) // 2
            self.geometry(f"{L}x{A}+{x}+{y}")

            c = tk.Canvas(self, width=L, height=A, highlightthickness=0, bg="#14202e")
            c.pack(fill="both", expand=True)
            self.c = c
            S = lambda v: int(v * s)  # noqa: E731

            c.create_rectangle(0, 0, L, S(6), fill="#2f80ed", width=0)

            # icona: foglio con angolo piegato e lente
            x0, y0 = S(44), S(62)
            c.create_polygon(x0, y0, x0 + S(62), y0, x0 + S(82), y0 + S(20), x0 + S(82), y0 + S(104),
                             x0, y0 + S(104), fill="#eef3f8", outline="")
            c.create_polygon(x0 + S(62), y0, x0 + S(62), y0 + S(20), x0 + S(82), y0 + S(20),
                             fill="#b9c7d6", outline="")
            for i in range(5):
                yy = y0 + S(34 + i * 13)
                c.create_line(x0 + S(12), yy, x0 + S(70 - (i % 2) * 18), yy, fill="#9fb3c8", width=S(3))
            cx, cy, r = x0 + S(70), y0 + S(86), S(22)
            c.create_oval(cx - r, cy - r, cx + r, cy + r, outline="#2f80ed", width=S(6))
            c.create_line(cx + S(15), cy + S(15), cx + S(36), cy + S(36), fill="#2f80ed",
                          width=S(9), capstyle="round")

            c.create_text(S(160), S(72), text=APP_NOME, anchor="w", fill="#ffffff",
                          font=("Segoe UI Semibold", 26))
            c.create_text(S(162), S(110), anchor="w", fill="#a9bed4", font=("Segoe UI", 11),
                          text="Pulizia dei metadati nei documenti Office\n"
                               "Ricerca di testo nascosto e firme di contenuti AI")
            c.create_text(S(162), S(160), anchor="w", fill="#6f879f", font=("Segoe UI", 9),
                          text=f"Versione {APP_VERSIONE}  |  {APP_AUTORE}")

            self.bx0, self.bx1 = S(44), L - S(44)
            self.by0, self.by1 = A - S(62), A - S(52)
            c.create_rectangle(self.bx0, self.by0, self.bx1, self.by1, fill="#243447", width=0)
            self.barra = c.create_rectangle(self.bx0, self.by0, self.bx0, self.by1,
                                            fill="#2f80ed", width=0)
            self.stato = c.create_text(self.bx0, self.by1 + S(18), anchor="w", fill="#a9bed4",
                                       font=("Segoe UI", 9), text="Avvio...")
            self.perc = c.create_text(self.bx1, self.by1 + S(18), anchor="e", fill="#a9bed4",
                                      font=("Segoe UI", 9), text="0%")
            self.update()

        def imposta(self, frazione, testo=None):
            frazione = max(0.0, min(1.0, frazione))
            x = self.bx0 + (self.bx1 - self.bx0) * frazione
            self.c.coords(self.barra, self.bx0, self.by0, x, self.by1)
            self.c.itemconfigure(self.perc, text=f"{int(frazione * 100)}%")
            if testo:
                self.c.itemconfigure(self.stato, text=testo)

    # ------------------------------------------------------------------
    class App(BaseTk):
        def __init__(self):
            super().__init__()
            self.withdraw()
            self.title(f"{APP_NOME} {APP_VERSIONE}")
            try:
                if sys.platform == "win32" and _risorsa("icona.ico").exists():
                    self.iconbitmap(default=str(_risorsa("icona.ico")))
                elif _risorsa("assets/icona.png").exists():
                    self._icona = tk.PhotoImage(file=str(_risorsa("assets/icona.png")))
                    self.iconphoto(True, self._icona)
            except tk.TclError:
                pass
            self.coda = queue.Queue()
            self.file = []
            self.in_corso = False
            self.dettagli = {}
            self.ultimo_report = None
            self.dnd_attivo = False

            self.splash = Splash(self)
            self.t0 = time.monotonic()
            self.passi = [
                ("Preparazione dell'interfaccia...", self._stile),
                ("Costruzione delle finestre...", self._costruisci),
                ("Attivazione del trascinamento dei file...", self._attiva_dnd),
                ("Caricamento dei controlli di analisi...", self._precarica),
                ("Pronto", lambda: None),
            ]
            self.passo = 0
            self.after(50, self._ciclo_avvio)

        # ---- avvio con splash ----------------------------------------
        def _ciclo_avvio(self):
            if self.passo < len(self.passi):
                _, funzione = self.passi[self.passo]
                funzione()
                self.passo += 1
            avanz = self._avanzamento()
            indice = min(len(self.passi) - 1, int(avanz * len(self.passi)))
            self.splash.imposta(avanz, self.passi[indice][0])
            if self.passo >= len(self.passi) and avanz >= 1.0:
                self.after(250, self._mostra_finestra)
            else:
                self.after(30, self._ciclo_avvio)

        def _avanzamento(self):
            reale = self.passo / len(self.passi)
            tempo = (time.monotonic() - self.t0) / DURATA_MINIMA_SPLASH
            return min(reale, tempo)

        def _mostra_finestra(self):
            self.splash.destroy()
            s = self.winfo_fpixels("1i") / 96.0
            L = min(int(1100 * s), self.winfo_screenwidth() - 40)
            A = min(int(800 * s), self.winfo_screenheight() - 80)
            x = (self.winfo_screenwidth() - L) // 2
            y = max(0, (self.winfo_screenheight() - A) // 2 - int(20 * s))
            self.geometry(f"{L}x{A}+{x}+{y}")
            self.minsize(int(860 * s), int(620 * s))
            self.deiconify()
            self.lift()
            self.focus_force()
            self.after(100, self._leggi_coda)

        def _precarica(self):
            # compila le espressioni regolari usate nell'analisi
            _produttori("avvio")
            _estratto("avvio")

        # ---- stile ---------------------------------------------------
        def _stile(self):
            self.s = self.winfo_fpixels("1i") / 96.0
            st = ttk.Style(self)
            if sys.platform == "win32" and "vista" in st.theme_names():
                st.theme_use("vista")
            elif "clam" in st.theme_names():
                st.theme_use("clam")
            base = tkfont.nametofont("TkDefaultFont")
            self.font_grassetto = base.copy()
            self.font_grassetto.configure(weight="bold")
            self.font_titolo = base.copy()
            self.font_titolo.configure(weight="bold", size=base.cget("size") + 1)
            st.configure("Treeview", rowheight=int(22 * self.s))
            st.configure("Azione.TButton", padding=(int(12 * self.s), int(3 * self.s)))
            st.configure("Riepilogo.TLabel", font=self.font_grassetto)

            # correzione nota di Tk 8.6.9: senza questa i colori delle righe non compaiono
            def mappa(opzione):
                return [e for e in st.map("Treeview", query_opt=opzione)
                        if e[:2] != ("!disabled", "!selected")]
            st.map("Treeview", foreground=mappa("foreground"), background=mappa("background"))

        # ---- costruzione interfaccia ---------------------------------
        def _costruisci(self):
            p = int(8 * self.s)
            self.var_proprieta = tk.BooleanVar(value=True)
            self.var_autori = tk.BooleanVar(value=True)
            self.var_percorsi = tk.BooleanVar(value=True)
            self.var_rsid = tk.BooleanVar(value=True)
            self.var_date_zip = tk.BooleanVar(value=True)
            self.var_report = tk.BooleanVar(value=True)
            self.var_dest = tk.StringVar(value="stessa")
            self.var_cartella = tk.StringVar(value="")
            self.var_stato = tk.StringVar(value="Pronto.")

            ttk.Label(self, textvariable=self.var_stato, anchor="w", relief="sunken",
                      padding=(p, 2)).pack(fill="x", side="bottom")

            corpo = ttk.PanedWindow(self, orient="vertical")
            corpo.pack(fill="both", expand=True, padx=p, pady=(p, 0))

            sopra = ttk.Frame(corpo)
            sotto = ttk.Frame(corpo)
            corpo.add(sopra, weight=2)
            corpo.add(sotto, weight=3)

            # file
            fr_file = ttk.LabelFrame(sopra, text="File da elaborare")
            barra = ttk.Frame(fr_file)
            barra.pack(fill="x", padx=p // 2, pady=p // 2)
            ttk.Button(barra, text="Aggiungi file...", command=self._aggiungi_file).pack(side="left")
            ttk.Button(barra, text="Aggiungi cartella...", command=self._aggiungi_cartella).pack(side="left", padx=p // 2)
            ttk.Button(barra, text="Rimuovi selezionati", command=self._rimuovi_sel).pack(side="left")
            ttk.Button(barra, text="Svuota elenco", command=self._svuota).pack(side="left", padx=p // 2)
            self.lbl_conta = ttk.Label(barra, text="0 file")
            self.lbl_conta.pack(side="right")

            self.zona = tk.Frame(fr_file, highlightthickness=2, highlightbackground="#c5d0db",
                                 highlightcolor="#c5d0db")
            self.zona.pack(fill="both", expand=True, padx=p // 2, pady=(0, p // 2))
            self.lista = tk.Listbox(self.zona, selectmode="extended", height=6, borderwidth=0,
                                    highlightthickness=0, activestyle="none")
            sb = ttk.Scrollbar(self.zona, orient="vertical", command=self.lista.yview)
            self.lista.configure(yscrollcommand=sb.set)
            self.lista.pack(side="left", fill="both", expand=True)
            sb.pack(side="right", fill="y")
            self.lista.bind("<Delete>", lambda e: self._rimuovi_sel())
            self.suggerimento = tk.Label(self.lista, bg=self.lista.cget("bg"), fg="#7a8a99",
                                         justify="center")
            self._aggiorna_conta()

            # opzioni su due colonne
            opzioni = ttk.Frame(sopra)
            opzioni.columnconfigure(0, weight=1)
            opzioni.columnconfigure(1, weight=1)

            fr_opz = ttk.LabelFrame(opzioni, text="Pulizia: cosa rimuovere")
            fr_opz.grid(row=0, column=0, sticky="nsew", padx=(0, p // 2))
            for var, testo in [
                (self.var_proprieta, "Proprietà del documento (autore, titolo, società, date, modello)"),
                (self.var_autori, "Nomi, account e date di commenti e revisioni"),
                (self.var_percorsi, "Percorsi locali (Excel, modello Word)"),
                (self.var_rsid, "Identificativi delle sessioni di Word (rsid)"),
                (self.var_date_zip, "Date interne dell'archivio (01/01/1980)"),
            ]:
                ttk.Checkbutton(fr_opz, text=testo, variable=var).pack(anchor="w", padx=p)

            fr_dest = ttk.LabelFrame(opzioni, text="Copie pulite e report")
            fr_dest.grid(row=0, column=1, sticky="nsew", padx=(p // 2, 0))
            ttk.Radiobutton(fr_dest, text="Nella cartella dell'originale (suffisso _pulito)",
                            variable=self.var_dest, value="stessa").pack(anchor="w", padx=p)
            riga = ttk.Frame(fr_dest)
            riga.pack(fill="x", padx=p)
            ttk.Radiobutton(riga, text="In:", variable=self.var_dest, value="scelta").pack(side="left")
            ttk.Entry(riga, textvariable=self.var_cartella).pack(side="left", fill="x", expand=True, padx=p // 2)
            ttk.Button(riga, text="Sfoglia...", command=self._scegli_cartella).pack(side="left")
            ttk.Checkbutton(fr_dest, text="Salva il report .txt con gli hash SHA-256",
                            variable=self.var_report).pack(anchor="w", padx=p, pady=(p // 2, 0))

            # azioni
            azioni = ttk.Frame(sopra)
            # i pulsanti restano sempre visibili: si riduce l'elenco dei file, non loro
            azioni.pack(side="bottom", fill="x", pady=p)
            opzioni.pack(side="bottom", fill="x", pady=(p // 2, 0))
            fr_file.pack(side="top", fill="both", expand=True)
            self.btn_avvia = ttk.Button(azioni, text="Pulisci metadati", style="Azione.TButton",
                                        command=self._avvia)
            self.btn_avvia.pack(side="left")
            self.btn_cerca = ttk.Button(azioni, text="Cerca testo nascosto e firme AI",
                                        style="Azione.TButton", command=self._avvia_ricerca)
            self.btn_cerca.pack(side="left", padx=p)
            self.barra_prog = ttk.Progressbar(azioni, mode="determinate")
            self.barra_prog.pack(side="left", fill="x", expand=True)

            # risultati
            fr_ris = ttk.LabelFrame(sotto, text="Risultati")
            fr_ris.pack(fill="both", expand=True)
            testa = ttk.Frame(fr_ris)
            testa.pack(fill="x", padx=p // 2, pady=(p // 2, 0))
            self.lbl_riepilogo = ttk.Label(testa, text="Nessuna elaborazione eseguita.",
                                           style="Riepilogo.TLabel")
            self.lbl_riepilogo.pack(side="left")
            self.btn_report = ttk.Button(testa, text="Apri report", state="disabled",
                                         command=lambda: self.ultimo_report and _apri(self.ultimo_report))
            self.btn_report.pack(side="right")
            ttk.Button(testa, text="Espandi tutto", command=lambda: self._espandi(True)).pack(side="right", padx=p // 2)
            ttk.Button(testa, text="Comprimi", command=lambda: self._espandi(False)).pack(side="right")

            divisore = ttk.PanedWindow(fr_ris, orient="vertical")
            divisore.pack(fill="both", expand=True, padx=p // 2, pady=p // 2)

            fr_albero = ttk.Frame(divisore)
            self.albero = ttk.Treeview(fr_albero, columns=("descrizione", "testo"), show="tree headings")
            self.albero.heading("#0", text="File / categoria / posizione")
            self.albero.heading("descrizione", text="Cosa è stato trovato")
            self.albero.heading("testo", text="Testo")
            self.albero.column("#0", width=int(330 * self.s), stretch=False)
            self.albero.column("descrizione", width=int(380 * self.s), stretch=False)
            self.albero.column("testo", width=int(300 * self.s), stretch=True)
            sb2 = ttk.Scrollbar(fr_albero, orient="vertical", command=self.albero.yview)
            self.albero.configure(yscrollcommand=sb2.set)
            self.albero.pack(side="left", fill="both", expand=True)
            sb2.pack(side="right", fill="y")
            self.albero.bind("<<TreeviewSelect>>", self._mostra_dettaglio)
            self.albero.bind("<Double-1>", self._doppio_clic)

            self.albero.tag_configure("file_ok", foreground="#2e7d32", font=self.font_grassetto)
            self.albero.tag_configure("file_avviso", foreground="#b71c1c", font=self.font_grassetto)
            self.albero.tag_configure("file_ai", foreground="#6a1b9a", font=self.font_grassetto)
            self.albero.tag_configure("file_info", foreground="#1565c0", font=self.font_grassetto)
            self.albero.tag_configure("errore", foreground="#b71c1c")
            self.albero.tag_configure("intervento", foreground="#37474f")
            for gruppo, colore in COLORE_GRUPPO.items():
                self.albero.tag_configure(f"g:{gruppo}", foreground=colore, font=self.font_grassetto)
                self.albero.tag_configure(f"v:{gruppo}", foreground=colore)

            fr_det = ttk.Frame(divisore)
            self.dettaglio = tk.Text(fr_det, height=7, wrap="word", state="disabled",
                                     font=tkfont.nametofont("TkDefaultFont"),
                                     borderwidth=1, relief="solid", padx=p, pady=p // 2)
            sb3 = ttk.Scrollbar(fr_det, orient="vertical", command=self.dettaglio.yview)
            self.dettaglio.configure(yscrollcommand=sb3.set)
            self.dettaglio.pack(side="left", fill="both", expand=True)
            sb3.pack(side="right", fill="y")
            self.dettaglio.tag_configure("etichetta", font=self.font_grassetto)
            divisore.add(fr_albero, weight=3)
            divisore.add(fr_det, weight=1)
            self._scrivi_dettaglio([("Seleziona una riga dei risultati per vederne qui il dettaglio completo.", "")])

        def _attiva_dnd(self):
            if TkinterDnD is None:
                self._aggiorna_conta()
                return
            try:
                for w in (self, self.zona, self.lista, self.suggerimento, self.albero):
                    w.drop_target_register(DND_FILES)
                    w.dnd_bind("<<Drop>>", self._rilascio)
                    w.dnd_bind("<<DropEnter>>", self._entra)
                    w.dnd_bind("<<DropLeave>>", self._esce)
                self.dnd_attivo = True
            except Exception:  # noqa: BLE001
                self.dnd_attivo = False
            self._aggiorna_conta()

        # ---- trascinamento -------------------------------------------
        def _entra(self, evento):
            self.zona.configure(highlightbackground="#2f80ed", highlightcolor="#2f80ed")
            self.var_stato.set("Rilascia per aggiungere i file all'elenco.")
            return evento.action

        def _esce(self, evento):
            self.zona.configure(highlightbackground="#c5d0db", highlightcolor="#c5d0db")
            self.var_stato.set("Pronto.")
            return evento.action

        def _rilascio(self, evento):
            self._esce(evento)
            if self.in_corso:
                return evento.action
            percorsi = self.tk.splitlist(evento.data)
            prima = len(self.file)
            self._aggiungi(self._espandi_percorsi(percorsi))
            aggiunti = len(self.file) - prima
            self.var_stato.set(f"{aggiunti} file aggiunti trascinandoli." if aggiunti
                               else "Nessun file supportato tra quelli trascinati.")
            return evento.action

        # ---- elenco file ---------------------------------------------
        @staticmethod
        def _supportato(p):
            return (p.suffix.lower() in (ESTENSIONI | ESTENSIONI_IMMAGINE | ESTENSIONI_VECCHIE)
                    and not p.name.startswith("~$"))

        def _espandi_percorsi(self, percorsi):
            trovati = []
            for x in percorsi:
                p = Path(x)
                if p.is_dir():
                    trovati.extend(sorted(str(f) for f in p.rglob("*")
                                          if f.is_file() and self._supportato(f)
                                          and "_pulito" not in f.stem))
                elif p.is_file() and self._supportato(p):
                    trovati.append(str(p))
            return trovati

        def _aggiorna_conta(self):
            self.lbl_conta.config(text=f"{len(self.file)} file")
            if self.file:
                self.suggerimento.place_forget()
            else:
                if self.dnd_attivo:
                    testo = "Trascina qui file o cartelle\noppure usa Aggiungi file / Aggiungi cartella"
                else:
                    testo = "Usa Aggiungi file o Aggiungi cartella"
                self.suggerimento.configure(text=testo)
                self.suggerimento.place(relx=0.5, rely=0.5, anchor="center")

        def _aggiungi(self, percorsi):
            for p in percorsi:
                p = str(Path(p))
                if p not in self.file:
                    self.file.append(p)
                    self.lista.insert("end", p)
            self._aggiorna_conta()

        def _aggiungi_file(self):
            tipi = [("Documenti Office e immagini",
                     " ".join(f"*{e}" for e in sorted(ESTENSIONI | ESTENSIONI_IMMAGINE))),
                    ("Documenti Office", " ".join(f"*{e}" for e in sorted(ESTENSIONI))),
                    ("Immagini", " ".join(f"*{e}" for e in sorted(ESTENSIONI_IMMAGINE))),
                    ("Tutti i file", "*.*")]
            self._aggiungi(filedialog.askopenfilenames(title="Scegli i file", filetypes=tipi))

        def _aggiungi_cartella(self):
            cartella = filedialog.askdirectory(title="Scegli una cartella (incluse sottocartelle)")
            if cartella:
                trovati = self._espandi_percorsi([cartella])
                self._aggiungi(trovati)
                self.var_stato.set(f"Dalla cartella {cartella}: {len(trovati)} file aggiunti.")

        def _rimuovi_sel(self):
            for i in reversed(self.lista.curselection()):
                self.lista.delete(i)
                del self.file[i]
            self._aggiorna_conta()

        def _svuota(self):
            self.lista.delete(0, "end")
            self.file.clear()
            self._aggiorna_conta()

        def _scegli_cartella(self):
            c = filedialog.askdirectory(title="Cartella di destinazione")
            if c:
                self.var_cartella.set(c)
                self.var_dest.set("scelta")

        # ---- risultati -----------------------------------------------
        def _intestazioni(self, tipo):
            if tipo == "pulizia":
                self.albero.heading("#0", text="File / intervento")
                self.albero.heading("descrizione", text="Esito")
                self.albero.heading("testo", text="Copia pulita")
            else:
                self.albero.heading("#0", text="File / categoria / posizione")
                self.albero.heading("descrizione", text="Cosa è stato trovato")
                self.albero.heading("testo", text="Testo")

        def _azzera_risultati(self, titolo):
            self.albero.delete(*self.albero.get_children())
            self.dettagli.clear()
            self.ultimo_report = None
            self.btn_report.config(state="disabled")
            self.lbl_riepilogo.config(text=titolo)
            self._scrivi_dettaglio([("Seleziona una riga dei risultati per vederne qui il dettaglio completo.", "")])

        def _scrivi_dettaglio(self, righe):
            self.dettaglio.configure(state="normal")
            self.dettaglio.delete("1.0", "end")
            for etichetta, valore in righe:
                if valore:
                    self.dettaglio.insert("end", etichetta + ": ", "etichetta")
                    self.dettaglio.insert("end", valore + "\n")
                else:
                    self.dettaglio.insert("end", etichetta + "\n")
            self.dettaglio.configure(state="disabled")

        def _mostra_dettaglio(self, _evento=None):
            sel = self.albero.selection()
            if sel and sel[0] in self.dettagli:
                self._scrivi_dettaglio(self.dettagli[sel[0]])

        def _doppio_clic(self, _evento):
            sel = self.albero.selection()
            if not sel:
                return
            righe = dict(self.dettagli.get(sel[0], []))
            percorso = righe.get("Copia pulita") or righe.get("File")
            if percorso and not self.albero.parent(sel[0]):
                _apri(str(Path(percorso).parent))

        def _espandi(self, aperto):
            def giro(nodo):
                for figlio in self.albero.get_children(nodo):
                    self.albero.item(figlio, open=aperto)
                    giro(figlio)
            giro("")

        def _inserisci_analisi(self, e):
            nome = Path(e["origine"]).name
            base = [("File", e["origine"]), ("SHA-256", e["hash"] or "-")]
            if e["errore"]:
                nodo = self.albero.insert("", "end", text=nome, values=("Errore", e["errore"]),
                                          tags=("file_avviso",), open=True)
                self.dettagli[nodo] = base + [("Errore", e["errore"])]
                return
            voci = e["voci"]
            conta = {}
            for v in voci:
                conta[v["gruppo"]] = conta.get(v["gruppo"], 0) + 1
            if not voci:
                riepilogo, tag = "Nessun elemento da segnalare", "file_ok"
            else:
                riepilogo = "  |  ".join(f"{ETICHETTA_BREVE[g]}: {n}" for g, n in
                                         sorted(conta.items(), key=lambda x: ORDINE_GRUPPI.index(x[0])))
                if G_AI in conta:
                    tag = "file_ai"
                elif any(g in conta for g in (G_NASCOSTO, G_ELIMINATO, G_UNICODE, G_OGGETTI, G_ESTERNI)):
                    tag = "file_avviso"
                else:
                    tag = "file_info"
            nodo = self.albero.insert("", "end", text=nome, values=(riepilogo, ""), tags=(tag,), open=True)
            self.dettagli[nodo] = base + [("Esito", riepilogo), ("Nota", NOTA_PIXEL)]
            for gruppo in ORDINE_GRUPPI:
                elementi = [v for v in voci if v["gruppo"] == gruppo]
                if not elementi:
                    continue
                aperto = gruppo not in (G_ALT, G_NOTE, G_INDIZI)
                g = self.albero.insert(nodo, "end", text=f"{ETICHETTA_BREVE[gruppo]} ({len(elementi)})",
                                       tags=(f"g:{gruppo}",), open=aperto)
                self.dettagli[g] = base + [("Categoria", gruppo), ("Elementi", str(len(elementi)))]
                for v in elementi:
                    breve = v["testo"].replace("\n", " ")
                    if len(breve) > 120:
                        breve = breve[:117] + "..."
                    iid = self.albero.insert(g, "end", text=v["dove"], values=(v["dettaglio"], breve),
                                             tags=(f"v:{gruppo}",))
                    self.dettagli[iid] = base + [("Categoria", gruppo), ("Posizione", v["dove"]),
                                                 ("Cosa è stato trovato", v["dettaglio"]),
                                                 ("Testo", v.get("completo") or v["testo"] or "-")]

        def _inserisci_pulizia(self, e):
            nome = Path(e["origine"]).name
            base = [("File", e["origine"]), ("SHA-256 originale", e["hash_prima"] or "-")]
            if Path(e["origine"]).suffix.lower() in ESTENSIONI_IMMAGINE:
                nodo = self.albero.insert("", "end", text=nome, tags=("intervento",),
                                          values=("Saltato", "Le immagini si controllano con la ricerca"))
                self.dettagli[nodo] = base + [("Esito", e["errore"])]
                return
            if e["errore"]:
                nodo = self.albero.insert("", "end", text=nome, values=("Non pulito", e["errore"]),
                                          tags=("file_avviso",))
                self.dettagli[nodo] = base + [("Errore", e["errore"])]
                return
            dest = Path(e["destinazione"]).name
            nodo = self.albero.insert("", "end", text=nome,
                                      values=(f"Pulito: {len(e['note'])} interventi", dest),
                                      tags=("file_ok",), open=False)
            self.dettagli[nodo] = base + [("Copia pulita", e["destinazione"]),
                                          ("SHA-256 copia", e["hash_dopo"]),
                                          ("Interventi", "\n  - " + "\n  - ".join(e["note"]))]
            for n in e["note"]:
                iid = self.albero.insert(nodo, "end", text="Intervento", values=(n, ""), tags=("intervento",))
                self.dettagli[iid] = base + [("Intervento", n)]

        # ---- elaborazione --------------------------------------------
        def _blocca(self, si):
            self.in_corso = si
            stato = "disabled" if si else "normal"
            self.btn_avvia.config(state=stato)
            self.btn_cerca.config(state=stato)

        def _controlla_elenco(self):
            if self.in_corso:
                return False
            if not self.file:
                messagebox.showinfo(APP_NOME, "Aggiungi almeno un file, anche trascinandolo nella finestra.")
                return False
            return True

        def _avvia(self):
            if not self._controlla_elenco():
                return
            cartella_out = None
            if self.var_dest.get() == "scelta":
                cartella_out = self.var_cartella.get().strip()
                if not cartella_out:
                    messagebox.showwarning(APP_NOME, "Indica la cartella di destinazione.")
                    return
            opz = {"proprieta": self.var_proprieta.get(), "autori": self.var_autori.get(),
                   "percorsi": self.var_percorsi.get(), "rsid": self.var_rsid.get(),
                   "date_zip": self.var_date_zip.get()}
            self._azzera_risultati("Pulizia in corso...")
            self._intestazioni("pulizia")
            self._blocca(True)
            self.barra_prog.config(maximum=len(self.file), value=0)
            self.var_stato.set("Pulizia dei metadati in corso...")
            threading.Thread(target=self._lavora,
                             args=(list(self.file), cartella_out, opz, self.var_report.get()),
                             daemon=True).start()

        def _avvia_ricerca(self):
            if not self._controlla_elenco():
                return
            cartella_rep = None
            if self.var_dest.get() == "scelta" and self.var_cartella.get().strip():
                cartella_rep = self.var_cartella.get().strip()
            self._azzera_risultati("Ricerca in corso...")
            self._intestazioni("ricerca")
            self._blocca(True)
            self.barra_prog.config(maximum=len(self.file), value=0)
            self.var_stato.set("Ricerca di testo nascosto e firme AI in corso (i file non vengono modificati)...")
            threading.Thread(target=self._lavora_ricerca,
                             args=(list(self.file), cartella_rep, self.var_report.get()),
                             daemon=True).start()

        def _lavora_ricerca(self, elenco, cartella_rep, report):
            esiti = []
            for i, f in enumerate(elenco, 1):
                esito = analizza_file(f)
                esiti.append(esito)
                self.coda.put(("analisi", i, esito))
            percorso_report = None
            if report:
                try:
                    cartella = cartella_rep or str(Path(elenco[0]).parent)
                    Path(cartella).mkdir(parents=True, exist_ok=True)
                    percorso_report = scrivi_report_analisi(esiti, cartella)
                except Exception as e:  # noqa: BLE001
                    self.coda.put(("msg", f"Report non salvato: {e}"))
            self.coda.put(("fine_analisi", esiti, percorso_report))

        def _lavora(self, elenco, cartella_out, opz, report):
            esiti = []
            for i, f in enumerate(elenco, 1):
                esito = pulisci_file(f, cartella_out, opz)
                esiti.append(esito)
                self.coda.put(("esito", i, esito))
            percorso_report = None
            if report:
                try:
                    cartella_rep = cartella_out or str(Path(elenco[0]).parent)
                    percorso_report = scrivi_report(esiti, cartella_rep)
                except Exception as e:  # noqa: BLE001
                    self.coda.put(("msg", f"Report non salvato: {e}"))
            self.coda.put(("fine", esiti, percorso_report))

        def _fine(self, rep):
            if rep:
                self.ultimo_report = str(rep)
                self.btn_report.config(state="normal")
            self._blocca(False)

        def _leggi_coda(self):
            try:
                while True:
                    evento = self.coda.get_nowait()
                    tipo = evento[0]
                    if tipo == "analisi":
                        self.barra_prog.config(value=evento[1])
                        self._inserisci_analisi(evento[2])
                    elif tipo == "esito":
                        self.barra_prog.config(value=evento[1])
                        self._inserisci_pulizia(evento[2])
                    elif tipo == "fine_analisi":
                        _, esiti, rep = evento
                        tot = len(esiti)
                        ai = sum(1 for e in esiti if any(v["gruppo"] == G_AI for v in e["voci"]))
                        nascosti = sum(1 for e in esiti if any(
                            v["gruppo"] in (G_NASCOSTO, G_ELIMINATO, G_UNICODE, G_OGGETTI) for v in e["voci"]))
                        errori = sum(1 for e in esiti if e["errore"])
                        testo = (f"Analizzati {tot} file  |  con firme AI: {ai}  |  "
                                 f"con testo o oggetti nascosti: {nascosti}")
                        if errori:
                            testo += f"  |  non analizzabili: {errori}"
                        self.lbl_riepilogo.config(text=testo)
                        self.var_stato.set("Ricerca completata. I watermark nei pixel (SynthID) vanno "
                                           "verificati online: vedi il dettaglio di ogni file.")
                        self._fine(rep)
                    elif tipo == "fine":
                        _, esiti, rep = evento
                        ok = sum(1 for e in esiti if not e["errore"])
                        doc = sum(1 for e in esiti
                                  if Path(e["origine"]).suffix.lower() not in ESTENSIONI_IMMAGINE)
                        self.lbl_riepilogo.config(
                            text=f"Puliti {ok} documenti su {doc}  |  doppio clic su un file per aprirne la cartella")
                        self.var_stato.set("Pulizia completata.")
                        self._fine(rep)
                    elif tipo == "msg":
                        self.var_stato.set(evento[1])
            except queue.Empty:
                pass
            self.after(100, self._leggi_coda)

    App().mainloop()


if __name__ == "__main__":
    avvia_gui()
