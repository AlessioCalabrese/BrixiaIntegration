"""Estrae i dati dalle email (.eml e .msg) di una cartella e genera un xlsx con lo sheet "Template Caricamento".

Il file generato è una BOZZA: l'operatore lo controlla/completa e poi lo seleziona manualmente in
carica_servizi.py. Colori: giallo = valore dedotto o predefinito (da verificare), rosso = dato mancante.
"""
import json
import re
import sys
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from email import policy
from email.parser import BytesParser
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from anagrafiche import Anagrafiche, descrivi, descrivi_punto, sigla_provincia
from leggi_perimetro import GIORNI, gruppo_compatibile, seleziona_cartella

FILE_CLIENTI = Path(__file__).parent / "clienti.json"
SHEET_TEMPLATE = "Template Caricamento"
SHEET_DETTAGLIO = "Dettaglio email"

INTESTAZIONI = ["Codice di riferimento", "Tipo Servizio", "Intestazione", "Mittente", "Descrizione punto", "#GPG",
                "DALLE", "ALLE", "GIORNI", "Festività", "Codice Fornitore", "ESECUTORE",
                "DATA DI ATTIVAZIONE", "DATA DI FINE", "NOTE (ignorata dal caricamento)", "FILE EMAIL"]
C_PUNTO, C_TIPO, C_INT, C_MITT, C_DESC, C_GPG, C_DALLE, C_ALLE, C_GIORNI, C_FEST, C_FORN, C_ESEC, C_DA, C_A, C_NOTE, C_FILE = range(16)

GIALLO = PatternFill("solid", fgColor="FFF2A8")
ROSSO = PatternFill("solid", fgColor="F4B6B6")

MESI = {m: i for i, m in enumerate(
    ["gennaio", "febbraio", "marzo", "aprile", "maggio", "giugno", "luglio", "agosto", "settembre", "ottobre",
     "novembre", "dicembre"], start=1)}
_GS = r"luned\w*|marted\w*|mercoled\w*|gioved\w*|venerd\w*|sabato|domenica"
RE_DATA_TESTO = re.compile(rf"(?:(?P<gs>{_GS})\s+)?(?P<g>\d{{1,2}})\s+(?P<m>{'|'.join(MESI)})(?:\s+(?P<a>\d{{4}}))?", re.I)
RE_DATA_NUM = re.compile(rf"(?:(?P<gs>{_GS})\s+)?(?P<g>\d{{1,2}})/(?P<m>\d{{1,2}})(?:/(?P<a>\d{{2,4}}))?", re.I)
_SEP = r"\s*(?:[-–—−/]|�|\ba\b|\balle\b)\s*"
RE_ORE = re.compile(r"(?<![\d:.])(\d{1,2})[.:](\d{2})" + _SEP + r"(\d{1,2})[.:](\d{2})(?!\d)")
RE_DALLE = re.compile(r"dalle\s+(?:ore\s+)?(\d{1,2})(?:[.:](\d{2}))?\s+alle\s+(?:ore\s+)?(\d{1,2})(?:[.:](\d{2}))?", re.I)
RE_GUARDIE = re.compile(r"\b(\d+|un|uno|una|due|tre|quattro|cinque)\s+(?:guardie|guardia|operatori|operatore|agenti|unit[àa]|gpg)\b", re.I)
NUMERI = {"un": 1, "uno": 1, "una": 1, "due": 2, "tre": 3, "quattro": 4, "cinque": 5}
RIGHE_INTESTAZIONE_MAIL = re.compile(r"^\s*(da|from|inviato|sent|a|to|cc|ccn|oggetto|subject|date|data)\s*:", re.I)


# ---------------------------------------------------------------- modello

@dataclass
class Turno:
    giorno: date
    dalle: time
    alle: time
    sede: str = ""
    unito: bool = False


@dataclass
class Richiesta:
    file: str
    mittente: str = ""
    data: datetime | None = None
    oggetto: str = ""
    cliente: dict | None = None
    parser: str = ""
    codice: str = ""
    codice_dedotto: bool = False
    descrizione: str = ""
    tipo_testo: str = ""
    guardie: int | None = None
    turni: list = field(default_factory=list)
    periodo: tuple | None = None  # (dal, al) dichiarato nel testo
    info: dict = field(default_factory=dict)
    note: list = field(default_factory=list)  # avvisi su tutta la richiesta
    errore: str = ""
    destinatari: str = ""
    luogo: str = ""


# ---------------------------------------------------------------- utilità

def pasquetta(anno):
    a, b, c = anno % 19, anno // 100, anno % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mese, giorno = divmod(h + l - 7 * m + 114, 31)
    return date(anno, mese, giorno + 1) + timedelta(days=1)


def e_festivo(d):
    return (d.month, d.day) in {(1, 1), (6, 1), (25, 4), (1, 5), (2, 6), (15, 8), (1, 11), (8, 12), (25, 12), (26, 12)} \
        or d == pasquetta(d.year)


def sigla(d):
    return GIORNI[d.weekday()]


def _ora(h, m):
    h, m = int(h), int(m or 0)
    if h == 24 and m == 0:
        return time(23, 59)
    if h > 23 or m > 59:
        return None
    return time(h, m)


def _html_a_testo(html):
    html = re.sub(r"<(script|style).*?</\1>", "", html, flags=re.S | re.I)
    html = re.sub(r"<br\s*/?>|</p>|</tr>|</div>|</li>", "\n", html, flags=re.I)
    html = re.sub(r"<[^>]+>", " ", html)
    from html import unescape
    return unescape(html)


def leggi_eml(percorso):
    with open(percorso, "rb") as fh:
        m = BytesParser(policy=policy.default).parse(fh)
    corpo = m.get_body(preferencelist=("plain", "html"))
    testo = corpo.get_content() if corpo else ""
    if corpo is not None and corpo.get_content_type() == "text/html":
        testo = _html_a_testo(testo)
    testo = testo.replace("\xa0", " ").replace("\r", "")
    testo = re.sub(r"[ \t]+", " ", testo)
    try:
        data = m["Date"].datetime if m["Date"] else None
    except Exception:
        data = None
    return {
        "da": str(m["From"] or ""), "a": str(m["To"] or ""), "cc": str(m["Cc"] or ""),
        "data": data, "oggetto": str(m["Subject"] or ""), "testo": testo,
        "allegati": [p.get_filename() for p in m.walk() if p.get_filename()],
    }


def leggi_msg_file(percorso):
    from lettore_msg import leggi_msg
    m = leggi_msg(percorso)
    testo = _html_a_testo(m["testo"]) if m["html"] else m["testo"]
    testo = testo.replace("\xa0", " ").replace("\r", "")
    testo = re.sub(r"[ \t]+", " ", testo)
    return {"da": m["da"], "a": m["a"], "cc": m["cc"], "data": m["data"], "oggetto": m["oggetto"],
            "testo": testo, "allegati": m["allegati"]}


def leggi_email(percorso):
    """Legge un file .eml oppure .msg (Outlook)."""
    if Path(percorso).suffix.lower() == ".msg":
        return leggi_msg_file(percorso)
    return leggi_eml(percorso)


def carica_config():
    if FILE_CLIENTI.exists():
        return json.loads(FILE_CLIENTI.read_text(encoding="utf-8"))
    return {"predefiniti": {"guardie": 1}, "tipi_servizio": {}, "clienti": []}


def riconosci_cliente(cfg, mail):
    pagliaio = " ".join([mail["da"], mail["a"], mail["cc"], mail["oggetto"], mail["testo"]]).lower()
    for c in cfg.get("clienti", []):
        if any(k.lower() in pagliaio for k in c.get("cerca", [])):
            return c
    return None


# ---------------------------------------------------------------- parser

def parse_poste(testo, rif, r):
    """Email generata dal sistema Poste PGS: campi fissi 'Etichetta: valore'."""
    etichette = ["Servizio richiesto", "Contratto di riferimento (CIG)", "Incaricato", "Numero del SR di Riferimento",
                 "Email ATTA/SF di competenza", "Numero Passaggi", "Cadenza oraria ogni", "Tempo di stazionamento",
                 "Motivazione", "Descrizione"]
    for e in etichette:
        m = re.search(rf"^{re.escape(e)}:\s*(.+)$", testo, re.M)
        if m:
            r.info[e] = m.group(1).strip()
    m = re.search(r"Ordine n\.\s*(\d+)(?:\s*-\s*Cod\. Intervento\s*([\w-]+))?", testo)
    if m:
        r.info["Ordine"] = m.group(1)
        if m.group(2):
            r.info["Cod. Intervento"] = m.group(2)
    m = re.search(r"^Sito:\s*(.+)$", testo, re.M)
    if m:
        r.descrizione = m.group(1).strip()
        c = re.match(r"(\d+)\s*-", r.descrizione)
        if c:
            r.codice, r.codice_dedotto = c.group(1), True
    r.tipo_testo = r.info.get("Servizio richiesto", "")
    if r.info.get("Ordine"):
        r.note.append(f"Ordine {r.info['Ordine']}" + (f" - Cod. Intervento {r.info['Cod. Intervento']}" if r.info.get("Cod. Intervento") else ""))
    if r.info.get("Numero Passaggi"):
        r.note.append(f"Passaggi: {r.info['Numero Passaggi']} ogni {r.info.get('Cadenza oraria ogni', '?')}, "
                      f"stazionamento {r.info.get('Tempo di stazionamento', '?')} (non gestiti dal caricamento)")

    m = re.search(r"Giorno:\s*(\d{1,2}/\d{1,2}/\d{4})\s+(\d{1,2}:\d{2})\s*[^\d\s]{1,2}\s*(\d{1,2}/\d{1,2}/\d{4})\s+(\d{1,2}:\d{2})", testo)
    if not m:
        r.note.append("Riga 'Giorno:' non riconosciuta")
        return
    inizio = datetime.strptime(f"{m.group(1)} {m.group(2)}", "%d/%m/%Y %H:%M")
    fine = datetime.strptime(f"{m.group(3)} {m.group(4)}", "%d/%m/%Y %H:%M")
    if fine <= inizio:
        r.note.append("Fine precedente all'inizio: controllare")
        return
    if fine.date() == inizio.date() or (fine.date() == inizio.date() + timedelta(days=1) and fine.time() <= inizio.time()):
        r.turni.append(Turno(inizio.date(), inizio.time(), fine.time()))
        return
    r.note.append("Intervallo su più giorni suddiviso per giorno")
    g = inizio.date()
    while g <= fine.date():
        r.turni.append(Turno(g, inizio.time() if g == inizio.date() else time(0, 0),
                             fine.time() if g == fine.date() else time(23, 59)))
        g += timedelta(days=1)


def _risolvi_data(g, m, a, gs, rif, note):
    g = int(g)
    m = int(m) if str(m).isdigit() else MESI[m.lower()]
    if a:
        anno = int(a) + (2000 if int(a) < 100 else 0)
        anni = [anno]
    else:
        anni = [rif.year, rif.year + 1, rif.year - 1]
    candidati = []
    for anno in anni:
        try:
            candidati.append(date(anno, m, g))
        except ValueError:
            pass
    if not candidati:
        note.append(f"Data non valida: {g}/{m}")
        return None
    if gs:
        for d in candidati:
            if sigla(d) == gs.lower()[:3]:
                return d
        note.append(f"'{gs} {g}/{m}' non coerente con il calendario: usata la data {candidati[0]:%d/%m/%Y}")
        return candidati[0]
    for d in candidati:
        if d >= rif - timedelta(days=90):
            return d
    return candidati[0]


def parse_generico(testo, rif, r):
    """Righe che contengono una data (anche con giorno della settimana) e uno o più intervalli orari."""
    visti = set()
    for riga in testo.splitlines():
        if RIGHE_INTESTAZIONE_MAIL.match(riga):
            continue
        date_trovate = []
        for rx in (RE_DATA_TESTO, RE_DATA_NUM):
            for m in rx.finditer(riga):
                date_trovate.append(m)
        date_trovate.sort(key=lambda m: m.start())
        if not date_trovate:
            continue
        fasce = []
        for m in RE_ORE.finditer(riga):
            fasce.append((_ora(m.group(1), m.group(2)), _ora(m.group(3), m.group(4))))
        for m in RE_DALLE.finditer(riga):
            fasce.append((_ora(m.group(1), m.group(2)), _ora(m.group(3), m.group(4))))
        fasce = [f for f in fasce if f[0] and f[1]]
        if not fasce:
            continue
        sede = ""
        m = re.search(r"->\s*(.+)$", riga)
        if m:
            sede = m.group(1).strip()

        giorni = []
        for m in date_trovate:
            d = _risolvi_data(m.group("g"), m.group("m"), m.group("a"), m.group("gs"), rif, r.note)
            if d:
                giorni.append(d)
        if len(date_trovate) == 2 and len(giorni) == 2 and giorni[0] <= giorni[1] \
                and re.fullmatch(r"\s*(?:fino\s+)?(?:al|a|-|–)\s*", riga[date_trovate[0].end():date_trovate[1].start()], re.I):
            giorni = [giorni[0] + timedelta(days=i) for i in range((giorni[1] - giorni[0]).days + 1)]
        elif len(giorni) > 1:
            r.note.append(f"Più date nella stessa riga: '{riga.strip()[:70]}'")
        for d in giorni:
            for dalle, alle in fasce:
                chiave = (d, dalle, alle, sede)
                if chiave not in visti:
                    visti.add(chiave)
                    r.turni.append(Turno(d, dalle, alle, sede))


def unisci_turni(turni):
    """Turni contigui nello stesso giorno e sede (06:00-14:00 + 14:00-22:00) -> un solo turno."""
    risultato = []
    for t in sorted(turni, key=lambda t: (t.giorno, t.sede, t.dalle)):
        if risultato and (risultato[-1].giorno, risultato[-1].sede) == (t.giorno, t.sede) and risultato[-1].alle == t.dalle:
            risultato[-1] = Turno(t.giorno, risultato[-1].dalle, t.alle, t.sede, unito=True)
        else:
            risultato.append(t)
    return sorted(risultato, key=lambda t: (t.giorno, t.dalle, t.sede))


@dataclass
class Riga:
    """Una riga del template: stesso orario su un insieme di giorni della settimana in un periodo."""
    dalle: time
    alle: time
    sede: str
    giorni: list  # sigle lun..dom
    da: date
    a: date
    n_date: int = 1
    unito: bool = False


def giorni_testo(sigle):
    """['mer','gio','ven','dom'] -> 'mer - ven, dom' (da 3 giorni consecutivi in su si usa l'intervallo)."""
    idx = sorted(GIORNI.index(g) for g in sigle)
    parti, i = [], 0
    while i < len(idx):
        j = i
        while j + 1 < len(idx) and idx[j + 1] == idx[j] + 1:
            j += 1
        if j - i >= 2:
            parti.append(f"{GIORNI[idx[i]]} - {GIORNI[idx[j]]}")
        else:
            parti += [GIORNI[k] for k in idx[i:j + 1]]
        i = j + 1
    return ", ".join(parti)


def _esatto(cluster):
    """Il periodo [min, max] con i giorni della settimana del gruppo non deve contenere date non richieste."""
    richieste = {t.giorno for t in cluster}
    giorni = {sigla(d) for d in richieste}
    d, fine = min(richieste), max(richieste)
    while d <= fine:
        if sigla(d) in giorni and d not in richieste:
            return False
        d += timedelta(days=1)
    return True


def _consecutivi(cluster):
    """I giorni della settimana del gruppo devono formare un unico intervallo (lun - gio), senza buchi."""
    idx = {GIORNI.index(sigla(t.giorno)) for t in cluster}
    return max(idx) - min(idx) + 1 == len(idx)


def raggruppa_turni(turni, per_data=False):
    """Raggruppa i turni con lo stesso orario (e sede) in righe 'giorni + periodo' esatte; per_data=True: una riga per data."""
    per_orario = {}
    for t in turni:
        per_orario.setdefault((t.sede, t.dalle, t.alle), []).append(t)
    righe = []
    for (sede, dalle, alle), lista in per_orario.items():
        lista.sort(key=lambda t: t.giorno)
        gruppi, corrente = [], []
        for t in lista:
            if corrente and not per_data and _esatto(corrente + [t]) and _consecutivi(corrente + [t]):
                corrente.append(t)
            else:
                if corrente:
                    gruppi.append(corrente)
                corrente = [t]
        gruppi.append(corrente)
        for g in gruppi:
            righe.append(Riga(dalle, alle, sede, sorted({sigla(t.giorno) for t in g}, key=GIORNI.index),
                              g[0].giorno, g[-1].giorno, len(g), any(t.unito for t in g)))
    return sorted(righe, key=lambda x: (x.da, x.a, x.dalle, x.sede))


def _espandi_come_il_caricamento(righe):
    """Date/orari che produrrebbe carica_servizi per questo elenco di righe con lo stesso codice."""
    gruppi = []
    for r in righe:
        g = next((g for g in gruppi if gruppo_compatibile(g["giorni"], g["da"], g["a"], r.giorni, r.da, r.a)), None)
        if g is None:
            g = {"giorni": {}, "da": r.da, "a": r.a}
            gruppi.append(g)
        g["da"], g["a"] = min(g["da"], r.da), max(g["a"], r.a)
        for giorno in r.giorni:
            g["giorni"][giorno] = (r.dalle, r.alle)
    prodotti = set()
    for g in gruppi:
        d = g["da"]
        while d <= g["a"]:
            if sigla(d) in g["giorni"]:
                prodotti.add((d, *g["giorni"][sigla(d)]))
            d += timedelta(days=1)
    return prodotti


def pianifica(richieste):
    """Righe da scrivere per ogni richiesta. Si raggruppa solo se il caricamento (che unisce le righe con lo
    stesso codice) produce esattamente le date richieste; altrimenti una riga per data."""
    valide = [r for r in richieste if not r.errore]
    piano = {id(r): raggruppa_turni(r.turni) for r in valide}

    def non_esatti():
        per_codice = {}
        for r in valide:
            if r.codice:
                per_codice.setdefault(r.codice, []).append(r)
        ko = []
        for rs in per_codice.values():
            righe = [x for r in rs for x in piano[id(r)]]
            richieste_ = {(t.giorno, t.dalle, t.alle) for r in rs for t in r.turni}
            if _espandi_come_il_caricamento(righe) != richieste_:
                ko += rs
        return ko

    for r in non_esatti():
        piano[id(r)] = raggruppa_turni(r.turni, per_data=True)
        r.note.append("Raggruppamento non applicabile senza eseguire date non richieste: una riga per data")
    for r in non_esatti():
        r.note.append("ATTENZIONE: il caricamento potrebbe eseguire date non richieste per questo codice, controllare")
    return piano


def trova_periodo(testo, rif, r):
    """Cerca una frase tipo 'tra mercoledì 01 luglio fino a domenica 12 luglio' / 'dal 01/07 al 12/07'."""
    for riga in testo.splitlines():
        if RIGHE_INTESTAZIONE_MAIL.match(riga) or RE_ORE.search(riga) or RE_DALLE.search(riga):
            continue
        trovate = sorted([m for rx in (RE_DATA_TESTO, RE_DATA_NUM) for m in rx.finditer(riga)], key=lambda m: m.start())
        if len(trovate) != 2:
            continue
        if not re.fullmatch(r"\s*(?:fino\s+(?:al|a)|al|a|e|-|–)\s*", riga[trovate[0].end():trovate[1].start()], re.I):
            continue
        note = []
        d = [_risolvi_data(m.group("g"), m.group("m"), m.group("a"), m.group("gs"), rif, note) for m in trovate]
        if all(d) and d[0] <= d[1]:
            r.periodo = (d[0], d[1])
            return


def analizza(percorso, cfg):
    r = Richiesta(file=percorso.name)
    try:
        mail = leggi_email(percorso)
        r.mittente, r.data, r.oggetto = mail["da"], mail["data"], mail["oggetto"]
        r.cliente = riconosci_cliente(cfg, mail)
        r.destinatari = " ".join([mail["a"]] + re.findall(r"^\s*A:\s*(.+)$", mail["testo"], re.M))
        rif = (r.data or datetime.now()).date()
        testo = mail["testo"]
        r.info = {"Da": mail["da"], "Data email": f"{r.data:%d/%m/%Y %H:%M}" if r.data else "",
                  "Oggetto": mail["oggetto"], "Allegati": ", ".join(mail["allegati"])}

        if re.search(r"^Giorno:\s*\d{1,2}/\d{1,2}/\d{4}", testo, re.M) and re.search(r"Ordine n\.", testo):
            r.parser = "Poste (campi fissi)"
            parse_poste(testo, rif, r)
        else:
            r.parser = "Generico (righe con data e orario)"
            parse_generico(testo, rif, r)
            trova_periodo(testo, rif, r)
            r.descrizione = re.sub(r"^\s*((R|I|RE|FW|FWD|RIF)\s*:\s*)+", "", mail["oggetto"], flags=re.I).strip()
            rx = (r.cliente or {}).get("codice_regex")
            if rx:
                m = re.search(rx, mail["oggetto"]) or re.search(rx, testo)
                if m:
                    r.codice, r.codice_dedotto = m.group(0), True

        m = RE_GUARDIE.search(testo)
        if m:
            v = m.group(1).lower()
            r.guardie = NUMERI.get(v) or int(v)

        r.turni = unisci_turni(r.turni)
        r.luogo = f"{r.oggetto} {r.descrizione}"
        sedi = {t.sede for t in r.turni if t.sede}
        if len(sedi) > 1:
            r.note.append("Sedi diverse nella stessa richiesta: verificare il codice punto di ciascuna sede")
        if not r.turni:
            r.note.append("Nessuna data/orario riconosciuti nel testo")
        r.info["Sedi"] = " | ".join(sorted(sedi))
        if r.turni:
            r.info["Turni richiesti"] = f"{len(r.turni)} dal {min(t.giorno for t in r.turni):%d/%m/%Y} al {max(t.giorno for t in r.turni):%d/%m/%Y}"
        if r.periodo:
            r.info["Periodo indicato nel testo"] = f"dal {r.periodo[0]:%d/%m/%Y} al {r.periodo[1]:%d/%m/%Y}"
            if r.turni and (min(t.giorno for t in r.turni), max(t.giorno for t in r.turni)) != r.periodo:
                r.note.append("Le date dei turni non coincidono con il periodo indicato nel testo: controllare")
    except Exception as e:  # una email illeggibile non deve fermare le altre
        r.errore = f"{type(e).__name__}: {e}"
    return r


# ---------------------------------------------------------------- righe del template

def _codici_tipo_servizio():
    """Id dei tipi servizio presenti in TipoServiziBrixia.xlsx (vuoto se il file manca)."""
    f = Path(__file__).parent / "TipoServiziBrixia.xlsx"
    if not f.exists():
        return {}
    ws = openpyxl.load_workbook(f, data_only=True, read_only=True).active
    return {str(r[0]): str(r[1]) for r in ws.iter_rows(min_row=2, values_only=True) if r[0]}


_TIPI = None


def _tipo(r, cfg):
    """Restituisce (codice, nota, da_verificare). Un codice che finisce con '?' in clienti.json e' una proposta."""
    global _TIPI
    if _TIPI is None:
        _TIPI = _codici_tipo_servizio()
    cliente = r.cliente or {}
    tipi = {k: v for k, v in (cliente.get("tipi_servizio") or cfg.get("tipi_servizio", {})).items() if not k.startswith("_")}
    if cliente.get("tipo_leg"):
        tipi = {".": cliente["tipo_leg"]}
    pagliaio = r.tipo_testo or f"{r.oggetto}\n{r.info.get('Oggetto', '')}"
    for chiave, codice in tipi.items():
        m = re.search(chiave, pagliaio, re.I)
        if m:
            codice = str(codice or "").strip()
            verifica = codice.endswith("?")
            codice = codice.rstrip("?").strip()
            if not codice:
                return "", f"Tipo servizio '{m.group(0)}' riconosciuto ma senza codice: compilare tipi_servizio in clienti.json", False
            if _TIPI and codice not in _TIPI:
                return codice, f"Codice tipo servizio '{codice}' non presente in TipoServiziBrixia.xlsx", True
            nota = f"Tipo servizio proposto: {codice} ({_TIPI.get(codice, '')}) da '{m.group(0)}': verificare" if verifica else ""
            return codice, nota, verifica
    return "", "Tipo servizio non riconosciuto", False


_ANAG = None


def _comune_punto(p):
    return re.sub(r"\s*\(.*?\)\s*", "", p.get("comune") or "").strip().lower()


def anagrafiche():
    global _ANAG
    if _ANAG is None:
        _ANAG = Anagrafiche()
    return _ANAG


def righe_template(r, cfg, righe_piano):
    cliente = r.cliente or {}
    eff = {**cfg.get("predefiniti", {}), **{k: v for k, v in cliente.items() if v not in (None, "")}}
    anag = anagrafiche()
    tipo, nota_tipo, tipo_verifica = _tipo(r, cfg)
    festivo = "SI" if any(e_festivo(t.giorno) for t in r.turni) else "NO"
    comuni = list(r.note) + ([nota_tipo] if nota_tipo else [])
    if not r.codice:
        comuni.append("Codice punto non presente nell'email")
    if r.guardie is None:
        comuni.append(f"Guardie non indicate: {eff.get('guardie', 1)} di default")
    if festivo == "SI":
        comuni.append("Una o più date sono festive")
    if cliente.get("nome"):
        cl = anag.clienti_per_nome(cliente["nome"])
        if cl:
            comuni.append("Cliente in anagrafica: " + ", ".join(f"{c['id']} ({c['descrizione']})" for c in cl))

    # ---- punto Brixia (colonna A)
    codice, codice_dedotto = r.codice, r.codice_dedotto
    punti_lista, comune_punto = [], ""
    if anag.punti:
        cand, come = anag.cerca_punti(r.codice, cliente.get("prefissi_punto"), r.luogo)
        scelto = cand[0] if len(cand) == 1 else anag.migliore_per_testo(cand, r.luogo) if cand else None
        if scelto:
            codice_dedotto = not (r.codice and come in ("id Brixia", "rif. cliente"))
            codice = scelto["id"]
            comune_punto = scelto.get("comune") or ""
            comuni.append(f"Punto in anagrafica ({come}): {descrivi_punto(scelto)}"
                          + ("" if scelto.get("attivo") == "1" else " - NON ATTIVO")
                          + (f"; codice email {r.codice} sostituito" if r.codice and r.codice.lower() != codice.lower() else ""))
            if len(cand) > 1:
                punti_lista = [scelto["id"]] + [p["id"] for p in cand if p is not scelto]
                comuni.append("Altri punti possibili (menu a tendina nella colonna A): "
                              + "; ".join(descrivi_punto(p) for p in cand if p is not scelto)[:300])
        elif cand:
            punti_lista = [p["id"] for p in cand]
            comuni.append(f"Punti possibili ({come}, menu a tendina nella colonna A): "
                          + "; ".join(descrivi_punto(p) for p in cand[:6]))
        elif r.codice:
            comuni.append(f"Codice punto {r.codice} non presente in puntiBrixia.csv: da verificare/censire")
            codice_dedotto = True

    # ---- fornitore (colonne K ed L)
    forn_sugg, candidati, motivo = (None, [], "")
    forn_fisso = str(eff.get("codice_fornitore", "")).strip()
    if not forn_fisso:
        forn_sugg, candidati, motivo = anag.suggerisci_fornitore(r.destinatari, f"{r.luogo} {comune_punto}")
        if forn_sugg:
            comuni.append(f"Fornitore proposto da {motivo}: verificare")
        elif candidati:
            comuni.append(f"Fornitori possibili ({motivo}): scegliere dal menu a tendina nella colonna ESECUTORE")
        elif anag.fornitori:
            comuni.append("Fornitore non individuato: scegliere dal menu a tendina nella colonna ESECUTORE")
    forn_lista = [anag.nome_elenco(f) for f in candidati] if len(candidati) > 1 else None

    righe = []
    for t in (righe_piano or [None]):
        v = [None] * 16
        flag = {}
        v[C_PUNTO] = codice or None
        flag[C_PUNTO] = ("giallo" if codice_dedotto else None) if codice else "rosso"
        v[C_TIPO] = tipo or None
        flag[C_TIPO] = ("giallo" if tipo_verifica else None) if tipo else "rosso"
        for col, chiave in ((C_INT, "intestazione"), (C_MITT, "mittente")):
            v[col] = eff.get(chiave) or None
            flag[col] = "rosso" if not v[col] else (None if cliente.get(chiave) else "giallo")
        v[C_DESC] = " - ".join(x for x in (r.descrizione, t.sede if t else "") if x) or None
        v[C_GPG] = r.guardie if r.guardie is not None else int(eff.get("guardie", 1))
        flag[C_GPG] = None if r.guardie is not None else "giallo"
        v[C_FEST] = festivo
        forn = forn_fisso or (forn_sugg["id"] if forn_sugg else "")
        v[C_FORN] = (int(forn) if forn.isdigit() else forn) or None
        flag[C_FORN] = ("giallo" if forn_sugg else None) if v[C_FORN] else "rosso"
        v[C_ESEC] = eff.get("esecutore") or (anag.nome_elenco(forn_sugg) if forn_sugg else None)
        if forn_sugg:
            flag[C_ESEC] = "giallo"
        elif not forn_fisso and anag.fornitori:
            flag[C_ESEC] = "rosso"
        if not forn_fisso and anag.fornitori:
            flag["_forn"] = forn_lista or "TUTTI"      # menu a tendina sull'esecutore, codice in K da formula
        if punti_lista:
            flag["_punti"] = punti_lista
        nota = list(comuni)
        if t:
            v[C_DALLE], v[C_ALLE], v[C_GIORNI], v[C_DA], v[C_A] = t.dalle, t.alle, giorni_testo(t.giorni), t.da, t.a
            if t.n_date > 1:
                nota.append(f"{t.n_date} date raggruppate in questa riga")
            if t.unito:
                flag[C_DALLE] = flag[C_ALLE] = "giallo"
                nota.append("Turni contigui nello stesso giorno uniti in un'unica fascia")
            if t.alle <= t.dalle:
                nota.append("Turno a cavallo della mezzanotte: data riferita al giorno di inizio")
        else:
            for c in (C_DALLE, C_ALLE, C_GIORNI, C_DA, C_A):
                flag[c] = "rosso"
        v[C_NOTE] = "; ".join(dict.fromkeys(nota)) or None
        v[C_FILE] = r.file
        righe.append((v, flag))
    return righe


# ---------------------------------------------------------------- scrittura xlsx

class Elenchi:
    """Foglio nascosto 'Elenchi' con le liste dei menu a tendina.

    Colonne A-B: tutti i fornitori (nome, codice) per la formula che compila il Codice Fornitore.
    Dalla colonna D: una colonna per ogni riga che ha un menu (fornitori candidati o punti candidati).
    """

    def __init__(self, wb, anag):
        self.wb, self.anag = wb, anag
        self.ws = wb.create_sheet("Elenchi")
        self.ws.sheet_state = "hidden"
        self.ws.append(["Fornitore", "Codice"])
        for nome, cod in anag.elenco_fornitori:
            self.ws.append([nome, int(cod) if cod.isdigit() else cod])
        self.n_forn = max(len(anag.elenco_fornitori), 1) + 1
        self.col = 4
        self._cache = {}

    def _lista(self, voci, titolo):
        chiave = tuple(voci)
        if chiave in self._cache:
            return self._cache[chiave]
        lettera = get_column_letter(self.col)
        self.ws.cell(1, self.col, titolo)
        for i, voce in enumerate(voci, start=2):
            self.ws.cell(i, self.col, voce)
        self.col += 1
        self._cache[chiave] = f"Elenchi!${lettera}$2:${lettera}${len(voci) + 1}"
        return self._cache[chiave]

    def _validazione(self, ws, cella, riferimento, messaggio):
        dv = DataValidation(type="list", formula1=f"={riferimento}", allow_blank=True)
        dv.showErrorMessage = False            # si puo' comunque scrivere un valore diverso
        dv.promptTitle, dv.prompt, dv.showInputMessage = "Scelta", messaggio, True
        ws.add_data_validation(dv)
        dv.add(cella)

    def menu_fornitore(self, ws, riga, candidati):
        if candidati == "TUTTI":
            rif = f"Elenchi!$A$2:$A${self.n_forn}"
        else:   # prima i candidati, poi tutti gli altri fornitori
            altri = [n for n, _ in self.anag.elenco_fornitori if n not in set(candidati)]
            rif = self._lista(list(candidati) + altri, f"Fornitori candidati {len(self._cache) + 1}")
        self._validazione(ws, f"{get_column_letter(C_ESEC + 1)}{riga}", rif,
                          "Scegli il fornitore: il Codice Fornitore si compila da solo.")
        esec = f"{get_column_letter(C_ESEC + 1)}{riga}"
        ws.cell(riga, C_FORN + 1).value = (
            f'=IF({esec}="","",IFERROR(INDEX(Elenchi!$B$2:$B${self.n_forn},MATCH({esec},Elenchi!$A$2:$A${self.n_forn},0)),""))')

    def menu_punti(self, ws, riga, ids):
        rif = self._lista(ids, f"Punti riga {riga}")
        self._validazione(ws, f"A{riga}", rif, "Scegli il punto Brixia (le descrizioni sono nelle NOTE).")

    def chiudi(self):
        self.ws.column_dimensions["A"].width = 50


def scrivi_xlsx(richieste, cfg, percorso):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_TEMPLATE
    ws.append(INTESTAZIONI)
    for c in range(1, len(INTESTAZIONI) + 1):
        ws.cell(1, c).font = Font(bold=True)
    n_righe = {}
    piano = pianifica(richieste)
    elenchi = Elenchi(wb, anagrafiche())
    viste = {}      # riga gia' scritta -> numero di riga: evita di duplicare la stessa richiesta (es. email inoltrata/ripetuta)
    for r in richieste:
        righe = righe_template(r, cfg, piano[id(r)]) if not r.errore else []
        n_righe[r.file] = 0
        doppie = {}
        for v, flag in righe:
            chiave = tuple(v[:C_NOTE])
            if chiave in viste:
                esistente = ws.cell(viste[chiave], C_FILE + 1)
                if r.file not in str(esistente.value).split("; "):
                    esistente.value = f"{esistente.value}; {r.file}"
                altro = ws.cell(viste[chiave], C_FILE + 1).value.split("; ")[0]
                doppie[altro] = doppie.get(altro, 0) + 1
                continue
            n_righe[r.file] += 1
            ws.append(v)
            viste[chiave] = ws.max_row
            riga = ws.max_row
            for col, tipo in flag.items():
                if isinstance(col, int) and tipo:
                    ws.cell(riga, col + 1).fill = GIALLO if tipo == "giallo" else ROSSO
            if flag.get("_forn"):
                elenchi.menu_fornitore(ws, riga, flag["_forn"])
            if flag.get("_punti"):
                elenchi.menu_punti(ws, riga, flag["_punti"])
            ws.cell(riga, C_DALLE + 1).number_format = ws.cell(riga, C_ALLE + 1).number_format = "HH:MM"
            ws.cell(riga, C_DA + 1).number_format = ws.cell(riga, C_A + 1).number_format = "DD/MM/YYYY"
        for altro, n in doppie.items():
            r.note.append(f"{n} righe identiche a quelle gia' generate dall'email {altro}: non duplicate")
    for i, larg in enumerate([16, 12, 24, 20, 46, 7, 8, 8, 10, 10, 14, 16, 14, 14, 70, 45], start=1):
        ws.column_dimensions[get_column_letter(i)].width = larg
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    wd = wb.create_sheet(SHEET_DETTAGLIO)
    wd.append(["File email", "Cliente riconosciuto", "Metodo", "Righe generate", "Informazioni estratte", "Avvisi"])
    for c in range(1, 7):
        wd.cell(1, c).font = Font(bold=True)
    for r in richieste:
        info = "\n".join(f"{k}: {v}" for k, v in r.info.items() if v)
        avvisi = r.errore and f"ERRORE: {r.errore}" or "\n".join(dict.fromkeys(r.note))
        wd.append([r.file, (r.cliente or {}).get("nome", "(non riconosciuto)"), r.parser, n_righe.get(r.file, 0), info, avvisi])
        for c in range(1, 7):
            wd.cell(wd.max_row, c).alignment = Alignment(wrap_text=True, vertical="top")
    wd.append([])
    wd.append(["Legenda"])
    wd.cell(wd.max_row, 1).font = Font(bold=True)
    wd.append(["Giallo"]); wd.cell(wd.max_row, 1).fill = GIALLO
    wd.cell(wd.max_row, 2, "valore dedotto o predefinito: da verificare")
    wd.append(["Rosso"]); wd.cell(wd.max_row, 1).fill = ROSSO
    wd.cell(wd.max_row, 2, "dato mancante: da compilare prima del caricamento")
    for i, larg in enumerate([50, 22, 32, 14, 70, 70], start=1):
        wd.column_dimensions[get_column_letter(i)].width = larg
    elenchi.chiudi()
    wb.save(percorso)
    return n_righe


def main(cartella=None):
    cartella = cartella or (sys.argv[1] if len(sys.argv) > 1 else "") or seleziona_cartella()
    if not cartella:
        print("Nessuna cartella selezionata.")
        return
    cartella = Path(cartella)
    emls = sorted(p for p in cartella.iterdir() if p.is_file() and p.suffix.lower() in (".eml", ".msg"))
    if not emls:
        print(f"Nessun file .eml o .msg trovato in {cartella}")
        return
    cfg = carica_config()
    richieste = [analizza(p, cfg) for p in emls]
    adesso = datetime.now()
    percorso = cartella / f"Template_Caricamento_da_email_il_{adesso:%d_%m_%Y_%H_%M}.xlsx"
    n_righe = scrivi_xlsx(richieste, cfg, percorso)

    print(f"Email lette: {len(richieste)}")
    for r in richieste:
        stato = f"ERRORE {r.errore}" if r.errore else f"{len(r.turni)} turni -> {n_righe[r.file]} righe"
        print(f"  {r.file[:70]}: {(r.cliente or {}).get('nome', 'cliente non riconosciuto')} - {stato}")
        for n in dict.fromkeys(r.note):
            print(f"      ! {n}")
    print(f"\nFile generato (bozza da controllare): {percorso}")
    return percorso


if __name__ == "__main__":
    main()
