"""Anagrafiche Brixia: fornitori (fornitoriBrixia.csv) e clienti (ClientiBrixia.xlsx).

Usate dall'estrazione email per proporre il codice fornitore (K) e l'esecutore (L).
I file sono opzionali: se mancano, i suggerimenti non vengono prodotti.
"""
import csv
import re
from pathlib import Path

import openpyxl

BASE = Path(__file__).resolve().parent
FILE_FORNITORI = BASE / "fornitoriBrixia.csv"
FILE_CLIENTI = BASE / "ClientiBrixia.xlsx"
FILE_PUNTI = BASE / "puntiBrixia.csv"

CAMPI_EMAIL = ("email_principale", "email_interventi", "email_servizi", "email_cps", "email_solleciti", "pec")
RE_INDIRIZZO = re.compile(r"[\w.+-]+@([\w-]+(?:\.[\w-]+)+)")
STOP = {"srl", "spa", "s", "p", "a", "r", "l", "sas", "snc", "di", "del", "della", "e", "vigilanza",
        "istituto", "giurata", "soc", "coop", "societa"}
MAX_CANDIDATI = 30
PAROLE_COMUNI = {"richiesta", "supporto", "servizio", "servizi", "operatore", "operatori", "fiduciario", "fiduciari",
                 "piantone", "piantonamento", "filiale", "agenzia", "trasferimento", "ronda", "vigilanza", "banca",
                 "sella", "amazon", "poste", "italiane", "buongiorno", "cordiali", "saluti", "periodo"}
DOMINI_GENERICI = {"gmail.com", "libero.it", "hotmail.it", "hotmail.com", "outlook.com", "outlook.it",
                   "yahoo.it", "yahoo.com", "pec.it", "legalmail.it", "alice.it", "virgilio.it"}


def _token(s):
    return {t for t in re.findall(r"[a-z0-9]+", re.sub(r"\(.*?\)", " ", (s or "").lower())) if t not in STOP}


def _comune(s):
    return re.sub(r"\s*\(.*?\)\s*", "", s or "").strip()


class Anagrafiche:
    def __init__(self):
        self.fornitori = []
        self.clienti = []
        self.punti = []
        if FILE_PUNTI.exists():
            with open(FILE_PUNTI, encoding="utf-8-sig", newline="") as fh:
                self.punti = list(csv.DictReader(fh, delimiter=";"))
        if FILE_FORNITORI.exists():
            with open(FILE_FORNITORI, encoding="utf-8-sig", newline="") as fh:
                self.fornitori = [r for r in csv.DictReader(fh, delimiter=";")
                                  if r.get("attivo") == "1" and r.get("accreditato") == "1"]
        if FILE_CLIENTI.exists():
            wb = openpyxl.load_workbook(FILE_CLIENTI, data_only=True, read_only=True)
            righe = list(wb.active.iter_rows(min_row=2, values_only=True))
            self.clienti = [{"id": r[0], "descrizione": r[1], "comune": r[2]} for r in righe if r[0]]
        self._per_indirizzo, self._per_dominio = {}, {}
        for f in self.fornitori:
            for campo in CAMPI_EMAIL:
                for ind in re.findall(r"[\w.+-]+@[\w.-]+", (f.get(campo) or "").lower()):
                    self._per_indirizzo.setdefault(ind, set()).add(f["id"])
                    self._per_dominio.setdefault(ind.split("@")[1], set()).add(f["id"])
        self._comuni = {}
        for f in self.fornitori:
            c = _comune(f.get("comune")).lower()
            if len(c) >= 4:
                self._comuni.setdefault(c, []).append(f)
        conteggio = {}
        for f in self.fornitori:
            conteggio[f["descrizione"].strip()] = conteggio.get(f["descrizione"].strip(), 0) + 1
        self._nome = {}
        for f in self.fornitori:
            d = f["descrizione"].strip()
            self._nome[f["id"]] = d if conteggio[d] == 1 else f"{d} [{f['id']}]"
        self.elenco_fornitori = sorted(((self._nome[f["id"]], f["id"]) for f in self.fornitori), key=lambda x: x[0].lower())

    def nome_elenco(self, f):
        """Testo mostrato nel menu a tendina (univoco)."""
        return self._nome[f["id"]]

    def fornitore_da_nome(self, nome):
        """Fornitore corrispondente a un nome scritto/selezionato (esatto, 'nome [id]', oppure univoco per parole)."""
        n = (nome or "").strip()
        if not n:
            return None
        for f in self.fornitori:
            if self._nome[f["id"]].lower() == n.lower():
                return f
        m = re.search(r"\[(\d+)\]\s*$", n)
        if m and any(f["id"] == m.group(1) for f in self.fornitori):
            return self._per_id(m.group(1))
        uguali = [f for f in self.fornitori if f["descrizione"].strip().lower() == n.lower()]
        if len(uguali) == 1:
            return uguali[0]
        t = _token(n)
        if t:
            ris = [f for f in self.fornitori if _token(f["descrizione"]) == t]
            if len(ris) == 1:
                return ris[0]
        return None

    def _per_id(self, i):
        return next(f for f in self.fornitori if f["id"] == i)

    # ---- clienti
    def clienti_per_nome(self, nome):
        t = _token(nome)
        if not t:
            return []
        return [c for c in self.clienti if t <= _token(c["descrizione"])]

    # ---- punti
    @staticmethod
    def _norm(c):
        c = (c or "").strip().lower()
        return c.lstrip("0") if c.isdigit() else c

    def cerca_punti(self, codice, prefissi, testo_luogo=""):
        """Punti candidati. Restituisce (lista, motivo).

        Con il codice: id uguale, id = prefisso+codice, rif_cliente uguale (anche senza lettere iniziali,
        es. BS0U -> 0U) oppure codice presente come parola nella descrizione. Se i prefissi del cliente sono
        noti si considerano solo i punti con id che inizia per uno di essi. Senza codice: punti del cliente
        con il comune citato nel testo.
        """
        pref = tuple(x.lower() for x in (prefissi or []))
        base = [p for p in self.punti if not pref or (p.get("id") or "").lower().startswith(pref)]
        c = (codice or "").strip().lower()
        if c:
            senza_lettere = re.sub(r"^[a-z]+", "", c)
            chiavi = {self._norm(c)} | ({self._norm(senza_lettere)} if senza_lettere else set())
            esatti = [p for p in self.punti if (p.get("id") or "").strip().lower() == c]
            if esatti:
                return esatti, "id Brixia"
            ids = {x + c for x in pref}
            ris = [p for p in base if (p.get("id") or "").lower() in ids
                   or self._norm(p.get("rif_cliente")) in chiavi and self._norm(p.get("rif_cliente"))]
            motivo = "rif. cliente"
            if pref:
                rx = re.compile(r"(?<![a-z0-9])" + re.escape(c) + r"(?![a-z0-9])")
                extra = [p for p in base if p not in ris
                         and rx.search(((p.get("descrizione") or "") + " " + (p.get("indirizzo") or "")).lower())]
                if extra:
                    ris, motivo = ris + extra, ("rif. cliente e descrizione" if ris else "codice nella descrizione")
            if ris:
                return ris, motivo
            # ricerca LIKE: il codice contenuto in id, rif. cliente, descrizione o indirizzo
            if pref or len(c) >= 4:
                ris = [p for p in base if c in " ".join((p.get(k) or "") for k in
                                                        ("id", "rif_cliente", "descrizione", "indirizzo")).lower()]
                if ris:
                    return sorted(ris, key=lambda p: p["id"])[:MAX_CANDIDATI], "ricerca LIKE sul codice"
            return [], ""
        if not pref:
            return [], ""
        t = (testo_luogo or "").lower()
        ris = [p for p in base if len(_comune(p.get("comune"))) >= 4
               and re.search(r"(?<![a-z])" + re.escape(_comune(p.get("comune")).lower()) + r"(?![a-z])", t)]
        if ris:
            return ris[:MAX_CANDIDATI], "comune citato"
        # ricerca LIKE: parole del testo contenute in descrizione, indirizzo o comune del punto
        parole = [w for w in _token(testo_luogo) if len(w) >= 5 and w not in PAROLE_COMUNI]
        if parole:
            ris = [p for p in base if any(w in " ".join((p.get(k) or "") for k in
                                                        ("descrizione", "indirizzo", "comune")).lower() for w in parole)]
            if ris:
                return sorted(ris, key=lambda p: p["id"])[:MAX_CANDIDATI], "ricerca LIKE sul testo"
        return [], ""

    @staticmethod
    def migliore_per_testo(candidati, testo):
        """Fra piu' candidati sceglie quello con piu' parole in comune col testo, se vince nettamente.

        Non contano CAP, sigle di provincia, nome del comune e parole generiche: conta l'indirizzo/denominazione.
        """
        generiche = {"banca", "sella", "via", "viale", "piazza", "bse", "post", "poste", "italiane"}
        t = {w for w in _token(testo) if w not in generiche and not re.fullmatch(r"\d{5}|[a-z]{1,2}", w)}
        punteggi = sorted(
            ((len(t - _token(p.get("comune")) & (_token(p.get("descrizione")) | _token(p.get("indirizzo")))), p)
             for p in candidati), key=lambda x: -x[0])
        if len(punteggi) > 1 and punteggi[0][0] > punteggi[1][0] and punteggi[0][0] >= 2:
            return punteggi[0][1]
        return None

    # ---- fornitori
    def fornitori_da_destinatari(self, destinatari):
        """Fornitori il cui indirizzo (o dominio, se univoco) compare tra i destinatari."""
        trovati = set()
        for dom_ind in RE_INDIRIZZO.finditer(destinatari.lower()):
            ind, dom = dom_ind.group(0), dom_ind.group(1)
            if ind in self._per_indirizzo:
                trovati |= self._per_indirizzo[ind]
            elif dom not in DOMINI_GENERICI and len(self._per_dominio.get(dom, ())) == 1:
                trovati |= self._per_dominio[dom]
        return [self._per_id(i) for i in sorted(trovati, key=int)]

    def fornitori_da_comune(self, testo):
        """Fornitori con sede in un comune citato nel testo (oggetto / sito)."""
        t = (testo or "").lower()
        ris = {}
        for c, lista in self._comuni.items():
            if re.search(rf"\b{re.escape(c)}\b", t):
                for f in lista:
                    ris[f["id"]] = f
        return list(ris.values())

    def fornitori_like(self, destinatari, testo):
        """Ricerca LIKE: nome del fornitore contenuto nel dominio dei destinatari (vigilanzatiger.it -> Tiger)
        oppure parole del testo contenute nel comune del fornitore."""
        ris = {}
        for m in RE_INDIRIZZO.finditer((destinatari or "").lower()):
            dom = m.group(1)
            if dom in DOMINI_GENERICI:
                continue
            etichetta = dom.split(".")[0]
            trovati = [f for f in self.fornitori
                       if any(len(t) >= 4 and t in etichetta for t in _token(f["descrizione"]))]
            if 0 < len(trovati) <= 8:
                ris.update({f["id"]: f for f in trovati})
        parole = [w for w in _token(testo) if len(w) >= 5 and w not in PAROLE_COMUNI]
        for f in self.fornitori:
            c = _comune(f.get("comune")).lower()
            if len(c) >= 5 and any(w in c or c in w for w in parole):
                ris[f["id"]] = f
        return sorted(ris.values(), key=lambda f: int(f["id"]))[:MAX_CANDIDATI]

    def suggerisci_fornitore(self, destinatari, testo_luogo):
        """Restituisce (fornitore_unico | None, candidati, motivo).

        Ordine: 1) un solo fornitore tra i destinatari; 2) uno solo presente sia tra i destinatari sia nel
        comune; 3) uno solo nel comune citato; 4) ricerca LIKE.
        Se non c'e' un candidato unico restituisce l'elenco, da cui scegliere con il menu a tendina.
        """
        dest = self.fornitori_da_destinatari(destinatari)
        com = self.fornitori_da_comune(testo_luogo)
        if len(dest) == 1:
            return dest[0], dest, "destinatario email"
        if dest and com:
            comuni_id = {f["id"] for f in com}
            both = [f for f in dest if f["id"] in comuni_id]
            if len(both) == 1:
                return both[0], both, "destinatario email e comune"
        if len(com) == 1:
            return com[0], com, "comune citato"
        like = self.fornitori_like(destinatari, testo_luogo)
        if len(like) == 1:
            return like[0], like, "ricerca LIKE"
        if com:
            return None, com, "comune citato"
        if like:
            return None, like, "ricerca LIKE"
        if 1 < len(dest) <= 8:
            return None, dest, "destinatario email"
        return None, [], ""


def sigla_provincia(comune):
    m = re.search(r"\(([A-Za-z]{2})\)\s*$", comune or "")
    return m.group(1).upper() if m else ""


def descrivi(f):
    return f"{f['id']} {f['descrizione']} ({f.get('comune') or '?'})"


def descrivi_punto(p):
    return f"{p['id']} {p['descrizione']} ({p.get('comune') or '?'})"
