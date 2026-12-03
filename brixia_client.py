import difflib
import os
import re
import time
from html import unescape
from pathlib import Path

import requests
from dotenv import load_dotenv

load_dotenv(Path(__file__).parent / ".env")

MAX_FILE_SIZE = "20971520"


def _norm(s):
    return re.sub(r"\s+", " ", s).strip().lower()


class BrixiaError(Exception):
    pass


def _it(d):
    return d.strftime("%d/%m/%Y")


def _iso(d):
    return d.strftime("%Y-%m-%d")


class BrixiaClient:
    def __init__(self, base_url=None, user=None, password=None):
        self.base_url = (base_url or os.getenv("BRIXIA_BASE_URL", "https://brixia.cosmopol.it")).rstrip("/")
        self.user = user or os.getenv("BRIXIA_USER")
        self.password = password or os.getenv("BRIXIA_PASSWORD")
        if not self.user or not self.password:
            raise BrixiaError("BRIXIA_USER / BRIXIA_PASSWORD mancanti nel file .env")
        self.session = requests.Session()
        self.session.headers["X-Requested-With"] = "XMLHttpRequest"
        postazione = os.getenv("BRIXIA_POSTAZIONE")
        if postazione:
            self.session.cookies.set("brixia_postazione", postazione, domain=self._domain())
        self.timeout = 30

    def _domain(self):
        return self.base_url.split("//", 1)[-1]

    def _url(self, path):
        return f"{self.base_url}{path}"

    def _get(self, path, **kwargs):
        r = self.session.get(self._url(path), timeout=self.timeout, **kwargs)
        r.raise_for_status()
        return r

    def _post(self, path, data):
        r = self.session.post(self._url(path), data=data, timeout=self.timeout)
        r.raise_for_status()
        return r

    @staticmethod
    def _form_id(html):
        m = re.search(r'name="form_id"[^>]*data-id="([^"]+)"', html)
        if not m:
            raise BrixiaError("form_id non trovato nella pagina")
        return m.group(1)

    # POST /login/post.php
    def login(self):
        pagina = self._get("/login/")
        form_id = self._form_id(pagina.text)
        data = [
            ("MAX_FILE_SIZE", MAX_FILE_SIZE),
            ("user", self.user),
            ("pw", self.password),
            ("to_mysql", ""),
            ("form_id", form_id),
            ("form_id", form_id),
            ("ajax", "1"),
            ("submit", "entra"),
        ]
        r = self._post("/login/post.php", data)
        esito = r.json()
        if esito.get("rc") != 1:
            raise BrixiaError(f"Login fallito: {esito.get('msg')}")
        return esito

    # GET /ajax/show_info.php?tipo=...&id=...
    def show_info(self, tipo, id_):
        return self._get("/ajax/show_info.php", params={"tipo": tipo, "id": id_})

    # GET /servizi/edit/orario_info.php?punti=...
    def orario_info(self, punti):
        return self._get("/servizi/edit/orario_info.php", params={"punti": punti})

    # GET /ajax/ac_fornitore.php?term=...&extra=...
    def cerca_fornitore(self, term, extra="accreditati"):
        return self._get("/ajax/ac_fornitore.php", params={"term": term, "extra": extra})

    # GET /ajax/get_fornitore.php?id=...&field=...
    def get_fornitore(self, id_, field="email_servizi,fax"):
        return self._get("/ajax/get_fornitore.php", params={"id": id_, "field": field})

    def _form_id_servizio(self, id_servizio=None):
        params = {"id": id_servizio} if id_servizio else None
        return self._form_id(self._get("/servizi/edit/", params=params).text)

    # POST /servizi/edit/post.php  (submit=salva)
    # orari: {"lun": "22:00-06:00", ...}; i giorni assenti sono "Non eseguire".
    # Indici weekday/day: 1..6 = lun..sab, 0 = dom, 7 = festivo. day: 1 normale, 2 H24, 0 non eseguire.
    # Senza id_servizio crea un nuovo servizio; l'id assegnato dal portale è nella risposta.
    def salva_servizio(self, tipo_leg, punto, date_da, date_a, orari, festivo, guardie=1,
                       id_servizio="", ext="", stato="0", stato_new="", submit="salva"):
        indici = {"lun": 1, "mar": 2, "mer": 3, "gio": 4, "ven": 5, "sab": 6, "dom": 0}
        weekday = {i: orari.get(g, "") for g, i in indici.items()} | {7: next(iter(orari.values()), "") if festivo else ""}
        day = {i: 1 if g in orari else 0 for g, i in indici.items()} | {7: 1 if festivo else 0}
        orario = next(iter(orari.values()), "")
        form_id = self._form_id_servizio(id_servizio or None)
        data = [
            ("MAX_FILE_SIZE", MAX_FILE_SIZE),
            ("id", id_servizio),
            ("stato", stato),
            ("stato_new", stato_new),
            ("tipo_leg", tipo_leg),
            ("punto", punto),
            ("mandante", ""),
            ("date_da", _it(date_da)),
            ("date_a", _it(date_a)),
            ("orario_lun_ven", "1"),
            ("preserve[]", "orario_lun_ven"),
            ("orario", orario),
            ("orario2", orario),
            ("orario3", orario),
            ("orario4", orario),
        ]
        data += [(f"weekday[{i}]", v) for i, v in weekday.items()]
        data += [(f"day[{i}]", v) for i, v in day.items()]
        data += [
            ("qta", "1"),
            ("per_day", "1"),
            ("guardie", guardie),
            ("postazione", ""),
            ("causale", ""),
            ("info_service", ""),
            ("num_ordine", ""),
            ("preserve[]", "non_di_competenza"),
            ("lista_fornitori", ""),
            ("ext", ext),
            ("tipo_allegato", "foglio_firme"),
            ("date_from", _it(date_da)),
            ("date_to", _it(date_a)),
            ("to_mysql", "date_da,date_a,date_from,date_to"),
            ("form_id", form_id),
            ("form_id", form_id),
            ("ajax", "1"),
            ("submit", submit),
        ]
        esito = self._post("/servizi/edit/post.php", data).json()
        if esito.get("rc") != 1:
            raise BrixiaError(f"Salvataggio servizio fallito: {esito.get('msg')}")
        m = re.search(r"id=(\d+)", esito.get("location", ""))
        esito["id"] = m.group(1) if m else id_servizio
        return esito

    # Crea il servizio da un Punto letto dall'Excel: date_da dalla colonna M, date_a dalla colonna N.
    def salva_punto(self, p, **kwargs):
        orari = {g: f.orario for g, f in p.giorni.items()}
        return self.salva_servizio(p.tipo_leg, p.punto, p.date_da, p.date_a, orari, p.festivo, p.guardie, **kwargs)

    # Pulsante "Prendi in carico": reinvia il form del servizio con stato_new=1.
    def prendi_in_carico(self, id_servizio, p):
        return self.salva_punto(p, id_servizio=id_servizio, stato="0", stato_new="1", submit="undefined")

    def pagina_servizio(self, id_servizio):
        html = self._get("/servizi/edit/", params={"id": id_servizio}).text

        def valore(nome):
            m = re.search(rf'<input[^>]*name="{nome}"[^>]*value="([^"]*)"', html)
            return m.group(1) if m else ""

        def opzioni(nome):
            m = re.search(rf'<select id="{nome}".*?</select>', html, re.S)
            voci = re.findall(r'<option value="([^"]*)"[^>]*>([^<]*)</option>', m.group(0)) if m else []
            return {_norm(unescape(lbl)): val for val, lbl in voci if val != "0"}

        titolo = re.search(r'<div class="title">(.*?)</div>', html, re.S)
        return {
            "titolo": re.sub(r"<[^>]+>", "", titolo.group(1)).strip() if titolo else "",
            "form_id": self._form_id(html),
            "date_da": valore("date_da"),
            "date_a": valore("date_a"),
            "date_from": valore("date_from"),
            "date_to": valore("date_to"),
            "intestazioni": opzioni("intestazione"),
            "mittenti": opzioni("mittente"),
        }

    # Il servizio appena creato è "Nuovo" e non mostra la sezione fornitore finché non è "Preso in carico".
    def attendi_servizio_pronto(self, id_servizio, timeout=90, intervallo=3):
        fine = time.time() + timeout
        while True:
            pag = self.pagina_servizio(id_servizio)
            if pag["intestazioni"] and pag["mittenti"]:
                return pag
            if time.time() >= fine:
                raise BrixiaError(
                    f"Servizio {id_servizio} non pronto per la gestione fornitore dopo {timeout}s "
                    f"(portale: '{pag['titolo']}')"
                )
            time.sleep(intervallo)

    @staticmethod
    def _risolvi(etichetta, voci, campo):
        if etichetta in voci.values():
            return etichetta
        if not voci and re.fullmatch(r"[a-z0-9-]+", etichetta):
            return etichetta
        simili = difflib.get_close_matches(_norm(etichetta), list(voci), n=1, cutoff=0.85)
        if not simili:
            raise BrixiaError(f"{campo} '{etichetta}' non trovato tra le voci del portale: {list(voci)}")
        return voci[simili[0]]

    def _post_fornitore(self, id_servizio, stato_new, intestazione, mittente, fornitore,
                        con_email, submit):
        pag = self.pagina_servizio(id_servizio)
        email = ""
        if con_email:
            email = self.get_fornitore(fornitore).json().get("email_servizi") or ""
        data = [
            ("MAX_FILE_SIZE", MAX_FILE_SIZE),
            ("id", id_servizio),
            ("stato", "1"),
            ("stato_new", stato_new),
            ("mandante", ""),
            ("date_da", pag["date_da"]),
            ("date_a", pag["date_a"]),
            ("ext", ""),
            ("intestazione", self._risolvi(intestazione, pag["intestazioni"], "Intestazione")),
            ("mittente", self._risolvi(mittente, pag["mittenti"], "Mittente")),
            ("fornitore", fornitore),
            ("email", email),
            ("fax_nr", ""),
            ("tipo_allegato", "foglio_firme"),
            ("date_from", pag["date_from"]),
            ("date_to", pag["date_to"]),
            ("to_mysql", "date_from,date_to"),
            ("form_id", pag["form_id"]),
            ("form_id", pag["form_id"]),
            ("ajax", "1"),
            ("submit", submit),
        ]
        esito = self._post("/servizi/edit/post.php", data).json()
        if esito.get("rc") != 1:
            raise BrixiaError(f"Operazione fornitore fallita sul servizio {id_servizio}: {esito.get('msg')}")
        return esito

    # POST /servizi/edit/post.php  (submit=servizio_set), email presa da get_fornitore
    def assegna_fornitore(self, id_servizio, intestazione, mittente, fornitore):
        return self._post_fornitore(id_servizio, "", intestazione, mittente, fornitore,
                                    True, "servizio_set")

    # POST /servizi/edit/post.php  (stato_new=2, "Confermato da fornitore")
    def conferma_fornitore(self, id_servizio, intestazione, mittente, fornitore):
        return self._post_fornitore(id_servizio, "2", intestazione, mittente, fornitore,
                                    False, "undefined")

    # Assegna e conferma il fornitore indicato nel Punto letto dall'Excel (colonne C, D, K).
    def gestisci_fornitore(self, id_servizio, p):
        pag = self.pagina_servizio(id_servizio)
        if not (pag["intestazioni"] and pag["mittenti"]):
            self.prendi_in_carico(id_servizio, p)
        pag = self.attendi_servizio_pronto(id_servizio, timeout=30)
        intestazione = self._risolvi(p.intestazione, pag["intestazioni"], "Intestazione")
        mittente = self._risolvi(p.mittente, pag["mittenti"], "Mittente")
        self.assegna_fornitore(id_servizio, intestazione, mittente, p.codice_fornitore)
        return self.conferma_fornitore(id_servizio, intestazione, mittente, p.codice_fornitore)
