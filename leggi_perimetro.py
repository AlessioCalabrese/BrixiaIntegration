import re
import subprocess
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta

import openpyxl

SHEET_NAME = "Template Caricamento"
GIORNI = ["lun", "mar", "mer", "gio", "ven", "sab", "dom"]


@dataclass
class Fascia:
    dalle: time
    alle: time
    fine_24: bool = False       # ALLE indicato come 24:00 (Python non ha un time 24:00: alle vale 00:00)

    @property
    def alle_testo(self):
        """Orario di fine: 24:00 se indicato cosi' oppure se DALLE e ALLE sono entrambi 00:00 (servizio su tutto il giorno)."""
        if self.fine_24 or (self.dalle == time(0, 0) and self.alle == time(0, 0)):
            return "24:00"
        return f"{self.alle:%H:%M}"

    @property
    def orario(self):
        return f"{self.dalle:%H:%M}-{self.alle_testo}"


@dataclass
class Punto:
    punto: str
    tipo_leg: str
    date_da: date
    date_a: date
    guardie: int
    festivo: bool
    codice_fornitore: str
    intestazione: str
    mittente: str
    giorni: dict = field(default_factory=dict)  # "lun".."dom" -> Fascia


SCRIPT_DIALOGO = """
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -AssemblyName System.Windows.Forms
$owner = New-Object System.Windows.Forms.Form -Property @{TopMost = $true}
$d = New-Object System.Windows.Forms.OpenFileDialog
$d.Title = 'Seleziona il file Excel'
$d.Filter = 'File Excel (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|Tutti i file (*.*)|*.*'
if ($d.ShowDialog($owner) -eq 'OK') { [Console]::Out.Write($d.FileName) }
"""

SCRIPT_DIALOGO_CARTELLA = """
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -AssemblyName System.Windows.Forms
$owner = New-Object System.Windows.Forms.Form -Property @{TopMost = $true}
$d = New-Object System.Windows.Forms.FolderBrowserDialog
$d.Description = 'Seleziona la cartella con le email (.eml)'
if ($d.ShowDialog($owner) -eq 'OK') { [Console]::Out.Write($d.SelectedPath) }
"""


def _esegui_dialogo(script):
    r = subprocess.run(
        ["powershell", "-NoProfile", "-STA", "-Command", script],
        capture_output=True, text=True, encoding="utf-8",
    )
    return r.stdout.strip()


def seleziona_file():
    return _esegui_dialogo(SCRIPT_DIALOGO)


def seleziona_cartella():
    return _esegui_dialogo(SCRIPT_DIALOGO_CARTELLA)


def espandi_giorni(testo):
    """'lun - dom' -> tutti i giorni; 'lun, mar ,merc' -> singoli giorni."""
    testo = str(testo).strip().lower().replace("–", "-").replace("—", "-")
    risultato = []
    for token in re.split(r"[,;]", testo):
        token = token.strip()
        if not token:
            continue
        estremi = [t.strip()[:3] for t in token.split("-") if t.strip()]
        for e in estremi:
            if e not in GIORNI:
                raise ValueError(f"Giorno non riconosciuto: '{e}' in '{testo}'")
        if len(estremi) == 1:
            risultato.append(estremi[0])
        else:
            i, j = GIORNI.index(estremi[0]), GIORNI.index(estremi[-1])
            while True:
                risultato.append(GIORNI[i])
                if i == j:
                    break
                i = (i + 1) % 7
    return list(dict.fromkeys(risultato))


def a_date(valore):
    return valore.date() if isinstance(valore, datetime) else valore


def a_ora(valore):
    if isinstance(valore, str):
        h, m = valore.strip().replace(".", ":").split(":")[:2]
        return time(int(h), int(m))
    return valore


def e_24(valore):
    """True se il valore di ALLE e' 24:00 (testo '24:00' oppure una durata di 24 ore, come con il formato [h]:mm)."""
    if isinstance(valore, timedelta):
        return valore == timedelta(hours=24)
    if isinstance(valore, str):
        return bool(re.fullmatch(r"24[:.]00(?:[:.]00)?", valore.strip()))
    return False


# Colonne obbligatorie del template (indice -> intestazione)
CAMPI_OBBLIGATORI = {
    0: "Codice di riferimento", 1: "Tipo Servizio", 2: "Intestazione", 3: "Mittente", 5: "#GPG",
    6: "DALLE", 7: "ALLE", 8: "GIORNI", 10: "Codice Fornitore", 12: "DATA DI ATTIVAZIONE", 13: "DATA DI FINE",
}


def _vuoto(v):
    return v is None or str(v).strip() == ""


def _codice_fornitore_da_nome(nome):
    """Codice fornitore ricavato dal nome in ESECUTORE (anagrafica fornitoriBrixia.csv), se univoco."""
    try:
        from anagrafiche import Anagrafiche
        global _ANAGRAFICHE
        if _ANAGRAFICHE is None:
            _ANAGRAFICHE = Anagrafiche()
        f = _ANAGRAFICHE.fornitore_da_nome(str(nome))
        return int(f["id"]) if f and f["id"].isdigit() else (f["id"] if f else None)
    except Exception:
        return None


_ANAGRAFICHE = None


def gruppo_compatibile(giorni_gruppo, da_gruppo, a_gruppo, giorni, da, a):
    """Regola con cui due righe con lo stesso codice diventano un solo punto: giorni della settimana
    diversi e periodi sovrapposti o contigui."""
    return not any(g in giorni_gruppo for g in giorni)         and da <= a_gruppo + timedelta(days=1) and a >= da_gruppo - timedelta(days=1)


def leggi_punti(path, errori=None):
    """Legge lo sheet e raggruppa le righe per codice (colonna A).

    Le righe con lo stesso codice vengono unite in un solo punto se hanno giorni diversi e periodi
    sovrapposti o contigui; se un giorno della settimana si ripete oppure c'è un buco tra i periodi
    nasce un punto distinto (servizio separato) con lo stesso codice.

    Righe con campi obbligatori mancanti o non leggibili: se `errori` è una lista vengono aggiunte come
    (codice, messaggio) e l'intero codice viene escluso; se è None viene sollevato ValueError.
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[SHEET_NAME]
    gruppi = {}
    invalidi = {}

    def segnala(codice, riga, testo):
        if errori is None:
            raise ValueError(f"riga {riga}: {testo}")
        invalidi.setdefault(codice, {}).setdefault(testo, []).append(riga)

    for riga, r in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        r = tuple(r) + (None,) * (14 - len(r))
        if all(_vuoto(v) for v in r[:14]):
            continue
        if _vuoto(r[10]) and not _vuoto(r[11]):
            # codice fornitore assente (es. formula non ancora calcolata da Excel): lo ricavo dal nome dell'esecutore
            trovato = _codice_fornitore_da_nome(r[11])
            if trovato is not None:
                r = r[:10] + (trovato,) + r[11:]
        codice = "" if _vuoto(r[0]) else str(r[0]).strip()
        mancanti = [nome for i, nome in CAMPI_OBBLIGATORI.items() if _vuoto(r[i])]
        if mancanti:
            segnala(codice or "(righe senza codice)", riga, f"campi mancanti: {', '.join(mancanti)}")
            continue
        try:
            fine_24 = e_24(r[7])
            tipo_leg, guardie, dalle, alle = r[1], int(r[5]), a_ora(r[6]), (time(0, 0) if fine_24 else a_ora(r[7]))
            festivo = str(r[9]).strip().upper() == "SI"
            fornitore = str(r[10]).strip()
            intestazione, mittente = str(r[2]).strip(), str(r[3]).strip()
            da, a = a_date(r[12]), a_date(r[13])
            if not isinstance(da, date) or not isinstance(a, date):
                raise ValueError("data di attivazione/fine non valida")
            giorni = espandi_giorni(r[8])
        except (ValueError, TypeError) as e:
            segnala(codice, riga, str(e))
            continue

        p = None
        for candidato in gruppi.setdefault(codice, []):
            if gruppo_compatibile(candidato.giorni, candidato.date_da, candidato.date_a, giorni, da, a):
                p = candidato
                break
        if p is None:
            p = Punto(codice, str(tipo_leg).strip(), da, a, guardie, festivo, fornitore, intestazione, mittente)
            gruppi[codice].append(p)
        else:
            p.date_da = min(p.date_da, da)
            p.date_a = max(p.date_a, a)
            for nome, nuovo in (("guardie", guardie), ("festivo", festivo), ("codice_fornitore", fornitore),
                                ("intestazione", intestazione), ("mittente", mittente)):
                if getattr(p, nome) != nuovo:
                    print(f"ATTENZIONE riga {riga}: {codice} ha {nome} diverso ({nuovo} invece di {getattr(p, nome)}), tengo il primo")

        fascia = Fascia(dalle, alle, fine_24)
        for g in giorni:
            p.giorni[g] = fascia

    if errori is not None:
        for codice, per_testo in invalidi.items():
            errori.append((codice, "; ".join(
                f"{'riga' if len(righe) == 1 else 'righe'} {', '.join(map(str, righe))}: {testo}"
                for testo, righe in per_testo.items())))
    return [p for codice, lista in gruppi.items() if codice not in invalidi for p in lista]


def stampa(punti):
    fmt_o = lambda t: t.strftime("%H:%M")
    fmt_d = lambda d: d.strftime("%d/%m/%Y")
    for p in punti:
        print(
            f"\npunto={p.punto}  tipo_leg={p.tipo_leg}  date_da={fmt_d(p.date_da)}  date_a={fmt_d(p.date_a)}"
            f"  guardie={p.guardie}  festivo={'SI' if p.festivo else 'NO'}  codiceFornitore={p.codice_fornitore}"
        )
        for g in GIORNI:
            f = p.giorni.get(g)
            if f:
                print(f"   {g}: {fmt_o(f.dalle)} - {f.alle_testo}")
            else:
                print(f"   {g}: -")


def main():
    path = seleziona_file()
    if not path:
        print("Nessun file selezionato.")
        return
    punti = leggi_punti(path)
    print(f"Letti {len(punti)} punti da: {path}")
    stampa(punti)


if __name__ == "__main__":
    main()
