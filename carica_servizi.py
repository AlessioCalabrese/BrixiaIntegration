from datetime import datetime
from pathlib import Path

from brixia_client import BrixiaClient, BrixiaError
from leggi_perimetro import leggi_punti, seleziona_file

CARTELLA_OUTPUT = Path(__file__).parent


def scrivi_recap(file_excel, risultati, quando=None, cartella=None):
    """Scrive il riepilogo nella stessa cartella del file selezionato (se non scrivibile, nella cartella del programma)."""
    quando = quando or datetime.now()
    nome = f"Elaborazione_caricamento_servizi_BRIXIA_il_{quando:%d_%m_%Y_%H_%M}.txt"
    cartella = Path(cartella) if cartella else Path(file_excel).resolve().parent
    percorso = cartella / nome

    caricati = [r for r in risultati if r["id"]]
    errori = [r for r in risultati if r["errore"]]

    righe = [
        f"Elaborazione del {quando:%d/%m/%Y} alle {quando:%H:%M}",
        f"File: {file_excel}",
        f"Punti elaborati: {len(risultati)}  -  servizi caricati: {len(caricati)}  -  con errori: {len(errori)}",
        "",
        "SERVIZI CARICATI",
    ]
    righe += [
        f"{r['punto']}  ->  id servizio {r['id']}  -  fornitore {'assegnato e confermato' if r['fornitore'] else 'NON gestito'}"
        for r in caricati
    ] or ["(nessuno)"]
    if errori:
        righe += ["", "ERRORI"]
        righe += [f"{r['punto']}  ->  {r['errore']}" for r in errori]
    righe += ["", "ID: " + ", ".join(r["id"] for r in caricati)]

    percorso.write_text("\n".join(righe) + "\n", encoding="utf-8")
    return percorso


def main():
    file_excel = seleziona_file()
    if not file_excel:
        print("Nessun file selezionato.")
        return

    errori_lettura = []
    punti = leggi_punti(file_excel, errori_lettura)
    client = BrixiaClient()
    client.login()

    risultati = []
    for codice, messaggio in errori_lettura:
        risultati.append({"punto": codice, "id": None, "fornitore": False, "errore": f"dati non validi nel file, {messaggio}"})
        print(f"{codice}: NON CARICATO, {messaggio}")
    for p in punti:
        r = {"punto": p.punto, "id": None, "fornitore": False, "errore": None}
        risultati.append(r)
        try:
            r["id"] = client.salva_punto(p)["id"]
            print(f"{p.punto}: servizio {r['id']}")
            client.gestisci_fornitore(r["id"], p)
            r["fornitore"] = True
            print(f"{p.punto}: fornitore {p.codice_fornitore} assegnato e confermato")
        except Exception as e:
            r["errore"] = str(e)
            print(f"{p.punto}: ERRORE {e}")

    percorso = scrivi_recap(file_excel, risultati)
    print(f"\nRecap salvato in: {percorso}")


if __name__ == "__main__":
    main()
