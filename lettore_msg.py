"""Lettore minimale di file .msg di Outlook (formato OLE/CFB), senza dipendenze esterne.

Funzione pubblica: leggi_msg(percorso) -> dict con
    da, a, cc, data, oggetto, testo (testo semplice o HTML), html (True se 'testo' e' HTML), allegati
"""
import re
import struct
from datetime import datetime, timedelta, timezone

FINE = 0xFFFFFFFE
LIBERO = 0xFFFFFFFF
FIRMA = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


class _Cfb:
    def __init__(self, dati):
        if dati[:8] != FIRMA:
            raise ValueError("Non e' un file .msg valido (firma OLE mancante)")
        self.d = dati
        self.sz = 1 << struct.unpack_from("<H", dati, 30)[0]
        self.sz_mini = 1 << struct.unpack_from("<H", dati, 32)[0]
        n_fat, prima_dir, _, soglia, prima_mini, n_mini, prima_difat, n_difat = struct.unpack_from(
            "<IIIIIIII", dati, 44)
        self.soglia = soglia
        # DIFAT -> elenco settori FAT
        difat = list(struct.unpack_from("<109I", dati, 76))
        s = prima_difat
        for _ in range(n_difat):
            if s in (FINE, LIBERO):
                break
            blocco = struct.unpack_from(f"<{self.sz // 4}I", self._settore(s))
            difat.extend(blocco[:-1])
            s = blocco[-1]
        self.fat = []
        for s in difat[:n_fat]:
            if s in (FINE, LIBERO):
                continue
            self.fat.extend(struct.unpack_from(f"<{self.sz // 4}I", self._settore(s)))
        # directory
        raw = self._catena(prima_dir)
        self.voci = []
        for i in range(len(raw) // 128):
            e = raw[i * 128:(i + 1) * 128]
            lun = struct.unpack_from("<H", e, 64)[0]
            nome = e[:max(lun - 2, 0)].decode("utf-16-le", "replace")
            tipo = e[66]
            sx, dx, figlio = struct.unpack_from("<III", e, 68)
            inizio = struct.unpack_from("<I", e, 116)[0]
            dim = struct.unpack_from("<Q", e, 120)[0]
            self.voci.append({"nome": nome, "tipo": tipo, "sx": sx, "dx": dx, "figlio": figlio,
                              "inizio": inizio, "dim": dim})
        # mini stream
        radice = self.voci[0]
        self.mini_stream = self._catena(radice["inizio"])[:radice["dim"]] if radice["inizio"] not in (FINE, LIBERO) else b""
        self.mini_fat = []
        if n_mini and prima_mini not in (FINE, LIBERO):
            raw = self._catena(prima_mini)
            self.mini_fat = list(struct.unpack_from(f"<{len(raw) // 4}I", raw))

    def _settore(self, n):
        o = (n + 1) * self.sz
        return self.d[o:o + self.sz]

    def _catena(self, n):
        out, visti = [], set()
        while n not in (FINE, LIBERO) and n < len(self.fat) and n not in visti:
            visti.add(n)
            out.append(self._settore(n))
            n = self.fat[n]
        return b"".join(out)

    def _catena_mini(self, n):
        out, visti = [], set()
        while n not in (FINE, LIBERO) and n < len(self.mini_fat) and n not in visti:
            visti.add(n)
            o = n * self.sz_mini
            out.append(self.mini_stream[o:o + self.sz_mini])
            n = self.mini_fat[n]
        return b"".join(out)

    def contenuto(self, voce):
        if voce["dim"] < self.soglia:
            return self._catena_mini(voce["inizio"])[:voce["dim"]]
        return self._catena(voce["inizio"])[:voce["dim"]]

    def figli(self, indice):
        """Indici dei figli diretti di una storage (visita dell'albero binario)."""
        radice = self.voci[indice]["figlio"]
        out, pila, visti = [], [radice], set()
        while pila:
            i = pila.pop()
            if i in (LIBERO, FINE) or i >= len(self.voci) or i in visti:
                continue
            visti.add(i)
            out.append(i)
            pila.append(self.voci[i]["sx"])
            pila.append(self.voci[i]["dx"])
        return out


def _proprieta(cfb, indice):
    """Dict {(id, tipo_hex): valore} da una storage: stream '__substg1.0_IIIITTTT' + __properties."""
    ris = {("HDR", ""): 32 if indice == 0 else 8}
    for i in cfb.figli(indice):
        v = cfb.voci[i]
        if v["tipo"] != 2:
            continue
        m = re.fullmatch(r"__substg1\.0_([0-9A-Fa-f]{4})([0-9A-Fa-f]{4})", v["nome"])
        if m:
            ris[(m.group(1).upper(), m.group(2).upper())] = cfb.contenuto(v)
        elif v["nome"] == "__properties_version1.0":
            ris[("PROPS", "")] = cfb.contenuto(v)
    return ris


def _decodifica(dati, tipo, codepage):
    if tipo == "001F":
        return dati.decode("utf-16-le", "replace").rstrip("\x00")
    for enc in (f"cp{codepage}" if codepage else "", "cp1252"):
        if not enc:
            continue
        try:
            return dati.decode(enc, "replace").rstrip("\x00")
        except LookupError:
            continue
    return dati.decode("latin-1").rstrip("\x00")


def _testo(prop, ident, codepage):
    for tipo in ("001F", "001E"):
        if (ident, tipo) in prop:
            return _decodifica(prop[(ident, tipo)], tipo, codepage)
    return ""


def _binario(prop, ident):
    return prop.get((ident, "0102"))


def _tempo(prop, ident):
    """Legge una proprieta' PT_SYSTIME (0040) dallo stream __properties."""
    blob = prop.get(("PROPS", ""))
    if not blob:
        return None
    tag = int(ident, 16) << 16 | 0x0040
    for o in range(prop[("HDR", "")], len(blob) - 15, 16):
        t, _, val = struct.unpack_from("<IIQ", blob, o)
        if t == tag and val:
            try:
                return datetime(1601, 1, 1, tzinfo=timezone.utc) + timedelta(microseconds=val // 10)
            except OverflowError:
                return None
    return None


def _intero(prop, ident):
    blob = prop.get(("PROPS", ""))
    if not blob:
        return None
    tag = int(ident, 16) << 16 | 0x0003
    for o in range(prop[("HDR", "")], len(blob) - 15, 16):
        t, _, val = struct.unpack_from("<IIQ", blob, o)
        if t == tag:
            return val & 0xFFFFFFFF
    return None


def _rtf_decomprimi(dati):
    """Decompressione RTF compresso (LZFu / MELA)."""
    if len(dati) < 16:
        return b""
    dim_comp, dim_raw, tipo, _ = struct.unpack_from("<IIII", dati, 0)
    corpo = dati[16:]
    if tipo == 0x414C454D:  # MELA: non compresso
        return corpo[:dim_raw]
    if tipo != 0x75465A4C:  # LZFu
        return b""
    iniziale = (b"{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript "
                b"\\fdecor MS Sans SerifSymbolArial{\\colortbl\\red0\\green0\\blue0\r\n\\par \\pard\\plain\\f0\\fs20"
                b"\\b\\i\\ul\\tx}\r\n")
    buf = bytearray(iniziale) + bytearray(4096 - len(iniziale))
    w = len(iniziale)
    out = bytearray()
    i = 0
    while i < len(corpo) and len(out) < dim_raw:
        ctrl = corpo[i]
        i += 1
        for bit in range(8):
            if len(out) >= dim_raw or i >= len(corpo):
                break
            if ctrl & (1 << bit):
                if i + 1 >= len(corpo):
                    break
                rif = (corpo[i] << 8) | corpo[i + 1]
                i += 2
                off, lung = rif >> 4, (rif & 0xF) + 2
                if off == w % 4096:
                    return bytes(out)
                for k in range(lung):
                    b = buf[(off + k) % 4096]
                    out.append(b)
                    buf[w % 4096] = b
                    w += 1
            else:
                b = corpo[i]
                i += 1
                out.append(b)
                buf[w % 4096] = b
                w += 1
    return bytes(out)


def _rtf_a_testo(rtf):
    """Estrazione grossolana del testo da RTF (usata solo se mancano corpo e HTML)."""
    s = rtf.decode("cp1252", "replace")
    m = re.search(r"\\fromhtml", s)
    if m:  # RTF che incapsula HTML: ricostruisce l'HTML dai blocchi {\*\htmltag...}
        s = re.sub(r"\{\\\*\\htmltag\d*\s*([^{}]*)\}", lambda x: x.group(1), s)
    s = re.sub(r"\\'([0-9a-fA-F]{2})", lambda x: bytes([int(x.group(1), 16)]).decode("cp1252", "replace"), s)
    s = re.sub(r"\\(par|line|tab)\b ?", lambda x: "\t" if x.group(1) == "tab" else "\n", s)
    s = re.sub(r"\{\\\*[^{}]*\}", "", s)
    s = re.sub(r"\\[a-zA-Z]+-?\d* ?", "", s)
    s = re.sub(r"[{}]", "", s)
    return s


def _indirizzo(prop_dest, codepage):
    smtp = _testo(prop_dest, "39FE", codepage)
    tipo = _testo(prop_dest, "3002", codepage).upper()
    addr = _testo(prop_dest, "3003", codepage)
    if not smtp and tipo == "SMTP":
        smtp = addr
    return smtp or addr


def leggi_msg(percorso):
    with open(percorso, "rb") as fh:
        cfb = _Cfb(fh.read())
    prop = _proprieta(cfb, 0)
    cp = _intero(prop, "3FFD") or 0
    cp = cp if cp not in (0, 1200, 1201) else 0

    # destinatari e allegati
    dest = {1: [], 2: [], 3: []}
    allegati = []
    for i in cfb.figli(0):
        v = cfb.voci[i]
        if v["tipo"] != 1:
            continue
        if v["nome"].startswith("__recip_version1.0_"):
            p = _proprieta(cfb, i)
            nome = _testo(p, "3001", cp)
            addr = _indirizzo(p, cp)
            tipo = _intero(p, "0C15") or 1
            if addr and nome and nome.lower() != addr.lower():
                voce = f"{nome} <{addr}>"
            else:
                voce = addr or nome
            if voce:
                dest.setdefault(tipo, []).append(voce)
        elif v["nome"].startswith("__attach_version1.0_"):
            p = _proprieta(cfb, i)
            n = _testo(p, "3707", cp) or _testo(p, "3704", cp)
            if n:
                allegati.append(n)

    # mittente
    nome_mitt = _testo(prop, "0C1A", cp)
    addr_mitt = _testo(prop, "5D01", cp) or _testo(prop, "0C1F", cp)
    if not addr_mitt:
        a = _testo(prop, "0065", cp)
        addr_mitt = a if "@" in a else ""
    da = f"{nome_mitt} <{addr_mitt}>" if nome_mitt and addr_mitt and nome_mitt.lower() != addr_mitt.lower() \
        else (addr_mitt or nome_mitt)

    a_dest = "; ".join(dest.get(1, [])) or _testo(prop, "0E04", cp)
    cc = "; ".join(dest.get(2, [])) or _testo(prop, "0E03", cp)

    # corpo
    testo, html = _testo(prop, "1000", cp), False
    if not testo.strip():
        b = _binario(prop, "1013")
        h = _testo(prop, "1013", cp) or (_decodifica(b, "001E", cp) if b else "")
        if h.strip():
            testo, html = h, True
    if not testo.strip():
        rtf = prop.get(("1009", "0102"))
        if rtf:
            t = _rtf_a_testo(_rtf_decomprimi(rtf))
            testo, html = t, "<html" in t.lower() or "<body" in t.lower()

    data = _tempo(prop, "0039") or _tempo(prop, "0E06")
    if data:
        data = data.astimezone()
    return {"da": da, "a": a_dest, "cc": cc, "data": data, "oggetto": _testo(prop, "0037", cp),
            "testo": testo, "html": html, "allegati": allegati}
