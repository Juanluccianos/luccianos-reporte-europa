"""
fetch_cierres.py  (Europa)
--------------------------
Reemplaza a fetch_touchbistro.py. En USA llegaba UN Excel con todos los locales;
en Europa llegan MUCHOS PDF (uno por punto de venta) en mails separados de
informatica@luccianos.com.ar. Este script:

  1. Entra por IMAP a la casilla que RECIBE (reportesluccianos@gmail.com).
  2. Junta TODOS los mails del remitente de los ultimos 2 dias.
  3. Extrae cada PDF adjunto y lo parsea (bilingue ES/IT: Roma viene en italiano).
  4. Se queda con los cierres cuyo DIA DE NEGOCIO == ayer.
     -> El dia NO se saca del asunto ni del nombre del PDF (mienten: los locales
        que cierran pasada la medianoche quedan estampados con la fecha del dia
        siguiente). El dia real es el de la linea "INICIO DE CAJA" / "APERTURA DI
        CASSA", que en los 17 cierres del 29/07 dice 29/07 en todos.
  5. Consolida los ~17 PDF en los 9 locales sumando por el campo "Sucursal:".
  6. Convierte BRUTO -> NETO dividiendo por 1.10 (IVA 10%).
  7. Deja Ventas_ayer.xlsx con UNA fila por local (col A = local, col C = neto,
     col F = tickets), que es el mismo formato que espera report.py. Asi el resto
     del sistema no se entera de que la fuente cambio.

Falla RUIDOSA (exit 1) si: aparece un local que no esta en la lista blanca, o si
a un local esperado le falta el cierre del dia. Preferimos cortar en rojo antes
que mandar un total incompleto.

Secrets (GitHub Actions), igual esquema que USA:
  IMAP_USER      -> reportesluccianos@gmail.com
  IMAP_APP_PASS  -> App Password de 16 caracteres de ESA casilla
"""
import argparse
import email
import imaplib
import io
import json
import os
import re
import sys
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from pathlib import Path

import openpyxl
import pdfplumber

from report import motivo_cierre, DIAS_ES

SENDER = os.environ.get("EU_SENDER", "informatica@luccianos.com.ar")
SALIDA = Path(__file__).parent / "Ventas_ayer.xlsx"
CIERRES_MANUALES = Path(__file__).parent / "data" / "cierres_manuales.json"
IVA = 0.10  # neto = bruto / (1 + IVA). Un solo lugar donde vive la alicuota.

# --- Locales ---------------------------------------------------------------
# Lo que dice el campo "Sucursal:" del PDF  ->  nombre canonico (el del Master
# 2025 y el que se muestra en el mail). Los PDF dicen "Barcelona"/"Malaga";
# el negocio los llama "Barcelona 1"/"Malaga 1".
DISPLAY = {
    "Barcelona": "Barcelona 1",
    "Barcelona 2": "Barcelona 2",
    "Madrid": "Madrid",
    "Roma": "Roma",
    "Malaga": "Málaga 1",
    "Malaga 3": "Málaga 3",
    "Valencia": "Valencia",
    "Alicante": "Alicante",
    "Granada": "Granada",
}
# Los 9 que TIENEN que estar todos los dias. Si falta uno, corta en rojo.
LOCALES_ESPERADOS = set(DISPLAY.values())

# Regex bilingues (ES / IT).
RE_SUC = re.compile(r"Sucursal:\s*(.+?)\s+Punto (?:de venta|vendita)\s+(\d+)")
RE_DIA = re.compile(r"(?:INICIO DE CAJA|APERTURA DI CASSA)\s+(\d{2}/\d{2}/\d{4})")
# Fecha de CIERRE de la caja (misma linea que la apertura). Sirve para detectar
# cajas que abarcan varios dias (el local no cerro la caja un dia).
RE_CIERRE = re.compile(r"(?:CIERRE|CHIUSURA):\s*(\d{2}/\d{2}/\d{4})")
RE_VENTA = re.compile(r"(?:TOTAL VENTA BRUTA|TOTALE VENDITA LORDA)\s+([\-\d.]+)")
# Tickets = facturas emitidas, sean A o B. Desde el 23/09/2026 los PDV de
# Barcelona 2 (801-804) emiten FACTURAS A en vez de B; con la regex vieja (solo B)
# sus tickets quedaban en 0 aunque la venta estaba bien. Las notas de credito
# ("N. CRED. B") NO matchean a proposito: no son clientes nuevos.
RE_TICK = re.compile(r"(?:FACTURAS|FATTURE) [AB]\s+[\-\d.]+\s+(\d+)")


def parse_pdf(data):
    """bytes de un PDF -> dict del cierre, o None si no se pudo leer la cabecera."""
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        txt = "\n".join((p.extract_text() or "") for p in pdf.pages)

    suc = pdv = dia = cierre = None
    bruto = 0.0
    tickets = 0
    for ln in txt.splitlines():
        m = RE_SUC.search(ln)
        if m:
            suc, pdv = m.group(1).strip(), m.group(2)
        m = RE_DIA.search(ln)
        if m and dia is None:
            dia = datetime.strptime(m.group(1), "%d/%m/%Y").date()
        m = RE_CIERRE.search(ln)
        if m and cierre is None:
            cierre = datetime.strptime(m.group(1), "%d/%m/%Y").date()
        m = RE_VENTA.search(ln)
        if m:
            bruto = float(m.group(1))          # TOTAL VENTA BRUTA ya = facturas - notas de credito
        m = RE_TICK.search(ln)
        if m:
            tickets += int(m.group(1))         # SUMA A + B: si un PDV emite las dos, cuentan ambas
    if suc is None or dia is None:
        return None
    if suc not in DISPLAY:
        raise ValueError(f"Local desconocido en un PDF: {suc!r} (PDV {pdv}). "
                         f"Agregalo a DISPLAY o revisa el cierre.")
    return {"local": DISPLAY[suc], "pdv": pdv, "dia": dia, "cierre": cierre,
            "bruto": bruto, "tickets": tickets}


def consolidar(cierres, dia_objetivo):
    """Suma los PDF del dia objetivo por local, deduplicando por (pdv, dia)."""
    neto = defaultdict(float)
    tickets = defaultdict(int)
    usados = 0
    # Candado: un terminal, un dia, una vez. Si de la misma caja llegan DOS PDF del mismo dia
    # (paso el 15/12/2026 con Barcelona 2 PDV 802: primero uno vacio y un minuto despues el
    # bueno con 321,30), se queda con el que tiene ventas, no con el primero que llego.
    # Un cierre manual con "pisar": true le gana siempre al PDF.
    elegido = {}
    for c in cierres:
        if c["dia"] != dia_objetivo:
            continue
        clave = (c["pdv"], c["dia"])
        prev = elegido.get(clave)
        if prev is None:
            elegido[clave] = c
        elif prev.get("pisar"):
            continue
        elif c.get("pisar") or (c["tickets"], c["bruto"]) > (prev["tickets"], prev["bruto"]):
            print(f"[AVISO] {c['local']} PDV {c['pdv']}: llegaron dos cierres del {c['dia']:%d/%m}; "
                  f"se usa el de {c['bruto']:,.2f} bruto en lugar del de {prev['bruto']:,.2f}.")
            elegido[clave] = c
    for c in elegido.values():
        neto[c["local"]] += c["bruto"] / (1 + IVA)
        tickets[c["local"]] += c["tickets"]
        usados += 1
        # Detalle de cada PDF usado: si un local sale raro, en el log de Actions se ve que llego
        print(f"[PDF] {c['local']:<12} PDV {c['pdv']:<5} abre {c['dia']:%d/%m}"
              + (f" cierre {c['cierre']:%d/%m}" if c.get("cierre") else "")
              + f" | bruto {c['bruto']:>10,.2f} | {c['tickets']} tickets")

    # Un local que NO esta de descanso y cuyos PDF suman 0 es un faltante disfrazado: llego el
    # cierre de una caja vacia (ej. un PDV secundario de Barcelona 2) pero no el de la caja que
    # vendio. El 15/12/2026 Barcelona 2 salio en 0 EUR asi. Se trata igual que si no hubiera PDF.
    en_cero = sorted(l for l in list(neto.keys())
                     if round(neto[l], 2) == 0 and tickets[l] == 0 and not motivo_cierre(l, dia_objetivo))
    for l in en_cero:
        print(f"[PISTA] {l}: llegaron cierres del {dia_objetivo:%d/%m} pero suman 0 EUR y 0 tickets. "
              f"Falta el PDF de la caja que vendio.")
        del neto[l], tickets[l]

    # Locales con DESCANSO FIJO ese dia (ej. Granada los lunes): si no mandaron
    # cierre, no es un faltante. Se registran en 0 para que el dia quede completo
    # en el historial (el semanal exige los 7 dias) y el reporte salga igual.
    # Si SI mandaron PDF (abrieron un feriado), ya estan en 'neto' y no se tocan.
    for local in sorted(LOCALES_ESPERADOS - set(neto.keys())):
        motivo = motivo_cierre(local, dia_objetivo)
        if motivo:
            neto[local] += 0.0
            tickets[local] += 0
            print(f"[INFO] {local}: sin cierre el {dia_objetivo} "
                  f"({DIAS_ES[dia_objetivo.weekday()].lower()}) por descanso {motivo}. Se registra en 0.")

    faltan = LOCALES_ESPERADOS - set(neto.keys())
    if faltan:
        # Ayuda para diagnosticar (solo imprime, no cambia nada):
        # 1) Que PDF de ese local SI hay en la casilla, con sus fechas.
        # 2) Si alguno PODRIA ser una caja de varios dias (abre antes del dia que
        #    falta y su fecha de CIERRE es posterior). Es solo una sospecha: la
        #    fecha de CIERRE del PDF a veces es cuando se GENERO o REENVIO el PDF,
        #    no cuando se cerro la caja (paso con Valencia PDV 602 el 05/11/2026:
        #    decia "cierre 05/11" y la caja se habia cerrado normal el 03/11).
        #    Por eso se pide verificar en la planilla de caja antes de cargar nada.
        for local in sorted(faltan):
            propios = sorted((c for c in cierres if c["local"] == local),
                             key=lambda c: (c["dia"], c["pdv"]))
            if not propios:
                print(f"[PISTA] {local}: no hay NINGUN PDF de este local en la casilla de los "
                      f"ultimos dias. O no lo mandaron, o todavia no llego.")
                continue
            vistos_txt = "; ".join(
                f"PDV {c['pdv']} abre {c['dia']:%d/%m}"
                + (f", cierre {c['cierre']:%d/%m}" if c.get("cierre") else "")
                + f", {c['bruto']:.2f} bruto" for c in propios)
            print(f"[PISTA] {local}: en la casilla hay -> {vistos_txt}. "
                  f"Ninguno corresponde al {dia_objetivo:%d/%m}.")
            for c in propios:
                if c.get("cierre") and c["dia"] < dia_objetivo < c["cierre"]:
                    print(f"[PISTA] {local} PDV {c['pdv']}: POSIBLE caja de varios dias (abre "
                          f"{c['dia']:%d/%m}, el PDF dice cierre {c['cierre']:%d/%m}). OJO: puede ser "
                          f"falsa alarma, la fecha de cierre a veces es la del reenvio del PDF.")
            print(f"[PISTA] Verificalo en la planilla de caja: sucursal {local}, fecha "
                  f"{dia_objetivo:%d/%m/%Y}, cada punto de venta. "
                  f"(a) Si algun PDV muestra venta ese dia -> es el cierre que falta: cargarlo "
                  f"en data/cierres_manuales.json. "
                  f"(b) Si ninguno tiene caja ese dia y la caja de un dia anterior trae las ventas "
                  f"juntas -> caja de varios dias: separarla con cierres manuales \"pisar\": true.")
        raise SystemExit(
            f"[ERROR] Faltan cierres del {dia_objetivo} para: {', '.join(sorted(faltan))}. "
            f"No genero Ventas_ayer.xlsx (prefiero cortar antes que mandar un total incompleto)."
        )
    return neto, tickets, usados


def escribir_xlsx(dia, neto, tickets):
    """Deja Ventas_ayer.xlsx en el formato que ya lee report.py:
    fila 0 = titulo con el rango de fechas (mismo dia dos veces, como el diario de USA),
    fila 1 = encabezados, luego una fila por local (A=local, C=neto, F=tickets)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    d = dia.strftime("%Y-%m-%d")
    ws["A1"] = f"Ventas {d} / {d}"
    ws.append(["Sucursal", "", "Net Sales", "", "", "Bill Count"])
    for local in sorted(neto):
        ws.append([local, "", round(neto[local], 2), "", "", tickets[local]])
    wb.save(SALIDA)


def cierres_manuales(dia_objetivo):
    """Cierres cargados a mano cuando un local no manda el PDF (PC caida, etc.).

    Normal: se agregan DESPUES de los PDF; si el cierre real llegara igual, gana el
    PDF por el candado (pdv, dia) de consolidar().
    Con "pisar": true: se ponen ANTES de los PDF y le ganan al PDF de ese mismo
    PDV y dia. Es para cuando el PDF existe pero esta mal (ej. una caja que abarca
    dos dias: el PDF trae todo junto con la fecha del primero; se carga a mano lo
    que corresponde a cada dia y el PDF queda ignorado).
    La clave del JSON es la fecha, asi que un dato viejo NO se re-aplica en dias
    futuros. Se carga el BRUTO (igual que TOTAL VENTA BRUTA): consolidar() le
    aplica el /1.10. Las claves que empiezan con "_" son notas y se ignoran.
    """
    if not CIERRES_MANUALES.exists():
        return []
    data = json.loads(CIERRES_MANUALES.read_text(encoding="utf-8"))
    fuera = []
    for c in data.get(dia_objetivo.isoformat(), []):
        if c["local"] not in DISPLAY.values():
            raise ValueError(f"Cierre manual con local invalido: {c['local']!r}. "
                             f"Locales validos: {sorted(DISPLAY.values())}")
        fuera.append({"local": c["local"], "pdv": str(c["pdv"]),
                      "dia": dia_objetivo, "pisar": bool(c.get("pisar")),
                      "bruto": float(c["bruto"]), "tickets": int(c["tickets"])})
    if fuera:
        print(f"[AVISO] Inyecto {len(fuera)} cierre(s) manual(es) para "
              f"{dia_objetivo}: {', '.join(c['local'] for c in fuera)}")
    return fuera


def main():
    # Sin flags, se comporta EXACTAMENTE como antes (el cron diario no cambia):
    # dia de negocio = ayer, ventana IMAP = 2 dias. Los flags son solo para el
    # modo rescate de dias viejos (ej. Roma no mando el PDF y el dia no salio).
    ap = argparse.ArgumentParser(description="Baja y consolida los cierres de un dia.")
    ap.add_argument("--dia", help="Dia de negocio a recuperar (YYYY-MM-DD). Default: ayer.")
    ap.add_argument("--ventana", type=int, default=2,
                    help="Dias hacia atras para buscar en IMAP. Subilo para rescatar dias viejos.")
    a = ap.parse_args()

    user = os.environ["IMAP_USER"]
    pwd = os.environ["IMAP_APP_PASS"]
    # Dia de negocio = ayer. Corremos 7:00 AR; a esa hora los cierres de anoche
    # (Europa va varias horas adelantada) ya entraron todos.
    if a.dia:
        dia_objetivo = datetime.strptime(a.dia, "%Y-%m-%d").date()
    else:
        dia_objetivo = (datetime.now(timezone.utc) - timedelta(days=1)).date()

    M = imaplib.IMAP4_SSL("imap.gmail.com")
    M.login(user, pwd)
    M.select("INBOX")
    since = (datetime.utcnow() - timedelta(days=a.ventana)).strftime("%d-%b-%Y")
    typ, data = M.search(None, f'(FROM "{SENDER}" SINCE {since})')
    ids = data[0].split()
    if not ids:
        print(f"[ERROR] No hay mails de {SENDER} en los ultimos 2 dias.")
        return 1

    cierres = []
    for mid in ids:
        typ, msgdata = M.fetch(mid, "(RFC822)")
        msg = email.message_from_bytes(msgdata[0][1])
        for part in msg.walk():
            fn = part.get_filename()
            if fn and fn.lower().endswith(".pdf"):
                c = parse_pdf(part.get_payload(decode=True))
                if c:
                    cierres.append(c)
    M.logout()

    manuales = cierres_manuales(dia_objetivo)
    # Los "pisar" van primero: el candado (pdv, dia) se queda con el primero que ve.
    cierres = ([c for c in manuales if c["pisar"]] + cierres +
               [c for c in manuales if not c["pisar"]])

    neto, tickets, usados = consolidar(cierres, dia_objetivo)
    escribir_xlsx(dia_objetivo, neto, tickets)
    total = sum(neto.values())
    print(f"[OK] {usados} PDF -> {len(neto)} locales | dia {dia_objetivo} | "
          f"neto total {total:,.2f} EUR -> {SALIDA.name}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
