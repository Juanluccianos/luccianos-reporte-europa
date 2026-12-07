"""
enviar_app.py
-------------
Le pasa a la app "Ventas" de Herramientas (ventas.luccianos.com.ar) los mismos números que usa el mail.

Corre al final del reporte diario (y del cierre mensual), DESPUÉS de mandar el mail. Manda TODO lo que tiene
el repo (es idempotente: la app guarda solo lo que cambió):
  - data/historico_<año>.json      -> ventas y tickets por día y local
  - data/Ventas_Master_2025.xlsx   -> el año anterior por día (el comparativo del mail)
  - data/mensual_master.json       -> ventas y tickets por mes y local
  - BRANCH_ORDER / PROPIAS / FRANQUICIAS de report.py -> orden de los locales y si son propios o franquicias

Si la app no responde, avisa en el log pero NO corta el job: el mail ya salió y el historial se commitea igual.
Mañana vuelve a mandar todo, así que nada se pierde.

Secretos del repo (Settings -> Secrets and variables -> Actions):
  VENTAS_SECRET   la misma clave que tiene el Worker ventas-api
  VENTAS_API_URL  (opcional) por defecto https://ventas-api.lucciano-viaticos.workers.dev
"""
import ast
import json
import os
import sys
import urllib.error
import urllib.request
from datetime import date, datetime
from pathlib import Path

import openpyxl

BASE = Path(__file__).parent
DATA = BASE / "data"
URL = os.environ.get("VENTAS_API_URL", "https://ventas-api.lucciano-viaticos.workers.dev").rstrip("/") + "/api/ingesta"

# El master de USA nombra los locales "00X - Nombre"; el historial usa el nombre corto del mail.
USA_CODIGOS = {"001": "Florida Mall", "002": "American Dream", "003": "Sawgrass",
               "004": "Weston", "005": "Vineland", "006": "Aventura"}
IVA_EUROPA = 0.10   # el master de Europa está en bruto; el mail lo pasa a neto dividiendo por 1,10


def _constantes_report():
    """Lee BRANCH_ORDER, PROPIAS, FRANQUICIAS y REGION de report.py sin ejecutarlo."""
    arbol = ast.parse((BASE / "report.py").read_text(encoding="utf-8"))
    out = {}
    for n in arbol.body:
        if isinstance(n, ast.Assign) and len(n.targets) == 1 and isinstance(n.targets[0], ast.Name):
            nombre = n.targets[0].id
            if nombre in ("BRANCH_ORDER", "PROPIAS", "FRANQUICIAS", "REGION"):
                try:
                    out[nombre] = ast.literal_eval(n.value)
                except ValueError:
                    pass
    return out


def _fecha(v):
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    return str(v)[:10]


def _num(v):
    if v is None:
        return 0.0
    return float(str(v).replace(",", "").replace("$", "").strip() or 0)


def dias_historico():
    filas = []
    for p in sorted(DATA.glob("historico_*.json")):
        for fecha, locales in json.loads(p.read_text(encoding="utf-8")).items():
            if not isinstance(locales, dict):
                continue
            for local, x in locales.items():
                if isinstance(x, dict):
                    filas.append({"fecha": fecha, "local": local, "venta": round(_num(x.get("venta")), 2),
                                  "tickets": int(_num(x.get("tickets")))})
    return filas


def dias_master(region):
    p = DATA / "Ventas_Master_2025.xlsx"
    if not p.exists():
        return []
    wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
    filas = []
    if region == "USA":
        ws = wb["Por Dia y Local"]
        filas_ws = ws.iter_rows(values_only=True)
        h = [str(c) for c in next(filas_ws)]
        cl, cf, cv, ct = h.index("Local"), h.index("Fecha"), h.index("Sales"), h.index("Tickets")
        for r in filas_ws:
            if r[cl] is None:
                continue
            local = USA_CODIGOS.get(str(r[cl]).strip()[:3])
            if local:
                filas.append({"fecha": _fecha(r[cf]), "local": local, "venta": round(_num(r[cv]), 2), "tickets": int(_num(r[ct]))})
    else:
        ws = wb["Ventas 2025"]
        filas_ws = ws.iter_rows(values_only=True)
        h = [str(c) for c in next(filas_ws)]
        cl, cf, cv = h.index("Local"), h.index("Fecha"), h.index("Venta Bruta (EUR)")
        ct = h.index("Tickets") if "Tickets" in h else None
        for r in filas_ws:
            if r[cl] is None:
                continue
            filas.append({"fecha": _fecha(r[cf]), "local": str(r[cl]).strip(),
                          "venta": round(_num(r[cv]) / (1 + IVA_EUROPA), 2),
                          "tickets": int(_num(r[ct])) if ct is not None else 0})
    return filas


def meses_master():
    p = DATA / "mensual_master.json"
    if not p.exists():
        return []
    filas = []
    for mes, locales in json.loads(p.read_text(encoding="utf-8")).items():
        if len(mes) != 7 or not isinstance(locales, dict):
            continue
        for local, x in locales.items():
            if isinstance(x, dict):
                filas.append({"mes": mes, "local": local, "venta": round(_num(x.get("venta")), 2), "tickets": int(_num(x.get("tickets")))})
    return filas


def main():
    secreto = os.environ.get("VENTAS_SECRET", "").strip()
    if not secreto:
        print("[AVISO] Falta el secreto VENTAS_SECRET: no se mandan las ventas a la app.")
        return 0
    c = _constantes_report()
    region = "USA" if c.get("REGION", "Europa") == "USA" else "EUR"
    propias = set(c.get("PROPIAS", []))
    franq = set(c.get("FRANQUICIAS", []))
    locales = [{"local": l, "grupo": "Propios" if l in propias else "Franquicias" if l in franq else None}
               for l in c.get("BRANCH_ORDER", [])]
    # El historial manda sobre el master si un día está en los dos
    dias = {(x["fecha"], x["local"]): x for x in dias_master(region)}
    for x in dias_historico():
        dias[(x["fecha"], x["local"])] = x
    cuerpo = {"region": region, "origen": os.environ.get("GITHUB_WORKFLOW", "manual"),
              "locales": locales, "dias": list(dias.values()), "meses": meses_master()}
    req = urllib.request.Request(URL, data=json.dumps(cuerpo).encode("utf-8"), method="POST",
                                 headers={"Content-Type": "application/json", "X-Ventas-Secret": secreto,
                                          "User-Agent": "luccianos-reporte"})
    for intento in range(3):
        try:
            with urllib.request.urlopen(req, timeout=90) as r:
                print("[OK] App de Ventas:", r.read().decode("utf-8")[:300])
                return 0
        except urllib.error.HTTPError as e:
            print(f"[AVISO] La app de Ventas respondió {e.code}: {e.read().decode('utf-8', 'replace')[:300]}")
            if e.code < 500:
                return 0
        except Exception as e:  # noqa: BLE001
            print(f"[AVISO] No se pudo mandar a la app de Ventas (intento {intento + 1} de 3): {e}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
