#!/usr/bin/env python3
"""Arma modulos.json (módulos complementarios según facturación) para la pestaña Cross-sell.

Uso: python3 scripts/modulos-facturas.py "CONSULTA DE FACTURAS DE MÉXICO MRR Original.xlsx" [--corte 2026-11] [--tc 18]
"""
import argparse, collections, datetime as dt, json, re, unicodedata
from pathlib import Path
import openpyxl

RAIZ = Path(__file__).resolve().parent.parent
MESES = "ene feb mar abr may jun jul ago sep oct nov dic".split()

ASISTENCIA = {"SERVICIOS", "AJUSTE - SERVICIO"}
PAQUETE = "ACCESOS + ASISTENCIA"  # trae el módulo de accesos dentro del precio: no se puede separar
MODULOS = {
    "DASHBOARD BI": "BI", "VACACIONES": "Vacaciones", "ACCESOS": "Accesos",
    "ACCESOS INTERNOS - RECURRENTE": "Accesos", "COMEDOR": "Comedor",
    "MODULO DE PRODUCTIVIDAD": "Productividad", "RAM": "RAM",
    "PLANIFICADOR INTELIGENTE - RECURRENTE": "Planificador",
    "MODULO DE ALERTAS - RECURRENTE": "Alertas", "VICTORIA CONNECT": "Victoria Connect",
    "WHATSAPP": "WhatsApp", "APP SUPERVISOR - RECURRENTE": "App Supervisor",
    "MODULO DE APROBACIÓN - RECURRENTE": "Aprobación",
    "MODULO DE INTEGRACIÓN - RECURRENTE": "Integración",
    "FORMULARIO PERSONALIZADO - RECURRENTE": "Formularios",
}
RFC_GENERICOS = {"XAXX010101000", "XEXX010101000"}


def norm(s):
    s = unicodedata.normalize("NFD", str(s or "")).encode("ascii", "ignore").decode().upper()
    return re.sub(r"[^A-Z0-9]+", " ", s).strip()


def llave(rfc, nombre):
    r = re.sub(r"[^A-Z0-9Ñ&]", "", str(rfc or "").upper())
    return r if len(r) >= 12 and r not in RFC_GENERICOS else "N:" + norm(nombre)


def etiqueta(m):
    return f"{m[0]}-{m[1]:02d}"


def leer_facturas(ruta, corte, tc):
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    montos = collections.defaultdict(float)  # (cliente, mes, concepto) -> MXN
    usu = collections.defaultdict(lambda: [0.0, 0.0])  # (cliente, mes) -> [usuarios, MXN de las líneas de asistencia con usuarios]
    nombres = {}
    for r in wb["CONSULTA DE FACTURAS"].iter_rows(min_row=3, values_only=True):
        rfc, nombre, mes, tipo, sub = r[0], r[1], r[14], r[13], r[10]
        if not (rfc or nombre) or not isinstance(mes, dt.datetime) or not isinstance(sub, (int, float)):
            continue
        estado = f"{r[17] or ''} {r[18] or ''}".lower()
        if "cancelada" in estado or "lación aceptada" in estado or "lacion aceptada" in estado:
            continue  # las ANULADA sí entran: vienen en negativo y netean a la original
        t = " ".join(str(tipo or "").upper().split())
        concepto = "ASIS" if t in ASISTENCIA else "PAQ" if t == PAQUETE else MODULOS.get(t)
        m = (mes.year, mes.month)
        if not concepto or m > corte:
            continue
        k = llave(rfc, nombre)
        if str(r[7]).upper() == "USD":
            sub *= tc
        montos[k, m, concepto] += sub
        if concepto == "ASIS" and isinstance(r[8], (int, float)) and r[8]:
            usu[k, m][0] += r[8]
            usu[k, m][1] += sub
        if k not in nombres or m >= nombres[k][0]:
            nombres[k] = (m, str(nombre).strip())
    datos = collections.defaultdict(lambda: collections.defaultdict(dict))
    for (k, m, c), v in montos.items():
        if v > 0.5:
            datos[k][m][c] = v
    return datos, {k: v[1] for k, v in nombres.items()}, usu


def leer_cartera(ruta):
    """RFC y nombre → (KAM, segmento, nombre en MARE MX)."""
    ws = openpyxl.load_workbook(ruta, read_only=True, data_only=True)["MARE MX"]
    filas = ws.iter_rows(values_only=True)
    for f in filas:
        if "CLIENTE" in f:
            h = {n: i for i, n in enumerate(f) if n is not None}
            break
    out = {}
    for f in filas:
        cli = f[h["CLIENTE"]]
        if not cli:
            continue
        info = (f[h["KAM"]] or "No Asignado", f[h["Cartera"]] or "Sin segmento", str(cli).strip())
        for k in (llave(f[h["RFC"]], cli), "N:" + norm(cli)):
            out.setdefault(k, info)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("facturas")
    ap.add_argument("--corte", default="2026-11", help="último mes cerrado (AAAA-MM)")
    ap.add_argument("--tc", type=float, default=18.0, help="MXN por USD para las facturas en dólares")
    a = ap.parse_args()
    corte = tuple(map(int, a.corte.split("-")))
    datos, nombres, usu = leer_facturas(a.facturas, corte, a.tc)
    cartera = leer_cartera(RAIZ / "cartera.xlsx")
    info = lambda k: cartera.get(k) or cartera.get("N:" + norm(nombres[k]))
    tiene_mod = lambda c: any(x != "ASIS" for x in c)

    todos = sorted({m for d in datos.values() for m in d})
    meses = []
    for m in [x for x in todos if x >= (2022, 1)]:
        base = [(k, d[m]) for k, d in datos.items() if m in d and ("ASIS" in d[m] or "PAQ" in d[m])]
        cross = [(k, c) for k, c in base if tiene_mod(c)]
        fila = {"mes": etiqueta(m), "base": len(base), "cross": len(cross),
                "total": sum(sum(c.values()) for _, c in base),
                "totalCross": sum(sum(c.values()) for _, c in cross),
                "modulos": sum(v for _, c in base for x, v in c.items() if x not in ("ASIS", "PAQ"))}
        for seg, nom in (("SMB", "smb"), ("ENTERPRISE", "ent")):
            b = [c for k, c in base if info(k) and info(k)[1] == seg]
            fila[nom] = [sum(map(tiene_mod, b)), len(b)]
        meses.append({k: round(v) if isinstance(v, float) else v for k, v in fila.items()})

    clientes = []
    for k, d in datos.items():
        con = sorted(m for m, c in d.items() if tiene_mod(c))
        if not con:
            continue
        hoy = d.get(corte, {})
        activo = tiene_mod(hoy)
        ref = corte if activo else con[-1]  # si ya no lo tiene, se muestra su último mes con módulo
        c = d[ref]
        asis = c.get("ASIS", 0)
        mods = []
        for x in sorted({x for m in con for x in d[m] if x != "ASIS"}):
            ms = [m for m in con if x in d[m]]
            mods.append({"m": "Accesos (paquete)" if x == "PAQ" else x, "desde": etiqueta(ms[0]),
                         "monto": round(c.get(x, 0)) if x != "PAQ" else None,
                         "pct": round(c[x] / asis * 100, 1) if x != "PAQ" and x in c and asis else None,
                         "vigente": x in c and activo})
        separable = sum(v for x, v in c.items() if x not in ("ASIS", "PAQ"))
        i = info(k)
        clientes.append({"cliente": i[2] if i else nombres[k], "factura": nombres[k],
                         "rfc": "" if k.startswith("N:") else k,
                         "kam": i[0] if i else "Sin cuenta en cartera", "cartera": i[1] if i else "",
                         "desde": etiqueta(con[0]), "meses": len(con), "activo": activo, "ref": etiqueta(ref),
                         "hist": {etiqueta(m): {("Accesos (paquete)" if x == "PAQ" else x): round(v) for x, v in d[m].items() if x != "ASIS"}
                                  for m in con if m >= (2022, 1) and ("ASIS" in d[m] or "PAQ" in d[m])},  # misma base que la tabla
                         "asis": round(asis), "mod": round(separable),
                         "pct": round(separable / asis * 100, 1) if asis and separable else None,
                         "mods": mods})
    clientes.sort(key=lambda x: (not x["activo"], -x["mod"]))

    salida = {"corte": etiqueta(corte), "tc": a.tc, "generado": dt.date.today().isoformat(),
              "fuente": Path(a.facturas).name, "meses": meses, "clientes": clientes}
    (RAIZ / "modulos.json").write_text(json.dumps(salida, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")

    # ---- precio de asistencia por usuario (todas las razones sociales con asistencia en los últimos 12 meses) ----
    def resta_meses(m, n):
        i = m[0] * 12 + m[1] - 1 - n
        return (i // 12, i % 12 + 1)
    def precio(k, m):
        u, monto = usu.get((k, m), (0, 0))
        return round(monto / u, 2) if u and monto > 0 else None
    cuentas = []
    for k, d in datos.items():
        ms = sorted(m for m, c in d.items() if "ASIS" in c and m <= corte)
        if not ms or ms[-1] < resta_meses(corte, 11):
            continue
        ref = ms[-1]
        p = precio(k, ref)
        if p is None:
            continue
        i = info(k)
        cuentas.append({"cliente": i[2] if i else nombres[k], "factura": nombres[k],
                        "rfc": "" if k.startswith("N:") else k, "ref": etiqueta(ref),
                        "usuarios": round(usu[k, ref][0]), "precio": p,
                        "hace12": precio(k, resta_meses(ref, 12))})
    cuentas.sort(key=lambda x: x["cliente"].lower())
    (RAIZ / "asistencia.json").write_text(json.dumps(
        {"corte": etiqueta(corte), "tc": a.tc, "generado": dt.date.today().isoformat(), "fuente": Path(a.facturas).name,
         "nota": "precio = subtotal de las líneas de asistencia ÷ usuarios facturados, en MXN sin IVA (dólares a tc)",
         "cuentas": cuentas}, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    print("asistencia.json:", len(cuentas), "razones sociales con precio por usuario")
    # control: la lista de clientes con módulo en cada mes debe coincidir con el conteo de la tabla
    for f in meses:
        n = sum(1 for c in clientes if f["mes"] in c["hist"])
        assert n == f["cross"], (f["mes"], n, f["cross"])

    for f in meses[-12:]:
        print(f["mes"], f["base"], f["cross"], f"{f['cross'] / f['base'] * 100:.1f}%",
              f"módulos/total {f['modulos'] / f['total'] * 100:.1f}%", "total MXN", f["total"], f["smb"], f["ent"])
    act = [c for c in clientes if c["activo"]]
    p = sorted(c["pct"] for c in act if c["pct"] is not None)
    print("clientes con módulo alguna vez", len(clientes), "vigentes", len(act), "sin cuenta", sum(not c["cartera"] for c in act))
    print("pct: mediana", p[len(p) // 2], "ponderado",
          round(sum(c["mod"] for c in act if c["asis"]) / sum(c["asis"] for c in act if c["asis"] and c["mod"]) * 100, 1),
          "n", len(p), "sin asistencia", sum(not c["asis"] for c in act), ">100%", sum(x > 100 for x in p))


if __name__ == "__main__":
    main()
