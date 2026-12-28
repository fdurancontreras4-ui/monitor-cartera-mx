#!/usr/bin/env python3
"""
Publica el pipeline de Zoho CRM (módulo Deals) en el Monitor de Cartera MX.

No se conecta a Zoho directamente — este script no tiene ni debe tener
credenciales de Zoho, porque el repo es público. La lectura de Zoho la hace
quien invoca este script (la skill /deals-zoho o la tarea programada
deals-mx-diario, ambas corriendo con el conector MCP de Zoho ya autorizado),
que vuelca los registros crudos a un JSON y se lo pasa a este script.

Este script se limita a: validar que los registros son los que deberían ser
(dueño, territorio y KAM correctos), compararlos contra el pipeline vigente,
darle forma a deals-mx.json y publicarlo (commit + push a main).

Criterio de Zoho (módulo Deals, vía searchRecords):
    ((Owner:equals:3525045000270215054)
     and((KAM:equals:Dafne de la Rosa)
      or(KAM:equals:Raúl Campos)
      or(KAM:equals:Karla Patiño)))
  más los deals con KAM asignado y otro Owner (los crea comercial a su nombre):
    ((Owner:not_equal:3525045000270215054)and(Stage:not_equal:Cierre Perdido)
     and((KAM:equals:Karla Patiño)or(KAM:equals:Raúl Campos)or(KAM:equals:Dafne de la Rosa)))
  (lo que comercial perdió no se trae: no cuenta como pérdida del KAM)

Uso:
    python3 scripts/subir-deals-zoho.py /tmp/deals-zoho-raw.json
    python3 scripts/subir-deals-zoho.py /tmp/deals-zoho-raw.json --dry-run
    python3 scripts/subir-deals-zoho.py /tmp/deals-zoho-raw.json --no-push

Formato esperado del JSON de entrada: una lista plana de registros crudos de
Zoho (uno por deal, todas las páginas ya combinadas), cada uno con al menos
los campos: id, Deal_Name, Account_Name{name,id}, KAM, Owner{name,id},
Territorio, Stage, Producto_Soluci_n, Valor_del_trato_Global, Correo_KAM,
Created_Time, Modified_Time, Mes_cierre_Cross_UP, Tipo_Trato, Monda_del_trato,
N_Empleados_que_marcan, Valor_por_usuario_Global.

Solo usa la librería estándar de Python 3 — no hay que instalar nada.
"""

import argparse
import html
import re
import unicodedata
import zipfile
import datetime as dt
import json
import subprocess
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
DESTINO = REPO / "deals-mx.json"

KAM_OWNER_ID = "3525045000270215054"
KAM_OWNER_NOMBRE = "KAM México"
TERRITORIO_ESPERADO = "México"
KAMS_VALIDOS = ["Dafne de la Rosa", "Raúl Campos", "Karla Patiño"]

# Orden real del pipeline en Zoho — los cerrados van al final.
ORDEN_ETAPAS = [
    "1. Trato Creado", "2. Primera Reunion Realizada", "3. En Levantamiento",
    "4. Propuesta Enviada / En Negociación", "5. Piloto", "6. Listo para Cierre",
    "7. Implementando", "8. Facturando", "Facturación congelada", "Cierre Perdido",
]
ETAPAS_CERRADAS = {"Cierre Perdido", "Facturación congelada"}

# Módulos que vende COMERCIAL (no KAM) a clientes que hoy están en la cartera — p. ej. Ambiark compró
# vacaciones con Alfredo Fuentes, o SEICSA/Boburham con Alertas en 6. Listo para Cierre (Alejandra Anzaldo,
# sin KAM). Se traen los vendidos (7 / 8) de cualquier cuenta y los ABIERTOS (1 a 6) solo de cuentas que
# están en la cartera (cartera.xlsx); lo perdido o congelado no. Van en la llave "comercial" de
# deals-mx.json, aparte de "deals", para no mezclarlos en la pestaña Pipeline; los usa Matriz módulos.
# El tope de searchRecords es 15 condiciones: por eso no entran Alertas Mail, Optimizador ni Formularios.
PRODUCTOS_COMERCIAL = [
    "Alertas", "Integraciones Victoria Connect", "Módulo Vacaciones", "Planificador Inteligente",
    "Dashboard BI", "Reporte a Medida", "Control de Acceso", "Servicio de Comedor", "VictorIA",
    "Marcaje WhatsApp", "Centro de Operaciones",
]
ETAPAS_VENDIDO = {"7. Implementando", "8. Facturando"}
CRITERIO_COMERCIAL = (
    "((Territorio:equals:México)and(Owner:not_equal:3525045000270215054)"
    "and(Stage:not_equal:Cierre Perdido)and(Stage:not_equal:Facturación congelada)and("
    + "or".join(f"(Producto_Soluci_n:equals:{p})" for p in PRODUCTOS_COMERCIAL) + "))"
)

# Implementaciones abiertas en México (módulo «Implementaciones» de Zoho, CustomModule17): la Matriz módulos
# marca con 🔧 las cuentas que tienen una. Abiertas = etapas 0 a 4 y «Detenida». Van en la llave
# "implementaciones" de deals-mx.json.
ETAPAS_IMPL_ABIERTAS = ("0.", "1.", "2.", "3.", "4.", "Detenida")
# implementación terminada con éxito (la cuenta ya quedó implementada): 5. Finalizada Conforme / 6. Finalizada sin
# capacitación. Abandono, Solicitud Rechazada y «Finalizado por no show / sin uso de plataforma» NO cuentan como éxito.
ETAPAS_IMPL_EXITO = ("5.", "6.")
CRITERIO_IMPLEMENTACIONES = (
    "((Pa_s:equals:México)and((Etapa_Implementaci_n:equals:0. Sin Asignar)"
    "or(Etapa_Implementaci_n:equals:1. En Traspaso)or(Etapa_Implementaci_n:equals:2. En Planificación)"
    "or(Etapa_Implementaci_n:equals:3. En Ejecución)or(Etapa_Implementaci_n:starts_with:4.)"
    "or(Etapa_Implementaci_n:equals:Detenida)))"
)
CAMPOS_IMPLEMENTACIONES = ("id,Name,Cliente,Pa_s,Etapa_Implementaci_n,Jefe_de_Proyectos,Fecha_Fin_Implementaci_n,"
                           "Sem_foro_Implementaci_n,Modified_Time")


def forma_implementacion(r):
    cli = r.get("Cliente") or {}
    return {
        "id": str(r.get("id", "")),
        "nombre": (r.get("Name") or "").strip(),
        "cuenta": (cli.get("name") or "").strip(),
        "cuenta_id": str(cli.get("id", "")),
        "etapa": (r.get("Etapa_Implementaci_n") or "").strip(),
        "jp": r.get("Jefe_de_Proyectos") or "",
        "fecha_fin": r.get("Fecha_Fin_Implementaci_n"),
        "semaforo": r.get("Sem_foro_Implementaci_n") or "",
        "modificado": r.get("Modified_Time"),
    }


TOTAL_MIN, TOTAL_MAX = 150, 1200   # rango sano — hoy son ~429 deals
DELTA_MAX = 0.25                   # 25% de variación de un corrida a otra
SOLAPAMIENTO_MIN = 0.70            # 70% de los IDs deben repetirse

VERDE, ROJO, AMARILLO, GRIS, NEGRITA, FIN_COLOR = (
    "\033[32m", "\033[31m", "\033[33m", "\033[90m", "\033[1m", "\033[0m"
) if sys.stdout.isatty() else ("", "", "", "", "", "")


def ok(msg):    print(f"  {VERDE}✓{FIN_COLOR} {msg}")
def aviso(msg): print(f"  {AMARILLO}⚠{FIN_COLOR}  {msg}")
def dato(msg):  print(f"    {GRIS}{msg}{FIN_COLOR}")
def titulo(msg):print(f"\n{NEGRITA}{msg}{FIN_COLOR}")


def morir(msg, sugerencia=None):
    print(f"\n{ROJO}✗ {msg}{FIN_COLOR}")
    if sugerencia:
        print(f"  {sugerencia}")
    sys.exit(1)


# ---------------------------------------------------------------- lectura y forma

def leer_crudos(path):
    try:
        crudos = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        morir(f"{path} no es JSON válido: {e}")
    if not isinstance(crudos, list):
        morir(f"{path} debería ser una lista de deals, no {type(crudos).__name__}.",
              "¿Se pasó por error la respuesta completa de searchRecords en vez de solo la lista `data`?")
    if not crudos:
        morir(f"{path} está vacío — no hay deals que publicar.")
    return crudos


def dar_forma(r):
    cuenta = r.get("Account_Name") or {}
    owner = r.get("Owner") or {}
    return {
        "id": str(r.get("id", "")),
        "trato": (r.get("Deal_Name") or "").strip(),
        "cuenta": (cuenta.get("name") or "").strip(),
        "cuenta_id": str(cuenta.get("id", "")),
        "kam": (r.get("KAM") or "").strip(),
        "correo_kam": r.get("Correo_KAM") or "",
        "etapa": (r.get("Stage") or "").strip(),
        "cerrado": (r.get("Stage") or "").strip() in ETAPAS_CERRADAS,
        "producto": (r.get("Producto_Soluci_n") or "").strip(),
        "valor": r.get("Valor_del_trato_Global"),
        "owner": (owner.get("name") or "").strip(),
        "creado": r.get("Created_Time"),
        "modificado": r.get("Modified_Time"),
        # para la pestaña KAMs: tipo de trato (cross / up), mes en que se debería cerrar, moneda,
        # usuarios y precio por usuario
        "tipo": (r.get("Tipo_Trato") or "").strip(),
        "mes_cierre": r.get("Mes_cierre_Cross_UP"),
        "moneda": r.get("Monda_del_trato") or "",
        "usuarios": r.get("N_Empleados_que_marcan"),
        "precio_usuario": r.get("Valor_por_usuario_Global"),
        # sección «Deals perdidos» (Matriz módulos y KAMs): razón y fecha en que pasó a Cierre Perdido
        "razon_perdida": r.get("Raz_n_de_P_rdida") or "",
        "razon_perdida_otro": (r.get("Explicaci_n_Raz_n_P_rdida_Otro") or "").strip(),
        "fecha_perdido": r.get("Fecha_paso_a_Cierre_Perdido"),
        # métricas de cierre (pestaña KAMs): fecha en que el deal pasó a 8. Facturando
        "fecha_facturando": r.get("Fecha_paso_a_Facturando"),
    }


def orden_etapa(etapa):
    try:
        return ORDEN_ETAPAS.index(etapa)
    except ValueError:
        return len(ORDEN_ETAPAS)  # etapas desconocidas al final, no rompen el sort


# ---------------------------------------------------------------- validación

def validar(crudos):
    titulo("Validando deals de Zoho")

    dueños = {}
    territorios = {}
    kams = {}
    for r in crudos:
        o = (r.get("Owner") or {}).get("name") or "(sin owner)"
        dueños[o] = dueños.get(o, 0) + 1
        t = r.get("Territorio") or "(sin territorio)"
        territorios[t] = territorios.get(t, 0) + 1
        k = (r.get("KAM") or "").strip() or "(sin KAM)"
        kams[k] = kams.get(k, 0) + 1

    # Comercial a veces crea el deal de un cliente KAM a su nombre (p. ej.
    # Planificador Inteligente DOMUS, de Adriana Delgado con KAM Karla). Manda
    # el campo KAM: esos deals entran igual, solo se informan.
    ajenos = {o: n for o, n in dueños.items() if o != KAM_OWNER_NOMBRE}
    ok(f"{len(crudos)} deals, {dueños.get(KAM_OWNER_NOMBRE, 0)} con Owner = {KAM_OWNER_NOMBRE}")
    if ajenos:
        detalle = ", ".join(f"{o}: {n}" for o, n in sorted(ajenos.items(), key=lambda x: -x[1])[:5])
        aviso(f"con KAM asignado pero otro Owner: {detalle}")

    ajenos_t = {t: n for t, n in territorios.items() if t != TERRITORIO_ESPERADO}
    if ajenos_t:
        detalle = ", ".join(f"{t}: {n}" for t, n in sorted(ajenos_t.items(), key=lambda x: -x[1])[:5])
        morir(f"Hay deals fuera de {TERRITORIO_ESPERADO} ({detalle}).")
    ok(f"todos con Territorio = {TERRITORIO_ESPERADO}")

    ajenos_k = {k: n for k, n in kams.items() if k not in KAMS_VALIDOS}
    if ajenos_k:
        detalle = ", ".join(f"{k}: {n}" for k, n in sorted(ajenos_k.items(), key=lambda x: -x[1])[:5])
        morir(f"Hay deals con KAM fuera de {KAMS_VALIDOS} ({detalle}).",
              "Puede ser un deal reasignado en Zoho, o un problema de codificación del nombre.")
    for k in KAMS_VALIDOS:
        ok(f"{kams.get(k, 0)} deals de {k}")

    if not (TOTAL_MIN <= len(crudos) <= TOTAL_MAX):
        morir(f"{len(crudos)} deals está fuera del rango esperado ({TOTAL_MIN}–{TOTAL_MAX}).",
              "O el fetch quedó incompleto (revisa la paginación), o el pipeline cambió muchísimo.")

    ids = {str(r.get("id", "")) for r in crudos if r.get("id")}
    if len(ids) != len(crudos):
        aviso(f"{len(crudos) - len(ids)} deals duplicados o sin id — se van a colapsar por id")
    return ids


def _norm(t):
    return re.sub(r"[^a-z0-9]+", " ", unicodedata.normalize("NFKD", t or "").encode("ascii", "ignore").decode().lower()).strip()


def cuentas_cartera():
    """Ids de cuenta de Zoho (links de la columna Zoho) y textos normalizados de cartera.xlsx.
    Solo librería estándar: lee los textos compartidos del .xlsx (el repo no instala openpyxl)."""
    xlsx = Path(__file__).resolve().parent.parent / "cartera.xlsx"
    if not xlsx.exists():
        return None, None
    with zipfile.ZipFile(xlsx) as z:
        xml = z.read("xl/sharedStrings.xml").decode("utf-8", "ignore")
    textos = [html.unescape(t) for t in re.findall(r"<t[^>]*>([^<]*)</t>", xml)]
    ids = set(re.findall(r"Accounts/(\d+)", " ".join(textos)))
    return ids, {_norm(t) for t in textos if t.strip()}


def validar_comercial(crudos):
    titulo("Validando deals de módulos de comercial")
    # a veces Zoho devuelve «México» con caracteres rotos («M��xico»): se normaliza antes de validar
    for r in crudos:
        t = r.get("Territorio") or ""
        if t != TERRITORIO_ESPERADO and re.fullmatch(r"M\W{1,3}xico", t):
            r["Territorio"] = TERRITORIO_ESPERADO
    malos = [r for r in crudos
             if (r.get("Owner") or {}).get("id") == KAM_OWNER_ID
             or (r.get("Territorio") or "") != TERRITORIO_ESPERADO
             or (r.get("Stage") or "").strip() in ("Cierre Perdido", "Facturación congelada")]
    if malos:
        morir(f"{len(malos)} deals de --comercial no cumplen el criterio (dueño KAM México, otro territorio, perdido o congelado).",
              "Revisa que se haya usado CRITERIO_COMERCIAL de este script.")
    ids_cartera, nombres_cartera = cuentas_cartera()
    if ids_cartera is None:
        aviso("No está cartera.xlsx: solo se publican los vendidos (7 / 8) de comercial")
    vistos, out, fuera = set(), [], 0
    for r in crudos:
        d = dar_forma(r)
        if d["id"] in vistos:
            continue
        vistos.add(d["id"])
        # abiertos: solo de cuentas que están en la cartera (por id de Zoho o por nombre)
        if d["etapa"] not in ETAPAS_VENDIDO and not (
                ids_cartera is not None and (d["cuenta_id"] in ids_cartera or _norm(d["cuenta"]) in nombres_cartera)):
            fuera += 1
            continue
        out.append(d)
    out.sort(key=lambda d: (d["cuenta"].lower(), d["producto"]))
    n_ab = sum(d["etapa"] not in ETAPAS_VENDIDO for d in out)
    ok(f"{len(out) - n_ab} deals de módulos vendidos por comercial + {n_ab} abiertos en cuentas de la cartera")
    if fuera:
        dato(f"{fuera} abiertos de comercial fuera de la cartera (no se publican)")
    return out


def comparar(deals, ids_nuevos, vigente_path):
    """Diff contra el pipeline publicado. Devuelve False si es idéntico."""
    if not vigente_path.exists():
        aviso("No hay deals-mx.json previo con el cual comparar — se publica sin diff")
        return True

    anterior = json.loads(vigente_path.read_text(encoding="utf-8"))
    previos = {d["id"]: d for d in anterior.get("deals", [])}
    ids_previos = set(previos)

    titulo("Comparando contra el pipeline publicado")

    solape = len(ids_nuevos & ids_previos) / max(len(ids_previos), 1)
    if solape < SOLAPAMIENTO_MIN:
        morir(f"Solo {solape:.0%} de los deals coinciden con lo publicado.",
              "No parece el mismo pipeline — revisa el criterio de búsqueda. Si es real, corre con --forzar.")
    ok(f"{solape:.0%} de los deals coinciden con lo publicado")

    delta = (len(deals) - len(previos)) / max(len(previos), 1)
    if abs(delta) > DELTA_MAX:
        morir(f"El total de deals cambió {delta:+.0%} ({len(previos)} → {len(deals)}).",
              "Es mucho para una corrida. Si el cambio es real, corre de nuevo con --forzar.")
    ok(f"{len(previos)} → {len(deals)} deals ({len(deals) - len(previos):+d})")

    actuales = {d["id"]: d for d in deals}
    if actuales == previos:
        aviso("El pipeline es idéntico al publicado (mismos deals, mismas etapas)")
        return False

    nuevos = ids_nuevos - ids_previos
    cerrados_o_movidos = ids_previos - ids_nuevos
    if nuevos:
        nombres = sorted(actuales[i]["trato"] or actuales[i]["cuenta"] for i in nuevos)
        dato(f"nuevos ({len(nuevos)}): " + ", ".join(nombres[:6]) + (" …" if len(nuevos) > 6 else ""))
    if cerrados_o_movidos:
        nombres = sorted(previos[i]["trato"] or previos[i]["cuenta"] for i in cerrados_o_movidos)
        dato(f"salieron del pipeline ({len(cerrados_o_movidos)}): "
             + ", ".join(nombres[:6]) + (" …" if len(cerrados_o_movidos) > 6 else ""))

    cambios_etapa = [
        (previos[i]["trato"] or previos[i]["cuenta"], previos[i]["etapa"], actuales[i]["etapa"])
        for i in (ids_nuevos & ids_previos)
        if previos[i]["etapa"] != actuales[i]["etapa"]
    ]
    if cambios_etapa:
        dato(f"cambiaron de etapa ({len(cambios_etapa)}):")
        for nombre, antes, ahora in cambios_etapa[:10]:
            dato(f"  {nombre}: {antes} → {ahora}")
        if len(cambios_etapa) > 10:
            dato(f"  … {len(cambios_etapa) - 10} más")

    def por_etapa(rs):
        c = {}
        for r in rs.values():
            c[r["etapa"]] = c.get(r["etapa"], 0) + 1
        return c
    antes, ahora = por_etapa(previos), por_etapa(actuales)
    print()
    for etapa in sorted(set(antes) | set(ahora), key=orden_etapa):
        a, b = antes.get(etapa, 0), ahora.get(etapa, 0)
        d = b - a
        marca = f"  ({'+' if d > 0 else ''}{d})" if d else ""
        dato(f"{etapa:<40} {a:>4} → {b:>4}{marca}")
    return True


# ---------------------------------------------------------------- publicación

def git(*args, check=True):
    r = subprocess.run(["git", "-C", str(REPO), *args], capture_output=True, text=True)
    if check and r.returncode != 0:
        morir(f"git {' '.join(args)} falló:\n{r.stderr.strip()}")
    return r.stdout.strip()


def publicar(payload, dry_run, push, forzar_commit_vacio=False):
    titulo("Publicando")
    if dry_run:
        dato(f"git add {DESTINO.name}")
        dato(f"git commit -m 'pipeline: sincroniza deals de Zoho'")
        dato("git push origin main" if push else "(sin push)")
        return

    DESTINO.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    ok(f"escrito {DESTINO.name}")

    git("add", "--", DESTINO.name)
    # estado.json: cuándo se sincronizó cada fuente (lo lee el tablero y lo muestra bajo el título)
    subprocess.run([sys.executable, "-I", str(REPO / "scripts" / "estado-datos.py")], check=False)
    git("add", "--", "estado.json")
    if not git("diff", "--cached", "--name-only") and not forzar_commit_vacio:
        morir("No hay nada que commitear — el archivo ya estaba así.")
    mensaje = f"pipeline: sincroniza deals de Zoho ({payload['total']} deals, {payload['generado'][:10]})"
    git("-c", "commit.gpgsign=false", "commit", "-m", mensaje)
    ok(f"commit: {git('log', '--oneline', '-1')}")
    if push:
        git("push", "origin", "main")
        ok("push a origin/main hecho")
        print(f"\n  El tablero se actualiza en ~1 min: "
              f"https://fdurancontreras4-ui.github.io/monitor-cartera-mx/")
    else:
        aviso("Sin push (--no-push). Cuando quieras: git push origin main")


# ---------------------------------------------------------------- main

def main():
    ap = argparse.ArgumentParser(description="Publica el pipeline de Zoho (Deals) en el Monitor de Cartera MX.")
    ap.add_argument("archivo", help="JSON con los deals crudos de Zoho (lista plana, todas las páginas combinadas)")
    ap.add_argument("--dry-run", action="store_true", help="valida y muestra el diff sin escribir ni commitear")
    ap.add_argument("--no-push", action="store_true", help="commitea pero no pushea")
    ap.add_argument("--comercial", metavar="JSON",
                    help="JSON con los deals crudos de CRITERIO_COMERCIAL (módulos vendidos por comercial). "
                         "Si no se pasa, se conservan los que ya había en deals-mx.json")
    ap.add_argument("--implementaciones", metavar="JSON",
                    help="JSON con las implementaciones crudas de CRITERIO_IMPLEMENTACIONES (Zoho, módulo Implementaciones). "
                         "Si no se pasa, se conservan las que ya había")
    ap.add_argument("--implementaciones-todas", metavar="JSON",
                    help="JSON con TODAS las implementaciones de México (cualquier etapa), para contar cuántas tiene "
                         "cada cuenta: con 1 sola (la abierta) es cliente nuevo. Si no se pasa, se conserva el conteo previo")
    ap.add_argument("--eventos", metavar="JSON",
                    help="JSON con los pares evento–deal (lista de {evento_id, evento, deal_id, deal_name}), sacados del módulo "
                         "Eventos de Zoho (related list Deals45). `searchRecords` NO devuelve el campo Eventos_asociados, por eso va "
                         "aparte. Si no se pasa, cada deal conserva los eventos que ya tenía en deals-mx.json")
    ap.add_argument("--forzar", action="store_true", help="publica aunque el solape/delta con lo previo sea sospechoso")
    args = ap.parse_args()

    origen = Path(args.archivo).expanduser()
    if not origen.exists():
        morir(f"No existe el archivo {origen}")

    crudos = leer_crudos(origen)

    if args.forzar:
        global TOTAL_MIN, TOTAL_MAX, SOLAPAMIENTO_MIN, DELTA_MAX
        TOTAL_MIN, TOTAL_MAX, SOLAPAMIENTO_MIN, DELTA_MAX = 1, 10**9, 0.0, 10**9

    ids = validar(crudos)
    deals = [dar_forma(r) for r in crudos]
    deals.sort(key=lambda d: (d["kam"], orden_etapa(d["etapa"]), -(d["valor"] or 0)))

    distinto = comparar(deals, ids, DESTINO)
    previo = {}
    if DESTINO.exists():
        try:
            previo = json.loads(DESTINO.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            previo = {}
    # eventos asociados a cada deal (campo Eventos_asociados de Zoho): vienen de --eventos o, si no, se conservan
    if args.eventos:
        pares = json.loads(Path(args.eventos).expanduser().read_text(encoding="utf-8"))
        por_deal = {}
        for x in pares:
            nombre = (x.get("evento") or "").strip()
            if nombre and nombre not in por_deal.setdefault(str(x.get("deal_id")), []):
                por_deal[str(x.get("deal_id"))].append(nombre)
        for d in deals:
            d["eventos"] = sorted(por_deal.get(d["id"], []))
        con = sum(1 for d in deals if d["eventos"])
        ok(f"{con} deals con evento asociado · {len({e for d in deals for e in d['eventos']})} eventos distintos")
        distinto = distinto or [d.get("eventos") for d in deals] != [d.get("eventos") for d in previo.get("deals", [])]
    else:
        ev_previo = {str(d.get("id")): d.get("eventos") or [] for d in previo.get("deals", [])}
        for d in deals:
            d["eventos"] = ev_previo.get(d["id"], [])
        if any(ev_previo.values()):
            aviso("Sin --eventos: cada deal conserva los eventos que ya tenía (los deals nuevos quedan sin evento).")
    if args.comercial:
        comercial = validar_comercial(leer_crudos(Path(args.comercial).expanduser()))
        distinto = distinto or comercial != previo.get("comercial")
    else:
        comercial = previo.get("comercial") or []
        if comercial:
            aviso(f"Sin --comercial: se conservan los {len(comercial)} deals de comercial que ya estaban.")
    # Un deal con KAM asignado ya va en el pipeline del KAM; no se repite como comercial.
    comercial = [c for c in comercial if str(c.get("id")) not in ids]
    if args.implementaciones:
        crudas = leer_crudos(Path(args.implementaciones).expanduser())
        impl = [forma_implementacion(r) for r in crudas
                if (r.get("Pa_s") in (None, TERRITORIO_ESPERADO))
                and (r.get("Etapa_Implementaci_n") or "").startswith(ETAPAS_IMPL_ABIERTAS)]
        ok(f"{len(impl)} implementaciones abiertas en México")
        distinto = distinto or impl != previo.get("implementaciones")
    else:
        impl = previo.get("implementaciones") or []
    if args.implementaciones_todas:
        todas = json.loads(Path(args.implementaciones_todas).expanduser().read_text(encoding="utf-8"))
        conteo, resumen = {}, {}
        for r in {str(r.get("id")): r for r in todas}.values():
            cid = str(r.get("cuenta_id") or ((r.get("Cliente") or {}).get("id")) or "")
            if cid:
                conteo[cid] = conteo.get(cid, 0) + 1
                et = (r.get("Etapa_Implementaci_n") or r.get("etapa") or "").strip()
                t = resumen.setdefault(cid, [0, 0, 0])   # [total, abiertas, finalizadas con éxito]
                t[0] += 1
                if et.startswith(ETAPAS_IMPL_ABIERTAS):
                    t[1] += 1
                elif et.startswith(ETAPAS_IMPL_EXITO):
                    t[2] += 1
        n_impl = sum(1 for t in resumen.values() if t[1] and not t[2])
        ok(f"{sum(conteo.values())} implementaciones históricas en {len(conteo)} cuentas · "
           f"{n_impl} cuentas implementando (abierta y ninguna finalizada antes)")
        distinto = distinto or conteo != previo.get("implementaciones_por_cuenta") \
            or resumen != previo.get("implementaciones_resumen")
    else:
        conteo = previo.get("implementaciones_por_cuenta") or {}
        resumen = previo.get("implementaciones_resumen") or {}
    if not distinto and not args.forzar:
        morir("El pipeline no cambió desde la última publicación — no hay nada que subir.",
              "Si de verdad quieres forzar la publicación, corre de nuevo con --forzar.")

    ahora = dt.datetime.now().astimezone().isoformat(timespec="seconds")
    payload = {
        "generado": ahora,
        "fuente": "Zoho CRM · Deals",
        "propietario": KAM_OWNER_NOMBRE,
        "territorio": TERRITORIO_ESPERADO,
        "kams": KAMS_VALIDOS,
        "total": len(deals),
        "deals": deals,
        "comercial": comercial,
        "implementaciones": impl,
        # {id de cuenta Zoho: n.º de implementaciones en toda su historia} — 1 = cliente nuevo
        "implementaciones_por_cuenta": conteo,
        # {id de cuenta Zoho: [total, abiertas, finalizadas con éxito]} — «implementando» = abiertas > 0 y
        # ninguna finalizada con éxito (las anteriores, si hay, fueron abandono / rechazo / no show)
        "implementaciones_resumen": resumen,
    }

    publicar(payload, args.dry_run, push=not args.no_push, forzar_commit_vacio=args.forzar)


if __name__ == "__main__":
    main()
