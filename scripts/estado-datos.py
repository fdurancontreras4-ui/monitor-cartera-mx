#!/usr/bin/env python3
"""
Escribe estado.json: cuándo se actualizó por última vez cada fuente del tablero.

El tablero (index.html) lo lee en cada carga y muestra la antigüedad de cada
dato, para que se note cuando algo quedó congelado en vez de verse al día.

Todo se deriva de git y de los propios archivos, así que se puede regenerar en
cualquier momento sin depender de que los otros scripts lo hayan escrito bien:

    python3 scripts/estado-datos.py            # escribe estado.json
    python3 scripts/estado-datos.py --mostrar  # solo lo imprime

Lo llaman copiar-cartera.sh y subir-deals-zoho.py al final de cada publicación.
Solo usa la librería estándar de Python 3.
"""

import argparse
import datetime as dt
import json
import pathlib
import re
import subprocess
import sys

REPO = pathlib.Path(__file__).resolve().parent.parent
ORIGEN_EXCEL = (pathlib.Path.home() / "Library/CloudStorage/OneDrive-VictoriaS.A"
                / "PostVenta/Cuentas Postventa.xlsx")


def git(*args):
    try:
        r = subprocess.run(["git", "-C", str(REPO), *args],
                           capture_output=True, text=True, timeout=20)
        return r.stdout.strip() if r.returncode == 0 else ""
    except Exception:
        return ""


def ultimo_commit(archivo):
    """(fecha ISO, asunto) del último commit que tocó el archivo."""
    out = git("log", "-1", "--format=%cI%x00%s", "--", archivo)
    if not out or "\x00" not in out:
        return None, ""
    fecha, asunto = out.split("\x00", 1)
    return fecha, asunto


def fecha_guardado_desde_asunto(asunto):
    """copiar-cartera.sh deja «(guardado 2026-12-18 11:48)» en el mensaje."""
    m = re.search(r"guardado (\d{4}-\d{2}-\d{2}) (\d{2}:\d{2})", asunto or "")
    if not m:
        return None
    try:
        local = dt.datetime.strptime(f"{m.group(1)} {m.group(2)}", "%Y-%m-%d %H:%M")
        return local.astimezone().isoformat(timespec="seconds")
    except ValueError:
        return None


def leer_deals(ruta):
    """(total, generado): el propio deals-mx.json declara cuándo se armó desde Zoho."""
    try:
        datos = json.loads(ruta.read_text(encoding="utf-8"))
    except Exception:
        return None, None
    if not isinstance(datos, dict):
        return None, None
    return datos.get("total"), datos.get("generado")


def construir():
    ahora = dt.datetime.now().astimezone()
    estado = {"generado": ahora.isoformat(timespec="seconds")}

    # ---- cartera ----
    xlsx = REPO / "cartera.xlsx"
    pub, asunto = ultimo_commit("cartera.xlsx")
    cartera = {
        "archivo": "cartera.xlsx",
        "publicado": pub,
        "origen_guardado": fecha_guardado_desde_asunto(asunto),
        "bytes": xlsx.stat().st_size if xlsx.exists() else None,
    }
    estado["cartera"] = cartera

    # ---- deals ----
    dj = REPO / "deals-mx.json"
    total, generado = leer_deals(dj) if dj.exists() else (None, None)
    estado["deals"] = {
        "archivo": "deals-mx.json",
        "sincronizado": generado,
        "total": total,
    }

    # ---- salud (el archivo vigente que declara salud_semanas.json) ----
    try:
        sem = json.loads((REPO / "salud_semanas.json").read_text(encoding="utf-8"))
        vigente = sem.get("vigente") if isinstance(sem, dict) else None
        pub_s, _ = ultimo_commit(vigente) if vigente else (None, "")
        estado["salud"] = {
            "archivo": vigente,
            "publicado": pub_s,
        }
    except Exception:
        pass

    return estado


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--mostrar", action="store_true", help="imprime sin escribir")
    args = ap.parse_args()

    estado = construir()
    texto = json.dumps(estado, ensure_ascii=False, indent=2) + "\n"
    if args.mostrar:
        print(texto, end="")
        return 0
    destino = REPO / "estado.json"
    try:
        previo = json.loads(destino.read_text(encoding="utf-8"))
        previo.pop("generado", None)
        nuevo = {k: v for k, v in estado.items() if k != "generado"}
        if previo == nuevo:
            print("  ✓ estado.json ya estaba al día")
            return 0
    except Exception:
        pass
    destino.write_text(texto, encoding="utf-8")
    c, d = estado.get("cartera", {}), estado.get("deals", {})
    print(f"  ✓ estado.json · cartera publicada {c.get('publicado')}"
          f" · deals {d.get('total')}, sincronizados {d.get('sincronizado')}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
