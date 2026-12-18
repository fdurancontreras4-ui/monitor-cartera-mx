#!/usr/bin/env python3
"""
Mantiene el tablero de GitHub Pages al día solo: cada pocos minutos mira el Excel
«Cuentas Postventa» de OneDrive y, si lo guardaste, lo sube al repo (commit + push
de cartera.xlsx). GitHub Pages republica el tablero en ~1 minuto.

    python3 scripts/auto-cartera.py configurar      # una vez: lo deja corriendo (cada 10 min)
    python3 scripts/auto-cartera.py configurar --cada 5 --con-deals
    python3 scripts/auto-cartera.py estado          # qué hay en el Excel, en el repo y en GitHub
    python3 scripts/auto-cartera.py pasada          # una revisión a mano (es lo que corre launchd)
    python3 scripts/auto-cartera.py desinstalar     # lo apaga

Quién hace qué: launchd abre cada X minutos una mini app (~/Applications/Actualizar
Cartera.app) y esa app corre la pasada. El rodeo es necesario porque macOS no deja
que un proceso en segundo plano lea la carpeta de OneDrive, pero sí deja que una app
pida ese permiso una sola vez («“Actualizar Cartera” quiere acceder a archivos de
OneDrive» → Permitir). Es el mismo truco de sincronizar-cartera-mac.py.

El trabajo pesado lo hace scripts/copiar-cartera.sh, que valida el Excel antes de
pisar nada y hace commit SOLO de cartera.xlsx. El Excel de OneDrive solo se lee.
Con --con-deals, además refresca los deals de Zoho (scripts/subir-deals-zoho.py).

Necesita la Mac prendida y la sesión abierta. Log: ~/Library/Logs/monitor-cartera-auto.log
Solo usa la librería estándar de Python 3.
"""

import datetime as dt
import json
import os
import plistlib
import subprocess
import sys
from pathlib import Path

ETIQUETA = "com.geovictoria.monitor-cartera-auto"
REPO = Path(__file__).resolve().parent.parent
CONFIG = Path.home() / ".config" / "monitor-cartera" / "auto.json"
PLIST = Path.home() / "Library" / "LaunchAgents" / f"{ETIQUETA}.plist"
LOG = Path.home() / "Library" / "Logs" / "monitor-cartera-auto.log"
APP = Path.home() / "Applications" / "Actualizar Cartera.app"
ORIGEN = Path.home() / "Library" / "CloudStorage" / "OneDrive-VictoriaS.A" / "PostVenta" / "Cuentas Postventa.xlsx"


def log(msg):
    linea = f"{dt.datetime.now():%Y-%m-%d %H:%M:%S} {msg}"
    print(linea, flush=True)
    try:
        LOG.parent.mkdir(parents=True, exist_ok=True)
        if LOG.exists() and LOG.stat().st_size > 512 * 1024:   # que no crezca sin fin
            viejo = LOG.read_text(encoding="utf-8", errors="replace")[-200_000:]
            LOG.write_text(viejo, encoding="utf-8")
        with LOG.open("a", encoding="utf-8") as f:
            f.write(linea + "\n")
    except Exception:
        pass


def leer_config():
    try:
        return json.loads(CONFIG.read_text(encoding="utf-8"))
    except Exception:
        return {"cada": 600, "deals": False}


def corre(cmd, titulo):
    """Corre un comando del repo y manda su salida al log. Devuelve True si terminó bien."""
    r = subprocess.run(cmd, cwd=str(REPO), capture_output=True, text=True)
    for linea in (r.stdout + r.stderr).splitlines():
        if linea.strip():
            log(f"  {linea.rstrip()}")
    if r.returncode != 0:
        log(f"✗ {titulo} falló (código {r.returncode})")
    return r.returncode == 0


def pasada():
    cfg = leer_config()
    if not ORIGEN.exists():
        log(f"✗ no encuentro el Excel en OneDrive ({ORIGEN}). ¿OneDrive sincronizando?")
        return 1
    log(f"revisando el Excel (guardado {dt.datetime.fromtimestamp(ORIGEN.stat().st_mtime):%Y-%m-%d %H:%M})")
    ok = corre(["bash", str(REPO / "scripts" / "copiar-cartera.sh")], "copiar-cartera.sh")
    if cfg.get("deals"):
        deals = REPO / "scripts" / "subir-deals-zoho.py"
        if deals.exists():
            log("refrescando deals de Zoho")
            ok = corre([sys.executable, str(deals)], "subir-deals-zoho.py") and ok
    return 0 if ok else 1


def estado():
    cfg = leer_config()
    print(f"Excel en OneDrive : ", end="")
    if ORIGEN.exists():
        st = ORIGEN.stat()
        print(f"{st.st_size:,} bytes · guardado {dt.datetime.fromtimestamp(st.st_mtime):%Y-%m-%d %H:%M}")
    else:
        print("no está (¿OneDrive sincronizando?)")
    pendiente = subprocess.run(["bash", str(REPO / "scripts" / "copiar-cartera.sh"), "--dry-run"],
                               cwd=str(REPO), capture_output=True, text=True)
    print("Respecto al repo  :", (pendiente.stdout + pendiente.stderr).strip().splitlines()[-1].strip() if pendiente.stdout or pendiente.stderr else "?")
    ult = subprocess.run(["git", "log", "-1", "--format=%ad · %s", "--date=format:%Y-%m-%d %H:%M", "--", "cartera.xlsx"],
                         cwd=str(REPO), capture_output=True, text=True).stdout.strip()
    print("Último commit     :", ult or "(ninguno)")
    cargado = subprocess.run(["launchctl", "list", ETIQUETA], capture_output=True, text=True).returncode == 0
    print("Automático        :", f"sí, cada {cfg.get('cada', 600)//60} min" + (" (con deals)" if cfg.get("deals") else "") if cargado else "no (apagado)")
    if LOG.exists():
        print(f"\nÚltimas líneas del log ({LOG}):")
        for linea in LOG.read_text(encoding='utf-8', errors='replace').splitlines()[-6:]:
            print("  " + linea)


def crear_app():
    """Mini app de AppleScript que corre la pasada; launchd la abre para que el permiso de OneDrive sea suyo."""
    comando = f"{sys.executable} {Path(__file__).resolve()} pasada"
    subprocess.run(["rm", "-rf", str(APP)], check=True)
    APP.parent.mkdir(parents=True, exist_ok=True)
    subprocess.run(["osacompile", "-o", str(APP), "-e", f"do shell script {json.dumps(comando)}"], check=True)
    info = APP / "Contents" / "Info.plist"
    with info.open("rb") as f:
        datos = plistlib.load(f)
    datos["LSUIElement"] = True            # sin ícono en el Dock en cada pasada
    datos["CFBundleIdentifier"] = "com.geovictoria.actualizar-cartera"
    with info.open("wb") as f:
        plistlib.dump(datos, f)
    subprocess.run(["codesign", "--force", "--deep", "-s", "-", str(APP)], check=True, capture_output=True)
    print(f"✓ app creada en {APP}")


def configurar(minutos, con_deals):
    if not ORIGEN.exists():
        sys.exit(f"✗ No encuentro {ORIGEN}\n  Abre OneDrive y asegúrate de que la carpeta PostVenta esté sincronizada.")
    CONFIG.parent.mkdir(parents=True, exist_ok=True)
    CONFIG.write_text(json.dumps({"cada": minutos * 60, "deals": con_deals}), encoding="utf-8")
    os.chmod(CONFIG, 0o600)
    print("✓ configuración guardada en", CONFIG)

    print("\nPrimera pasada a mano:")
    if pasada() != 0:
        sys.exit("✗ La primera pasada falló; mira el mensaje de arriba antes de dejarlo automático.")

    crear_app()
    plist = {
        "Label": ETIQUETA,
        "ProgramArguments": ["/usr/bin/open", "-g", "-j", str(APP)],
        "StartInterval": minutos * 60,
        "RunAtLoad": True,
    }
    PLIST.parent.mkdir(parents=True, exist_ok=True)
    subprocess.run(["launchctl", "unload", str(PLIST)], capture_output=True)
    with PLIST.open("wb") as f:
        plistlib.dump(plist, f)
    subprocess.run(["launchctl", "load", str(PLIST)], check=True)
    print(f"✓ queda revisando cada {minutos} minutos" + (" (cartera + deals)" if con_deals else " (cartera)"))
    print("  Si aparece «“Actualizar Cartera” quiere acceder a archivos de OneDrive», pulsa Permitir.")
    print("  Para ver cómo va:  python3 scripts/auto-cartera.py estado")


def desinstalar():
    subprocess.run(["launchctl", "unload", str(PLIST)], capture_output=True)
    PLIST.unlink(missing_ok=True)
    subprocess.run(["rm", "-rf", str(APP)])
    print("✓ apagado. Nada más cambia: el repo y el Excel quedan como están.")


if __name__ == "__main__":
    cmd = sys.argv[1] if len(sys.argv) > 1 else "estado"
    if cmd == "configurar":
        minutos = 10
        if "--cada" in sys.argv:
            minutos = max(1, int(sys.argv[sys.argv.index("--cada") + 1]))
        configurar(minutos, "--con-deals" in sys.argv)
    elif cmd == "pasada":
        sys.exit(pasada())
    elif cmd == "estado":
        estado()
    elif cmd == "desinstalar":
        desinstalar()
    else:
        sys.exit(__doc__)
