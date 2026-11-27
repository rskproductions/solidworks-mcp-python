#!/usr/bin/env python
"""
Registra (o corrige) el servidor "solidworks" en la configuracion de Claude
Desktop usando ESTE interprete de Python:

    "solidworks": {"command": "<este python.exe>", "args": ["-m", "solidworks_mcp"]}

Ejecutalo con el mismo Python en el que hiciste `pip install -e .`:

    & "C:\\ruta\\a\\python.exe" tools\\configure_claude_desktop.py

Hace copia de seguridad (claude_desktop_config.json.bak-AAAAMMDD-HHMMSS) y
conserva el resto de servidores y opciones. Despues hay que cerrar Claude
Desktop del todo y volver a abrirlo.
"""

import datetime
import json
import os
import shutil
import sys


def candidatos():
    """Rutas posibles del archivo de configuracion de Claude Desktop en Windows:
    la clasica (%APPDATA%) y la de la version de Microsoft Store (MSIX), que
    redirige APPDATA a %LOCALAPPDATA%\\Packages\\Claude_*\\LocalCache\\Roaming."""
    out = []
    appdata = os.environ.get("APPDATA", "")
    if appdata:
        out.append(os.path.join(appdata, "Claude", "claude_desktop_config.json"))
    pk = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Packages")
    if os.path.isdir(pk):
        for d in os.listdir(pk):
            if d.lower().startswith("claude"):
                out.append(os.path.join(pk, d, "LocalCache", "Roaming", "Claude",
                                        "claude_desktop_config.json"))
    return out


def leer(ruta):
    """{} si no existe o esta vacio; utf-8-sig tolera el BOM del Bloc de notas."""
    if not os.path.exists(ruta):
        return None
    txt = open(ruta, encoding="utf-8-sig").read().strip()
    return json.loads(txt) if txt else {}


def ultima_copia_util(ruta):
    """(ruta, cfg) de la copia de seguridad mas reciente que tenga algo mas que
    mcpServers (las .bak-* que dejan este script y las ediciones anteriores)."""
    d, base = os.path.dirname(ruta), os.path.basename(ruta)
    if not os.path.isdir(d):
        return None
    copias = [os.path.join(d, f) for f in os.listdir(d) if f.startswith(base + ".bak")]
    for c in sorted(copias, key=os.path.getmtime, reverse=True):
        try:
            cfg = leer(c)
        except ValueError:
            continue
        if cfg and [k for k in cfg if k != "mcpServers"]:
            return c, cfg
    return None


def escribir(ruta, cfg):
    if os.path.exists(ruta):
        copia = ruta + ".bak-" + datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
        shutil.copy2(ruta, copia)
        print("  copia de seguridad:", copia)
    servidores = cfg.setdefault("mcpServers", {})
    antes = servidores.get("solidworks")
    servidores["solidworks"] = {"command": sys.executable, "args": ["-m", "solidworks_mcp"]}
    with open(ruta, "w", encoding="utf-8") as fh:
        json.dump(cfg, fh, indent=2, ensure_ascii=False)
    print("  antes:", json.dumps(antes, ensure_ascii=False))
    print("  ahora:", json.dumps(servidores["solidworks"], ensure_ascii=False))


def main():
    try:
        import solidworks_mcp  # noqa: F401
    except ImportError:
        sys.exit("Este Python no tiene solidworks_mcp instalado. Ejecuta antes:\n"
                 "  \"%s\" -m pip install -e ." % sys.executable)

    rutas = candidatos()
    existentes = [r for r in rutas if os.path.exists(r)]
    for r in rutas:
        try:
            cfg = leer(r)
        except ValueError as exc:
            print("NO TOCADO (JSON invalido, revisalo a mano):", r, "->", exc)
            continue
        estado = "no existe" if cfg is None else ("vacio" if not cfg else "%d claves" % len(cfg))
        print("%s  [%s]" % (r, estado))
    # Se escribe en todos los que existen; si no existe ninguno, en la de Store
    # si esta instalada (ultima candidata), si no en la clasica.
    destino = existentes or [rutas[-1]]
    for r in destino:
        try:
            cfg = leer(r) or {}
        except ValueError:
            continue
        if not [k for k in cfg if k != "mcpServers"]:
            base = ultima_copia_util(r)
            if base:
                print("El archivo solo tiene (o no tiene) mcpServers: se recupera el resto de")
                print("  la configuracion de", base[0])
                for k, v in base[1].items():
                    cfg.setdefault(k, v)
                for k, v in base[1].get("mcpServers", {}).items():
                    cfg.setdefault("mcpServers", {}).setdefault(k, v)
        os.makedirs(os.path.dirname(r), exist_ok=True)
        print("Escribiendo", r)
        escribir(r, cfg)
    print("Cierra Claude Desktop del todo (tambien el icono de la bandeja) y vuelve a abrirlo.")


if __name__ == "__main__":
    main()
