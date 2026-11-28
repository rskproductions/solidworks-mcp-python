#!/usr/bin/env python
"""
Bateria completa, de la instalacion al uso, contra SOLIDWORKS abierto:

  A  instalacion   pip install -e ., import, --probe (26 tools), scripts compilan
  B  datos         indice de la ayuda, volcado de la typelib, constantes
  C  protocolo MCP un servidor real por stdio llamando a LAS 26 herramientas
  D  selftest      scripts/selftest.py (lectura) y --build
  E  probetas      scripts/probetas.py (23 pasos verificados por volumen)

    python scripts\\test_all.py            todo
    python scripts\\test_all.py C E        solo esas fases

Cada fase corre en su propio proceso y de una en una: nunca hay dos clientes
COM hablando con SOLIDWORKS a la vez (eso lo tumba). No lances otras llamadas
al MCP mientras corre. Resultado: data/out/test_all.json.
"""

import json
import os
import queue
import subprocess
import sys
import threading
import time

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(REPO, "src"))
from solidworks_mcp.paths import DATA, INDEX_DB, OUT_DIR, SWCONST_JSON, TYPELIB_TXT  # noqa: E402

PY = sys.executable
T = os.path.join(OUT_DIR, "test_all")
os.makedirs(T, exist_ok=True)
RES = []
ODOMEKRON = os.path.join(os.path.dirname(REPO), "sw_mcp", "out", "odomekron", "OdomeKron.SLDASM")


def rec(fase, paso, ok, detalle="", t=None):
    RES.append({"fase": fase, "paso": paso, "ok": ok, "detalle": detalle, "s": t})
    marca = {True: "OK  ", False: "MAL ", None: "SALT"}[ok]
    linea = "%s [%s] %-38s %s%s" % (marca, fase, paso, " ".join(str(detalle).split())[:110],
                                     "" if t is None else "  (%.1f s)" % t)
    print(linea, flush=True)
    with open(os.path.join(OUT_DIR, "test_all_progreso.log"), "a", encoding="utf-8") as fh:
        fh.write(linea + "\n")       # se cierra en cada linea: legible desde fuera en vivo


def run(cmd, timeout=600):
    t0 = time.time()
    # stdin=DEVNULL: si este script lo lanza el servidor MCP, heredaria su
    # canal JSON-RPC y los hijos se quedarian colgados al arrancar.
    p = subprocess.run(cmd, cwd=REPO, capture_output=True, text=True, timeout=timeout,
                       stdin=subprocess.DEVNULL, creationflags=0x08000000, env=_env())
    return p, time.time() - t0


def _env():
    e = dict(os.environ)
    e.pop("PYTHONPATH", None)
    e["PYTHONIOENCODING"] = "utf-8"
    return e


# ---------------------------------------------------------------- A
def fase_a():
    p, t = run([PY, "-m", "pip", "install", "-e", ".", "--no-deps", "-q", "--no-warn-script-location"])
    rec("A", "pip install -e .", p.returncode == 0, (p.stderr or p.stdout).strip()[-100:], t)
    p, t = run([PY, "-c", "import solidworks_mcp,os;print(solidworks_mcp.__version__, os.path.dirname(solidworks_mcp.__file__))"])
    rec("A", "import solidworks_mcp", p.returncode == 0, p.stdout.strip() or p.stderr[-100:], t)
    p, t = run([PY, "-c", "import win32com.client, pythoncom; print('pywin32 ok')"])
    rec("A", "pywin32", p.returncode == 0, p.stdout.strip() or p.stderr[-100:], t)
    p, t = run([PY, "-m", "solidworks_mcp", "--probe"])
    try:
        n = len(json.loads(p.stdout)["tools"])
    except Exception:
        n = -1
    rec("A", "--probe", n == 26, "%d herramientas" % n, t)
    p, t = run([PY, "-m", "compileall", "-q", "src", "tools", "scripts"])
    rec("A", "compileall src/tools/scripts", p.returncode == 0, p.stdout[-100:], t)


# ---------------------------------------------------------------- B
def fase_b():
    for nombre, ruta, minimo in (("indice de la ayuda", INDEX_DB, 10e6),
                                 ("volcado typelib", TYPELIB_TXT, 1e6),
                                 ("constantes swconst", SWCONST_JSON, 1e5)):
        ok = os.path.exists(ruta) and os.path.getsize(ruta) > minimo
        rec("B", nombre, ok, "%s (%.1f MB)" % (ruta, os.path.getsize(ruta) / 1e6 if os.path.exists(ruta) else 0))
    rec("B", "carpeta de datos", os.path.isdir(DATA), DATA)


# ---------------------------------------------------------------- C
class Cliente:
    def __init__(self):
        self.p = subprocess.Popen([PY, "-m", "solidworks_mcp"], cwd=REPO, stdin=subprocess.PIPE,
                                  stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, text=True,
                                  encoding="utf-8", creationflags=0x08000000, env=_env())
        self.q = queue.Queue()
        threading.Thread(target=self._lee, daemon=True).start()
        self.id = 0

    def _lee(self):
        for linea in self.p.stdout:
            self.q.put(linea)

    def llamar(self, metodo, params=None, timeout=120):
        self.id += 1
        msg = {"jsonrpc": "2.0", "id": self.id, "method": metodo}
        if params is not None:
            msg["params"] = params
        self.p.stdin.write(json.dumps(msg) + "\n")
        self.p.stdin.flush()
        fin = time.time() + timeout
        while time.time() < fin:
            try:
                r = json.loads(self.q.get(timeout=max(0.1, fin - time.time())))
            except queue.Empty:
                break
            if r.get("id") == self.id:
                return r
        raise TimeoutError("%s sin respuesta en %d s" % (metodo, timeout))

    def tool(self, nombre, args=None, timeout=120):
        t0 = time.time()
        r = self.llamar("tools/call", {"name": nombre, "arguments": args or {}}, timeout)
        res = r.get("result", {})
        txt = res.get("content", [{}])[0].get("text", json.dumps(r.get("error")))
        ok = not res.get("isError") and "error" not in r
        try:
            datos = json.loads(txt)
        except Exception:
            datos = txt
        return ok, datos, time.time() - t0

    def cerrar(self):
        try:
            self.p.stdin.close()
            self.p.wait(10)
        except Exception:
            self.p.kill()


def fase_c():
    cli = Cliente()
    try:
        r = cli.llamar("initialize", {"protocolVersion": "2025-06-18", "capabilities": {},
                                      "clientInfo": {"name": "test_all", "version": "1"}})
        rec("C", "initialize", "result" in r, r.get("result", {}).get("serverInfo"))
        r = cli.llamar("tools/list")
        n = len(r.get("result", {}).get("tools", []))
        rec("C", "tools/list", n == 26, "%d herramientas" % n)

        def t(nombre, args=None, check=lambda d: True, timeout=120, etiqueta=None):
            try:
                ok, d, s = cli.tool(nombre, args, timeout)
                ok = ok and bool(check(d))
            except Exception as exc:
                ok, d, s = False, repr(exc), None
            rec("C", etiqueta or nombre, ok, d if not ok else _resumen(d), s)
            return d

        # conocimiento de la API (no tocan SOLIDWORKS)
        t("sw_api_search", {"pattern": r"IFeatureManager\.FeatureExtrusion2\("}, lambda d: d["count"] >= 1, etiqueta="sw_api_search (regex)")
        t("sw_api_search", {"text": "bounding box"}, lambda d: d["count"] >= 1, etiqueta="sw_api_search (texto)")
        t("sw_api_doc", {"iface": "IFeatureManager", "member": "FeatureCut4"}, lambda d: "FeatureCut4" in d["doc"])
        t("sw_api_enum", {"name": "swEndConditions_e"}, lambda d: d.get("members"))
        t("sw_api_members", {"iface": "IBody2", "kind": "property"}, lambda d: len(d) > 0)
        t("sw_api_example", {"id": 614}, lambda d: "CreateSectionViewAt5" in d.get("code", ""))

        # sesion y modelado
        t("sw_connect", None, lambda d: d.get("connected"))
        t("sw_new_part", None, lambda d: d.get("unidades") == "MMGS")
        t("sw_doc_info", None, lambda d: d.get("type") == 1)
        t("sw_extrude", {"profile": [{"type": "rect", "x0": 0, "y0": 0, "x1": 40, "y1": 30}],
                         "z0": 0, "z1": 6, "name": "Base"}, etiqueta="sw_extrude (placa)")
        t("sw_extrude", {"profile": [{"type": "circle", "x": 20, "y": 15, "d": 8}], "z0": 0, "z1": 6,
                         "cut": True, "through": True, "name": "Agujero"}, etiqueta="sw_extrude (corte pasante)")
        t("sw_extrude", {"profile": [{"type": "hexagon", "cx": 8, "cy": 8, "af": 6}], "z0": 6, "z1": 10,
                         "name": "Hexagono"}, etiqueta="sw_extrude (desde z=6)")
        t("sw_list_bodies", None, lambda d: len(d.get("bodies", d)) == 1)
        t("sw_bbox", None, lambda d: [round(v, 3) for v in d["bbox_mm"]["size"]] == [40.0, 30.0, 10.0])
        t("sw_list_features", None, lambda d: any(f["name"] == "Hexagono" for f in d["features"]))
        t("sw_rebuild")
        import math
        v_teor = 40 * 30 * 6 - math.pi * 16 * 6 + (3 * math.sqrt(3) / 2) * (6 / math.sqrt(3)) ** 2 * 4
        t("sw_mass_properties", {"material": "6061-T6 (SS)"},
          lambda d: abs(d["volumen_mm3"] - v_teor) < 0.01 and abs(d["densidad"] - 2700) < 1,
          etiqueta="sw_mass_properties (6061-T6)")
        t("sw_check_machining", {"export_dir": T}, lambda d: d["cabe"] and d["export"]["existe"])
        t("sw_execute_script", {"script": "result=[len(fx.equations(doc)), mz.CARVERA_AIR['nombre'], c.overall_bbox(doc)['size']]",
                                "readOnly": True}, lambda d: "result" in d and "readOnlyViolation" not in d)
        png = os.path.join(T, "pieza.png")
        t("sw_screenshot", {"path": png, "direction": "isometric", "width": 800, "height": 600},
          lambda d: os.path.getsize(png) > 1000)
        prt = os.path.join(T, "pieza_test.SLDPRT")
        t("sw_save_as", {"path": prt, "step": True}, lambda d: os.path.exists(prt))
        stp = os.path.join(T, "pieza_test_b.step")
        t("sw_export_step", {"path": stp}, lambda d: os.path.exists(stp) and os.path.getsize(stp) > 1000)

        # propiedades personalizadas y eventos del documento (pieza guardada)
        t("sw_events", {"action": "start", "source": "doc", "events": ["rebuild", "property"], "minutes": 5},
          lambda d: d.get("activa"), etiqueta="sw_events start (doc)")
        t("sw_properties", {"action": "set", "name": "PartNo", "value": "MCP-001"},
          lambda d: d["value"] == "MCP-001" and d["kind"] == "text", etiqueta="sw_properties set (texto)")
        t("sw_properties", {"action": "set", "name": "Qty", "value": 4},
          lambda d: d["value"] == "4" and d["kind"] == "number", etiqueta="sw_properties set (numero)")
        t("sw_properties", {"action": "set", "name": "Comprada", "value": False},
          lambda d: d["kind"] == "yesno", etiqueta="sw_properties set (si/no)")
        t("sw_properties", {"action": "link", "name": "Peso", "source": "SW-Mass"},
          lambda d: d["kind"] == "text", etiqueta="sw_properties link (SW-Mass)")
        t("sw_properties", {"action": "get", "name": "Peso"},
          lambda d: "SW-Mass" in d["raw"] and any(ch.isdigit() for ch in d["value"]), etiqueta="sw_properties get (vinculada)")
        t("sw_properties", {"action": "delete", "name": "Qty"}, lambda d: d.get("deleted") == "Qty",
          etiqueta="sw_properties delete")
        t("sw_properties", None, lambda d: [p["name"] for p in d["properties"]] == ["PartNo", "Comprada", "Peso"],
          etiqueta="sw_properties list")
        t("sw_rebuild", {"full": True}, etiqueta="sw_rebuild (con eventos)")
        t("sw_events", {"action": "read"},
          lambda d: {"AddCustomPropertyNotify", "RegenPostNotify2"} <= {e["event"] for e in d["events"]}
          or {"AddCustomPropertyNotify", "RegenPostNotify"} <= {e["event"] for e in d["events"]},
          etiqueta="sw_events read")
        t("sw_events", {"action": "stop"}, lambda d: len(d.get("paradas", [])) >= 1, etiqueta="sw_events stop")
        t("sw_save_as", {"path": prt}, lambda d: os.path.exists(prt), etiqueta="sw_save_as (con propiedades)")

        t("sw_close", None, lambda d: d.get("closed"))

        # plano de la pieza guardada
        pdf = os.path.join(T, "pieza_test.pdf")
        t("sw_drawing", {"action": "create", "model_path": prt, "views": "first_angle", "extra": ["isometric"],
                         "scale": [2, 1]},
          lambda d: len(d["views"]) >= 4 and d["sheet_scale"] == [2.0, 1.0], etiqueta="sw_drawing create (pieza)")
        t("sw_drawing", {"action": "info"}, lambda d: len(d["sheets"]) >= 1, etiqueta="sw_drawing info")
        t("sw_drawing", {"action": "export", "path": pdf}, lambda d: os.path.getsize(pdf) > 5000,
          etiqueta="sw_drawing export (pdf)")
        t("sw_close", None, lambda d: d.get("closed"), etiqueta="sw_close (plano)")

        t("sw_open", {"path": prt}, lambda d: True)
        t("sw_doc_info", None, lambda d: d.get("type") == 1, etiqueta="sw_doc_info (reabierta)")
        t("sw_close", None, lambda d: d.get("closed"), etiqueta="sw_close (reabierta)")

        # ensamblaje
        if os.path.exists(ODOMEKRON):
            t("sw_open", {"path": ODOMEKRON}, etiqueta="sw_open (OdomeKron)", timeout=180)
            t("sw_doc_info", None, lambda d: d.get("components", 0) >= 20, etiqueta="sw_doc_info (ensamblaje)")
            t("sw_bbox", None, lambda d: abs(d["bbox_mm"]["size"][0] - 77) < 0.5, etiqueta="sw_bbox (ensamblaje)")
            t("sw_interferences", None, lambda d: "parejas" in d, timeout=300)
            csv_bom = os.path.join(T, "odomekron_bom.csv")
            t("sw_bom", {"props": ["Description"], "csv_path": csv_bom},
              lambda d: d["componentes"] >= 20 and d["distintos"] >= 5 and os.path.exists(csv_bom)
              and sum(f["quantity"] for f in d["filas"]) == d["componentes"])
            pdf_asm = os.path.join(T, "odomekron_plano.pdf")
            t("sw_drawing", {"action": "create", "model_path": ODOMEKRON, "views": ["isometric"], "bom": True},
              lambda d: len(d["bom"]["filas"]) >= 3, etiqueta="sw_drawing create (ensamblaje + lista)", timeout=180)
            t("sw_drawing", {"action": "export", "path": pdf_asm}, lambda d: os.path.getsize(pdf_asm) > 5000,
              etiqueta="sw_drawing export (pdf ensamblaje)")
            t("sw_close", None, lambda d: d.get("closed"), etiqueta="sw_close (plano ensamblaje)")
            t("sw_close", None, lambda d: d.get("closed"), etiqueta="sw_close (ensamblaje)")
        else:
            rec("C", "ensamblaje OdomeKron", None, "no existe " + ODOMEKRON)
    finally:
        cli.cerrar()


def _resumen(d):
    if isinstance(d, dict):
        return {k: d[k] for k in list(d)[:3]}
    if isinstance(d, list):
        return "%d elementos" % len(d)
    return d


# ---------------------------------------------------------------- D / E
def fase_script(fase, args, nombre, timeout):
    try:
        p, t = run([PY, "-u"] + args, timeout=timeout)
    except subprocess.TimeoutExpired:
        rec(fase, nombre, False, "sin terminar en %d s" % timeout)
        return
    salida = (p.stdout + p.stderr).strip().splitlines()
    with open(os.path.join(T, nombre + ".log"), "w", encoding="utf-8") as fh:
        fh.write(p.stdout + p.stderr)
    rec(fase, nombre, p.returncode == 0, salida[-1] if salida else "", t)


def fase_d():
    fase_script("D", [os.path.join("scripts", "selftest.py")], "selftest (lectura)", 120)
    fase_script("D", [os.path.join("scripts", "selftest.py"), "--build"], "selftest --build", 300)


def fase_e():
    fase_script("E", [os.path.join("scripts", "probetas.py")], "probetas (23 pasos)", 900)


if __name__ == "__main__":
    pedidas = [a.upper() for a in sys.argv[1:]] or list("ABCDE")
    open(os.path.join(OUT_DIR, "test_all_progreso.log"), "w").close()
    t0 = time.time()
    for f in pedidas:
        print("\n== fase %s" % f, flush=True)
        try:
            {"A": fase_a, "B": fase_b, "C": fase_c, "D": fase_d, "E": fase_e}[f]()
        except Exception as exc:
            rec(f, "fase entera", False, repr(exc))
    mal = [r for r in RES if r["ok"] is False]
    print("\n%d comprobaciones, %d fallos, %.0f s" % (len(RES), len(mal), time.time() - t0), flush=True)
    with open(os.path.join(OUT_DIR, "test_all.json"), "w", encoding="utf-8") as fh:
        json.dump(RES, fh, indent=1, ensure_ascii=False, default=str)
    sys.exit(1 if mal else 0)
