"""Registro de eventos de SOLIDWORKS desde fuera del proceso.

Un servidor MCP no recibe llamadas: las hace. Por eso los eventos se GRABAN:
start() se suscribe, los eventos se acumulan en memoria y read() los devuelve.
Cada suscripcion caduca sola (por defecto a los 10 min) para que nunca quede
un receptor olvidado.

    from solidworks_mcp import events
    events.start("app")                       # abrir, cerrar, cambiar de documento...
    events.start("doc", ["rebuild", "save"])  # documento activo, solo esos
    events.read()                             # [{'t', 'source', 'event', 'args'}, ...]
    events.stop()

Como funciona (comprobado con SOLIDWORKS 2026 SP4, 28-11-2026):
  * El objeto vivo no da su ITypeInfo (por eso falla tambien makepy): la
    biblioteca de tipos se carga del registro (LoadRegTypeLib), como dump_api.py.
  * De ella salen el IID y los DISPID de DSldWorksEvents, DPartDocEvents,
    DAssemblyDocEvents y DDrawingDocEvents.
  * El receptor es un objeto Python envuelto con DesignatedWrapPolicy y
    _dispid_to_func_. Debe responder a QueryInterface(IID de eventos) con su
    IDispatch desde _query_interface_: si el IID va en _com_interfaces_,
    pywin32 busca una pasarela para esa interfaz, no la tiene y Advise da
    E_NOINTERFACE.
  * La suscripcion vive en un hilo MTA propio: las llamadas de SOLIDWORKS
    llegan por hilos RPC sin necesitar bucle de mensajes, y nunca chocan con
    el hilo principal del servidor.
  * Los manejadores devuelven siempre 0 (no cancelan nada) y NO llaman a la
    API: un evento es una llamada sincrona de SOLIDWORKS a este proceso.

Nombres amigables y lista de eventos por fuente adaptados de SwPy
(swpy/events.py, https://github.com/muerus/SolidWorks-Python, MIT).
"""
import collections
import threading
import time
import winreg

import pythoncom
import win32com.client as w
from win32com.server.util import wrap

ALIASES = {
    "rebuild": ("RegenPostNotify2", "RegenPostNotify"),
    "before_rebuild": ("RegenNotify",),
    "save": ("FileSavePostNotify",),
    "save_as": ("FileSaveAsNotify2", "FileSaveAsNotify"),
    "selection": ("NewSelectionNotify",),
    "clear_selection": ("ClearSelectionsNotify",),
    "close": ("DestroyNotify2", "DestroyNotify"),
    "dimension": ("DimensionChangeNotify",),
    "add_item": ("AddItemNotify",),
    "delete_item": ("DeleteItemNotify",),
    "rename_item": ("RenameItemNotify",),
    "config": ("ActiveConfigChangePostNotify",),
    "property": ("AddCustomPropertyNotify", "ChangeCustomPropertyNotify", "DeleteCustomPropertyNotify"),
    "active_doc": ("ActiveDocChangeNotify",),
    "open": ("FileOpenPostNotify",),
    "new": ("FileNewNotify2",),
    "close_doc": ("FileCloseNotify",),
    "mate": ("AddMatePostNotify2", "AddMatePostNotify"),
    "component_move": ("ComponentMoveNotify2",),
    "sheet": ("ActivateSheetPostNotify",),
}
# Se disparan continuamente: no se graban salvo que se pidan por nombre.
NOISY = {"OnIdleNotify", "DynamicHighlightNotify", "UserSelectionPreNotify", "UserSelectionPostNotify",
         "SketchSolveNotify", "DragStateChangeNotify"}
IFACES = {"app": "DSldWorksEvents", 1: "DPartDocEvents", 2: "DAssemblyDocEvents", 3: "DDrawingDocEvents"}

_lock = threading.Lock()
_buffer = collections.deque(maxlen=5000)
_subs = {}               # id -> Subscription
_typelib = None
_next_id = [1]


def _load_typelib():
    global _typelib
    if _typelib is None:
        def val(path, name=""):
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, path) as k:
                return winreg.QueryValueEx(k, name)[0]
        clsid = val(r"SldWorks.Application\CLSID")
        libid = val(r"CLSID\%s\TypeLib" % clsid)
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"TypeLib\%s" % libid) as k:
            vers, i = [], 0
            while True:
                try:
                    vers.append(winreg.EnumKey(k, i))
                    i += 1
                except OSError:
                    break
        ver = sorted(vers, key=lambda v: [int(x, 16) for x in v.split(".")])[-1]
        major, minor = (int(x, 16) for x in ver.split("."))
        _typelib = pythoncom.LoadRegTypeLib(libid, major, minor, 0)
    return _typelib


def event_interface(iface):
    """(IID, {dispid: nombre}) de una dispinterfaz de eventos."""
    tl = _load_typelib()
    for i in range(tl.GetTypeInfoCount()):
        if tl.GetDocumentation(i)[0] == iface:
            t = tl.GetTypeInfo(i)
            a = t.GetTypeAttr()
            names = {}
            for k in range(a.cFuncs):
                memid = t.GetFuncDesc(k).memid
                names[memid] = t.GetNames(memid)[0]
            return a.iid, names
    raise KeyError(iface)


def available(source="app", doc_type=1):
    """Eventos de una fuente: alias aplicables + nombres de la API."""
    _iid, names = event_interface(IFACES["app"] if source == "app" else IFACES[doc_type])
    api = sorted(set(names.values()))
    return {"aliases": sorted(a for a, ns in ALIASES.items() if any(n in api for n in ns)), "api": api}


def _wanted(names, filtro):
    """Nombres de la API a grabar (None = todos menos NOISY)."""
    api = set(names.values())
    if not filtro:
        return api - NOISY
    out = set()
    for f in filtro:
        if f in ALIASES:
            out |= {n for n in ALIASES[f] if n in api}
        elif f in api:
            out.add(f)
        else:
            raise ValueError("Evento desconocido %r para esta fuente. Alias: %s" % (f, ", ".join(sorted(ALIASES))))
    return out


def _simple(a):
    if isinstance(a, (int, float, str, bool)) or a is None:
        return a
    return "<%s>" % type(a).__name__     # sin llamar a la API dentro del evento


def _make_sink(sub_id, iid, names, wanted, label, counters):
    attrs = {"_com_interfaces_": [], "_public_methods_": [], "_dispid_to_func_": dict(names)}

    def _query_interface_(self, q):
        if q == iid:
            return wrap(self, pythoncom.IID_IDispatch)
        return 0
    attrs["_query_interface_"] = _query_interface_
    for _dispid, n in names.items():
        def handler(self, *args, _n=n):
            counters[_n] = counters.get(_n, 0) + 1
            if _n in wanted:
                with _lock:
                    _buffer.append({"t": round(time.time(), 3), "sub": sub_id, "source": label,
                                    "event": _n, "args": [_simple(a) for a in args]})
            return 0
        attrs[n] = handler
    return type("SwEventSink", (), attrs)()


class Subscription:
    def __init__(self, source, filtro, minutes):
        self.id = _next_id[0]
        _next_id[0] += 1
        self.source, self.filtro, self.minutes = source, list(filtro or []), minutes
        self.label = source
        self.started = time.time()
        self.counters = {}
        self.error = None
        self._stop = threading.Event()
        self._ready = threading.Event()
        self._thread = threading.Thread(target=self._run, name="sw-events-%d" % self.id, daemon=True)

    def start(self):
        self._thread.start()
        self._ready.wait(15)
        if self.error:
            raise RuntimeError(self.error)
        if not self._ready.is_set():
            raise RuntimeError("La suscripcion no respondio en 15 s.")
        return self

    def _run(self):
        pythoncom.CoInitializeEx(pythoncom.COINIT_MULTITHREADED)
        cp = cookie = None
        try:
            app = w.GetActiveObject("SldWorks.Application")
            if self.source == "app":
                target, iface = app, IFACES["app"]
            else:
                target = app.ActiveDoc
                if target is None:
                    raise RuntimeError("No hay documento activo para source='doc'.")
                iface = IFACES.get(int(target.GetType))
                if iface is None:
                    raise RuntimeError("Tipo de documento sin eventos: %s" % target.GetType)
                self.label = "doc:" + target.GetTitle
            iid, names = event_interface(iface)
            wanted = _wanted(names, self.filtro)
            sink = _make_sink(self.id, iid, names, wanted, self.label, self.counters)
            cp = target._oleobj_.QueryInterface(pythoncom.IID_IConnectionPointContainer).FindConnectionPoint(iid)
            cookie = cp.Advise(wrap(sink, pythoncom.IID_IDispatch))
            self.wanted = sorted(wanted)
            self._ready.set()
            self._stop.wait(self.minutes * 60.0)
        except Exception as exc:
            self.error = "%s: %s" % (type(exc).__name__, exc)
            self._ready.set()
        finally:
            if cp is not None and cookie is not None:
                try:
                    cp.Unadvise(cookie)
                except Exception:
                    pass             # SOLIDWORKS o el documento ya no existen
            with _lock:
                _subs.pop(self.id, None)
            pythoncom.CoUninitialize()

    def stop(self, timeout=10):
        self._stop.set()
        self._thread.join(timeout)

    def status(self):
        return {"id": self.id, "source": self.label, "filter": self.filtro or "todos menos los ruidosos",
                "activa": self._thread.is_alive(), "segundos": round(time.time() - self.started, 1),
                "caduca_en_s": round(self.minutes * 60 - (time.time() - self.started), 1),
                "recibidos": sum(self.counters.values()),
                "ignorados": {k: v for k, v in self.counters.items() if k in NOISY}}


def start(source="app", events=None, minutes=10.0):
    """Empieza a grabar. source: 'app' (SOLIDWORKS) o 'doc' (documento activo).
    events: alias o nombres de la API; None = todos menos los ruidosos."""
    if source not in ("app", "doc"):
        raise ValueError("source debe ser 'app' o 'doc'")
    minutes = max(0.1, min(float(minutes), 120.0))
    sub = Subscription(source, events, minutes).start()
    with _lock:
        _subs[sub.id] = sub
    st = sub.status()
    st["grabando"] = sub.wanted if len(sub.wanted) <= 30 else "%d eventos" % len(sub.wanted)
    return st


def read(clear=True, limit=500):
    """Eventos grabados (los mas antiguos primero)."""
    with _lock:
        out = list(_buffer)[:limit]
        if clear:
            for _ in range(len(out)):
                _buffer.popleft()
        pending = len(_buffer)
    return {"events": out, "pendientes": pending, "suscripciones": [s.status() for s in list(_subs.values())]}


def stop(sub_id=None):
    """Para una suscripcion (o todas). Devuelve cuantas se pararon."""
    with _lock:
        subs = [s for s in _subs.values() if sub_id is None or s.id == sub_id]
    for s in subs:
        s.stop()
    return {"paradas": [s.id for s in subs]}


def status():
    with _lock:
        return {"suscripciones": [s.status() for s in _subs.values()], "pendientes": len(_buffer)}
