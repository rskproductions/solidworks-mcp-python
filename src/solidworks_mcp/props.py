"""Propiedades personalizadas de un documento o de una configuracion.

    from solidworks_mcp import props
    props.items(doc)                             # [{'name', 'value', 'raw', 'kind'}]
    props.set(doc, "PartNo", "P-100")            # str -> Texto
    props.set(doc, "Qty", 4)                     # int / float -> Numero
    props.set(doc, "Comprado", True)             # bool -> Si o no
    props.set(doc, "Fecha", "2026-11-28", kind="date")
    props.link(doc, "Peso", "SW-Mass")           # vinculada a una propiedad del sistema
    props.get(doc, "Peso")                       # valor resuelto (str)
    props.set(doc, "Acabado", "Anodizado", config="Predeterminado")

Logica de tipos y peculiaridades adaptada de SwPy (swpy/props.py,
https://github.com/muerus/SolidWorks-Python, licencia MIT, (c) muerus):
  * los numeros con exponente ('1e-3') crean propiedades rotas: se escriben
    siempre en notacion decimal;
  * SOLIDWORKS rechaza el literal "No" al crear una Si/No: se guarda "0";
  * cambiar el tipo de una propiedad existente exige borrar y volver a crear.

Comprobado con pywin32 tardio en SOLIDWORKS 2026 SP4 (28-11-2026):
  * Extension.CustomPropertyManager("") funciona como llamada;
  * ICustomPropertyManager.GetNames es PROPIEDAD (tupla o None);
  * Get6 exige sus cuatro parametros de salida como VARIANT byref explicitos.
"""
import datetime
import math
import numbers
import os
from decimal import Decimal

import pythoncom
import win32com.client as w

from . import core as c

# swCustomInfoType_e
TEXT, NUMBER, DOUBLE, YESNO, DATE = 30, 3, 5, 11, 64
KINDS = {TEXT: "text", NUMBER: "number", DOUBLE: "number", YESNO: "yesno", DATE: "date"}
# swCustomPropertyAddOption_e
ONLY_IF_NEW, DELETE_AND_ADD, REPLACE_VALUE = 0, 1, 2
# swCustomInfoGetResult_e / swCustomInfoDeleteResult_e
GET_NOT_PRESENT = 1
DELETE_OK, DELETE_NOT_PRESENT = 0, 1
ADD_ERRORS = {1: "GenericFail", 2: "MismatchAgainstExistingType", 3: "MismatchAgainstSpecifiedType"}
_EXT = {1: ".SLDPRT", 2: ".SLDASM", 3: ".SLDDRW"}


def manager(doc, config=""):
    """ICustomPropertyManager del documento ('' = propiedades de archivo) o
    de una configuracion. KeyError si la configuracion no existe."""
    if not config:
        return doc.Extension.CustomPropertyManager("")
    cfg = c.soft(doc, "GetConfigurationByName", config)
    if cfg is None:
        raise KeyError("%s no tiene la configuracion %r" % (doc.GetTitle, config))
    return cfg.CustomPropertyManager


def _get6(mgr, name):
    """(codigo, expresion, valor resuelto). codigo 1 = no existe."""
    raw = w.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")
    res = w.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")
    was = w.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BOOL, False)
    link = w.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BOOL, False)
    rc = mgr.Get6(name, False, raw, res, was, link)
    return rc, raw.value, res.value


def names(doc, config=""):
    return list(manager(doc, config).GetNames or [])


def kind(doc, name, config=""):
    mgr = manager(doc, config)
    if _get6(mgr, name)[0] == GET_NOT_PRESENT:
        raise KeyError(name)
    return KINDS.get(mgr.GetType2(name), "unknown")


def get(doc, name, config=""):
    """Valor resuelto (str); KeyError si no existe."""
    rc, _raw, res = _get6(manager(doc, config), name)
    if rc == GET_NOT_PRESENT:
        raise KeyError(name)
    return res


def raw(doc, name, config=""):
    """Expresion guardada ('"SW-Mass@pieza.SLDPRT"' en una vinculada)."""
    rc, expr, _res = _get6(manager(doc, config), name)
    if rc == GET_NOT_PRESENT:
        raise KeyError(name)
    return expr


def items(doc, config=""):
    """Todas las propiedades en el orden de SOLIDWORKS."""
    mgr = manager(doc, config)
    out = []
    for n in list(mgr.GetNames or []):
        rc, expr, res = _get6(mgr, n)
        out.append({"name": n, "value": res, "raw": expr, "kind": KINDS.get(mgr.GetType2(n), "unknown")})
    return out


def _number(value):
    if isinstance(value, numbers.Integral):
        return NUMBER, str(int(value))
    value = float(value)
    if not math.isfinite(value):
        raise ValueError("las propiedades numericas deben ser finitas, no %r" % value)
    if value == int(value) and abs(value) < 1e15:
        return NUMBER, str(int(value))
    return DOUBLE, format(Decimal(repr(value)), "f")


def encode(value, kind=None):
    """(swCustomInfoType_e, texto) para un valor de Python; kind fuerza el tipo
    ('text', 'number', 'yesno', 'date')."""
    if kind is None:
        if isinstance(value, bool):
            kind = "yesno"
        elif isinstance(value, numbers.Real):
            kind = "number"
        elif isinstance(value, datetime.date):
            kind = "date"
        elif isinstance(value, str):
            kind = "text"
        else:
            raise TypeError("valores admitidos: str, int, float, bool o fecha, no %s" % type(value).__name__)
    if kind == "text":
        return TEXT, str(value)
    if kind == "number":
        if isinstance(value, str):
            try:
                value = Decimal(value.strip().replace(",", "."))
            except ArithmeticError:
                raise ValueError("no es un numero: %r" % value) from None
            value = int(value) if value == value.to_integral_value() else float(value)
        if isinstance(value, bool) or not isinstance(value, numbers.Real):
            raise TypeError("una propiedad numerica necesita un numero, no %r" % (value,))
        return _number(value)
    if kind == "yesno":
        if isinstance(value, str) and value.strip().lower() in ("yes", "no", "si", "sí", "true", "false"):
            value = value.strip().lower() in ("yes", "si", "sí", "true")
        if not isinstance(value, bool):
            raise TypeError("una propiedad Si/No necesita True/False, no %r" % (value,))
        return YESNO, "Yes" if value else "0"
    if kind == "date":
        if isinstance(value, datetime.datetime):
            value = value.date()
        if isinstance(value, str):
            value = datetime.date.fromisoformat(value.strip())
        if not isinstance(value, datetime.date):
            raise TypeError("una propiedad de fecha necesita una fecha o 'AAAA-MM-DD', no %r" % (value,))
        return DATE, value.isoformat()
    raise ValueError("tipo desconocido %r (text, number, yesno o date)" % kind)


def set(doc, name, value, kind=None, config=""):
    """Crea o actualiza. Cambiar el tipo de una existente la mueve al final."""
    if not isinstance(name, str) or not name.strip():
        raise ValueError("nombre de propiedad no valido: %r" % (name,))
    code, text = encode(value, kind)
    mgr = manager(doc, config)
    if _get6(mgr, name)[0] == GET_NOT_PRESENT:
        option = ONLY_IF_NEW
    elif KINDS.get(mgr.GetType2(name)) == KINDS[code]:
        option = REPLACE_VALUE
    else:
        option = DELETE_AND_ADD
    rc = mgr.Add3(name, code, text, option)
    if rc != 0:
        raise ValueError("SOLIDWORKS rechazo la propiedad %r = %r (%s)" % (name, text, ADD_ERRORS.get(rc, rc)))
    return {"name": name, "value": get(doc, name, config), "kind": KINDS[code]}


def link(doc, name, source, config=""):
    """Propiedad de texto vinculada a una propiedad del sistema ('SW-Mass',
    'SW-Material', 'SW-File Name'...) o a una cota ('D1@Saliente-Extruir1')."""
    if source.upper().startswith("SW-") and "@" not in source:
        path = c.soft(doc, "GetPathName") or ""
        source += "@" + (os.path.basename(path) if path else doc.GetTitle + _EXT.get(c.doc_type(doc), ""))
    return set(doc, name, '"%s"' % source, kind="text", config=config)


def delete(doc, name, config=""):
    rc = manager(doc, config).Delete2(name)
    if rc == DELETE_NOT_PRESENT:
        raise KeyError(name)
    if rc != DELETE_OK:
        raise ValueError("SOLIDWORKS no puede borrar la propiedad %r (vinculada?)" % name)
    return {"deleted": name}
