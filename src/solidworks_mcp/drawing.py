"""Planos: crear un dibujo de una pieza o ensamblaje guardado, anadir vistas,
lista de materiales en tabla, informacion y exportacion (PDF de todas las hojas).

    from solidworks_mcp import drawing
    dw = drawing.create(r"C:\\...\\Caja.SLDPRT", views="first_angle", extra=["isometric"])
    drawing.info(dw)
    drawing.export(dw, r"C:\\...\\Caja.pdf")

Estructura (crear -> vistas estandar -> exportar con ExportPdfData) adaptada
de SwPy (swpy/drawing.py, https://github.com/muerus/SolidWorks-Python, MIT).
Hechos de esta instalacion (SOLIDWORKS 2026 SP4 en espanol, 28-11-2026):
  * Los nombres de vista del modelo van en el idioma de SOLIDWORKS
    ("*Frontal", "*Isometrica"...). IModelDoc2.GetModelViewNames los da en el
    orden de swStandardViews_e precedidos de "*Normal a": se traducen desde ahi.
  * La plantilla Dibujo.drwdot viene en METROS: se pasa a MMGS (como en el
    plano de OdomeKron, sw_mcp/odomekron_plano.py).
  * ISheet.SetScale(num, den, True, False) fija la escala; la primera vista
    insertada la reajusta, asi que se aplica al final.
  * Extension.SaveAs con IExportPdfData exporta el PDF aunque SetSheets
    devuelva False.
"""
import os

from . import core as c

# swStandardViews_e
STD_VIEWS = {"front": 1, "back": 2, "left": 3, "right": 4, "top": 5, "bottom": 6,
             "isometric": 7, "trimetric": 8, "dimetric": 9}
_ALIAS = {"frontal": "front", "alzado": "front", "posterior": "back", "izquierda": "left",
          "derecha": "right", "superior": "top", "planta": "top", "inferior": "bottom",
          "isometrica": "isometric", "isométrica": "isometric", "trimetrica": "trimetric",
          "trimétrica": "trimetric", "dimetrica": "dimetric", "dimétrica": "dimetric"}
_EN = {1: "*Front", 2: "*Back", 3: "*Left", 4: "*Right", 5: "*Top", 6: "*Bottom",
       7: "*Isometric", 8: "*Trimetric", 9: "*Dimetric"}

# swUserPreferenceStringValue_e / swUserPreferenceIntegerValue_e (ver odomekron_plano.py)
TPL_DRAWING = 10
swUnitSystem, swUnitSystem_MMGS = 263, 5
swUnitsLinear, swMM = 47, 0
swUnitsLinearDecimalPlaces, swDetailingLinearDimPrecision = 49, 24
# swBomType_e / swBOMConfigurationAnchorType_e
BOM_TYPES = {"parts_only": 1, "top_level": 2, "indented": 3}
BOM_ANCHOR = {"top_left": 1, "top_right": 2, "bottom_left": 3, "bottom_right": 4}
# swExportDataFileType_e / swExportDataSheetsToExport_e / swSaveAsOptions_e
EXPORT_PDF, ALL_SHEETS, CURRENT_SHEET = 1, 1, 2
SAVE_SILENT, SAVE_COPY = 1, 2


def _is_drawing(doc):
    if c.doc_type(doc) != 3:
        raise TypeError("%s no es un dibujo" % doc.GetTitle)
    return doc


def _open_model(path):
    """(doc, abierto_aqui): el modelo ya abierto o abierto en solo lectura."""
    sw = c.sw_app()
    for d in c.soft(sw, "GetDocuments") or []:
        if (c.soft(d, "GetPathName") or "").lower() == path.lower():
            return d, False
    kind = 2 if path.lower().endswith(".sldasm") else 1
    err, warn = c.byref_int(0), c.byref_int(0)
    d = sw.OpenDoc6(path, kind, 1 | 2, "", err, warn)       # silencioso + solo lectura
    if d is None:
        raise RuntimeError("No se pudo abrir %s (error %s)" % (path, err.value))
    return d, True


def view_names(model_doc):
    """{'front': '*Frontal', ...} en el idioma de esta instalacion."""
    names = list(c.soft(model_doc, "GetModelViewNames") or [])
    out = {}
    for key, vid in STD_VIEWS.items():
        if _EN[vid] in names:
            out[key] = _EN[vid]
        elif len(names) >= 10:                 # "*Normal a" + las 9 estandar, en orden
            out[key] = names[vid]
        elif len(names) >= 9:
            out[key] = names[vid - 1]
    return out


def _std_key(name):
    k = name.strip().lstrip("*").lower()
    return _ALIAS.get(k, k)


def _set_mm(dw):
    ext = dw.Extension
    ext.SetUserPreferenceInteger(swUnitSystem, 0, swUnitSystem_MMGS)
    ext.SetUserPreferenceInteger(swUnitsLinear, 0, swMM)
    ext.SetUserPreferenceInteger(swUnitsLinearDecimalPlaces, 0, 2)
    ext.SetUserPreferenceInteger(swDetailingLinearDimPrecision, 0, 2)


def create(model_path, views="first_angle", extra=None, template=None, scale=None, units_mm=True):
    """Dibujo nuevo de una pieza o ensamblaje GUARDADO.

    views: 'first_angle' (ISO, Europa), 'third_angle', una lista de vistas
           ('front', 'top', 'isometric'... o nombres del modelo) o None.
    extra: vistas adicionales tras las estandar, p.ej. ['isometric'].
    scale: (num, den) de la hoja, p.ej. (2, 1).
    """
    model_path = os.path.abspath(model_path)
    if not os.path.exists(model_path):
        raise FileNotFoundError(model_path)
    sw = c.sw_app()
    model, opened = _open_model(model_path)
    try:
        local = view_names(model)
        tpl = template or sw.GetUserPreferenceStringValue(TPL_DRAWING)
        dw = sw.NewDocument(tpl, 0, 0.0, 0.0)
        if dw is None:
            raise RuntimeError("No se pudo crear el dibujo con la plantilla %r" % tpl)
        c.wait_ready()
        if units_mm:
            _set_mm(dw)
        creadas = []
        if views == "first_angle":
            if not dw.Create1stAngleViews2(model_path):
                raise RuntimeError("Create1stAngleViews2 fallo para %s" % os.path.basename(model_path))
            creadas.append("estandar 1er diedro")
        elif views == "third_angle":
            if not dw.Create3rdAngleViews2(model_path):
                raise RuntimeError("Create3rdAngleViews2 fallo para %s" % os.path.basename(model_path))
            creadas.append("estandar 3er diedro")
        lista = list(views) if isinstance(views, (list, tuple)) else []
        lista += list(extra or [])
        for i, v in enumerate(lista):
            nombre = local.get(_std_key(v), v)
            pos = (0.30, 0.20) if _std_key(v) == "isometric" and views in ("first_angle", "third_angle") \
                else (0.08 + 0.11 * (i % 3), 0.20 - 0.09 * (i // 3))
            vw = dw.CreateDrawViewFromModelView3(model_path, nombre, pos[0], pos[1], 0)
            if vw is None:
                raise RuntimeError("No se pudo insertar la vista %r (%s). Vistas del modelo: %s"
                                   % (v, nombre, sorted(local.values())))
            creadas.append(nombre)
        if scale:
            num, den = scale
            dw.GetCurrentSheet.SetScale(float(num), float(den), True, False)
        dw.ForceRebuild3(False)
    finally:
        if opened:
            sw.CloseDoc(model.GetTitle)
    _activate(dw)
    out = info(dw)
    out["creadas"] = creadas
    return dw, out


def _activate(doc):
    """Al cerrar el modelo abierto en solo lectura, SOLIDWORKS activa OTRO
    documento (visto 28-11-2026: export y close actuaron sobre una pieza
    ajena). El plano recien creado se vuelve a activar explicitamente."""
    err = c.byref_int(0)
    c.sw_app().ActivateDoc3(doc.GetTitle, False, 0, err)
    c.wait_ready()


def views(dw):
    """Vistas (IView) de la hoja activa, sin la propia hoja."""
    _is_drawing(dw)
    v = c.soft(dw, "GetFirstView")
    v = c.soft(v, "GetNextView") if v is not None else None
    out = []
    while v is not None:
        out.append(v)
        v = c.soft(v, "GetNextView")
    return out


def info(dw):
    _is_drawing(dw)
    sheet = c.soft(dw, "GetCurrentSheet")
    props = list(c.soft(sheet, "GetProperties2") or []) if sheet is not None else []
    vs = []
    for v in views(dw):
        try:
            sr = list(v.ScaleRatio)
        except Exception:
            sr = None
        vs.append({"name": c.soft(v, "GetName2"), "model": os.path.basename(c.soft(v, "GetReferencedModelName") or ""),
                   "orientation": c.soft(v, "GetOrientationName"), "scale": sr})
    return {"title": dw.GetTitle, "path": c.soft(dw, "GetPathName") or "",
            "sheets": list(c.soft(dw, "GetSheetNames") or []),
            "sheet_scale": props[2:4] if len(props) >= 4 else None, "views": vs}


def add_view(dw, model_path, view="isometric", at_mm=(300, 200)):
    """Inserta una vista con nombre del modelo en la hoja activa (posicion en mm)."""
    _is_drawing(dw)
    model, opened = _open_model(os.path.abspath(model_path))
    try:
        nombre = view_names(model).get(_std_key(view), view)
    finally:
        if opened:
            c.sw_app().CloseDoc(model.GetTitle)
            _activate(dw)
    v = dw.CreateDrawViewFromModelView3(os.path.abspath(model_path), nombre, at_mm[0] / 1000.0, at_mm[1] / 1000.0, 0)
    if v is None:
        raise RuntimeError("No se pudo insertar la vista %r" % nombre)
    return {"view": c.soft(v, "GetName2"), "orientation": nombre}


def insert_bom(dw, view_name=None, bom_type="parts_only", anchor="top_right", template=None, at_mm=None):
    """Tabla de lista de materiales sobre una vista de ENSAMBLAJE del dibujo.
    Devuelve las filas leidas de la tabla."""
    _is_drawing(dw)
    vs = views(dw)
    if view_name:
        vs = [v for v in vs if c.soft(v, "GetName2") == view_name]
    vs = [v for v in vs if (c.soft(v, "GetReferencedModelName") or "").lower().endswith(".sldasm")]
    if not vs:
        raise RuntimeError("No hay ninguna vista de un ensamblaje en la hoja activa.")
    view = vs[0]
    sw = c.sw_app()
    if template is None:
        lang = c.soft(sw, "GetCurrentLanguage") or "english"
        cand = [os.path.join(sw.GetExecutablePath, "lang", lang, "bom-standard.sldbomtbt"),
                os.path.join(sw.GetExecutablePath, "lang", "english", "bom-standard.sldbomtbt")]
        template = next((p for p in cand if os.path.exists(p)), cand[0])
    sheet = c.soft(dw, "GetCurrentSheet")
    props = list(c.soft(sheet, "GetProperties2") or [])
    w_m, h_m = (props[5], props[6]) if len(props) >= 7 else (0.42, 0.297)
    if at_mm is None:
        x = w_m - 0.01 if "right" in anchor else 0.01
        y = h_m - 0.01 if "top" in anchor else 0.01
    else:
        x, y = at_mm[0] / 1000.0, at_mm[1] / 1000.0
    cfg = c.soft(view, "ReferencedConfiguration") or ""
    bom = view.InsertBomTable4(False, x, y, BOM_ANCHOR[anchor], BOM_TYPES[bom_type], cfg, template, False, 0, False)
    if bom is None:
        raise RuntimeError("InsertBomTable4 devolvio None (plantilla %s)" % template)
    dw.ForceRebuild3(False)
    filas = [[bom.Text(i, j) for j in range(bom.ColumnCount)] for i in range(bom.RowCount)]
    return {"plantilla": template, "filas": filas}


def export(doc, path, all_sheets=True):
    """Copia en el formato de la extension (.pdf .dxf .dwg .step .png ...).
    Los dibujos exportan todas las hojas a PDF por defecto."""
    path = os.path.abspath(path)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    data = c.null_dispatch()
    if path.lower().endswith(".pdf") and c.doc_type(doc) == 3:
        data = c.sw_app().GetExportFileData(EXPORT_PDF)
        data.SetSheets(ALL_SHEETS if all_sheets else CURRENT_SHEET, c.null_dispatch())
    err, warn = c.byref_int(0), c.byref_int(0)
    ok = doc.Extension.SaveAs(path, 0, SAVE_SILENT | SAVE_COPY, data, err, warn)
    if not ok or not os.path.exists(path):
        raise RuntimeError("Exportacion a %s fallida (error %s, aviso %s)" % (os.path.basename(path), err.value, warn.value))
    return {"exported": path, "kb": round(os.path.getsize(path) / 1024, 1), "warnings": warn.value}
