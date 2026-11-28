' sw_mcp_runner -- interprete EN PROCESO del servidor solidworks-mcp-python.
'
' Por que existe: SOLIDWORKS 2026 SP4 (34.4) se cae al entrar o salir de un
' croquis cuando las llamadas COM llegan desde OTRO proceso (Python). La misma
' secuencia ejecutada como macro dentro de SOLIDWORKS no falla (28-11-2026).
' El servidor escribe un lote de ordenes en lote.txt (junto a este .swp),
' lo ejecuta con ISldWorks.RunMacro2 y lee resultado.txt.
'
' INSTALACION (una vez): Herramientas > Macro > Nueva, guardar como
' sw_mcp_runner.swp en la carpeta src\solidworks_mcp\runner del proyecto,
' borrar el contenido del modulo, pegar TODO este fichero y guardar (Ctrl+S).
'
' Formato de lote.txt (UTF-8, una orden por linea, campos separados por TAB):
'   CALL  <obj> <metodo> <arg>...   obj: SM FM DOC EXT SEL SW
'   SET   <obj> <propiedad> <arg>
'   CLEARSEL
'   SELFEAT <nombre> <arg append> <arg marca>
'   SELLAST <arg append> <arg marca>
'   SKETCH_BEGIN        AddToDB=True + InsertSketch, exige croquis activo
'   SKXFORM             ModelToSketchTransform del croquis activo (16 reales)
'   SKETCH_END          AddToDB=False + cierra si sigue abierto; da el croquis
' Argumentos: b:1 b:0 (booleano)  i:<entero>  d:<real con punto>  s:<texto>  n: (Nothing)
' resultado.txt: "R<TAB>linea<TAB>valor" por orden, "FIN" o "E<TAB>linea<TAB>num<TAB>texto".
' Valores: o:<nombre> (objeto con Name; "o:" = Nothing), b:, d:, s:, e: (vacio), a:<n;n;...>
Option Explicit

Dim swApp As Object
Dim doc As Object

Sub main()
    Dim carpeta As String, txt As String, sal As String, desc As String
    Dim lineas() As String, f() As String
    Dim i As Long
    Set swApp = Application.SldWorks
    carpeta = swApp.GetCurrentMacroPathName
    carpeta = Left$(carpeta, InStrRev(carpeta, "\") - 1)
    txt = LeerUTF8(carpeta & "\lote.txt")
    lineas = Split(Replace(txt, vbCr, ""), vbLf)
    Set doc = swApp.ActiveDoc
    sal = ""
    i = -1
    On Error GoTo Fallo
    If doc Is Nothing Then Err.Raise 1001, , "No hay documento activo"
    For i = 0 To UBound(lineas)
        If Len(lineas(i)) > 0 Then
            f = Split(lineas(i), vbTab)
            desc = Ejecutar(f)
            sal = sal & "R" & vbTab & CStr(i) & vbTab & desc & vbLf
        End If
    Next i
    sal = sal & "FIN" & vbLf
    EscribirUTF8 carpeta & "\resultado.txt", sal
    Exit Sub
Fallo:
    sal = sal & "E" & vbTab & CStr(i) & vbTab & CStr(Err.Number) & vbTab & Replace(Err.Description, vbLf, " ") & vbLf
    On Error Resume Next
    doc.SketchManager.AddToDB = False
    If Not doc.SketchManager.ActiveSketch Is Nothing Then doc.SketchManager.InsertSketch True
    EscribirUTF8 carpeta & "\resultado.txt", sal
End Sub

Function Ejecutar(f() As String) As String
    Dim o As Object, sm As Object, ft As Object
    Dim a() As Variant
    Dim k As Long, n As Long
    Dim col As Collection
    Select Case f(0)
    Case "CALL"
        Set o = Objetivo(f(1))
        n = UBound(f) - 2
        If n > 0 Then
            ReDim a(n - 1)
            For k = 0 To n - 1
                AsignarArg a(k), f(k + 3)
            Next k
        End If
        Set col = Llamar(o, f(2), a, n)
        Ejecutar = Describir(col)
    Case "SET"
        Set o = Objetivo(f(1))
        ReDim a(0)
        AsignarArg a(0), f(3)
        CallByName o, f(2), VbLet, a(0)
        Ejecutar = "e:"
    Case "CLEARSEL"
        doc.ClearSelection2 True
        Ejecutar = "e:"
    Case "SELFEAT"
        Set ft = BuscarFeature(f(1))
        If ft Is Nothing Then Err.Raise 1002, , "No existe la operacion '" & f(1) & "'"
        ReDim a(1)
        AsignarArg a(0), f(2)
        AsignarArg a(1), f(3)
        Ejecutar = "b:" & IIf(ft.Select2(a(0), a(1)), "1", "0")
    Case "SELLAST"
        Set ft = doc.FeatureByPositionReverse(0)
        ReDim a(1)
        AsignarArg a(0), f(1)
        AsignarArg a(1), f(2)
        Ejecutar = "b:" & IIf(ft.Select2(a(0), a(1)), "1", "0")
    Case "SKETCH_BEGIN"
        Set sm = doc.SketchManager
        sm.AddToDB = True
        sm.InsertSketch True
        If sm.ActiveSketch Is Nothing Then Err.Raise 1003, , "InsertSketch no abrio el croquis (nada seleccionado o seleccion no valida)"
        Ejecutar = "e:"
    Case "SKXFORM"
        Set sm = doc.SketchManager
        If sm.ActiveSketch Is Nothing Then Err.Raise 1008, , "SKXFORM sin croquis activo"
        Ejecutar = "a:" & UnirNumeros(sm.ActiveSketch.ModelToSketchTransform.ArrayData)
    Case "SKETCH_END"
        Set sm = doc.SketchManager
        sm.AddToDB = False
        If Not sm.ActiveSketch Is Nothing Then sm.InsertSketch True
        Ejecutar = "o:" & doc.FeatureByPositionReverse(0).Name
    Case Else
        Err.Raise 1004, , "Orden desconocida: " & f(0)
    End Select
End Function

Function Objetivo(nombre As String) As Object
    Select Case nombre
    Case "SM": Set Objetivo = doc.SketchManager
    Case "FM": Set Objetivo = doc.FeatureManager
    Case "DOC": Set Objetivo = doc
    Case "EXT": Set Objetivo = doc.Extension
    Case "SEL": Set Objetivo = doc.SelectionManager
    Case "SW": Set Objetivo = swApp
    Case Else: Err.Raise 1005, , "Objeto desconocido: " & nombre
    End Select
End Function

Sub AsignarArg(ByRef dst As Variant, tok As String)
    Dim v As String
    v = Mid$(tok, 3)
    Select Case Left$(tok, 2)
    Case "b:": dst = (v = "1")
    Case "i:": dst = CLng(Val(v))
    Case "d:": dst = Val(v)
    Case "s:": dst = v
    Case "n:": Set dst = Nothing
    Case Else: Err.Raise 1006, , "Argumento mal formado: " & tok
    End Select
End Sub

Function Llamar(o As Object, m As String, a() As Variant, n As Long) As Collection
    ' Collection.Add acepta objeto o valor: no hace falta saber de antemano
    ' si el metodo devuelve un objeto (Set) o un escalar.
    Dim col As New Collection
    Select Case n
        Case 0: col.Add CallByName(o, m, VbMethod)
        Case 1: col.Add CallByName(o, m, VbMethod, a(0))
        Case 2: col.Add CallByName(o, m, VbMethod, a(0), a(1))
        Case 3: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2))
        Case 4: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3))
        Case 5: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4))
        Case 6: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5))
        Case 7: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6))
        Case 8: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7))
        Case 9: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8))
        Case 10: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9))
        Case 11: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10))
        Case 12: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11))
        Case 13: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12))
        Case 14: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13))
        Case 15: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14))
        Case 16: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15))
        Case 17: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16))
        Case 18: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17))
        Case 19: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18))
        Case 20: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19))
        Case 21: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20))
        Case 22: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20), a(21))
        Case 23: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20), a(21), a(22))
        Case 24: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20), a(21), a(22), a(23))
        Case 25: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20), a(21), a(22), a(23), a(24))
        Case 26: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20), a(21), a(22), a(23), a(24), a(25))
        Case 27: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20), a(21), a(22), a(23), a(24), a(25), a(26))
        Case 28: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20), a(21), a(22), a(23), a(24), a(25), a(26), a(27))
        Case 29: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20), a(21), a(22), a(23), a(24), a(25), a(26), a(27), a(28))
        Case 30: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20), a(21), a(22), a(23), a(24), a(25), a(26), a(27), a(28), a(29))
        Case 31: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20), a(21), a(22), a(23), a(24), a(25), a(26), a(27), a(28), a(29), a(30))
        Case 32: col.Add CallByName(o, m, VbMethod, a(0), a(1), a(2), a(3), a(4), a(5), a(6), a(7), a(8), a(9), a(10), a(11), a(12), a(13), a(14), a(15), a(16), a(17), a(18), a(19), a(20), a(21), a(22), a(23), a(24), a(25), a(26), a(27), a(28), a(29), a(30), a(31))
    Case Else: Err.Raise 1007, , "Demasiados argumentos: " & n
    End Select
    Set Llamar = col
End Function

Function Describir(col As Collection) As String
    Dim nombre As String
    If IsObject(col(1)) Then
        If col(1) Is Nothing Then
            Describir = "o:"
        Else
            nombre = "?"
            On Error Resume Next
            nombre = col(1).Name
            On Error GoTo 0
            Describir = "o:" & nombre
        End If
    ElseIf IsEmpty(col(1)) Then
        Describir = "e:"
    ElseIf VarType(col(1)) = vbBoolean Then
        Describir = "b:" & IIf(col(1), "1", "0")
    ElseIf IsArray(col(1)) Then
        Describir = "a:" & UnirNumeros(col(1))
    ElseIf IsNumeric(col(1)) Then
        Describir = "d:" & Trim$(Str$(col(1)))
    Else
        Describir = "s:" & CStr(col(1))
    End If
End Function

Function UnirNumeros(v As Variant) As String
    Dim k As Long, t As String
    t = ""
    On Error Resume Next
    For k = LBound(v) To UBound(v)
        If k > LBound(v) Then t = t & ";"
        t = t & Trim$(Str$(v(k)))
    Next k
    UnirNumeros = t
End Function

Function BuscarFeature(nombre As String) As Object
    Dim ft As Object
    Set ft = doc.FirstFeature
    Do While Not ft Is Nothing
        If ft.Name = nombre Then
            Set BuscarFeature = ft
            Exit Function
        End If
        Set ft = ft.GetNextFeature
    Loop
    Set BuscarFeature = Nothing
End Function

Function LeerUTF8(ruta As String) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.LoadFromFile ruta
    LeerUTF8 = st.ReadText
    st.Close
End Function

Sub EscribirUTF8(ruta As String, texto As String)
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText texto
    st.SaveToFile ruta, 2
    st.Close
End Sub
