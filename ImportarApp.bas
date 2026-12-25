Attribute VB_Name = "ImportarApp"
' ============================================================================
' ImportarApp  -  pasa al Excel lo apuntado en la app del iPhone
' Lee los ficheros .json de  <carpeta del Excel>\App\cambios  y  \App\apuntes,
' los aplica y los mueve a  \App\importados.
' Uso: Alt+F8 > ImportarApp > Ejecutar   (o un botón en la barra de acceso rápido)
' ============================================================================
Option Explicit

Private Const NOMBRE_RUTA As String = "RutaCarpetaApp"
Private pos As Long, txt As String

Public Sub ImportarApp()
    Dim base As String, nCamb As Long, nApu As Long, nFilas As Long, avisos As String
    base = CarpetaApp()
    If base = "" Then Exit Sub
    Asegurar base & "\importados"
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo Fallo
    VerMovs.EmpezarAccion "Importar desde la app"

    ' 1) cambios de categorías (primero, por si los apuntes usan una subcategoría nueva)
    Dim f As Variant, o As Object, acc As String
    For Each f In Ficheros(base & "\cambios")
        Set o = LeerJSON(base & "\cambios\" & f)
        acc = o("accion")
        If acc <> "reclasificar" Then
            avisos = avisos & AplicarCambio(o)
            Mover base, "cambios", CStr(f): nCamb = nCamb + 1
        End If
    Next
    Application.Calculate

    ' 2) apuntes
    For Each f In Ficheros(base & "\apuntes")
        Set o = LeerJSON(base & "\apuntes\" & f)
        nFilas = nFilas + AnadirApunte(o)
        Mover base, "apuntes", CStr(f): nApu = nApu + 1
    Next

    ' 3) reclasificaciones
    For Each f In Ficheros(base & "\cambios")
        Set o = LeerJSON(base & "\cambios\" & f)
        If o("accion") = "reclasificar" Then
            avisos = avisos & Reclasificar(o)
            Mover base, "cambios", CStr(f): nCamb = nCamb + 1
        End If
    Next

    VerMovs.DescribirAccion "Importado desde la app: " & nApu & " apuntes, " & nCamb & " cambios"
    VerMovs.TerminarAccion
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Importado desde la app:" & vbCrLf & _
           "  " & nApu & " apuntes (" & nFilas & " filas en Movimientos)" & vbCrLf & _
           "  " & nCamb & " cambios de categorías / reclasificaciones" & _
           IIf(avisos <> "", vbCrLf & vbCrLf & "Avisos:" & vbCrLf & avisos, ""), vbInformation, "ImportarApp"
    Exit Sub
Fallo:
    VerMovs.TerminarAccion
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox "Error al importar: " & Err.Description & vbCrLf & "(lo ya importado se ha movido a App\importados)", vbExclamation, "ImportarApp"
End Sub

' ---------------------------------------------------------------- apuntes
Private Function AnadirApunte(o As Object) As Long
    Dim fecha As Date, et As String, d As String, nota As String
    fecha = FechaISO(o("fecha"))
    et = Etiqueta(CStr(o("sub")))
    d = Texto(o, "desc"): nota = Texto(o, "nota")
    If nota = "" Then nota = "Desde la app" Else nota = nota & " · desde la app"
    If o("tipo") = "traspaso" Then
        Dim imp2 As Double
        imp2 = o("importe")
        If o.Exists("importe_destino") Then If Not IsNull(o("importe_destino")) Then imp2 = o("importe_destino")
        FilaMov fecha, CStr(o("cuenta")), -Abs(CDbl(o("importe"))), et, d, nota
        FilaMov fecha, CStr(o("destino")), Abs(imp2), et, d, nota
        AnadirApunte = 2
    Else
        FilaMov fecha, CStr(o("cuenta")), CDbl(o("importe")), et, d, nota
        AnadirApunte = 1
    End If
End Function

Private Sub FilaMov(fecha As Date, cuenta As String, importe As Double, et As String, d As String, nota As String)
    Dim ws As Worksheet, r As Long
    Set ws = ThisWorkbook.Worksheets("Movimientos")
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If ws.Cells(r, 10).Formula = "" Then          ' sin fórmulas: se copian de la fila anterior
        ws.Range(ws.Cells(r - 1, 10), ws.Cells(r - 1, 22)).Copy ws.Cells(r, 10)
    End If
    ws.Cells(r, 1).Value = fecha
    ws.Cells(r, 2).Value = cuenta
    ws.Cells(r, 3).Value = importe
    ws.Cells(r, 4).Value = et
    ws.Cells(r, 5).Value = d
    ws.Cells(r, 6).Value = "App"
    ws.Cells(r, 7).Value = "No"
    ws.Cells(r, 9).Value = nota
    VerMovs.PasoIns r, VerMovs.LeerFila(r)
End Sub

' ---------------------------------------------------------------- cambios de categorías
Private Function AplicarCambio(o As Object) As String
    Dim acc As String, cod As String, r As Long, wc As Worksheet, wsb As Worksheet
    Set wc = ThisWorkbook.Worksheets("Categorias")
    Set wsb = ThisWorkbook.Worksheets("Subcategorias")
    acc = o("accion")
    If acc = "eliminar_mov" Then AplicarCambio = VerMovs.EliminarDesdeApp(o): Exit Function
    If acc = "editar_mov" Then
        Dim etq As String
        If o("nuevo").Exists("sub") Then etq = Etiqueta(CStr(o("nuevo")("sub")))
        AplicarCambio = VerMovs.EditarDesdeApp(o, etq): Exit Function
    End If
    cod = o("cod")
    Select Case acc
        Case "cat_nueva"
            If FilaCodigo(wc, cod) > 0 Then Exit Function
            r = PrimeraLibre(wc)
            wc.Cells(r, 1).Value = cod: wc.Cells(r, 2).Value = o("tipo"): wc.Cells(r, 3).Value = o("nombre"): wc.Cells(r, 4).Value = Date
        Case "sub_nueva"
            If FilaCodigo(wsb, cod) > 0 Then Exit Function
            r = PrimeraLibre(wsb)
            wsb.Cells(r, 1).Value = cod: wsb.Cells(r, 2).Value = o("cat"): wsb.Cells(r, 3).Value = o("nombre"): wsb.Cells(r, 4).Value = Date
        Case "renombrar_cat", "renombrar_sub", "baja_cat", "baja_sub", "eliminar_cat", "eliminar_sub"
            Dim ws As Worksheet
            If Right(acc, 3) = "cat" Then Set ws = wc Else Set ws = wsb
            r = FilaCodigo(ws, cod)
            If r = 0 Then AplicarCambio = "  · No encuentro el código " & cod & vbCrLf: Exit Function
            If Left(acc, 9) = "renombrar" Then
                ws.Cells(r, 3).Value = o("nombre")
            ElseIf Left(acc, 4) = "baja" Then
                ws.Cells(r, 5).Value = FechaISO(o("fecha"))
            Else
                Dim col As Long, n As Long
                If ws Is wc Then col = 13 Else col = 12           ' Movimientos: M = cód. cat, L = cód. sub
                With ThisWorkbook.Worksheets("Movimientos")   ' solo cuentan los movimientos desde el 1/1/2027 (2026 es referencia)
                    n = Application.WorksheetFunction.CountIfs(.Columns(col), cod, .Columns(1), ">=" & CLng(DateSerial(2027, 1, 1)))
                End With
                If n > 0 Then
                    AplicarCambio = "  · " & ws.Cells(r, 3).Value & " no se ha eliminado: tiene " & n & " movimientos" & vbCrLf
                Else
                    If ws Is wc Then
                        Dim k As Long                                ' borra también sus subcategorías (vacías)
                        For k = 2 To 301
                            If wsb.Cells(k, 2).Value = cod Then wsb.Range(wsb.Cells(k, 1), wsb.Cells(k, 6)).ClearContents
                        Next
                        ws.Range(ws.Cells(r, 1), ws.Cells(r, 5)).ClearContents
                    Else
                        ws.Range(ws.Cells(r, 1), ws.Cells(r, 6)).ClearContents
                    End If
                End If
            End If
    End Select
End Function

Private Function Reclasificar(o As Object) As String
    Dim ws As Worksheet, et As String, it As Variant, r As Long, falta As Long
    Set ws = ThisWorkbook.Worksheets("Movimientos")
    et = Etiqueta(CStr(o("sub")))
    For Each it In o("movs")
        r = it("fila")
        If Not Coincide(ws, r, it) Then r = BuscarMov(ws, it)
        If r > 0 Then
            Dim antes As Variant
            antes = VerMovs.LeerFila(r)
            ws.Cells(r, 4).Value = et
            VerMovs.PasoMod r, antes, VerMovs.LeerFila(r)
        Else
            falta = falta + 1
        End If
    Next
    If falta > 0 Then Reclasificar = "  · " & falta & " movimientos a reclasificar no se han encontrado" & vbCrLf
End Function

Private Function Coincide(ws As Worksheet, r As Long, it As Variant) As Boolean
    If r < 2 Then Exit Function
    If Not IsDate(ws.Cells(r, 1).Value) Then Exit Function
    Coincide = (Format(ws.Cells(r, 1).Value, "yyyy-mm-dd") = it("fecha")) And (ws.Cells(r, 2).Value = it("cuenta")) _
               And (Abs(ws.Cells(r, 3).Value - it("importe")) < 0.005)
End Function

Private Function BuscarMov(ws As Worksheet, it As Variant) As Long
    Dim r As Long, ult As Long
    ult = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 2 To ult
        If Coincide(ws, r, it) Then BuscarMov = r: Exit Function
    Next
End Function

' ---------------------------------------------------------------- utilidades del libro
Private Function Etiqueta(cod As String) As String
    Dim wsb As Worksheet, wc As Worksheet, r As Long, rc As Long
    Set wsb = ThisWorkbook.Worksheets("Subcategorias"): Set wc = ThisWorkbook.Worksheets("Categorias")
    r = FilaCodigo(wsb, cod)
    If r = 0 Then Etiqueta = "[" & cod & "]": Exit Function
    rc = FilaCodigo(wc, CStr(wsb.Cells(r, 2).Value))
    Etiqueta = IIf(rc > 0, wc.Cells(rc, 3).Value, wsb.Cells(r, 2).Value) & " " & ChrW(8250) & " " & wsb.Cells(r, 3).Value & " [" & cod & "]"
End Function

Private Function FilaCodigo(ws As Worksheet, cod As String) As Long
    Dim m As Variant
    m = Application.Match(cod, ws.Range("A1:A400"), 0)
    If Not IsError(m) Then FilaCodigo = m
End Function

Private Function PrimeraLibre(ws As Worksheet) As Long
    Dim r As Long
    r = 2
    Do While ws.Cells(r, 1).Value <> ""
        r = r + 1
    Loop
    PrimeraLibre = r
End Function

Private Function FechaISO(s As Variant) As Date
    FechaISO = DateSerial(CInt(Left(s, 4)), CInt(Mid(s, 6, 2)), CInt(Mid(s, 9, 2)))
End Function

Private Function Texto(o As Object, k As String) As String
    If o.Exists(k) Then If Not IsNull(o(k)) Then Texto = CStr(o(k))
End Function

' ---------------------------------------------------------------- carpetas y ficheros
Private Function CarpetaApp() As String
    Dim p As String, cand As Variant, fd As Object
    On Error Resume Next
    p = Mid(ThisWorkbook.Names(NOMBRE_RUTA).RefersTo, 3)
    p = Left(p, Len(p) - 1)
    On Error GoTo 0
    If p <> "" Then If Dir(p, vbDirectory) <> "" Then CarpetaApp = p: Exit Function
    p = ThisWorkbook.Path
    If LCase(Left(p, 4)) = "http" Then
        ' https://d.docs.live.net/<id>/Documentos/Personal/Gastos  ->  %OneDrive%\Documentos\Personal\Gastos
        Dim resto As String, i As Long
        resto = Mid(p, InStr(9, p, "/") + 1)
        resto = Mid(resto, InStr(resto, "/") + 1)
        resto = Replace(resto, "/", "\")
        For Each cand In Array(Environ("OneDriveConsumer"), Environ("OneDrive"))
            If cand <> "" Then
                If Dir(cand & "\" & resto, vbDirectory) <> "" Then p = cand & "\" & resto: Exit For
            End If
        Next
    End If
    If Dir(p & "\App", vbDirectory) <> "" Then CarpetaApp = p & "\App": Guardar CarpetaApp: Exit Function
    Set fd = Application.FileDialog(4)   ' msoFileDialogFolderPicker
    fd.Title = "Elige la carpeta App (OneDrive > Documentos > Personal > Gastos > App)"
    If fd.Show = -1 Then CarpetaApp = fd.SelectedItems(1): Guardar CarpetaApp
End Function

Private Sub Guardar(p As String)
    On Error Resume Next
    ThisWorkbook.Names(NOMBRE_RUTA).Delete
    ThisWorkbook.Names.Add Name:=NOMBRE_RUTA, RefersTo:="=""" & p & """", Visible:=False
End Sub

Private Sub Asegurar(p As String)
    If Dir(p, vbDirectory) = "" Then MkDir p
End Sub

Private Function Ficheros(carpeta As String) As Collection
    Dim c As New Collection, n As String, arr() As String, i As Long, j As Long, t As String, tot As Long
    If Dir(carpeta, vbDirectory) = "" Then Set Ficheros = c: Exit Function
    n = Dir(carpeta & "\*.json")
    Do While n <> ""
        tot = tot + 1: ReDim Preserve arr(1 To tot): arr(tot) = n
        n = Dir()
    Loop
    If tot > 0 Then
        For i = 1 To tot - 1                       ' orden por nombre = orden de creación
            For j = i + 1 To tot
                If arr(j) < arr(i) Then t = arr(i): arr(i) = arr(j): arr(j) = t
            Next
        Next
        For i = 1 To tot: c.Add arr(i): Next
    End If
    Set Ficheros = c
End Function

Private Sub Mover(base As String, sub_ As String, nombre As String)
    Dim destino As String
    destino = base & "\importados\" & Format(Now, "yyyymmdd") & "_" & nombre
    If Dir(destino) <> "" Then Kill destino
    Name base & "\" & sub_ & "\" & nombre As destino
    VerMovs.PasoFichero destino, base & "\" & sub_ & "\" & nombre
End Sub

' ---------------------------------------------------------------- JSON (UTF-8)
Private Function LeerJSON(ruta As String) As Object
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile ruta
    txt = st.ReadText: st.Close
    pos = 1
    Set LeerJSON = Valor()
End Function

Private Sub Blancos()
    Do While pos <= Len(txt)
        Select Case Mid(txt, pos, 1)
            Case " ", vbTab, vbCr, vbLf, ChrW(65279): pos = pos + 1
            Case Else: Exit Do
        End Select
    Loop
End Sub

Private Function Valor() As Variant
    Blancos
    Select Case Mid(txt, pos, 1)
        Case "{": Set Valor = Objeto()
        Case "[": Set Valor = Lista()
        Case """": Valor = Cadena()
        Case "t": pos = pos + 4: Valor = True
        Case "f": pos = pos + 5: Valor = False
        Case "n": pos = pos + 4: Valor = Null
        Case Else: Valor = Numero()
    End Select
End Function

Private Function Objeto() As Object
    Dim d As Object, k As String
    Set d = CreateObject("Scripting.Dictionary")
    pos = pos + 1: Blancos
    If Mid(txt, pos, 1) = "}" Then pos = pos + 1: Set Objeto = d: Exit Function
    Do
        Blancos
        k = Cadena()
        Blancos
        pos = pos + 1                     ' :
        Blancos
        d.Add k, Valor()
        Blancos
        If Mid(txt, pos, 1) = "," Then pos = pos + 1 Else pos = pos + 1: Exit Do
    Loop
    Set Objeto = d
End Function

Private Function Lista() As Collection
    Dim c As New Collection
    pos = pos + 1: Blancos
    If Mid(txt, pos, 1) = "]" Then pos = pos + 1: Set Lista = c: Exit Function
    Do
        Blancos
        c.Add Valor()
        Blancos
        If Mid(txt, pos, 1) = "," Then pos = pos + 1 Else pos = pos + 1: Exit Do
    Loop
    Set Lista = c
End Function

Private Function Cadena() As String
    Dim s As String, ch As String
    pos = pos + 1
    Do While pos <= Len(txt)
        ch = Mid(txt, pos, 1)
        If ch = """" Then pos = pos + 1: Exit Do
        If ch = "\" Then
            pos = pos + 1: ch = Mid(txt, pos, 1)
            Select Case ch
                Case "n": s = s & vbLf
                Case "t": s = s & vbTab
                Case "r": s = s & vbCr
                Case "u": s = s & ChrW(CLng("&H" & Mid(txt, pos + 1, 4))): pos = pos + 4
                Case Else: s = s & ch
            End Select
        Else
            s = s & ch
        End If
        pos = pos + 1
    Loop
    Cadena = s
End Function

Private Function Numero() As Double
    Dim ini As Long
    ini = pos
    Do While pos <= Len(txt) And InStr("+-0123456789.eE", Mid(txt, pos, 1)) > 0
        pos = pos + 1
    Loop
    Numero = Val(Mid(txt, ini, pos - ini))
End Function
