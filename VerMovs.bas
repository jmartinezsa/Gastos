Attribute VB_Name = "VerMovs"
' ============================================================================
' VerMovs  -  hoja «Ver movimientos» (como en el libro de clases):
'   · filtra por mes, año o todo, por cuenta, categoría, tipo y texto; o «Posibles duplicados»
'   · se corrige escribiendo encima de las casillas amarillas (fecha, cuenta, importe, categoría,
'     descripción, notas) y se elimina con «x Eliminar» (en un traspaso, pregunta por la otra parte)
'   · Deshacer: las 5 últimas acciones (correcciones, eliminaciones e importaciones de la app).
'     La lista se vacía al cerrar el Excel.
' ============================================================================
Option Explicit

Private Const HV As String = "Ver movimientos"
Private Const PRIMERA As Long = 9          ' primera fila de la lista
Private Const MAX_FILAS As Long = 3000
Private Const MAX_DESHACER As Long = 5

Private mPila As Collection                ' acciones para deshacer (cada una: Array(descripción, Collection de pasos))
Private mActual As Collection              ' pasos de la acción en curso
Private mDescActual As String
Private mOcupado As Boolean
Private mSoloDup As Boolean

' ============================================================================ abrir y pintar
Public Sub AbrirVerMovimientos()
    Dim w As Worksheet
    Set w = HojaVer()
    MenuInicio.MostrarHoja HV
    Refrescar
End Sub

Private Function HojaVer() As Worksheet
    Dim w As Worksheet
    On Error Resume Next
    Set w = ThisWorkbook.Worksheets(HV)
    On Error GoTo 0
    If w Is Nothing Then
        Set w = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("Movimientos"))
        w.Name = HV
        MontarHoja w
    End If
    Set HojaVer = w
End Function

Private Sub MontarHoja(w As Worksheet)
    Dim c As Variant, i As Long
    mOcupado = True
    w.Cells.Font.Name = "Arial": w.Cells.Font.Size = 10
    ActiveWindow.DisplayGridlines = False
    w.Range("B1").Value = "Movimientos": w.Range("B1").Font.Size = 16: w.Range("B1").Font.Bold = True
    w.Range("B1").Font.Color = RGB(31, 56, 100)
    w.Range("B2").Value = "Elige el periodo y los filtros (casillas amarillas de arriba). Para corregir, escribe encima de las casillas amarillas de la lista. " & _
                          "«" & ChrW(10005) & " Eliminar» borra el movimiento. «Deshacer» vuelve atrás (5 últimas acciones)."
    w.Range("B2").Font.Color = RGB(107, 114, 128): w.Range("B2").Font.Italic = True
    c = Array("Periodo", "Año", "Mes", "Cuenta", "Categoría", "Tipo", "Buscar texto")
    For i = 0 To 6
        With w.Cells(4, 2 + i)
            .Value = c(i): .Font.Bold = True: .Font.Size = 9: .Font.Color = RGB(107, 114, 128)
        End With
        With w.Cells(5, 2 + i)
            .Interior.Color = RGB(255, 242, 204): .Font.Color = RGB(0, 0, 255): .Font.Bold = True
            .BorderAround xlContinuous, xlThin, , RGB(186, 117, 23)
            .HorizontalAlignment = xlCenter
        End With
    Next
    w.Range("B5").Value = "Mes"
    w.Range("C5").Value = Year(Date)
    w.Range("D5").Value = NombreMes(Month(Date))
    w.Range("E5").Value = "(todas)": w.Range("F5").Value = "(todas)": w.Range("G5").Value = "(todos)"
    Lista w.Range("B5"), "Mes,Año,Todo"
    Lista w.Range("C5"), "2026,2027,2028,2029,2030,2031,2032"
    Lista w.Range("D5"), "enero,febrero,marzo,abril,mayo,junio,julio,agosto,septiembre,octubre,noviembre,diciembre"
    Lista w.Range("G5"), "(todos),Gasto,Ingreso,Transferencia,Reembolsable"
    w.Range("H5").HorizontalAlignment = xlLeft
    ' cabecera de la lista
    c = Array("Fecha", "Cuenta", "Importe", "Moneda", "Categoría " & ChrW(8250) & " Subcategoría", "Descripción", "Notas", "Origen", "", "fila")
    For i = 0 To 9
        With w.Cells(8, 2 + i)
            .Value = c(i): .Font.Bold = True: .Font.Color = RGB(255, 255, 255): .Interior.Color = RGB(31, 56, 100)
            .HorizontalAlignment = xlCenter
        End With
    Next
    w.Columns("A").ColumnWidth = 2
    w.Columns("B").ColumnWidth = 11: w.Columns("C").ColumnWidth = 16: w.Columns("D").ColumnWidth = 12: w.Columns("E").ColumnWidth = 14
    w.Columns("F").ColumnWidth = 40: w.Columns("G").ColumnWidth = 36: w.Columns("H").ColumnWidth = 24: w.Columns("I").ColumnWidth = 9
    w.Columns("J").ColumnWidth = 11: w.Columns("K").Hidden = True
    w.Columns("Y:AA").Hidden = True
    w.Rows(5).RowHeight = 20
    ' botones
    Dim x As Double
    x = w.Range("J4").Left
    Boton w, "vm_ant", ChrW(8249) & " Anterior", w.Range("J5").Left, w.Range("J5").Top - 1, 70, "VerMovs.PeriodoAnterior", RGB(230, 241, 251), RGB(12, 68, 124)
    Boton w, "vm_sig", "Siguiente " & ChrW(8250), w.Range("J5").Left + 74, w.Range("J5").Top - 1, 70, "VerMovs.PeriodoSiguiente", RGB(230, 241, 251), RGB(12, 68, 124)
    Boton w, "vm_quitar", "Quitar filtros", w.Range("J5").Left + 148, w.Range("J5").Top - 1, 84, "VerMovs.QuitarFiltros", RGB(241, 239, 232), RGB(68, 68, 65)
    Boton w, "vm_dup", "Posibles duplicados", w.Range("J5").Left + 236, w.Range("J5").Top - 1, 118, "VerMovs.VerDuplicados", RGB(250, 238, 218), RGB(99, 56, 6)
    Boton w, "vm_desh", ChrW(8630) & " Deshacer", w.Range("J5").Left + 358, w.Range("J5").Top - 1, 84, "VerMovs.Deshacer", RGB(238, 237, 254), RGB(60, 52, 137)
    ActiveWindow.FreezePanes = False
    w.Activate
    w.Range("A9").Select
    ActiveWindow.FreezePanes = True
    w.Range("A1").Select
    mOcupado = False
End Sub

Private Sub Boton(w As Worksheet, nombre As String, texto As String, x As Double, y As Double, ancho As Double, macro As String, fondo As Long, letra As Long)
    Dim s As Shape
    Set s = w.Shapes.AddShape(msoShapeRoundedRectangle, x, y, ancho, 20)
    s.Name = nombre
    s.Fill.ForeColor.RGB = fondo
    s.Line.ForeColor.RGB = letra: s.Line.Weight = 0.75
    s.Placement = xlFreeFloating
    With s.TextFrame2
        .TextRange.Text = texto
        .TextRange.Font.Name = "Arial": .TextRange.Font.Size = 9: .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = letra
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .VerticalAnchor = msoAnchorMiddle
        .MarginLeft = 1: .MarginRight = 1: .MarginTop = 0: .MarginBottom = 0
        .WordWrap = msoFalse
    End With
    s.OnAction = "'" & ThisWorkbook.Name & "'!" & macro
End Sub

Private Sub Lista(c As Range, valores As String)
    With c.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=valores
        .IgnoreBlank = True: .InCellDropdown = True: .ShowError = False
    End With
End Sub

Private Function NombreMes(m As Long) As String
    NombreMes = Split("enero,febrero,marzo,abril,mayo,junio,julio,agosto,septiembre,octubre,noviembre,diciembre", ",")(m - 1)
End Function

Private Function NumMes(s As String) As Long
    Dim i As Long
    For i = 1 To 12
        If LCase(Trim(s)) = NombreMes(i) Then NumMes = i: Exit Function
    Next
    If IsNumeric(s) Then NumMes = CLng(s)
    If NumMes < 1 Or NumMes > 12 Then NumMes = Month(Date)
End Function

' listas de cuentas y categorías (columnas ocultas Y y Z) para los filtros
Private Sub ListasFiltro(w As Worksheet)
    Dim wc As Worksheet, wk As Worksheet, r As Long, n As Long
    Set wc = ThisWorkbook.Worksheets("Cuentas"): Set wk = ThisWorkbook.Worksheets("Categorias")
    w.Range("Y1:Z200").ClearContents
    w.Range("Y1").Value = "(todas)": n = 1
    For r = 2 To 60
        If wc.Cells(r, 1).Value <> "" Then n = n + 1: w.Cells(n, 25).Value = wc.Cells(r, 1).Value
    Next
    w.Range("Z1").Value = "(todas)": n = 1
    For r = 2 To 120
        If wk.Cells(r, 3).Value <> "" Then n = n + 1: w.Cells(n, 26).Value = wk.Cells(r, 3).Value
    Next
    Lista w.Range("E5"), "=$Y$1:$Y$" & w.Cells(w.Rows.Count, 25).End(xlUp).Row
    Lista w.Range("F5"), "=$Z$1:$Z$" & w.Cells(w.Rows.Count, 26).End(xlUp).Row
End Sub

Public Sub Refrescar()
    Dim w As Worksheet, wm As Worksheet, d As Variant, ult As Long, i As Long, m As Long, k As Long
    Dim modo As String, anio As Long, mes As Long, desde As Date, hasta As Date
    Dim fCta As String, fCat As String, fTipo As String, fTxt As String, t As String
    Dim idx() As Long, clave() As Double, dup As Object, kk As String
    Dim ing As Double, gas As Double, tra As Long
    Set w = HojaVer(): Set wm = ThisWorkbook.Worksheets("Movimientos")
    mOcupado = True
    Application.ScreenUpdating = False
    On Error GoTo Fin
    ListasFiltro w
    modo = CStr(w.Range("B5").Value): If modo = "" Then modo = "Mes"
    anio = Val(w.Range("C5").Value): If anio < 2000 Then anio = Year(Date)
    mes = NumMes(CStr(w.Range("D5").Value))
    Select Case modo
        Case "Año": desde = DateSerial(anio, 1, 1): hasta = DateSerial(anio, 12, 31)
        Case "Todo": desde = DateSerial(1990, 1, 1): hasta = DateSerial(2100, 12, 31)
        Case Else: modo = "Mes": desde = DateSerial(anio, mes, 1): hasta = DateSerial(anio, mes + 1, 0)
    End Select
    fCta = CStr(w.Range("E5").Value): If fCta = "(todas)" Then fCta = ""
    fCat = CStr(w.Range("F5").Value): If fCat = "(todas)" Then fCat = ""
    fTipo = CStr(w.Range("G5").Value): If fTipo = "(todos)" Then fTipo = ""
    fTxt = LCase(Trim(CStr(w.Range("H5").Value)))

    ult = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
    If ult < 2 Then ult = 2
    d = wm.Range("A1:Q" & ult).Value
    If mSoloDup Then
        Set dup = CreateObject("Scripting.Dictionary")
        For i = 2 To ult
            If IsDate(d(i, 1)) Then
                kk = ClaveDup(d, i)
                dup(kk) = dup(kk) + 1
            End If
        Next
    End If
    ReDim idx(1 To ult): ReDim clave(1 To ult)
    For i = 2 To ult
        If IsDate(d(i, 1)) Then
            If d(i, 1) >= desde And d(i, 1) <= hasta Then
                If (fCta = "" Or CStr(d(i, 2)) = fCta) And (fCat = "" Or CStr(d(i, 14)) = fCat) And (fTipo = "" Or CStr(d(i, 11)) = fTipo) Then
                    If fTxt = "" Or InStr(1, LCase(d(i, 4) & " " & d(i, 5) & " " & d(i, 9)), fTxt) > 0 Then
                        If Not mSoloDup Then
                            m = m + 1
                        ElseIf dup(ClaveDup(d, i)) > 1 Then
                            m = m + 1
                        Else
                            GoTo Sigue
                        End If
                        idx(m) = i: clave(m) = CDbl(d(i, 1)) * 100000# + i
                        If m >= MAX_FILAS Then Exit For
                    End If
                End If
            End If
        End If
Sigue:
    Next
    If m > 1 Then Ordenar idx, clave, 1, m       ' más recientes arriba (en duplicados, juntos)
    ' borrar lo anterior
    k = w.Cells(w.Rows.Count, 11).End(xlUp).Row
    If k < PRIMERA Then k = PRIMERA
    With w.Range(w.Cells(PRIMERA, 2), w.Cells(k + 2, 11))
        .ClearContents: .ClearFormats: .Validation.Delete
    End With
    If m > 0 Then
        Dim o() As Variant
        ReDim o(1 To m, 1 To 10)
        For k = 1 To m
            i = idx(k)
            o(k, 1) = d(i, 1): o(k, 2) = d(i, 2): o(k, 3) = d(i, 3): o(k, 4) = d(i, 10): o(k, 5) = d(i, 4)
            o(k, 6) = d(i, 5): o(k, 7) = d(i, 9): o(k, 8) = d(i, 6): o(k, 9) = ChrW(10005) & " Eliminar": o(k, 10) = i
            Select Case CStr(d(i, 11))
                Case "Ingreso": ing = ing + Val(d(i, 17))
                Case "Gasto": gas = gas - Val(d(i, 17))
                Case "Transferencia": tra = tra + 1
            End Select
        Next
        With w.Range(w.Cells(PRIMERA, 2), w.Cells(PRIMERA + m - 1, 11))
            .Value = o
            .Font.Name = "Arial": .Font.Size = 10
        End With
        w.Range(w.Cells(PRIMERA, 2), w.Cells(PRIMERA + m - 1, 2)).NumberFormat = "dd/mm/yyyy"
        w.Range(w.Cells(PRIMERA, 4), w.Cells(PRIMERA + m - 1, 4)).NumberFormat = "#,##0.00;[Red]-#,##0.00"
        Dim colL As Variant
        For Each colL In Array("B", "C", "D", "F", "G", "H")
            With w.Range(w.Cells(PRIMERA, colL), w.Cells(PRIMERA + m - 1, colL))
                .Interior.Color = RGB(255, 242, 204): .Font.Color = RGB(0, 0, 255)
            End With
        Next
        w.Range(w.Cells(PRIMERA, 5), w.Cells(PRIMERA + m - 1, 5)).Font.Color = RGB(107, 114, 128)
        w.Range(w.Cells(PRIMERA, 9), w.Cells(PRIMERA + m - 1, 9)).Font.Color = RGB(107, 114, 128)
        With w.Range(w.Cells(PRIMERA, 10), w.Cells(PRIMERA + m - 1, 10))
            .Font.Color = RGB(192, 0, 0): .Font.Underline = xlUnderlineStyleSingle: .HorizontalAlignment = xlCenter
        End With
        w.Range(w.Cells(PRIMERA, 5), w.Cells(PRIMERA + m - 1, 5)).HorizontalAlignment = xlCenter
        With w.Range(w.Cells(PRIMERA, 3), w.Cells(PRIMERA + m - 1, 3)).Validation
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=ListaCuentas"
        End With
        With w.Range(w.Cells(PRIMERA, 6), w.Cells(PRIMERA + m - 1, 6)).Validation
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=ListaCat"
        End With
        With w.Range(w.Cells(PRIMERA, 2), w.Cells(PRIMERA + m - 1, 10)).Borders(xlInsideHorizontal)
            .LineStyle = xlContinuous: .Color = RGB(230, 230, 230)
        End With
    Else
        w.Cells(PRIMERA, 2).Value = IIf(mSoloDup, "(no hay posibles duplicados en este periodo)", "(no hay movimientos con esos filtros en este periodo)")
        w.Cells(PRIMERA, 2).Font.Color = RGB(107, 114, 128)
    End If
    Select Case modo
        Case "Mes": t = "Movimientos de " & NombreMes(mes) & " de " & anio
        Case "Año": t = "Movimientos de " & anio
        Case Else: t = "Todos los movimientos"
    End Select
    If mSoloDup Then t = t & " " & ChrW(183) & " posibles duplicados (misma fecha, cuenta, importe y categoría)"
    w.Range("B1").Value = t
    w.Range("B6").Value = m & IIf(m = 1, " movimiento", " movimientos") & IIf(m >= MAX_FILAS, " (solo se ven " & MAX_FILAS & ": acota el periodo)", "") & _
                          "   " & ChrW(183) & "   Ingresos " & Format(ing, "#,##0.00") & " " & ChrW(8364) & "   " & ChrW(183) & "   Gastos " & Format(gas, "#,##0.00") & " " & ChrW(8364) & _
                          "   " & ChrW(183) & "   Resultado " & Format(ing - gas, "#,##0.00") & " " & ChrW(8364) & IIf(tra > 0, "   " & ChrW(183) & "   " & tra & " filas de traspasos", "")
    w.Range("B6").Font.Bold = True
    w.Range("B6").Font.Color = IIf(ing - gas >= 0, RGB(30, 123, 69), RGB(163, 45, 45))
Fin:
    Application.ScreenUpdating = True
    mOcupado = False
    If Err.Number <> 0 Then MsgBox "No se pudo mostrar la lista: " & Err.Description, vbExclamation, "Movimientos"
End Sub

Private Function ClaveDup(d As Variant, ByVal i As Long) As String
    ClaveDup = CLng(d(i, 1)) & "|" & d(i, 2) & "|" & Format(Val(d(i, 3)), "0.00") & "|" & d(i, 4)
End Function

Private Sub Ordenar(idx() As Long, clave() As Double, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, p As Double, ti As Long, tc As Double
    i = lo: j = hi: p = clave((lo + hi) \ 2)
    Do While i <= j
        Do While clave(i) > p: i = i + 1: Loop
        Do While clave(j) < p: j = j - 1: Loop
        If i <= j Then
            tc = clave(i): clave(i) = clave(j): clave(j) = tc
            ti = idx(i): idx(i) = idx(j): idx(j) = ti
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then Ordenar idx, clave, lo, j
    If i < hi Then Ordenar idx, clave, i, hi
End Sub

' ============================================================================ botones
Public Sub PeriodoAnterior(): MoverPeriodo -1: End Sub
Public Sub PeriodoSiguiente(): MoverPeriodo 1: End Sub

Private Sub MoverPeriodo(ByVal paso As Long)
    Dim w As Worksheet, anio As Long, mes As Long
    Set w = HojaVer()
    anio = Val(w.Range("C5").Value): If anio < 2000 Then anio = Year(Date)
    mes = NumMes(CStr(w.Range("D5").Value))
    mOcupado = True
    If w.Range("B5").Value = "Año" Then
        w.Range("C5").Value = anio + paso
    Else
        w.Range("B5").Value = "Mes"
        mes = mes + paso
        If mes < 1 Then mes = 12: anio = anio - 1
        If mes > 12 Then mes = 1: anio = anio + 1
        w.Range("C5").Value = anio: w.Range("D5").Value = NombreMes(mes)
    End If
    mOcupado = False
    Refrescar
End Sub

Public Sub QuitarFiltros()
    Dim w As Worksheet
    Set w = HojaVer()
    mOcupado = True
    w.Range("E5").Value = "(todas)": w.Range("F5").Value = "(todas)": w.Range("G5").Value = "(todos)": w.Range("H5").Value = ""
    mSoloDup = False
    mOcupado = False
    Refrescar
End Sub

Public Sub VerDuplicados()
    mSoloDup = Not mSoloDup
    Refrescar
    If mSoloDup Then
        HojaVer().Shapes("vm_dup").TextFrame2.TextRange.Text = "Ver todos"
    Else
        HojaVer().Shapes("vm_dup").TextFrame2.TextRange.Text = "Posibles duplicados"
    End If
End Sub

' ============================================================================ eventos (los llama ThisWorkbook)
Public Sub CambioEnHoja(ByVal Target As Range)
    Dim w As Worksheet, c As Range, zona As Range, r As Long, fila As Long, col As Long, v As Variant
    Dim antes As Variant, despues As Variant, n As Long, msgAviso As String
    If mOcupado Then Exit Sub
    Set w = Target.Worksheet
    If Not Intersect(Target, w.Range("B5:H5")) Is Nothing Then
        Refrescar
        Exit Sub
    End If
    Set zona = Intersect(Target, w.Range(w.Cells(PRIMERA, 2), w.Cells(PRIMERA + MAX_FILAS, 10)))
    If zona Is Nothing Then Exit Sub
    Dim wm As Worksheet
    Set wm = ThisWorkbook.Worksheets("Movimientos")
    EmpezarAccion "Corrección en Movimientos"
    For Each c In zona.Cells
        r = c.Row
        fila = Val(w.Cells(r, 11).Value)
        col = 0
        Select Case c.Column
            Case 2: col = 1
            Case 3: col = 2
            Case 4: col = 3
            Case 6: col = 4
            Case 7: col = 5
            Case 8: col = 9
        End Select
        If fila >= 2 And col > 0 Then
            v = c.Value
            If col = 1 And Not IsDate(v) Then msgAviso = "La fecha no es válida (" & v & ")": GoTo SigueC
            If col = 3 And Not IsNumeric(v) Then msgAviso = "El importe no es un número (" & v & ")": GoTo SigueC
            antes = LeerFila(fila)
            If col = 1 Then wm.Cells(fila, col).Value = CDate(v) Else wm.Cells(fila, col).Value = v
            despues = LeerFila(fila)
            PasoMod fila, antes, despues
            n = n + 1
            mDescActual = "Corregido: " & Format(despues(1), "dd/mm/yyyy") & " " & despues(2) & " " & Format(despues(3), "#,##0.00") & _
                          IIf(n > 1, " (y " & n - 1 & " más)", "")
        End If
SigueC:
    Next
    TerminarAccion
    If msgAviso <> "" Then MsgBox msgAviso & ". No se ha cambiado esa casilla.", vbExclamation, "Movimientos"
    Refrescar
End Sub

Public Sub Clic(ByVal Target As Range)
    Dim w As Worksheet, r As Long, fila As Long
    If mOcupado Then Exit Sub
    If Target.Cells.Count <> 1 Then Exit Sub
    If Target.Column <> 10 Or Target.Row < PRIMERA Then Exit Sub
    Set w = Target.Worksheet
    fila = Val(w.Cells(Target.Row, 11).Value)
    If fila < 2 Then Exit Sub
    mOcupado = True
    w.Cells(Target.Row, 1).Select
    mOcupado = False
    EliminarMovimiento fila
End Sub

Private Sub EliminarMovimiento(ByVal fila As Long)
    Dim wm As Worksheet, v As Variant, otra As Long, resp As VbMsgBoxResult, txt As String
    Set wm = ThisWorkbook.Worksheets("Movimientos")
    v = LeerFila(fila)
    txt = Format(v(1), "dd/mm/yyyy") & "  " & v(2) & "  " & Format(v(3), "#,##0.00") & vbCrLf & v(4) & IIf(v(5) <> "", vbCrLf & v(5), "")
    If MsgBox("¿Eliminar este movimiento?" & vbCrLf & vbCrLf & txt, vbYesNo + vbQuestion, "Eliminar movimiento") <> vbYes Then Exit Sub
    otra = OtraParte(fila)
    If otra > 0 Then
        Dim w2 As Variant
        w2 = LeerFila(otra)
        resp = MsgBox("Es un traspaso. ¿Elimino también la otra parte?" & vbCrLf & vbCrLf & _
                      Format(w2(1), "dd/mm/yyyy") & "  " & w2(2) & "  " & Format(w2(3), "#,##0.00"), vbYesNoCancel + vbQuestion, "Eliminar movimiento")
        If resp = vbCancel Then Exit Sub
        If resp = vbNo Then otra = 0
    End If
    EmpezarAccion "Eliminado: " & Format(v(1), "dd/mm/yyyy") & " " & v(2) & " " & Format(v(3), "#,##0.00") & IIf(otra > 0, " (y la otra parte del traspaso)", "")
    If otra > fila Then BorrarFilaMov otra: BorrarFilaMov fila Else BorrarFilaMov fila: If otra > 0 Then BorrarFilaMov otra
    TerminarAccion
    Refrescar
End Sub

' la otra parte de un traspaso: fila vecina, misma fecha, tipo Transferencia, signo contrario
Private Function OtraParte(ByVal fila As Long) As Long
    Dim wm As Worksheet, r As Variant
    Set wm = ThisWorkbook.Worksheets("Movimientos")
    If wm.Cells(fila, 11).Value <> "Transferencia" Then Exit Function
    For Each r In Array(fila + 1, fila - 1)
        If r >= 2 Then
            If wm.Cells(r, 11).Value = "Transferencia" And wm.Cells(r, 1).Value = wm.Cells(fila, 1).Value _
               And Sgn(wm.Cells(r, 3).Value) = -Sgn(wm.Cells(fila, 3).Value) And wm.Cells(r, 2).Value <> wm.Cells(fila, 2).Value Then
                OtraParte = r: Exit Function
            End If
        End If
    Next
End Function

' ============================================================================ cambios pedidos desde la app
' o = { accion: "eliminar_mov", movs: [ {fila, fecha, cuenta, importe, desc} ] }
Public Function EliminarDesdeApp(o As Object) As String
    Dim it As Variant, r As Long, filas As Collection, i As Long, j As Long, falta As Long, arr() As Long, t As Long
    Set filas = New Collection
    For Each it In o("movs")
        r = BuscarFilaApp(it)
        If r > 0 Then filas.Add r Else falta = falta + 1
    Next
    If filas.Count > 0 Then
        ReDim arr(1 To filas.Count)
        For i = 1 To filas.Count: arr(i) = filas(i): Next
        For i = 1 To UBound(arr) - 1           ' de abajo arriba
            For j = i + 1 To UBound(arr)
                If arr(j) > arr(i) Then t = arr(i): arr(i) = arr(j): arr(j) = t
            Next
        Next
        For i = 1 To UBound(arr)
            If i = 1 Or arr(i) <> arr(IIf(i > 1, i - 1, 1)) Then BorrarFilaMov arr(i)
        Next
    End If
    If falta > 0 Then EliminarDesdeApp = "  · " & falta & " movimientos a eliminar no se han encontrado (¿ya estaban borrados?)" & vbCrLf
End Function

' o = { accion: "editar_mov", fila, fecha, cuenta, importe, desc,  nuevo: {fecha, cuenta, importe, sub, desc, nota} }
Public Function EditarDesdeApp(o As Object, etiqueta As String) As String
    Dim r As Long, wm As Worksheet, nv As Object, antes As Variant
    Set wm = ThisWorkbook.Worksheets("Movimientos")
    r = BuscarFilaApp(o)
    If r = 0 Then EditarDesdeApp = "  · Un movimiento a corregir no se ha encontrado" & vbCrLf: Exit Function
    Set nv = o("nuevo")
    antes = LeerFila(r)
    If nv.Exists("fecha") Then wm.Cells(r, 1).Value = DateSerial(CInt(Left(nv("fecha"), 4)), CInt(Mid(nv("fecha"), 6, 2)), CInt(Mid(nv("fecha"), 9, 2)))
    If nv.Exists("cuenta") Then wm.Cells(r, 2).Value = nv("cuenta")
    If nv.Exists("importe") Then wm.Cells(r, 3).Value = CDbl(nv("importe"))
    If etiqueta <> "" Then wm.Cells(r, 4).Value = etiqueta
    If nv.Exists("desc") Then wm.Cells(r, 5).Value = nv("desc")
    If nv.Exists("nota") Then wm.Cells(r, 9).Value = nv("nota")
    PasoMod r, antes, LeerFila(r)
End Function

Private Function BuscarFilaApp(ByVal it As Variant) As Long
    Dim wm As Worksheet, r As Long, ult As Long
    Set wm = ThisWorkbook.Worksheets("Movimientos")
    r = Val(it("fila"))
    If CoincideApp(wm, r, it) Then BuscarFilaApp = r: Exit Function
    ult = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
    For r = 2 To ult
        If CoincideApp(wm, r, it) Then BuscarFilaApp = r: Exit Function
    Next
End Function

Private Function CoincideApp(wm As Worksheet, ByVal r As Long, ByVal it As Variant) As Boolean
    If r < 2 Then Exit Function
    If Not IsDate(wm.Cells(r, 1).Value) Then Exit Function
    CoincideApp = (Format(wm.Cells(r, 1).Value, "yyyy-mm-dd") = it("fecha")) And (CStr(wm.Cells(r, 2).Value) = CStr(it("cuenta"))) _
                  And (Abs(Val(wm.Cells(r, 3).Value) - CDbl(it("importe"))) < 0.005)
End Function

' ============================================================================ deshacer
Public Sub EmpezarAccion(desc As String)
    Set mActual = New Collection
    mDescActual = desc
End Sub

Public Sub DescribirAccion(desc As String)
    mDescActual = desc
End Sub

Public Sub TerminarAccion()
    If mActual Is Nothing Then Exit Sub
    If mActual.Count > 0 Then
        If mPila Is Nothing Then Set mPila = New Collection
        mPila.Add Array(mDescActual & "  (" & Format(Now, "hh:mm") & ")", mActual)
        Do While mPila.Count > MAX_DESHACER: mPila.Remove 1: Loop
    End If
    Set mActual = Nothing
End Sub

Public Sub PasoIns(ByVal fila As Long, valores As Variant)
    If mActual Is Nothing Then Exit Sub
    mActual.Add Array("ins", fila, valores, Empty)
End Sub

Public Sub PasoMod(ByVal fila As Long, antes As Variant, despues As Variant)
    If mActual Is Nothing Then Exit Sub
    mActual.Add Array("mod", fila, antes, despues)
End Sub

Public Sub PasoFichero(actual As String, original As String)
    If mActual Is Nothing Then Exit Sub
    mActual.Add Array("fic", 0, actual, original)
End Sub

Public Sub Deshacer()
    Dim acc As Variant, pasos As Collection, i As Long, p As Variant, txtLista As String, r As Long, falla As Long
    If mPila Is Nothing Then Set mPila = New Collection
    If mPila.Count = 0 Then
        MsgBox "No hay nada que deshacer." & vbCrLf & "(Se guardan las 5 últimas acciones desde que abriste el Excel.)", vbInformation, "Deshacer"
        Exit Sub
    End If
    For i = mPila.Count To 1 Step -1
        txtLista = txtLista & IIf(i = mPila.Count, ChrW(9654) & " ", "    ") & mPila(i)(0) & vbCrLf
    Next
    If MsgBox("Últimas acciones (la de arriba es la que se deshace):" & vbCrLf & vbCrLf & txtLista & vbCrLf & _
              "¿Deshacer «" & mPila(mPila.Count)(0) & "»?", vbYesNo + vbQuestion, "Deshacer") <> vbYes Then Exit Sub
    acc = mPila(mPila.Count)
    Set pasos = acc(1)
    Application.ScreenUpdating = False
    mOcupado = True
    For i = pasos.Count To 1 Step -1
        p = pasos(i)
        Select Case p(0)
            Case "ins"                                   ' se añadió una fila: quitarla
                r = BuscarFila(p(1), p(2))
                If r > 0 Then QuitarFila r Else falla = falla + 1
            Case "del"                                   ' se borró una fila: volver a ponerla
                PonerFila p(1), p(2)
            Case "mod"                                   ' se cambió una fila: volver a lo de antes
                r = BuscarFila(p(1), p(3))
                If r > 0 Then EscribirFila r, p(2) Else falla = falla + 1
            Case "fic"                                   ' se movió un fichero de la app: devolverlo
                On Error Resume Next
                If Dir(CStr(p(2))) <> "" And Dir(CStr(p(3))) = "" Then Name CStr(p(2)) As CStr(p(3))
                On Error GoTo 0
        End Select
    Next
    mPila.Remove mPila.Count
    mOcupado = False
    Application.ScreenUpdating = True
    If HojaVisible() Then Refrescar
    MsgBox "Deshecho: " & acc(0) & IIf(falla > 0, vbCrLf & vbCrLf & falla & " filas ya no estaban como se dejaron (se cambiaron después) y no se han tocado.", ""), _
           vbInformation, "Deshacer"
End Sub

Private Function HojaVisible() As Boolean
    On Error Resume Next
    HojaVisible = (ThisWorkbook.Worksheets(HV).Visible = xlSheetVisible)
End Function

' ============================================================================ filas de Movimientos
Public Function LeerFila(ByVal fila As Long) As Variant
    Dim v As Variant, o(1 To 9) As Variant, i As Long
    v = ThisWorkbook.Worksheets("Movimientos").Range("A" & fila & ":I" & fila).Value
    For i = 1 To 9: o(i) = v(1, i): Next
    LeerFila = o
End Function

Private Sub EscribirFila(ByVal fila As Long, v As Variant)
    Dim o(1 To 1, 1 To 9) As Variant, i As Long
    For i = 1 To 9: o(1, i) = v(i): Next
    ThisWorkbook.Worksheets("Movimientos").Range("A" & fila & ":I" & fila).Value = o
End Sub

Private Function IgualFila(ByVal fila As Long, v As Variant) As Boolean
    Dim a As Variant, i As Long
    If fila < 2 Then Exit Function
    a = LeerFila(fila)
    For i = 1 To 9
        If IsNumeric(a(i)) And IsNumeric(v(i)) And Not IsEmpty(a(i)) And Not IsEmpty(v(i)) Then
            If Abs(CDbl(a(i)) - CDbl(v(i))) > 0.005 Then Exit Function
        ElseIf CStr(a(i)) <> CStr(v(i)) Then
            Exit Function
        End If
    Next
    IgualFila = True
End Function

Private Function BuscarFila(ByVal pref As Long, v As Variant) As Long
    Dim wm As Worksheet, r As Long, ult As Long
    If IgualFila(pref, v) Then BuscarFila = pref: Exit Function
    Set wm = ThisWorkbook.Worksheets("Movimientos")
    ult = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
    For r = 2 To ult
        If IgualFila(r, v) Then BuscarFila = r: Exit Function
    Next
End Function

' borra una fila de Movimientos y lo apunta para deshacer
Public Sub BorrarFilaMov(ByVal fila As Long)
    If Not mActual Is Nothing Then mActual.Add Array("del", fila, LeerFila(fila), Empty)
    QuitarFila fila
End Sub

Private Sub QuitarFila(ByVal fila As Long)
    Dim wm As Worksheet
    Set wm = ThisWorkbook.Worksheets("Movimientos")
    wm.Rows(fila).Delete
    ArreglarAux fila
End Sub

Private Sub PonerFila(ByVal fila As Long, v As Variant)
    Dim wm As Worksheet, ult As Long, src As Long
    Set wm = ThisWorkbook.Worksheets("Movimientos")
    ult = wm.Cells(wm.Rows.Count, 1).End(xlUp).Row
    If fila > ult + 1 Then fila = ult + 1
    If fila < 2 Then fila = 2
    wm.Rows(fila).Insert
    If fila > ult Then src = fila - 1 Else src = fila + 1
    wm.Range("A" & src & ":V" & src).Copy wm.Range("A" & fila)       ' formatos, listas y fórmulas
    EscribirFila fila, v
    ArreglarAux fila
End Sub

' columnas U y V: contadores que se apoyan en la fila de arriba
Private Sub ArreglarAux(ByVal fila As Long)
    Dim wm As Worksheet, r As Long
    Set wm = ThisWorkbook.Worksheets("Movimientos")
    For r = fila To fila + 1
        If r >= 2 Then
            wm.Cells(r, 21).FormulaR1C1 = "=N(R[-1]C)+IF(AND(RC2<>"""",RC2=selCta),1,0)"
            wm.Cells(r, 22).FormulaR1C1 = "=N(R[-1]C)+IF(AND(RC1<>"""",RC14=detCat,OR(detSub=""(todas)"",RC15=detSub),RC1>=detDesde,RC1<=detHasta),1,0)"
        End If
    Next
End Sub
