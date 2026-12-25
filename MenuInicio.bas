Attribute VB_Name = "MenuInicio"
' ============================================================================
' MenuInicio  -  el libro enseña solo la pestaña Inicio, con un menú de botones
' (al estilo del libro de clases). Cada botón abre su hoja; al volver a Inicio
' (pestaña Inicio o Ctrl+Mayús+M) las demás se ocultan.
' MontarMenu: crea o rehace los botones. Se ejecuta una vez (o si se descolocan).
' ============================================================================
Option Explicit

Private Const NAV As String = "nav_"
Private Const ALTO As Double = 30
Private Const TAM_ICO As Double = 22

' ---------------------------------------------------------------- navegación
Public Sub IrA()
    Dim n As String
    n = Application.Caller
    If Right(n, 4) = "_ico" Then n = Left(n, Len(n) - 4)
    MostrarHoja Mid(n, Len(NAV) + 1)
End Sub

Public Sub MostrarHoja(ByVal nombre As String)
    Dim ws As Worksheet
    Application.ScreenUpdating = False
    ThisWorkbook.Worksheets(nombre).Visible = xlSheetVisible
    ThisWorkbook.Worksheets(nombre).Activate
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Inicio" And ws.Name <> nombre And ws.Visible = xlSheetVisible Then ws.Visible = xlSheetHidden
    Next
    Application.ScreenUpdating = True
End Sub

Public Sub IrMenu()
    ThisWorkbook.Worksheets("Inicio").Visible = xlSheetVisible
    ThisWorkbook.Worksheets("Inicio").Activate
    OcultarResto
End Sub

Public Sub OcultarResto()
    Dim ws As Worksheet
    Application.ScreenUpdating = False
    ThisWorkbook.Worksheets("Inicio").Visible = xlSheetVisible
    If Not ActiveSheet Is ThisWorkbook.Worksheets("Inicio") Then ThisWorkbook.Worksheets("Inicio").Activate
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Inicio" And ws.Visible = xlSheetVisible Then ws.Visible = xlSheetHidden
    Next
    Application.ScreenUpdating = True
End Sub

Public Sub MostrarTodas()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> "Listas" Then ws.Visible = xlSheetVisible
    Next
End Sub

Public Sub BotonImportar()
    ImportarApp.ImportarApp
    On Error Resume Next
    If ThisWorkbook.Worksheets("Ver movimientos").Visible = xlSheetVisible Then VerMovs.Refrescar
End Sub

Public Sub BotonVerMovs()
    VerMovs.AbrirVerMovimientos
End Sub

Public Sub BotonDeshacer()
    VerMovs.Deshacer
End Sub

' ---------------------------------------------------------------- montar el menú
Public Sub MontarMenu()
    Dim w As Worksheet, i As Long
    Set w = ThisWorkbook.Worksheets("Inicio")
    For i = w.Shapes.Count To 1 Step -1
        If Left(w.Shapes(i).Name, Len(NAV)) = NAV Then w.Shapes(i).Delete
    Next

    ' botón grande
    Dim x As Double, y As Double, ancho As Double, alt As Double, s As Shape, t1 As String, t2 As String
    x = w.Range("B9").Left: y = w.Range("B9").Top + 1
    ancho = w.Range("H9").Left + w.Range("H9").Width - x
    alt = w.Range("B9:B10").Height - 2
    t1 = "Importar desde la app"
    t2 = "Pasa al Excel lo apuntado en el iPhone: gastos, ingresos, traspasos y cambios de categorías"
    Set s = Forma(w, NAV & "_importar", t1 & vbLf & t2, x, y, ancho, alt, RGB(225, 245, 238), RGB(15, 110, 86), RGB(8, 80, 65), "BotonImportar")
    s.Line.Weight = 2
    With s.TextFrame2
        .MarginLeft = 56
        .TextRange.ParagraphFormat.Alignment = msoAlignLeft
        .TextRange.Characters(1, Len(t1)).Font.Size = 15
        .TextRange.Characters(Len(t1) + 2, Len(t2)).Font.Size = 10
        .TextRange.Characters(Len(t1) + 2, Len(t2)).Font.Bold = msoFalse
    End With
    Icono w, NAV & "_importar_ico", ChrW(&H21E9), x + 14, y + (alt - 32) / 2, 32, RGB(15, 110, 86), "BotonImportar"

    ' secciones (los títulos están en la fila 12; botones en las filas 13, 15, 17...)
    Seccion w, "B", "violeta", Array( _
        "Panel|Panel del año|" & ChrW(&H25A4), "Informe|Informe de gastos|" & ChrW(&H2263), _
        "Real_vs_Ppto|Real vs presupuesto|" & ChrW(&H2696), "Patrimonio|Patrimonio|" & ChrW(&H25B2), _
        "Inversiones|Inversiones|" & ChrW(&H2197), "Posiciones|Acciones (posiciones)|" & ChrW(&H25D4))
    Seccion w, "D", "azul", Array( _
        "Resumen|Resumen de cuentas|" & ChrW(&H3A3), "Cuenta|Extracto de una cuenta|" & ChrW(&H2630), _
        "Detalle|Detalle de categoría|" & ChrW(&H2315), "Extractos|Control de extractos|" & ChrW(&H2713), _
        "Cuentas|Cuentas (alta y baja)|" & ChrW(&H2699))
    Seccion w, "F", "ambar", Array( _
        "Presupuesto|Presupuesto mensual|" & ChrW(&H25CE), "TiposCambio|Tipos de cambio|" & ChrW(&H21C4), _
        "Valoraciones|Valoraciones|" & ChrW(&H20AC))
    Seccion w, "H", "gris", Array( _
        "_vermov|Ver y corregir movimientos|" & ChrW(&H2315), "Movimientos|Movimientos (tabla)|" & ChrW(&H2261), _
        "Categorias|Categorías|" & ChrW(&H25A6), "Subcategorias|Subcategorías|" & ChrW(&H25A7), _
        "_deshacer|Deshacer (últimas 5)|" & ChrW(&H21B6), "_todas|Mostrar todas las hojas|" & ChrW(&H25C9), _
        "_ocultar|Ocultar las hojas|" & ChrW(&H25CC))

    w.Activate
    ActiveWindow.DisplayGridlines = False
    w.Range("A1").Select
    OcultarResto
End Sub

Private Sub Seccion(w As Worksheet, col As String, estilo As String, items As Variant)
    Dim i As Long, p As Variant, c As Range, macro As String
    For i = 0 To UBound(items)
        p = Split(items(i), "|")
        Set c = w.Range(col & (13 + 2 * i))
        Select Case p(0)
            Case "_todas": macro = "MostrarTodas"
            Case "_ocultar": macro = "OcultarResto"
            Case "_vermov": macro = "BotonVerMovs"
            Case "_deshacer": macro = "BotonDeshacer"
            Case Else: macro = "IrA"
        End Select
        Boton w, NAV & p(0), CStr(p(1)), CStr(p(2)), c.Left, c.Top + (c.Height - ALTO) / 2 + 2, c.Width, estilo, macro
    Next
End Sub

Private Sub Boton(w As Worksheet, nombre As String, texto As String, simbolo As String, x As Double, y As Double, ancho As Double, estilo As String, macro As String)
    Dim fondo As Long, borde As Long, letra As Long, icono_ As Long, s As Shape
    Select Case estilo
        Case "violeta": fondo = RGB(238, 237, 254): borde = RGB(175, 169, 236): letra = RGB(60, 52, 137): icono_ = RGB(83, 74, 183)
        Case "azul": fondo = RGB(230, 241, 251): borde = RGB(133, 183, 235): letra = RGB(12, 68, 124): icono_ = RGB(24, 95, 165)
        Case "ambar": fondo = RGB(250, 238, 218): borde = RGB(239, 159, 39): letra = RGB(99, 56, 6): icono_ = RGB(186, 117, 23)
        Case Else: fondo = RGB(241, 239, 232): borde = RGB(180, 178, 169): letra = RGB(68, 68, 65): icono_ = RGB(95, 94, 90)
    End Select
    Set s = Forma(w, nombre, texto, x, y, ancho, ALTO, fondo, borde, letra, macro)
    s.TextFrame2.MarginLeft = TAM_ICO + 14
    s.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
    Icono w, nombre & "_ico", simbolo, x + 5, y + (ALTO - TAM_ICO) / 2, TAM_ICO, icono_, macro
End Sub

Private Function Forma(w As Worksheet, nombre As String, texto As String, x As Double, y As Double, ancho As Double, alto_ As Double, _
                       fondo As Long, borde As Long, letra As Long, macro As String) As Shape
    Dim s As Shape
    Set s = w.Shapes.AddShape(msoShapeRoundedRectangle, x, y, ancho, alto_)
    s.Name = nombre
    s.Adjustments.Item(1) = 0.18
    s.Fill.ForeColor.RGB = fondo
    s.Line.ForeColor.RGB = borde
    s.Line.Weight = 1
    s.Shadow.Visible = msoFalse
    s.Placement = xlFreeFloating
    With s.TextFrame2
        .TextRange.Text = texto
        .TextRange.Font.Name = "Arial"
        .TextRange.Font.Size = 11
        .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = letra
        .VerticalAnchor = msoAnchorMiddle
        .WordWrap = msoTrue
        .MarginRight = 4: .MarginTop = 1: .MarginBottom = 1
    End With
    s.OnAction = "'" & ThisWorkbook.Name & "'!MenuInicio." & macro
    Set Forma = s
End Function

Private Sub Icono(w As Worksheet, nombre As String, simbolo As String, x As Double, y As Double, lado As Double, color As Long, macro As String)
    Dim s As Shape
    Set s = w.Shapes.AddShape(msoShapeRoundedRectangle, x, y, lado, lado)
    s.Name = nombre
    s.Adjustments.Item(1) = 0.22
    s.Fill.ForeColor.RGB = color
    s.Line.Visible = msoFalse
    s.Shadow.Visible = msoFalse
    s.Placement = xlFreeFloating
    With s.TextFrame2
        .TextRange.Text = simbolo
        .TextRange.Font.Name = "Segoe UI Symbol"
        .TextRange.Font.Size = IIf(lado > 26, 18, 12)
        .TextRange.Font.Bold = msoFalse
        .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .VerticalAnchor = msoAnchorMiddle
        .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
        .WordWrap = msoFalse
    End With
    s.OnAction = "'" & ThisWorkbook.Name & "'!MenuInicio." & macro
End Sub
