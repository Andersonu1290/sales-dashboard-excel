Attribute VB_Name = "modDashboard"
Option Explicit

' ==========================================================
' Macros del Sales Dashboard Interactivo
' Hoja del dashboard: "Dashboard"
' Hoja de datos:      "Sample - Superstore"
' Si cambias los nombres de las hojas, edita las constantes.
' ==========================================================

Private Const HOJA_DASH As String = "Dashboard"
Private Const HOJA_DATOS As String = "Sample - Superstore"

' 1) Restablece todos los filtros (segmentadores y linea de tiempo)
Public Sub LimpiarFiltros()
    Dim sc As SlicerCache
    Application.ScreenUpdating = False
    On Error Resume Next
    For Each sc In ThisWorkbook.SlicerCaches
        If sc.SlicerCacheType = xlTimeline Then
            sc.TimelineState.ClearDateFilter
        Else
            sc.ClearManualFilter
        End If
    Next sc
    On Error GoTo 0
    Application.ScreenUpdating = True
    MsgBox "Filtros del dashboard restablecidos.", vbInformation, "Sales Dashboard"
End Sub

' 2) Actualiza tablas dinamicas y graficos con los datos mas recientes
Public Sub ActualizarDashboard()
    Application.ScreenUpdating = False
    ThisWorkbook.RefreshAll
    Application.CalculateUntilAsyncQueriesDone
    Application.ScreenUpdating = True
    MsgBox "Datos y graficos actualizados: " & Format(Now, "dd/mm/yyyy hh:nn"), _
           vbInformation, "Sales Dashboard"
End Sub

' 3) Exporta el dashboard a PDF (usa el area de impresion definida)
Public Sub ExportarDashboardPDF()
    Dim ws As Worksheet
    Dim ruta As String
    Set ws = ThisWorkbook.Worksheets(HOJA_DASH)
    ruta = ThisWorkbook.Path
    If Len(ruta) = 0 Then ruta = Environ("USERPROFILE") & "\Documents"
    ruta = ruta & "\Sales_Dashboard_" & Format(Date, "yyyy-mm-dd") & ".pdf"
    On Error GoTo Fallo
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=ruta, _
        Quality:=xlQualityStandard, IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, OpenAfterPublish:=True
    Exit Sub
Fallo:
    MsgBox "No se pudo exportar el PDF: " & Err.Description, vbExclamation, "Sales Dashboard"
End Sub

' 4) Genera una hoja "Resumen" con KPIs y ventas/ganancia por region (con formulas)
Public Sub GenerarResumenEjecutivo()
    Dim ws As Worksheet
    Dim d As String
    Dim regiones As Variant
    Dim i As Long, r As Long

    d = "'" & HOJA_DATOS & "'!"
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("Resumen").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True

    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(HOJA_DASH))
    ws.Name = "Resumen"
    ws.Cells.Font.Name = "Arial"

    ws.Range("A1").Value = "Resumen ejecutivo de ventas"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14

    ws.Range("A3").Value = "Ventas totales"
    ws.Range("B3").Formula = "=SUM(" & d & "S:S)"
    ws.Range("A4").Value = "Ganancia total"
    ws.Range("B4").Formula = "=SUM(" & d & "V:V)"
    ws.Range("A5").Value = "Margen de ganancia"
    ws.Range("B5").Formula = "=IF(B3=0,0,B4/B3)"
    ws.Range("A6").Value = "Registros analizados"
    ws.Range("B6").Formula = "=COUNTA(" & d & "B:B)-1"
    ws.Range("B3:B4").NumberFormat = "$#,##0"
    ws.Range("B5").NumberFormat = "0.0%"
    ws.Range("B6").NumberFormat = "#,##0"

    ws.Range("A8:D8").Value = Array("Region", "Ventas", "Ganancia", "Margen")
    ws.Range("A8:D8").Font.Bold = True
    ws.Range("A8:D8").Interior.Color = RGB(237, 125, 49)
    ws.Range("A8:D8").Font.Color = RGB(255, 255, 255)

    regiones = Array("Central", "East", "South", "West")
    For i = 0 To UBound(regiones)
        r = 9 + i
        ws.Cells(r, 1).Value = regiones(i)
        ws.Cells(r, 2).Formula = "=SUMIFS(" & d & "S:S," & d & "N:N,A" & r & ")"
        ws.Cells(r, 3).Formula = "=SUMIFS(" & d & "V:V," & d & "N:N,A" & r & ")"
        ws.Cells(r, 4).Formula = "=IF(B" & r & "=0,0,C" & r & "/B" & r & ")"
    Next i

    ws.Range("A13").Value = "Total"
    ws.Range("B13").Formula = "=SUM(B9:B12)"
    ws.Range("C13").Formula = "=SUM(C9:C12)"
    ws.Range("D13").Formula = "=IF(B13=0,0,C13/B13)"
    ws.Range("A13:D13").Font.Bold = True
    ws.Range("B9:C13").NumberFormat = "$#,##0"
    ws.Range("D9:D13").NumberFormat = "0.0%"
    ws.Columns("A:D").AutoFit
    ws.Range("A15").Value = "Fuente: hoja '" & HOJA_DATOS & "' (columnas Region, Sales y Profit)."
    ws.Range("A15").Font.Italic = True
End Sub

' 5) Crea los botones en la hoja Dashboard (a la derecha del area de impresion)
Public Sub CrearBotones()
    Dim ws As Worksheet
    Dim nombres As Variant, macros As Variant
    Dim i As Long
    Dim shp As Shape
    Dim x As Double, y As Double

    Set ws = ThisWorkbook.Worksheets(HOJA_DASH)
    nombres = Array("Limpiar filtros", "Actualizar datos", "Exportar a PDF", "Resumen ejecutivo")
    macros = Array("LimpiarFiltros", "ActualizarDashboard", "ExportarDashboardPDF", "GenerarResumenEjecutivo")
    x = ws.Range("Z3").Left
    y = ws.Range("Z3").Top

    For i = 0 To UBound(nombres)
        On Error Resume Next
        ws.Shapes("btn_" & macros(i)).Delete
        On Error GoTo 0
        Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y + i * 36, 150, 28)
        shp.Name = "btn_" & macros(i)
        shp.TextFrame2.TextRange.Text = nombres(i)
        shp.Fill.ForeColor.RGB = RGB(237, 125, 49)
        shp.Line.Visible = msoFalse
        shp.OnAction = macros(i)
    Next i
    MsgBox "Botones creados a la derecha del dashboard.", vbInformation, "Sales Dashboard"
End Sub
