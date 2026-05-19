Option Explicit

Private Const DATA_SHEET As String = "Sheet1"
Private Const DASHBOARD_SHEET As String = "Dashboard"
Private Const COL_BOX_HEADER As String = "¿A qué BOX perteneció durante el taller?"
Private Const COL_CODE_HEADER As String = "Ingrese el código generado que dirige hacia su asistente de IA"

Public Sub CrearDashboardJotform()
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    EnsureDashboardSheet
    ActualizarDashboardJotform

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "Dashboard creado y actualizado.", vbInformation, "Dashboard Jotform"
End Sub

Public Sub ActualizarDashboardJotform()
    Dim wsData As Worksheet
    Dim wsDash As Worksheet
    Dim boxCol As Long
    Dim codeCol As Long
    Dim lastRow As Long
    Dim totalPersonas As Long
    Dim totalEntregable As Long
    Dim pendientes As Long
    Dim dictTotal As Object
    Dim dictDone As Object
    Dim rowIndex As Long
    Dim boxValue As String
    Dim codeValue As String
    Dim key As Variant
    Dim outputRow As Long

    Set wsData = ThisWorkbook.Worksheets(DATA_SHEET)
    Set wsDash = EnsureDashboardSheet()
    Set dictTotal = CreateObject("Scripting.Dictionary")
    Set dictDone = CreateObject("Scripting.Dictionary")

    boxCol = FindHeaderColumn(wsData, COL_BOX_HEADER)
    codeCol = FindHeaderColumn(wsData, COL_CODE_HEADER)

    If boxCol = 0 Or codeCol = 0 Then
        MsgBox "No se encontraron las columnas necesarias de BOX o Código IA.", vbExclamation, "Dashboard Jotform"
        Exit Sub
    End If

    lastRow = wsData.Cells(wsData.Rows.Count, boxCol).End(xlUp).Row
    If lastRow < 2 Then lastRow = 1

    For rowIndex = 2 To lastRow
        boxValue = NormalizeBox(wsData.Cells(rowIndex, boxCol).Value)
        codeValue = Trim$(CStr(wsData.Cells(rowIndex, codeCol).Value))

        If Len(boxValue) > 0 Then
            totalPersonas = totalPersonas + 1
            AddToDictionary dictTotal, boxValue

            If HasEntregable(codeValue) Then
                totalEntregable = totalEntregable + 1
                AddToDictionary dictDone, boxValue
            End If
        End If
    Next rowIndex

    pendientes = totalPersonas - totalEntregable

    With wsDash
        .Cells.Clear
        .Range("A1").Value = "Dashboard de entregables"
        .Range("A2").Value = "Actualizado: " & Format(Now, "dd/mm/yyyy hh:mm:ss")

        .Range("A4").Value = "Total personas"
        .Range("B4").Value = totalPersonas
        .Range("C4").Value = "Con entregable"
        .Range("D4").Value = totalEntregable
        .Range("E4").Value = "Pendientes"
        .Range("F4").Value = pendientes
        .Range("G4").Value = "% entrega"
        If totalPersonas > 0 Then
            .Range("H4").Value = totalEntregable / totalPersonas
        Else
            .Range("H4").Value = 0
        End If
        .Range("H4").NumberFormat = "0.0%"

        .Range("A7").Value = "BOX"
        .Range("B7").Value = "Personas"
        .Range("C7").Value = "Con entregable"
        .Range("D7").Value = "Pendientes"
        .Range("E7").Value = "% entrega"

        outputRow = 8
        For Each key In SortedDictionaryKeys(dictTotal)
            .Cells(outputRow, 1).Value = key
            .Cells(outputRow, 2).Value = dictTotal(key)
            .Cells(outputRow, 3).Value = GetDictionaryValue(dictDone, key)
            .Cells(outputRow, 4).Value = .Cells(outputRow, 2).Value - .Cells(outputRow, 3).Value
            If .Cells(outputRow, 2).Value > 0 Then
                .Cells(outputRow, 5).Value = .Cells(outputRow, 3).Value / .Cells(outputRow, 2).Value
            Else
                .Cells(outputRow, 5).Value = 0
            End If
            .Cells(outputRow, 5).NumberFormat = "0.0%"
            outputRow = outputRow + 1
        Next key

        FormatDashboard wsDash, outputRow - 1
        BuildDashboardChart wsDash, outputRow - 1
    End With
End Sub

Private Function EnsureDashboardSheet() As Worksheet
    On Error Resume Next
    Set EnsureDashboardSheet = ThisWorkbook.Worksheets(DASHBOARD_SHEET)
    On Error GoTo 0

    If EnsureDashboardSheet Is Nothing Then
        Set EnsureDashboardSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        EnsureDashboardSheet.Name = DASHBOARD_SHEET
    End If
End Function

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal headerText As String) As Long
    Dim lastCol As Long
    Dim colIndex As Long

    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For colIndex = 1 To lastCol
        If Trim$(CStr(ws.Cells(1, colIndex).Value)) = headerText Then
            FindHeaderColumn = colIndex
            Exit Function
        End If
    Next colIndex

    FindHeaderColumn = 0
End Function

Private Function NormalizeBox(ByVal rawValue As Variant) As String
    Dim textValue As String
    Dim i As Long
    Dim digits As String
    Dim ch As String

    textValue = Trim$(CStr(rawValue))
    If Len(textValue) = 0 Then
        NormalizeBox = "Sin BOX"
        Exit Function
    End If

    For i = 1 To Len(textValue)
        ch = Mid$(textValue, i, 1)
        If ch Like "#" Then digits = digits & ch
    Next i

    If Len(digits) > 0 Then
        NormalizeBox = "BOX " & digits
    Else
        NormalizeBox = textValue
    End If
End Function

Private Function HasEntregable(ByVal codeValue As String) As Boolean
    codeValue = Trim$(codeValue)
    HasEntregable = Len(codeValue) > 0 And codeValue <> "0"
End Function

Private Sub AddToDictionary(ByVal dict As Object, ByVal key As String)
    If dict.Exists(key) Then
        dict(key) = dict(key) + 1
    Else
        dict.Add key, 1
    End If
End Sub

Private Function GetDictionaryValue(ByVal dict As Object, ByVal key As Variant) As Long
    If dict.Exists(key) Then
        GetDictionaryValue = CLng(dict(key))
    Else
        GetDictionaryValue = 0
    End If
End Function

Private Function SortedDictionaryKeys(ByVal dict As Object) As Variant
    Dim keys As Variant
    Dim i As Long
    Dim j As Long
    Dim temp As Variant

    keys = dict.Keys
    If dict.Count <= 1 Then
        SortedDictionaryKeys = keys
        Exit Function
    End If

    For i = LBound(keys) To UBound(keys) - 1
        For j = i + 1 To UBound(keys)
            If CStr(keys(i)) > CStr(keys(j)) Then
                temp = keys(i)
                keys(i) = keys(j)
                keys(j) = temp
            End If
        Next j
    Next i

    SortedDictionaryKeys = keys
End Function

Private Sub FormatDashboard(ByVal ws As Worksheet, ByVal lastOutputRow As Long)
    With ws
        .Columns("A:H").ColumnWidth = 16
        .Rows("1:1").RowHeight = 32
        .Range("A1:H1").Merge
        .Range("A1").Font.Size = 22
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Color = RGB(23, 32, 27)
        .Range("A2:H2").Merge
        .Range("A2").Font.Color = RGB(100, 112, 103)

        .Range("A4:H4").Font.Bold = True
        .Range("A4:H4").Interior.Color = RGB(238, 242, 234)
        .Range("A4:H4").Borders.LineStyle = xlContinuous

        .Range("A7:E7").Font.Bold = True
        .Range("A7:E7").Font.Color = RGB(255, 255, 255)
        .Range("A7:E7").Interior.Color = RGB(22, 122, 91)

        If lastOutputRow >= 8 Then
            .Range("A8:E" & lastOutputRow).Borders.LineStyle = xlContinuous
            .Range("A8:E" & lastOutputRow).Interior.Color = RGB(255, 255, 255)
            .Range("B8:D" & lastOutputRow).NumberFormat = "0"
        End If

        .Range("A:H").VerticalAlignment = xlCenter
    End With
End Sub

Private Sub BuildDashboardChart(ByVal ws As Worksheet, ByVal lastOutputRow As Long)
    Dim chartObject As ChartObject

    For Each chartObject In ws.ChartObjects
        chartObject.Delete
    Next chartObject

    If lastOutputRow < 8 Then Exit Sub

    Set chartObject = ws.ChartObjects.Add(Left:=ws.Range("G7").Left, Top:=ws.Range("G7").Top, Width:=420, Height:=270)
    With chartObject.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=ws.Range("A7:C" & lastOutputRow)
        .HasTitle = True
        .ChartTitle.Text = "Personas vs entregables por BOX"
        .Legend.Position = xlLegendPositionBottom
        .Axes(xlValue).HasMajorGridlines = True
    End With
End Sub
