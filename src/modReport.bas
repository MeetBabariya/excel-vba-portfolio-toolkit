Attribute VB_Name = "modReport"
'====================================================================
' modReport  -  builds a formatted "Report" worksheet + chart
' Demonstrates: programmatic sheet creation, cell formatting,
'               borders/fills, and chart generation via VBA.
'====================================================================
Option Explicit

Private Const TRADING_DAYS As Double = 252#
Private Const HEADER_COLOR As Long = 12419407   ' RGB(79, 129, 189)

Public Sub BuildReport(ByVal portfolio As clsPortfolio, ByRef tickers() As String)
    Dim ws As Worksheet
    Set ws = EnsureSheet("Report")
    ws.Cells.Clear

    ' ---- Title --------------------------------------------------
    With ws.Range("A1")
        .value = "Portfolio Risk Report"
        .Font.Size = 16
        .Font.Bold = True
    End With
    ws.Range("A2").value = "Generated: " & Format(Now, "yyyy-mm-dd hh:nn")

    ' ---- Portfolio-level metrics --------------------------------
    Dim rows As Variant
    rows = Array( _
        Array("Annualized return", portfolio.AnnualReturn(), "0.00%"), _
        Array("Annualized volatility", portfolio.AnnualVolatility(), "0.00%"), _
        Array("Sharpe ratio (rf=0)", portfolio.SharpeRatio(0#), "0.00"), _
        Array("1-day VaR (95%)", portfolio.ParametricVaR(0.95), "0.00%"), _
        Array("1-day VaR (99%)", portfolio.ParametricVaR(0.99), "0.00%"))

    ws.Range("A4").value = "Portfolio metric"
    ws.Range("B4").value = "Value"
    StyleHeader ws.Range("A4:B4")

    Dim i As Long
    For i = 0 To UBound(rows)
        ws.Cells(5 + i, 1).value = rows(i)(0)
        With ws.Cells(5 + i, 2)
            .value = rows(i)(1)
            .NumberFormat = rows(i)(2)
        End With
    Next i
    ws.Range("A4:B" & (5 + UBound(rows))).Borders.LineStyle = xlContinuous

    ' ---- Per-asset table ----------------------------------------
    Dim startRow As Long
    startRow = 5 + UBound(rows) + 2
    ws.Cells(startRow, 1).value = "Asset"
    ws.Cells(startRow, 2).value = "Weight"
    ws.Cells(startRow, 3).value = "Annual return"
    ws.Cells(startRow, 4).value = "Annual volatility"
    StyleHeader ws.Range(ws.Cells(startRow, 1), ws.Cells(startRow, 4))

    Dim n As Long: n = portfolio.AssetCount
    For i = 1 To n
        Dim a As clsAsset
        Set a = portfolio.Asset(i)
        Dim r As Long: r = startRow + i
        ws.Cells(r, 1).value = a.ticker
        ws.Cells(r, 2).value = portfolio.Weight(i): ws.Cells(r, 2).NumberFormat = "0.0%"
        ws.Cells(r, 3).value = a.MeanReturn() * TRADING_DAYS: ws.Cells(r, 3).NumberFormat = "0.00%"
        ws.Cells(r, 4).value = a.Volatility() * Sqr(TRADING_DAYS): ws.Cells(r, 4).NumberFormat = "0.00%"
    Next i
    ws.Range(ws.Cells(startRow, 1), ws.Cells(startRow + n, 4)).Borders.LineStyle = xlContinuous

    ' ---- Chart: annualized volatility by asset ------------------
    AddVolatilityChart ws, startRow, n

    ws.Columns("A:D").AutoFit
    ws.Activate
    ws.Range("A1").Select
End Sub

' ---- Helpers -----------------------------------------------------
Private Function EnsureSheet(ByVal name As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(name)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.name = name
    End If
    Set EnsureSheet = ws
End Function

Private Sub StyleHeader(ByVal rng As Range)
    With rng
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = HEADER_COLOR
        .Borders.LineStyle = xlContinuous
    End With
End Sub

Private Sub AddVolatilityChart(ByVal ws As Worksheet, ByVal startRow As Long, ByVal n As Long)
    Dim catRange As Range, valRange As Range
    Set catRange = ws.Range(ws.Cells(startRow + 1, 1), ws.Cells(startRow + n, 1))
    Set valRange = ws.Range(ws.Cells(startRow + 1, 4), ws.Cells(startRow + n, 4))

    Dim co As ChartObject
    Set co = ws.ChartObjects.Add(Left:=350, Top:=60, Width:=380, Height:=240)
    With co.Chart
        .ChartType = xlColumnClustered
        .SetSourceData Source:=valRange
        .SeriesCollection(1).XValues = catRange
        .SeriesCollection(1).name = "Annualized volatility"
        .HasTitle = True
        .ChartTitle.Text = "Annualized Volatility by Asset"
        .Axes(xlValue).TickLabels.NumberFormat = "0%"
    End With
End Sub
