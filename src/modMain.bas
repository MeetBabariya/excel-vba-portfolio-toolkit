Attribute VB_Name = "modMain"
'====================================================================
' modMain  -  entry point that wires everything together
' Demonstrates: worksheet automation, Scripting.Dictionary,
'               dynamic arrays, structured error handling.
'
' Expected input:
'   Sheet "Prices": row 1 headers = Date, TICKER1, TICKER2, ...
'                   rows below     = date + closing prices
'   Sheet "Weights" (optional): col A ticker, col B weight (sum ~ 1)
'                   If absent, an equal weighting is used.
'
' Run: place cursor in RunPortfolioAnalysis and press F5 (or assign
'      it to a button on the sheet).
'====================================================================
Option Explicit

Public Sub RunPortfolioAnalysis()
    On Error GoTo Fail

    Dim wsPrices As Worksheet
    Set wsPrices = ThisWorkbook.Worksheets("Prices")

    Dim lastRow As Long, lastCol As Long
    lastRow = wsPrices.Cells(wsPrices.Rows.Count, 1).End(xlUp).Row
    lastCol = wsPrices.Cells(1, wsPrices.Columns.Count).End(xlToLeft).Column

    If lastRow < 3 Or lastCol < 2 Then
        Err.Raise vbObjectError + 1, , "The 'Prices' sheet needs a header row and at least two price rows."
    End If

    Dim weights As Object
    Set weights = LoadWeights(lastCol - 1)   ' Dictionary: ticker -> weight

    Dim portfolio As clsPortfolio
    Set portfolio = New clsPortfolio

    Dim col As Long, i As Long, nRows As Long
    nRows = lastRow - 1                       ' number of price observations

    Dim tickers() As String
    ReDim tickers(1 To lastCol - 1)

    For col = 2 To lastCol
        Dim ticker As String
        ticker = CStr(wsPrices.Cells(1, col).value)
        tickers(col - 1) = ticker

        Dim prices() As Double
        ReDim prices(1 To nRows)
        For i = 1 To nRows
            prices(i) = CDbl(wsPrices.Cells(i + 1, col).value)
        Next i

        Dim asset As clsAsset
        Set asset = New clsAsset
        asset.ticker = ticker
        asset.LoadPrices prices

        Dim w As Double
        If weights.Exists(ticker) Then
            w = weights(ticker)
        Else
            w = 1# / (lastCol - 1)            ' equal weight fallback
        End If
        portfolio.AddAsset asset, w
    Next col

    modReport.BuildReport portfolio, tickers
    MsgBox "Portfolio analysis complete. See the 'Report' sheet.", vbInformation
    Exit Sub

Fail:
    MsgBox "Analysis failed: " & Err.Description, vbExclamation, "Portfolio Toolkit"
End Sub

' ---- Build a ticker->weight dictionary from the Weights sheet ----
Private Function LoadWeights(ByVal expectedCount As Long) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Weights")
    On Error GoTo 0
    If ws Is Nothing Then
        Set LoadWeights = dict                ' empty -> caller uses equal weights
        Exit Function
    End If

    Dim lastRow As Long, i As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For i = 2 To lastRow                       ' assume a header in row 1
        If Len(ws.Cells(i, 1).value) > 0 Then
            dict(CStr(ws.Cells(i, 1).value)) = CDbl(ws.Cells(i, 2).value)
        End If
    Next i
    Set LoadWeights = dict
End Function
