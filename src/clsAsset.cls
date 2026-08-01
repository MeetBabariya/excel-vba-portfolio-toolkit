VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsAsset"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'====================================================================
' clsAsset  -  represents a single asset (ticker + price history)
' Demonstrates: class modules (OOP), property procedures, arrays,
'               encapsulated return/statistics calculations.
'====================================================================
Option Explicit

Private mTicker As String
Private mPrices() As Double     ' 1-based array of closing prices
Private mCount As Long

' ---- Properties --------------------------------------------------
Public Property Get Ticker() As String
    Ticker = mTicker
End Property

Public Property Let Ticker(ByVal value As String)
    mTicker = value
End Property

Public Property Get Count() As Long
    Count = mCount
End Property

' ---- Load prices from a variant array ---------------------------
Public Sub LoadPrices(ByRef priceArray() As Double)
    mPrices = priceArray
    mCount = UBound(mPrices) - LBound(mPrices) + 1
End Sub

' ---- Daily simple returns (length = Count - 1) ------------------
Public Function Returns() As Double()
    Dim r() As Double
    Dim i As Long
    ReDim r(1 To mCount - 1)
    For i = 2 To mCount
        r(i - 1) = mPrices(i) / mPrices(i - 1) - 1#
    Next i
    Returns = r
End Function

' ---- Mean daily return ------------------------------------------
Public Function MeanReturn() As Double
    Dim r() As Double
    r = Returns()
    MeanReturn = RiskMetrics_Mean(r)
End Function

' ---- Daily volatility (standard deviation of returns) -----------
Public Function Volatility() As Double
    Dim r() As Double
    r = Returns()
    Volatility = RiskMetrics_StdDev(r)
End Function
