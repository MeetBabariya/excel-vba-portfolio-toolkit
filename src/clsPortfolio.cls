VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsPortfolio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'====================================================================
' clsPortfolio  -  a weighted collection of clsAsset objects
' Demonstrates: Collection usage, covariance-based portfolio math,
'               annualization, VaR, Sharpe ratio.
'====================================================================
Option Explicit

Private Const TRADING_DAYS As Double = 252#

Private mAssets As Collection      ' of clsAsset
Private mWeights As Collection     ' of Double, parallel to mAssets

Private Sub Class_Initialize()
    Set mAssets = New Collection
    Set mWeights = New Collection
End Sub

' ---- Add an asset with a portfolio weight -----------------------
Public Sub AddAsset(ByVal asset As clsAsset, ByVal weight As Double)
    mAssets.Add asset
    mWeights.Add weight
End Sub

Public Property Get AssetCount() As Long
    AssetCount = mAssets.Count
End Property

' ---- Access an individual asset by 1-based index -----------------
Public Function Asset(ByVal index As Long) As clsAsset
    Set Asset = mAssets(index)
End Function

Public Function Weight(ByVal index As Long) As Double
    Weight = mWeights(index)
End Function

' ---- Weighted mean daily return of the portfolio ----------------
Public Function ExpectedDailyReturn() As Double
    Dim i As Long, total As Double
    For i = 1 To mAssets.Count
        total = total + mWeights(i) * mAssets(i).MeanReturn()
    Next i
    ExpectedDailyReturn = total
End Function

' ---- Portfolio daily volatility via the covariance matrix -------
' sigma_p = sqrt( w' * Cov * w )
Public Function DailyVolatility() As Double
    Dim n As Long: n = mAssets.Count
    Dim i As Long, j As Long
    Dim variance As Double

    Dim ri() As Double, rj() As Double
    For i = 1 To n
        ri = mAssets(i).Returns()
        For j = 1 To n
            rj = mAssets(j).Returns()
            variance = variance + mWeights(i) * mWeights(j) * _
                       RiskMetrics_Covariance(ri, rj)
        Next j
    Next i
    DailyVolatility = Sqr(variance)
End Function

' ---- Annualized figures -----------------------------------------
Public Function AnnualReturn() As Double
    AnnualReturn = ExpectedDailyReturn() * TRADING_DAYS
End Function

Public Function AnnualVolatility() As Double
    AnnualVolatility = DailyVolatility() * Sqr(TRADING_DAYS)
End Function

' ---- Sharpe ratio (risk-free rate as a decimal, e.g. 0.02) ------
Public Function SharpeRatio(Optional ByVal riskFree As Double = 0#) As Double
    Dim vol As Double: vol = AnnualVolatility()
    If vol = 0# Then
        SharpeRatio = 0#
    Else
        SharpeRatio = (AnnualReturn() - riskFree) / vol
    End If
End Function

' ---- Parametric (normal) 1-day Value-at-Risk --------------------
' Returns VaR as a positive fraction of portfolio value.
Public Function ParametricVaR(Optional ByVal confidence As Double = 0.95) As Double
    Dim z As Double
    z = RiskMetrics_NormInv(1# - confidence)      ' negative for confidence > 0.5
    ParametricVaR = -(ExpectedDailyReturn() + z * DailyVolatility())
End Function
