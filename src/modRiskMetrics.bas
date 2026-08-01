Attribute VB_Name = "modRiskMetrics"
'====================================================================
' modRiskMetrics  -  statistical helpers used by the classes
' Demonstrates: array processing, numeric algorithms (Acklam's
'               inverse-normal approximation), reusable functions.
'====================================================================
Option Explicit

' ---- Mean of a 1-D Double array ---------------------------------
Public Function RiskMetrics_Mean(ByRef arr() As Double) As Double
    Dim i As Long, total As Double, n As Long
    n = UBound(arr) - LBound(arr) + 1
    For i = LBound(arr) To UBound(arr)
        total = total + arr(i)
    Next i
    RiskMetrics_Mean = total / n
End Function

' ---- Sample standard deviation ----------------------------------
Public Function RiskMetrics_StdDev(ByRef arr() As Double) As Double
    Dim i As Long, m As Double, ss As Double, n As Long
    n = UBound(arr) - LBound(arr) + 1
    m = RiskMetrics_Mean(arr)
    For i = LBound(arr) To UBound(arr)
        ss = ss + (arr(i) - m) ^ 2
    Next i
    RiskMetrics_StdDev = Sqr(ss / (n - 1))
End Function

' ---- Sample covariance of two equal-length arrays ---------------
Public Function RiskMetrics_Covariance(ByRef a() As Double, ByRef b() As Double) As Double
    Dim i As Long, ma As Double, mb As Double, total As Double, n As Long
    n = UBound(a) - LBound(a) + 1
    ma = RiskMetrics_Mean(a)
    mb = RiskMetrics_Mean(b)
    For i = LBound(a) To UBound(a)
        total = total + (a(i) - ma) * (b(i - LBound(a) + LBound(b)) - mb)
    Next i
    RiskMetrics_Covariance = total / (n - 1)
End Function

' ---- Empirical percentile (for historical VaR) ------------------
' p in [0,1]; uses linear interpolation on a sorted copy.
Public Function RiskMetrics_Percentile(ByRef arr() As Double, ByVal p As Double) As Double
    Dim sorted() As Double, i As Long, j As Long, tmp As Double, n As Long
    n = UBound(arr) - LBound(arr) + 1
    ReDim sorted(1 To n)
    For i = 1 To n
        sorted(i) = arr(LBound(arr) + i - 1)
    Next i
    ' Simple insertion sort (arrays here are small).
    For i = 2 To n
        tmp = sorted(i)
        j = i - 1
        Do While j >= 1
            If sorted(j) <= tmp Then Exit Do
            sorted(j + 1) = sorted(j)
            j = j - 1
        Loop
        sorted(j + 1) = tmp
    Next i

    Dim rank As Double, lo As Long, frac As Double
    rank = p * (n - 1) + 1
    lo = Int(rank)
    frac = rank - lo
    If lo >= n Then
        RiskMetrics_Percentile = sorted(n)
    Else
        RiskMetrics_Percentile = sorted(lo) + frac * (sorted(lo + 1) - sorted(lo))
    End If
End Function

' ---- Inverse standard-normal CDF (Acklam's algorithm) -----------
' Version-independent alternative to WorksheetFunction.Norm_S_Inv.
Public Function RiskMetrics_NormInv(ByVal p As Double) As Double
    Dim a(1 To 6) As Double, b(1 To 5) As Double
    Dim c(1 To 6) As Double, d(1 To 4) As Double
    Dim pLow As Double, pHigh As Double, q As Double, r As Double

    a(1) = -39.6968302866538: a(2) = 220.946098424521: a(3) = -275.928510446969
    a(4) = 138.357751867269: a(5) = -30.6647980661472: a(6) = 2.50662827745924
    b(1) = -54.4760987982241: b(2) = 161.585836858041: b(3) = -155.698979859887
    b(4) = 66.8013118877197: b(5) = -13.2806815528857
    c(1) = -0.00778489400243029: c(2) = -0.322396458041136: c(3) = -2.40075827716184
    c(4) = -2.54973253934373: c(5) = 4.37466414146497: c(6) = 2.93816398269878
    d(1) = 0.00778469570904146: d(2) = 0.32246712907004: d(3) = 2.445134137143
    d(4) = 3.75440866190742

    pLow = 0.02425: pHigh = 1# - pLow

    If p < pLow Then
        q = Sqr(-2# * Log(p))
        RiskMetrics_NormInv = (((((c(1) * q + c(2)) * q + c(3)) * q + c(4)) * q + c(5)) * q + c(6)) / _
                              ((((d(1) * q + d(2)) * q + d(3)) * q + d(4)) * q + 1#)
    ElseIf p <= pHigh Then
        q = p - 0.5
        r = q * q
        RiskMetrics_NormInv = (((((a(1) * r + a(2)) * r + a(3)) * r + a(4)) * r + a(5)) * r + a(6)) * q / _
                              (((((b(1) * r + b(2)) * r + b(3)) * r + b(4)) * r + b(5)) * r + 1#)
    Else
        q = Sqr(-2# * Log(1# - p))
        RiskMetrics_NormInv = -(((((c(1) * q + c(2)) * q + c(3)) * q + c(4)) * q + c(5)) * q + c(6)) / _
                               ((((d(1) * q + d(2)) * q + d(3)) * q + d(4)) * q + 1#)
    End If
End Function
