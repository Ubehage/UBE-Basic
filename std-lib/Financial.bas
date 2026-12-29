Attribute VB_Name = "Financial"
' VB6's Financial module (vb6-lang/11-numbers.md "Financial functions"): its checks, steps and limits. The growth
' (1 + Rate) ^ NPer and the growth less 1 are worked out in twice the digits of a Double, so that a small Rate or a long time
' costs no digits. Money paid out is negative, money received positive; Due: 0 the end, anything else the start of a period.
Option Explicit

' ---------------------------------------------------------------- twice the digits: a number is Hi + Lo, Lo below the last bit of Hi

Private Sub AddTwo(ByVal A As Double, ByVal B As Double, ByRef Hi As Double, ByRef Lo As Double)
    Dim s As Double, t As Double
    s = A + B
    t = s - A
    Lo = (A - (s - t)) + (B - t)
    Hi = s
End Sub

' (Below 1E+290, where the halves do not overflow.)
Private Sub TimesTwo(ByVal A As Double, ByVal B As Double, ByRef Hi As Double, ByRef Lo As Double)
    Const SPLITTER As Double = 134217729#
    Dim p As Double, t As Double, a1 As Double, a0 As Double, b1 As Double, b0 As Double
    p = A * B
    t = SPLITTER * A: a1 = t - (t - A): a0 = A - a1
    t = SPLITTER * B: b1 = t - (t - B): b0 = B - b1
    Lo = ((a1 * b1 - p) + a1 * b0 + a0 * b1) + a0 * b0
    Hi = p
End Sub

' (Hi, Lo) = (Hi, Lo) * (BHi, BLo)
Private Sub TimesPair(ByRef Hi As Double, ByRef Lo As Double, ByVal BHi As Double, ByVal BLo As Double)
    Dim p As Double, e As Double
    TimesTwo Hi, BHi, p, e
    e = e + (Hi * BLo + Lo * BHi)
    AddTwo p, e, Hi, Lo
End Sub

' ln(1 + X), X above -1
Private Function LogOf1Plus(ByVal X As Double) As Double
    Dim u As Double
    u = 1 + X
    If u = 1 Then LogOf1Plus = X: Exit Function
    If Abs(X) > 0.5 Then LogOf1Plus = MathLog(u) Else LogOf1Plus = MathLog(u) * (X / (u - 1))
End Function

' e^X - 1
Private Function ExpLess1(ByVal X As Double) As Double
    Dim u As Double
    u = MathExp(X)
    If u = 1 Then ExpLess1 = X: Exit Function
    If Abs(X) > 0.5 Then ExpLess1 = u - 1 Else ExpLess1 = (u - 1) * (X / MathLog(u))
End Function

' P = (1 + Rate) ^ N and Q = P - 1.
Private Sub Growth(ByVal Rate As Double, ByVal N As Double, ByRef P As Double, ByRef Q As Double)
    Dim hi As Double, lo As Double, bh As Double, bl As Double, w As LongLong, f As Double, e As Double, size As Double
    If Rate > -1 Then size = LogOf1Plus(Rate) * N Else size = 1000
    If Abs(size) > 600 Or Abs(N) > 1E+15 Then
        ' very large or small, or no positive number at all: digits are not the matter
        P = Power(1 + Rate, N)
        Q = P - 1
        Exit Sub
    End If
    AddTwo 1, Rate, bh, bl
    hi = 1
    w = Fix(Abs(N))
    f = Abs(N) - w
    Do While w > 0
        If (w And 1) <> 0 Then TimesPair hi, lo, bh, bl
        w = w \ 2
        If w > 0 Then TimesPair bh, bl, bh, bl
    Loop
    P = hi + lo
    Q = (hi - 1) + lo
    If f > 0 Then
        e = ExpLess1(LogOf1Plus(Rate) * f)
        Q = Q + P * e
        P = P + P * e
    End If
    If N < 0 Then
        Q = -Q / P
        P = 1 / P
    End If
End Sub

' ---------------------------------------------------------------- depreciation

Public Function SLN(ByVal Cost As Double, ByVal Salvage As Double, ByVal Life As Double) As Double
    If Life = 0 Then RaiseNumber 5
    SLN = (Cost - Salvage) / Life
End Function

Public Function SYD(ByVal Cost As Double, ByVal Salvage As Double, ByVal Life As Double, ByVal Period As Double) As Double
    If Salvage < 0 Or Period > Life Or Period <= 0 Then RaiseNumber 5
    SYD = 2 * (Cost - Salvage) * (Life - Period + 1) / (Life * (Life + 1))
End Function

Public Function DDB(ByVal Cost As Double, ByVal Salvage As Double, ByVal Life As Double, ByVal Period As Double, _
    Optional ByVal Factor As Double = 2) As Double
    Dim d As Double, p As Double, q As Double
    If Factor <= 0 Or Salvage < 0 Or Period <= 0 Or Period > Life Then RaiseNumber 5
    If Cost <= 0 Then Exit Function
    If Life < 2 Or (Life = 2 And Period <= 1) Then DDB = Cost - Salvage: Exit Function
    If Life = 2 Then Exit Function
    d = Factor * Cost / Life
    If Period <= 1 Then
        If d > Cost - Salvage Then d = Cost - Salvage
        DDB = d
        Exit Function
    End If
    ' of the value left before the period its share, but not below the salvage
    Growth -Factor / Life, Period - 1, p, q
    d = d * p
    If d > (Cost - Salvage) + Cost * q Then d = (Cost - Salvage) + Cost * q
    If d > 0 Then DDB = d
End Function

' ---------------------------------------------------------------- equal payments
'
' PresentValue * P + Payment * k * Q / Rate + FutureValue = 0, with k = 1, or 1 + Rate when Due. The part of a payment that is
' not interest grows by 1 + Rate each period; from that IPmt and PPmt follow without a difference of two nearly equal amounts.

Private Function Start(ByVal Rate As Double, ByVal Due As Integer) As Double
    If Due <> 0 Then Start = 1 + Rate Else Start = 1
End Function

Public Function Pmt(ByVal Rate As Double, ByVal NPer As Double, ByVal PV As Double, Optional ByVal FV As Double, _
    Optional ByVal Due As Integer) As Double
    Dim p As Double, q As Double
    If NPer = 0 Then RaiseNumber 5
    If Rate = 0 Then Pmt = (-FV - PV) / NPer: Exit Function
    Growth Rate, NPer, p, q
    Pmt = -((FV + PV) + q * PV) / (q * Start(Rate, Due)) * Rate
End Function

Public Function PV(ByVal Rate As Double, ByVal NPer As Double, ByVal Pmt As Double, Optional ByVal FV As Double, _
    Optional ByVal Due As Integer) As Double
    Dim p As Double, q As Double
    If Rate = 0 Then PV = -FV - Pmt * NPer: Exit Function
    Growth Rate, NPer, p, q
    PV = -(q * Start(Rate, Due) * Pmt / Rate + FV) / p
End Function

Public Function FV(ByVal Rate As Double, ByVal NPer As Double, ByVal Pmt As Double, Optional ByVal PV As Double, _
    Optional ByVal Due As Integer) As Double
    Dim p As Double, q As Double
    If Rate = 0 Then FV = -PV - Pmt * NPer: Exit Function
    Growth Rate, NPer, p, q
    FV = -PV - q * (PV + Start(Rate, Due) * Pmt / Rate)
End Function

Public Function IPmt(ByVal Rate As Double, ByVal Per As Double, ByVal NPer As Double, ByVal PV As Double, _
    Optional ByVal FV As Double, Optional ByVal Due As Integer) As Double
    Dim p As Double, q As Double, before As Double, g As Double, h As Double
    If Per <= 0 Or Per >= NPer + 1 Then RaiseNumber 5
    If Rate = 0 Or (Due <> 0 And Per = 1) Then Exit Function
    Growth Rate, NPer, p, q
    Growth Rate, Per - 1, before, g
    Growth Rate, NPer - Per + 1, p, h
    IPmt = -Rate * (PV * before * (h / q) - FV * (g / q)) / Start(Rate, Due)
End Function

Public Function PPmt(ByVal Rate As Double, ByVal Per As Double, ByVal NPer As Double, ByVal PV As Double, _
    Optional ByVal FV As Double, Optional ByVal Due As Integer) As Double
    Dim p As Double, q As Double, before As Double, g As Double
    If Per <= 0 Or Per >= NPer + 1 Then RaiseNumber 5
    If Rate = 0 Or (Due <> 0 And Per = 1) Then PPmt = Pmt(Rate, NPer, PV, FV, Due): Exit Function
    Growth Rate, NPer, p, q
    Growth Rate, Per - 1, before, g
    PPmt = -(FV + PV) * (Rate / q) * before / Start(Rate, Due)
End Function

Public Function NPer(ByVal Rate As Double, ByVal Pmt As Double, ByVal PV As Double, Optional ByVal FV As Double, _
    Optional ByVal Due As Integer) As Double
    Dim t As Double, a As Double, b As Double, r As Double
    If Rate <= -1 Then RaiseNumber 5
    If Rate = 0 Then
        If Pmt = 0 Then RaiseNumber 5
        NPer = -(FV + PV) / Pmt
        Exit Function
    End If
    t = Pmt * Start(Rate, Due) / Rate
    a = t - FV
    b = t + PV
    t = -(FV + PV)
    If a < 0 And b < 0 Then a = -a: b = -b: t = -t
    If a <= 0 Or b <= 0 Then RaiseNumber 5
    ' ln(a / b), a / b = 1 + t / b
    r = t / b
    If Abs(r) < 0.5 Then r = LogOf1Plus(r) Else r = MathLog(a) - MathLog(b)
    NPer = r / LogOf1Plus(Rate)
End Function

' What is left over at the interest rate R: 0 for the right one.
Private Function RateError(ByVal R As Double, ByVal NPer As Double, ByVal Pmt As Double, ByVal PV As Double, ByVal FV As Double, _
    ByVal Due As Integer) As Double
    Dim p As Double, q As Double
    If R = 0 Then RateError = PV + Pmt * NPer + FV: Exit Function
    Growth R, NPer, p, q
    RateError = q * (Start(R, Due) * Pmt / R + PV) + (PV + FV)
End Function

' The rate by the secant method, from Guess and half or twice as much. After VB6's test for the end it goes on as long as it
' comes closer, so that the result does not depend on Guess.
Public Function Rate(ByVal NPer As Double, ByVal Pmt As Double, ByVal PV As Double, Optional ByVal FV As Double, _
    Optional ByVal Due As Integer, Optional ByVal Guess As Double = 0.1) As Double
    Dim r0 As Double, r1 As Double, r2 As Double, y0 As Double, y1 As Double, y2 As Double, k As Long
    If NPer <= 0 Then RaiseNumber 5
    r0 = Guess
    y0 = RateError(r0, NPer, Pmt, PV, FV, Due)
    If y0 > 0 Then r1 = r0 / 2 Else r1 = r0 * 2
    y1 = RateError(r1, NPer, Pmt, PV, FV, Due)
    For k = 1 To 40
        If y1 = y0 Then
            If r0 < r1 Then r0 = r0 - 0.00001 Else r0 = r0 + 0.00001
            y0 = RateError(r0, NPer, Pmt, PV, FV, Due)
            If y1 = y0 Then RaiseNumber 5
        End If
        r2 = r1 - (r1 - r0) * y1 / (y1 - y0)
        y2 = RateError(r2, NPer, Pmt, PV, FV, Due)
        If Abs(y2) < 0.0000001 Then
            Do While y2 <> 0 And y2 <> y1 And Abs(y2) < Abs(y1)
                r0 = r1: y0 = y1: r1 = r2: y1 = y2
                r2 = r1 - (r1 - r0) * y1 / (y1 - y0)
                y2 = RateError(r2, NPer, Pmt, PV, FV, Due)
            Loop
            If Abs(y2) < Abs(y1) Then Rate = r2 Else Rate = r1
            If Abs(Rate) < 0.000000001 Then
                If PV + Pmt * NPer + FV = 0 Then Rate = 0
            End If
            Exit Function
        End If
        r0 = r1: y0 = y1: r1 = r2: y1 = y2
    Next
    RaiseNumber 5
End Function

' ---------------------------------------------------------------- uneven payments

' How many elements V has: error 5 when it has more than one dimension or no elements.
Private Function CountOf(V() As Double) As LongLong
    Dim d As LongLong
    d = MemLongLong(VarPtr(V))
    If d = 0 Then RaiseNumber 5
    If MemLongLong(d) <> 1 Then RaiseNumber 5
    CountOf = UBound(V) - LBound(V) + 1
    If CountOf < 1 Then RaiseNumber 5
End Function

' The sum of V(i) / (1 + Rate) ^ i, the first i 1. Which: 0 all values, 1 those above 0, -1 those below 0.
Private Function Discounted(ByVal Rate As Double, V() As Double, ByVal Which As Long) As Double
    Dim i As LongLong, bh As Double, bl As Double, hi As Double, lo As Double, s As Double, e As Double, rest As Double
    Dim x As Double, p As Double
    AddTwo 1, Rate, bh, bl
    hi = 1
    For i = LBound(V) To UBound(V)
        If hi < 1E+250 Then
            TimesPair hi, lo, bh, bl
        Else
            hi = hi * bh
        End If
        If Which = 0 Or V(i) * Which > 0 Then
            x = V(i) / hi
            AddTwo s, x, s, e
            rest = rest + e
            If hi < 1E+250 And Abs(x) < 1E+290 Then
                ' what the division left
                TimesTwo x, hi, p, e
                rest = rest + (((V(i) - p) - e) - x * lo) / hi
            End If
        End If
    Next
    Discounted = s + rest
End Function

Public Function NPV(ByVal Rate As Double, ValueArray() As Double) As Double
    If Rate = -1 Or CountOf(ValueArray) < 1 Then RaiseNumber 5
    NPV = Discounted(Rate, ValueArray, 0)
End Function

Public Function MIRR(ValueArray() As Double, ByVal FinanceRate As Double, ByVal ReinvestRate As Double) As Double
    Dim n As LongLong, x As Double, paid As Double
    n = CountOf(ValueArray)
    If FinanceRate = -1 Or ReinvestRate = -1 Or n < 2 Then RaiseNumber 5
    paid = Discounted(FinanceRate, ValueArray, -1)
    If paid = 0 Then RaiseNumber 11
    x = -Discounted(ReinvestRate, ValueArray, 1) / ((1 + FinanceRate) * paid)
    If ReinvestRate < -1 Then
        x = x * Power(1 + ReinvestRate, n)
        If x < 0 Then RaiseNumber 5
        MIRR = Power(x, 1 / (n - 1)) - 1
        Exit Function
    End If
    If x < 0 Then RaiseNumber 5
    If x = 0 Then MIRR = -1: Exit Function
    MIRR = ExpLess1((LogOf1Plus(ReinvestRate) * n + MathLog(x)) / (n - 1))
End Function

' The secant method as in Rate; no result, or numbers too large on the way: error 5.
Public Function IRR(ValueArray() As Double, Optional ByVal Guess As Double = 0.1) As Double
    Dim r0 As Double, r1 As Double, r2 As Double, y0 As Double, y1 As Double, y2 As Double, k As Long, i As LongLong, tol As Double
    If Guess <= -1 Or CountOf(ValueArray) < 2 Then RaiseNumber 5
    On Error GoTo Failed
    For i = LBound(ValueArray) To UBound(ValueArray)
        If Abs(ValueArray(i)) > tol Then tol = Abs(ValueArray(i))
    Next
    tol = tol * 0.000000001
    r0 = Guess
    y0 = Discounted(r0, ValueArray, 0)
    If y0 > 0 Then r1 = r0 + 0.00001 Else r1 = r0 - 0.00001
    If r1 <= -1 Then GoTo Failed
    y1 = Discounted(r1, ValueArray, 0)
    For k = 1 To 40
        If y1 = y0 Then
            If r0 < r1 Then r0 = r0 - 0.00001 Else r0 = r0 + 0.00001
            y0 = Discounted(r0, ValueArray, 0)
            If y1 = y0 Then GoTo Failed
        End If
        r2 = r1 - (r1 - r0) * y1 / (y1 - y0)
        If r2 <= -1 Then r2 = (r1 - 1) / 2
        y2 = Discounted(r2, ValueArray, 0)
        If Abs(y2) < tol And Abs(r2 - r1) < 0.0000001 Then
            Do While y2 <> 0 And y2 <> y1 And Abs(y2) < Abs(y1)
                r0 = r1: y0 = y1: r1 = r2: y1 = y2
                r2 = r1 - (r1 - r0) * y1 / (y1 - y0)
                y2 = Discounted(r2, ValueArray, 0)
            Loop
            If Abs(y2) < Abs(y1) Then IRR = r2 Else IRR = r1
            Exit Function
        End If
        r0 = r1: y0 = y1: r1 = r2: y1 = y2
    Next
Failed:
    On Error GoTo 0
    RaiseNumber 5
End Function
