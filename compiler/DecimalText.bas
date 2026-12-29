Attribute VB_Name = "DecimalText"
' Whole numbers of any size written as decimal text ("-123"). The seed is 32-bit VB6 without LongLong,
' so the compiler keeps literal values as text. Functions only, no state.
Option Explicit

' Multiplies a non-negative decimal text by a small factor and adds a small value.
Public Function MulAdd(ByVal Digits As String, ByVal Factor As Long, ByVal Addend As Long) As String
    Dim i As Long, carry As Long, d As Long, r As String
    carry = Addend
    For i = Len(Digits) To 1 Step -1
        d = (Asc(Mid$(Digits, i, 1)) - 48) * Factor + carry
        r = Chr$(48 + (d Mod 10)) & r
        carry = d \ 10
    Next
    Do While carry > 0
        r = Chr$(48 + (carry Mod 10)) & r
        carry = carry \ 10
    Loop
    MulAdd = StripZeros(r)
End Function

Public Function StripZeros(ByVal Digits As String) As String
    Do While Len(Digits) > 1 And Left$(Digits, 1) = "0"
        Digits = Mid$(Digits, 2)
    Loop
    If Digits = "" Then Digits = "0"
    StripZeros = Digits
End Function

' Compares two non-negative decimal texts: -1, 0 or 1.
Public Function CompareAbs(ByVal X As String, ByVal Y As String) As Long
    X = StripZeros(X): Y = StripZeros(Y)
    If Len(X) < Len(Y) Then
        CompareAbs = -1
    ElseIf Len(X) > Len(Y) Then
        CompareAbs = 1
    ElseIf X = Y Then
        CompareAbs = 0
    ElseIf X < Y Then
        CompareAbs = -1
    Else
        CompareAbs = 1
    End If
End Function

' Subtracts Y from X, both non-negative, X >= Y.
Public Function SubAbs(ByVal X As String, ByVal Y As String) As String
    Dim i As Long, j As Long, borrow As Long, d As Long, r As String
    j = Len(Y)
    For i = Len(X) To 1 Step -1
        d = Asc(Mid$(X, i, 1)) - 48 - borrow
        If j >= 1 Then d = d - (Asc(Mid$(Y, j, 1)) - 48): j = j - 1
        If d < 0 Then d = d + 10: borrow = 1 Else borrow = 0
        r = Chr$(48 + d) & r
    Next
    SubAbs = StripZeros(r)
End Function

' The value of a hexadecimal or octal literal's digits, read as a signed number of Bits bits
' (16, 32 or 64), as VB6 reads &HFFFF as -1.
Public Function FromRadix(ByVal Digits As String, ByVal Radix As Long, ByVal Bits As Long) As String
    Dim v As String, limit As String, full As String
    v = RadixValue(Digits, Radix)
    limit = PowerOfTwo(Bits - 1)   ' values >= this are negative
    If CompareAbs(v, limit) >= 0 Then
        full = PowerOfTwo(Bits)
        FromRadix = "-" & SubAbs(full, v)
    Else
        FromRadix = v
    End If
End Function

' The value of hexadecimal or octal digits as a non-negative decimal text.
Public Function RadixValue(ByVal Digits As String, ByVal Radix As Long) As String
    Dim i As Long, v As String, c As String, d As Long
    v = "0"
    For i = 1 To Len(Digits)
        c = UCase$(Mid$(Digits, i, 1))
        If c >= "0" And c <= "9" Then d = Asc(c) - 48 Else d = Asc(c) - 55
        v = MulAdd(v, Radix, d)
    Next
    RadixValue = v
End Function

Public Function PowerOfTwo(ByVal N As Long) As String
    Dim i As Long, v As String
    v = "1"
    For i = 1 To N
        v = MulAdd(v, 2, 0)
    Next
    PowerOfTwo = v
End Function

' True when the signed decimal text fits in a signed integer of Bits bits.
Public Function FitsSigned(ByVal Value As String, ByVal Bits As Long) As Boolean
    If Left$(Value, 1) = "-" Then
        FitsSigned = CompareAbs(Mid$(Value, 2), PowerOfTwo(Bits - 1)) <= 0
    Else
        FitsSigned = CompareAbs(Value, PowerOfTwo(Bits - 1)) < 0
    End If
End Function

Public Function AddAbs(ByVal X As String, ByVal Y As String) As String
    Dim i As Long, j As Long, carry As Long, d As Long, r As String
    i = Len(X): j = Len(Y)
    Do While i >= 1 Or j >= 1 Or carry > 0
        d = carry
        If i >= 1 Then d = d + Asc(Mid$(X, i, 1)) - 48: i = i - 1
        If j >= 1 Then d = d + Asc(Mid$(Y, j, 1)) - 48: j = j - 1
        r = Chr$(48 + (d Mod 10)) & r
        carry = d \ 10
    Loop
    AddAbs = StripZeros(r)
End Function

' Signed addition of two decimal texts.
Public Function AddSigned(ByVal X As String, ByVal Y As String) As String
    Dim nx As Boolean, ny As Boolean, ax As String, ay As String
    nx = (Left$(X, 1) = "-"): ny = (Left$(Y, 1) = "-")
    If nx Then ax = Mid$(X, 2) Else ax = X
    If ny Then ay = Mid$(Y, 2) Else ay = Y
    If nx = ny Then
        If nx Then AddSigned = Negate(AddAbs(ax, ay)) Else AddSigned = AddAbs(ax, ay)
    ElseIf CompareAbs(ax, ay) >= 0 Then
        If nx Then AddSigned = Negate(SubAbs(ax, ay)) Else AddSigned = SubAbs(ax, ay)
    Else
        If ny Then AddSigned = Negate(SubAbs(ay, ax)) Else AddSigned = SubAbs(ay, ax)
    End If
End Function

Public Function MulSigned(ByVal X As String, ByVal Y As String) As String
    Dim neg As Boolean, i As Long, r As String
    If Left$(X, 1) = "-" Then neg = Not neg: X = Mid$(X, 2)
    If Left$(Y, 1) = "-" Then neg = Not neg: Y = Mid$(Y, 2)
    r = "0"
    For i = 1 To Len(Y)
        r = AddAbs(MulAdd(r, 10, 0), MulAdd(X, Asc(Mid$(Y, i, 1)) - 48, 0))
    Next
    If neg Then MulSigned = Negate(r) Else MulSigned = r
End Function

Public Function Negate(ByVal Value As String) As String
    If Left$(Value, 1) = "-" Then
        Negate = Mid$(Value, 2)
    ElseIf Value = "0" Then
        Negate = "0"
    Else
        Negate = "-" & Value
    End If
End Function

' Divides X by Y (both non-negative, Y not 0): the quotient; Rest gets the remainder.
Public Function DivAbs(ByVal X As String, ByVal Y As String, ByRef Rest As String) As String
    Dim i As Long, r As String, q As String, d As Long
    r = "0"
    For i = 1 To Len(X)
        r = MulAdd(r, 10, Asc(Mid$(X, i, 1)) - 48)
        d = 0
        Do While CompareAbs(r, Y) >= 0
            r = SubAbs(r, Y): d = d + 1
        Loop
        q = q & Chr$(48 + d)
    Next
    Rest = r
    DivAbs = StripZeros(q)
End Function

' X \ Y and X Mod Y as VB: the quotient is cut toward zero, the remainder has the sign of X.
Public Function DivSigned(ByVal X As String, ByVal Y As String, ByRef Rest As String) As String
    Dim nx As Boolean, ny As Boolean, q As String
    nx = (Left$(X, 1) = "-"): ny = (Left$(Y, 1) = "-")
    If nx Then X = Mid$(X, 2)
    If ny Then Y = Mid$(Y, 2)
    q = DivAbs(X, Y, Rest)
    If nx Then Rest = Negate(Rest)
    If nx <> ny Then DivSigned = Negate(q) Else DivSigned = q
End Function

' A signed value of N bits as N binary digits, two's complement, highest first.
Private Function ToBits(ByVal X As String, ByVal N As Long) As String
    Dim r As String, rest As String, i As Long
    If Left$(X, 1) = "-" Then X = SubAbs(PowerOfTwo(N), Mid$(X, 2))
    For i = 1 To N
        X = DivAbs(X, "2", rest)
        r = rest & r
    Next
    ToBits = r
End Function

Private Function FromBits(ByVal Bits As String) As String
    Dim i As Long, v As String
    v = "0"
    For i = 1 To Len(Bits)
        v = MulAdd(v, 2, Asc(Mid$(Bits, i, 1)) - 48)
    Next
    If Left$(Bits, 1) = "1" Then FromBits = Negate(SubAbs(PowerOfTwo(Len(Bits)), v)) Else FromBits = v
End Function

' And, Or, Xor (Op in lower case) of two signed values, bit by bit (64, or 128 when one needs them); Not when Op is "not" (Y unused).
Public Function BitsOp(ByVal X As String, ByVal Y As String, ByVal Op As String) As String
    Dim bx As String, by As String, r As String, i As Long, p As Boolean, q As Boolean, o As Boolean, n As Long
    n = 64
    If Not (FitsSigned(X, 64) And FitsSigned(Y, 64)) Then n = 128
    bx = ToBits(X, n)
    If Op <> "not" Then by = ToBits(Y, n)
    For i = 1 To n
        p = (Mid$(bx, i, 1) = "1")
        Select Case Op
        Case "not": o = Not p
        Case "and": q = (Mid$(by, i, 1) = "1"): o = p And q
        Case "or": q = (Mid$(by, i, 1) = "1"): o = p Or q
        Case Else: q = (Mid$(by, i, 1) = "1"): o = p Xor q
        End Select
        If o Then r = r & "1" Else r = r & "0"
    Next
    BitsOp = FromBits(r)
End Function

' Compares two signed decimal texts: -1, 0 or 1.
Public Function CompareSigned(ByVal X As String, ByVal Y As String) As Long
    Dim nx As Boolean, ny As Boolean
    nx = (Left$(X, 1) = "-"): ny = (Left$(Y, 1) = "-")
    If nx And Not ny Then CompareSigned = -1: Exit Function
    If ny And Not nx Then CompareSigned = 1: Exit Function
    If nx Then CompareSigned = CompareAbs(Mid$(Y, 2), Mid$(X, 2)) Else CompareSigned = CompareAbs(X, Y)
End Function
