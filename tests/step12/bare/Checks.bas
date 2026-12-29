Attribute VB_Name = "Checks"
' Checks of the language in a bare program (README.md): Report shows each on the screen of the program that runs them.
Option Explicit

Public Type Point
    X As Long
    Y As Long
End Type

Public Type Figure
    Id As Byte
    Corners(1 To 4) As Point
    Scale As Double
End Type

Public Enum Colours
    Red = 1
    Green
    Blue = 10
End Enum

Private Const GREETING As String = "UBE" & " " & "64"

Private mGrid(0 To 9, 1 To 5) As Integer
Private mFigures(0 To 2) As Figure
Private mWide As Long128
Public Shared8(0 To 7) As Byte

Public Sub RunChecks()
    Dim i As Long, j As Long, n As Long, s As Figure, t As Figure, local(-2 To 3) As LongLong, d As Double, c As Currency, x As Decimal
    ' numbers
    n = 0
    For i = 1 To 100: n = n + i: Next
    Report 1, n = 5050
    Report 2, 17 \ 5 = 3 And 17 Mod 5 = 2 And -17 \ 5 = -3 And -17 Mod 5 = -2
    d = Two() / 3
    Report 3, d > 0.66666 And d < 0.66667 And CLng(d * 3) = 2
    Report 4, Sqr(Two() * 8) = 4 And Abs(-Two()) = 2 And Int(-2.5 * Two() / 2) = -3 And Fix(-2.5 * Two() / 2) = -2 And Sgn(-Two()) = -1
    Report 5, Round(Two() + 0.5) = 2 And Round(3.5 * Two() / 2) = 4
    c = 1.25: c = c * 3 + 0.0001
    Report 6, c = 3.7501@
    x = CDec(1) / 8: x = x * x + 1
    Report 7, x * 64 = 65
    mWide = 1
    For i = 1 To 30: mWide = mWide * i: Next
    For i = 30 To 2 Step -1: mWide = mWide \ i: Next
    Report 8, mWide = 1
    Report 9, 2 ^ (Two() * 5) = 1024 And (&HF0F0& Xor &HFF&) = &HF00F& And (Not 0) = -1
    ' control flow
    n = 0
    Do
        n = n + 1
        If n Mod 2 = 0 Then GoTo Again
        If n > 20 Then Exit Do
Again:
    Loop While n < 100
    Report 10, n = 21
    n = 0
    For i = 0 To 12
        Select Case i
        Case 1, 3, 5: n = n + 1
        Case 6 To 8: n = n + 10
        Case Is > 11: n = n + 100
        End Select
    Next
    Report 11, n = 133
    Report 12, Factorial(12) = 479001600 And Fib(20) = 6765
    ' arrays: of the module, of the procedure, in Types; whole ones as arguments
    For i = 0 To 9
        For j = 1 To 5
            mGrid(i, j) = i * 10 + j
        Next
    Next
    Report 13, SumOf(mGrid) = 2400 And mGrid(9, 5) = 95 And UBound(mGrid, 2) = 5 And LBound(mGrid, 2) = 1
    For i = -2 To 3: local(i) = i: Next
    Report 14, Longest(local) = 3 And LBound(local) = -2
    Erase mGrid, local
    Report 15, SumOf(mGrid) = 0 And local(3) = 0
    s.Id = 200: s.Scale = 1.5
    With s.Corners(3)
        .X = 7: .Y = -7
    End With
    t = s
    s.Corners(3).X = 0
    mFigures(2) = t
    Report 16, mFigures(2).Corners(3).X = 7 And mFigures(2).Corners(3).Y = -7 And t.Id = 200 And t.Scale = 1.5 And s.Corners(3).X = 0
    t = Doubled(mFigures(2))
    Report 17, t.Corners(3).X = 14 And t.Scale = 3 And mFigures(2).Scale = 1.5 And Len(t) = 41 And LenB(t) = 48
    ' constants and texts
    Report 18, Blue = 10 And Green = 2 And Len(GREETING) = 6 And Asc("A") = 65
    Report 19, Counter() = 1 And Counter() = 2 And Counter() = 3
    ' large storage in the frame, moved in one piece
    Report 20, BigFrame() = 40000
#If Bare Then
    ' memory at an address
    Dim p As LongPtr, bytes(0 To 15) As Byte, w As Long
    p = StrPtr(GREETING)
    Report 21, MemInteger(p) = Asc("U") And MemInteger(p + 10) = Asc("4") And MemInteger(p + 12) = 0
    p = VarPtr(bytes(0))
    MemLong(p + 4) = &H12345678
    Report 22, bytes(4) = &H78 And bytes(7) = &H12 And MemLong(p + 4) = &H12345678 And MemByte(p + 5) = &H56 And VarPtr(bytes) = p
    MemLongLong(p) = -2
    MemCopy p + 1, p, 8
    Report 23, bytes(0) = 254 And bytes(1) = 254 And bytes(8) = 255 And bytes(9) = 0
    MemZero p, 16
    Report 24, MemLongLong(p) = 0 And MemLongLong(p + 8) = 0
    ' Asm, and a procedure called at its address
    w = 5
    Asm
        mov eax, w
        lea eax, [rax + rax * 2]
        mov w, eax
    End Asm
    Report 25, w = 15
    Report 26, CallAt(AddressOf Triple, 14) = 42
    w = AtomicAdd(w, 1)
    Report 27, w = 16
#End If
End Sub

Private Function Two() As Long
    Static n As Long
    n = 2
    Two = n
End Function

Private Function Factorial(ByVal N As Long) As Long
    If N < 2 Then Factorial = 1 Else Factorial = N * Factorial(N - 1)
End Function

Private Function Fib(ByVal N As Long) As Long
    If N < 2 Then Fib = N: Exit Function
    Fib = Fib(N - 1) + Fib(N - 2)
End Function

Private Function SumOf(ByRef A() As Integer) As Long
    Dim i As Long, j As Long
    For i = LBound(A, 1) To UBound(A, 1)
        For j = LBound(A, 2) To UBound(A, 2)
            SumOf = SumOf + A(i, j)
        Next
    Next
End Function

Private Function Longest(ByRef A() As LongLong) As LongLong
    Dim i As Long
    For i = LBound(A) To UBound(A)
        If A(i) > Longest Then Longest = A(i)
    Next
End Function

Private Function Doubled(ByRef S As Figure) As Figure
    Dim i As Long
    Doubled = S
    For i = 1 To 4
        Doubled.Corners(i).X = 2 * S.Corners(i).X
    Next
    Doubled.Scale = 2 * S.Scale
End Function

Private Function Counter() As Long
    Static n As Long
    n = n + 1
    Counter = n
End Function

Private Function BigFrame() As Long
    Dim a(1 To 20000) As Integer, b(1 To 20000) As Integer, i As Long
    For i = 1 To 20000: a(i) = i Mod 3: Next
    For i = 1 To 20000: b(i) = 2 - a(i): Next
    For i = 1 To 20000: BigFrame = BigFrame + a(i) + b(i): Next
End Function

#If Bare Then
Private Function Triple(ByVal N As LongLong) As LongLong
    Triple = 3 * N
End Function

' Calls the function at Fn with one argument, by the C convention of the program: rdi in a raw file, rcx in a UEFI program.
Private Function CallAt(ByVal Fn As LongPtr, ByVal A As LongLong) As LongLong
    Dim r As LongLong
    Asm
        mov rcx, A
        mov rdi, rcx
        mov rax, Fn
        sub rsp, 32
        call rax
        add rsp, 32
        mov r, rax
    End Asm
    CallAt = r
End Function
#End If
