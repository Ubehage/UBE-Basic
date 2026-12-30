Attribute VB_Name = "Main"
' Variables, constants and parameters with the names of the program's own procedures: the nearest definition is meant (vb6-lang/measure/m173-own-names).
Option Explicit
Private Type Pair
    A As Long
    B As Long
End Type
Private mGood As Long, mWrong As Long, mSub As Long

Private Function F(ByVal N As Long) As Long
    F = N * 10
End Function
Private Function G() As Long
    G = 77
End Function
Private Function Q(ByVal T As String) As String
    Q = "q" & T
End Function
Private Sub S(ByVal N As Long)
    mSub = N
End Sub
Private Property Get P() As Long
    P = mSub
End Property
Private Property Let P(ByVal V As Long)
    mSub = V
End Property
Private Function P2() As Pair
    P2.A = 5: P2.B = 6
End Function
Private Function Hidden(ByVal N As Long) As Long        ' (Other has a Public variable of the name)
    Hidden = N * 11
    If N > 5 Then Hidden = Hidden(N - 5) + Hidden
End Function
Private Sub Go(ByVal N As Long)                         ' (and of this one)
    mSub = N * 2
End Sub
Private Function Left(ByVal T As String, ByVal N As Long) As String
    Left = "<" & Strings.Left(T, N) & ">"
End Function
Private Function Same(ByVal V As Long) As Long
    Same = V
End Function
Private Sub Bump(ByRef V As Long)
    V = V + 8
End Sub

Private Sub Check(ByVal What As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then mGood = mGood + 1: Exit Sub
    mWrong = mWrong + 1
    Console.WriteLine What & ": " & Got & " instead of " & Want
End Sub

' ---- as VB6
Private Sub Plain()
    Dim F As Long, G As Long, S As Long, P As Long, Q As String
    F = 1: G = 2: S = 3: P = 4: Q = "x"
    Check "read", F & G & S & P & Q, "1234x"
    Check "qualified", Main.F(2) & " " & F & " " & Main.G & " " & G, "20 1 77 2"
    Main.S 6
    Check "qualified Sub", mSub & " " & S, "6 3"
    Main.P = 9
    Check "qualified Property", Main.P & " " & P, "9 4"
    Bump F
    Check "ByRef", F & " " & Same(F), "9 9"
    For S = 1 To 3: Next
    Check "For", CStr(S), "4"
End Sub
Private Sub Arrays()
    Dim F(1 To 3) As Long, S(2) As Long, G As New Collection, P As Variant
    F(2) = 7: S(1) = 6: G.Add 5: P = Array(1, 2, 3)
    Check "array", F(2) & S(1) & G(1) & P(2), "7653"
End Sub
Private Sub Redims()
    ReDim F(1 To 3)
    F(2) = 4
    Check "ReDim", F(2) & " " & UBound(F), "4 3"
End Sub
Private Sub Statics()
    Static F As Long
    Const S = 5
    F = F + S
    Check "Static, Const", CStr(F), "5"
End Sub
Private Sub Variants()
    Dim F As Variant
    F = 1
    On Error Resume Next
    mSub = F(2)
    Check "a Variant is indexed", CStr(Err.Number), "13"
End Sub
Private Sub Params(ByVal F As Long, ByVal S As Long, ByVal Far As Long)
    Check "parameters", F & S & Far, "123"
    S 8
    Check "parameters beside", F(2) & " " & mSub & " " & Far(3), "20 8 300"
End Sub
Private Sub Names()
    Dim Names As Long, Other As Long, Thing As Long, Pair As Long
    Names = 4: Other = 5: Thing = 6: Pair = 7
    Check "its own name, a module, a class, a Type", Names & Other & Thing & Pair & Far(1), "4567100"
End Sub
Private Sub Modules()
    Dim Far As Long, FarSub As Long, Level As Long
    Far = 1: FarSub = 2: Level = 3
    Other.FarSub 5
    Check "of another module", Far & FarSub & Level & " " & Other.Far(2) & " " & Other.Level, "123 200 55"
    Other.Hidden = 3: Other.Go = 4
    Check "own procedures before variables of other modules", Hidden(2) & " " & Hidden(7) & " " & Other.Hidden, "22 99 3"
    Go 5
    Check "an own Sub", mSub & " " & Other.Go, "10 4"
End Sub

' ---- more than VB6: where only the procedure can be meant
Private Sub Beside()
    Dim F As Long, G As Long, S As Long, Far As Long, FarSub As Long, P2 As Long, Left As Long, Q As Long, At As LongPtr
    F = 1: G = 2: S = 3: Far = 4: FarSub = 5: P2 = 6: Left = 7: Q = 8
    Check "calls", F(2) & " " & F & " " & G() & " " & G & " " & Far(F(F)) & " " & Far, "20 1 77 2 1000 4"
    S 5
    Check "Sub", mSub & " " & S, "5 3"
    Call S(F)
    Check "Call", mSub & " " & S, "1 3"
    FarSub FarSub
    Check "Sub of another module", Total & " " & FarSub, "55 5"
    Check "member of a result", P2.B & " " & P2, "6 6"
    Check "the own Left before the library's", Left("abc", 2) & " " & Left & " " & VBA.Left("abc", 2), "<ab> 7 ab"
    Check "in an argument", Q(Q) & " " & Q(CStr(F(Q))), "q8 q80"
    At = AddressOf F
    Check "AddressOf", CStr(At <> 0), "True"
    F(1)
    F = F + F(F) + F
    Check "in one expression", CStr(F), "12"
End Sub

Sub Main()
    Dim T As New Thing
    Console.Show
    Plain
    Arrays
    Redims
    Statics
    Variants
    Params 1, 2, 3
    Names
    Modules
    Beside
    Check "class", T.Locals, "2000 1 44 2 3 4 7 3000 500 3"
    Check "constants of a module", Rate & " " & Large, "6 9"
    ReDim List(3): List(2) = 9
    Check "a Public array", CStr(List(2)), "9"
    Check "a variable named as a module of std-lib", Feeds.Locals, T.Locals
    Check "a function named as one", Kept.Locals, T.Locals
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub
