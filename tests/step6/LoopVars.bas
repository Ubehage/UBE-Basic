Attribute VB_Name = "LoopVars"
Option Explicit
' Elements of arrays and members of Types as the variables of For and For Each; the value of a Property Let. VB6 and UBE
' compile this same file, and their outputs are compared (vb6-lang/measure/m111-loop-variables holds VB6's).
Private Type Rec
    N As Long
    V As Variant
    A(2) As Integer
End Type

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Open App.Path & "\results.txt" For Append As #1: Print #1, Text: Close #1
#End If
End Sub

Private Property Let Opt(Optional ByVal A As Long = 7, ByVal V As Long)
    W "Opt " & A & "=" & V
End Property

' The caller's variable is not changed.
Private Property Let Changes(V As Long)
    W "Changes " & V
    V = 99
End Property

Private Property Let ChangesAny(V As Variant)
    W "ChangesAny " & TypeName(V) & V
    V = 99
End Property

Private Sub Params(ParamArray P() As Variant)
    Dim s As String, l(1) As Long
    l(0) = 8: l(1) = 9
    For P(0) = 1 To 3: s = s & P(0): Next
    For Each P(1) In l: s = s & P(1): Next
    W "ParamArray " & s & P(0) & TypeName(P(1))
End Sub

Sub Main(): Console.Show
    Dim x(3) As Variant, dx() As Variant, l(1) As Long, fl(2) As Long, r As Rec, rs() As Rec, i As Long, s As String, n As Integer
    Dim v As Variant
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1: Close #1
#End If
    l(0) = 4: l(1) = 5
    s = "": For Each x(0) In l: s = s & x(0): Next: W "Each element " & s & TypeName(x(0))
    s = "": i = 1: For Each x(i) In l: s = s & x(1): i = 2: Next x(i): W "Each, another index " & s & "|" & x(1) & "|" & x(2)
    s = "": For Each r.V In l: s = s & r.V: Next r.V: W "Each member " & s
    s = "": For x(0) = 1 To 3: s = s & x(0): Next x: W "element " & s & x(0)
    s = "": For fl(1) = 1 To 3: s = s & fl(1): Next fl(1): W "Long element " & s & fl(1)
    s = "": For r.N = 3 To 1 Step -1: s = s & r.N: Next r.N: W "member " & s & r.N
    s = "": For r.A(1) = 1 To 3: s = s & r.A(1): Next: W "element of a member " & s & r.A(1)
    s = "": fl(0) = 0: i = 1: For fl(i) = 1 To 3: s = s & fl(1): i = 0: Next: W "another index " & s & fl(1) & fl(0)
    ReDim rs(1)
    s = "": For rs(1).N = 1 To 3: s = s & rs(1).N: ReDim Preserve rs(rs(1).N + 50): Next: W "moved array " & s & rs(1).N
    ReDim dx(1)
    s = "": For Each dx(0) In l: ReDim dx(5): s = s & "k": Next: W "ReDim " & s
    s = "": For Each dx(0) In dx: s = s & "k": Next: W "its own array " & s
    With r
        s = "": For .N = 1 To 3: s = s & .N: Next .N: W "With " & s
        s = "": For Each .V In l: s = s & .V: Next: W "With, Each " & s
    End With
    s = "": For x(0) = 1 To 2: For fl(1) = 1 To 2: s = s & x(0) & fl(1) & " ": Next fl(1), x(0): W "nested " & s
    n = 5: v = 6: Params n, v: W "after " & n & TypeName(v)
    Opt = 5: Opt(3) = 6
    n = 7: Changes = n: Changes = "8": i = 9: Changes = i: v = 10: Changes = v: W "after " & n & i & v
    ChangesAny = n: ChangesAny = v: ChangesAny = i: W "after " & n & i & v
End Sub
