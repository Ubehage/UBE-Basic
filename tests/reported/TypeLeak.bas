Attribute VB_Name = "TypeLeak"
Option Explicit
Private Type Big
    S As String
    N As Long
    L() As String
    V As Variant
End Type
Private G As Variant
Private Function F() As Long
    F = 1
End Function
Private Function Fails() As Long
    Err.Raise 5
End Function
Sub Main()
    Dim b As Big, v As Variant, i As Long, x As Variant, w As Variant
    Console.Show
    b.S = String$(500000, "x"): ReDim b.L(1): b.L(1) = b.S
    On Error Resume Next
    For i = 1 To 5000
        v = b
        v.N = F()
        v.S = v.S
        v.L(1) = "a" & F()
        v.V = Array(b.S)
        v.V(0) = CStr(F())
        With v
            .N = 2
            v = 5
            .N = .N + F()
        End With
        G = b
        With G
            .N = Fails()
            .L(1) = "z" & F()
            G = Empty
            x = .S
        End With
        w = Array(b)
        w(0).L(F()) = "q"
        w(0).N = Fails()
        x = w(0).L
    Next
    Console.WriteLine "no leak"
End Sub
