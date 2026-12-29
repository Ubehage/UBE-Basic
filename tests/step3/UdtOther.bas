Attribute VB_Name = "UdtOther"
Option Explicit
' Types and variables of another module.

Private Type Local2
    A As Long
    B As String
End Type

Public Sub TestOther()
    Dim l As Local2, p As Point
    l.A = 5: l.B = "local type"
    Udts.Shared.LL = 77
    p = Udts.MakePoint(l.A, 6)
    Console.WriteLine "other module: " & l.A & " " & l.B & " " & Shared.LL & " " & Udts.Shared.Sub1.Tag & " " & p.X & p.Y
End Sub
