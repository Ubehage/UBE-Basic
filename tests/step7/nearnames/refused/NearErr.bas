Attribute VB_Name = "NearErr"
Option Explicit
' What this module has itself is nearer than what Other has, also where it cannot be used: VB6 refuses each of these lines too.
Private mL As Long
Private V3 As Long
Private Property Let L1(ByVal V As Long)
    mL = V
End Property
Private Property Let L2(ByVal V As Long)
    mL = V
End Property
Private Property Let L3(ByVal V As Long)
    mL = V
End Property
Private Property Let L4(ByVal V As Long)
    mL = V
End Property
Private Property Get G1() As Long
    G1 = mL
End Property
Private Property Get G2() As Long
    G2 = mL
End Property
Private Property Set S1(ByVal V As Object)
    mL = 1
End Property
Private Sub P1()
    mL = 2
End Sub
Private Sub P2()
    mL = 3
End Sub
Private Function F1() As Long
    F1 = mL
End Function
Private Function F2() As Long
    F2 = mL
End Function
Private Function F3() As Long
    F3 = mL
End Function
Private Sub T1()
    Debug.Print L1
End Sub
Private Sub T2()
    Debug.Print L2
End Sub
Private Sub T3()
    Debug.Print L3
End Sub
Private Sub T4()
    L4
End Sub
Private Sub T5()
    G1 = 5
End Sub
Private Sub T6()
    G2 = 5
End Sub
Private Sub T7()
    S1 = 5
End Sub
Private Sub T8()
    P1 = 5
End Sub
Private Sub T9()
    Debug.Print P2
End Sub
Private Sub T10()
    F1 = 5
End Sub
Private Sub T11()
    Debug.Print F2(1)
End Sub
Private Sub T12()
    Debug.Print F3.B3
End Sub
Private Sub T13()
    Debug.Print V3.C3
End Sub
Sub Main()
End Sub
