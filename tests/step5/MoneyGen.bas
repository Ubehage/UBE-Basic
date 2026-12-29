Attribute VB_Name = "MoneyGen"
Option Explicit
Private Sub P1()
    Const KA As Currency = 1E+20
    Dim v As Double
    v = KA
End Sub
Private Sub P2()
    Const KB = 922337203685477.5807@ + 0.0001@
    Dim v As Double
    v = KB
End Sub
Private Sub P3()
    Const KC = 30370005.0002@ * 30370005.0002@
    Dim v As Double
    v = KC
End Sub
Private Sub P4()
    Const KD As Integer = 32767.5@
    Dim v As Double
    v = KD
End Sub
Private Sub P5()
    Const KE = 1@ / 0@
    Dim v As Double
    v = KE
End Sub
Private Sub P6()
    Const KF As Currency = 922337203685478
    Dim v As Double
    v = KF
End Sub
Private Sub P7()
    Const KG As Currency = "abc"
    Dim v As Double
    v = KG
End Sub
Private Sub P8()
    Const KH = 1@ - 922337203685477.5808@
    Dim v As Double
    v = KH
End Sub
Private Sub P9()
    Const KI As Byte = 255.5@
    Dim v As Double
    v = KI
End Sub
Sub S(Optional ByVal C As Currency = 1E+300)
End Sub
Sub T(ByRef C As Currency)
End Sub
Private Sub Q1()
    S
End Sub
Private Sub Q2()
    Dim d As Double
    T d
End Sub
Sub Main()
End Sub
