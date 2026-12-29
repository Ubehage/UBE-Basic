Attribute VB_Name = "NotOperand"
Option Explicit
' Not directly after another operator (vb6-lang/measure/m98-not-operand), and call statements whose first
' argument starts with a parenthesis. Only faults are written.
#If -6 <> Not 5 Or (2 * Not 1 + 1) <> -6 Or (6 + Not 3 And 4) <> 0 Then
fault
#End If
Private Const CA = 2 * Not 1 + 1

Private Sub Ok(ByVal Got As Long, ByVal Want As Long, ByVal What As String)
    If Got <> Want Then Console.WriteLine "FAIL " & What & ": " & Got
End Sub

Private Sub Double2(X As Long)
    X = X * 2
End Sub

Sub Main(): Console.Show
    Dim a As Long, b As Long, c As Long, d As Long
    a = 5: b = 3: c = 6: d = 12
    Ok (-4 = Not b), -1, "= Not"
    Ok (2 * Not 1 + 1), -6, "* Not +"
    Ok (c + Not b And 4), 0, "+ Not And"
    Ok (-1 = Not a = b), -1, "= Not ="
    Ok (-Not a), 6, "- Not"
    Ok (d - Not a * 2), 23, "- Not *"
    Ok (d - Not a + 2 Or 1), 21, "- Not + Or"
    Ok CA, -6, "constant"
    Double2 a: Ok (a), 10, "ByRef"
    Double2 (a): Ok (a), 10, "copy"
    Double2 (a) + 1: Ok a, 10, "expression"
    Ok (a + b) * 2, (13) * 2, "both"
    Console.WriteLine ("do") & ("ne")
End Sub
