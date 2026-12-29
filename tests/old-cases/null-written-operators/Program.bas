Attribute VB_Name = "Program"
Option Explicit
Sub Show(ByVal T As String, V As Variant)
  If Err.Number <> 0 Then
    Console.WriteLine T & ": err " & Err.Number
  ElseIf IsNull(V) Then
    Console.WriteLine T & ": " & VarType(V) & " Null"
  Else
    Console.WriteLine T & ": " & VarType(V) & " " & CStr(V)
  End If
  Err.Clear
End Sub
Sub Main()
  Dim V As Variant
  Dim L As Long
  Dim S As String
  Console.Show
  On Error Resume Next
  V = Empty: V = -Null: Show "-Null", V
  V = Empty: V = - - Null: Show "- - Null", V
  V = Empty: V = - - - Null: Show "- - - Null", V
  V = Empty: V = +Null: Show "+Null", V
  V = Empty: V = - + Null: Show "- + Null", V
  V = Empty: V = + - Null: Show "+ - Null", V
  V = Empty: V = -(Null): Show "-(Null)", V
  V = Empty: V = -(-Null): Show "-(-Null)", V
  V = Empty: V = Not Null: Show "Not Null", V
  V = Empty: V = Not Not Null: Show "Not Not Null", V
  V = Empty: V = Not -Null: Show "Not -Null", V
  V = Empty: V = -Not Null: Show "-Not Null", V
  V = Empty: V = Null + 1: Show "Null + 1", V
  V = Empty: V = 1 + Null: Show "1 + Null", V
  V = Empty: V = Null - 1: Show "Null - 1", V
  V = Empty: V = Null * 2: Show "Null * 2", V
  V = Empty: V = Null / 2: Show "Null / 2", V
  V = Empty: V = Null \ 2: Show "Null \ 2", V
  V = Empty: V = Null Mod 2: Show "Null Mod 2", V
  V = Empty: V = Null ^ 2: Show "Null ^ 2", V
  V = Empty: V = 2 ^ Null: Show "2 ^ Null", V
  V = Empty: V = 2 ^ -Null: Show "2 ^ -Null", V
  V = Empty: V = Null & "x": Show "Null & ""x""", V
  V = Empty: V = "x" & Null: Show """x"" & Null", V
  V = Empty: V = Null & Null: Show "Null & Null", V
  V = Empty: V = Null + Null: Show "Null + Null", V
  V = Empty: V = Null + "a": Show "Null + ""a""", V
  V = Empty: V = Null + Empty: Show "Null + Empty", V
  V = Empty: V = Null + True: Show "Null + True", V
  V = Empty: V = Null + #1/1/2000#: Show "Null + #1/1/2000#", V
  V = Empty: V = Null + 1@: Show "Null + 1@", V
  V = Empty: V = Null = 1: Show "Null = 1", V
  V = Empty: V = Null <> 1: Show "Null <> 1", V
  V = Empty: V = Null < 1: Show "Null < 1", V
  V = Empty: V = Null > "a": Show "Null > ""a""", V
  V = Empty: V = Null = Null: Show "Null = Null", V
  V = Empty: V = 1 = Null: Show "1 = Null", V
  V = Empty: V = Null And 0: Show "Null And 0", V
  V = Empty: V = Null And -1: Show "Null And -1", V
  V = Empty: V = 0 And Null: Show "0 And Null", V
  V = Empty: V = Null Or -1: Show "Null Or -1", V
  V = Empty: V = Null Or 0: Show "Null Or 0", V
  V = Empty: V = Null Xor 1: Show "Null Xor 1", V
  V = Empty: V = Null Eqv 1: Show "Null Eqv 1", V
  V = Empty: V = Null Imp 0: Show "Null Imp 0", V
  V = Empty: V = Null Imp -1: Show "Null Imp -1", V
  V = Empty: V = 0 Imp Null: Show "0 Imp Null", V
  V = Empty: V = -1 Imp Null: Show "-1 Imp Null", V
  V = Empty: V = (Null) + 1: Show "(Null) + 1", V
End Sub
