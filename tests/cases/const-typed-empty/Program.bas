Attribute VB_Name = "Program"
' Empty alone as the value of a typed constant, an Enum's member and an array's bound is that type's empty value:
' 0, "" or False (VB6, measured 2026-12-21). UBE 0.0.288 said Empty is a Function; 0.0.289 before its review said
' "a constant of type Variant, which UBE has not built yet".
Option Explicit
Const CL As Long = Empty
Const CS As String = Empty
Const CB As Boolean = Empty
Const CD As Double = Empty
Const CT As Date = Empty
Const CC As Currency = Empty
Const CY As Byte = Empty
Private Const CI As Integer = Empty

Enum Kinds
  First = 3
  Middle = Empty
  Third
End Enum

Sub Main()
  Dim A(Empty To 2) As Long
  Dim B(Empty) As Long
  Console.Show
  Console.WriteLine VarType(CL) & " " & CL
  Console.WriteLine VarType(CS) & " [" & CS & "] " & Len(CS)
  Console.WriteLine VarType(CB) & " " & CB
  Console.WriteLine VarType(CD) & " " & CD
  Console.WriteLine VarType(CT) & " " & CDbl(CT)
  Console.WriteLine VarType(CC) & " " & CC
  Console.WriteLine VarType(CY) & " " & CY
  Console.WriteLine VarType(CI) & " " & CI
  Console.WriteLine First & " " & Middle & " " & Third & " " & VarType(Middle)
  Console.WriteLine LBound(A) & " " & UBound(A) & " " & LBound(B) & " " & UBound(B)
End Sub
