Attribute VB_Name = "Program"
' Erase of a Variant in a record (Erase R.V, Erase RA(0).V, Erase .V in a With of an element, Erase Mod2.GT.V) and of
' another module's Variant (Erase Mod2.GV) empties the array it holds and keeps its VarType, as Erase V does; one that
' holds no array gives error 13 and keeps its value; a class Erases its own Variant field (VB6, measured 2026-12-21:
' this program's output). Before 0.0.290: "V is not an array; Erase needs the name of an array (VB6: Expected array)".
Option Explicit
Sub Main()
  Dim R As TR
  Dim RA(1) As TR
  Dim H As New Holder
  Dim N As Long
  Console.Show
  On Error Resume Next
  R.V = Array(1, 2, 3)
  Erase R.V
  Console.WriteLine "R.V " & Err.Number & " " & TypeName(R.V)
  N = -1
  N = UBound(R.V)
  Console.WriteLine "UBound " & Err.Number & " " & N
  Err.Clear
  RA(1).V = Array(1, 2, 3)
  With RA(1)
    Erase .V
  End With
  N = -1
  N = UBound(RA(1).V)
  Console.WriteLine "With RA(1) " & Err.Number & " " & N & " " & TypeName(RA(1).V)
  Err.Clear
  RA(0).V = Array("a", "b")
  Erase RA(0).V
  N = -1
  N = UBound(RA(0).V)
  Console.WriteLine "RA(0).V " & Err.Number & " " & N & " " & TypeName(RA(0).V)
  Err.Clear
  GT.V = Array(1, 2, 3)
  Erase Mod2.GT.V
  N = -1
  N = UBound(GT.V)
  Console.WriteLine "Mod2.GT.V " & Err.Number & " " & N & " " & TypeName(GT.V)
  Err.Clear
  GV = Array(4, 5)
  Erase Mod2.GV
  N = -1
  N = UBound(GV)
  Console.WriteLine "Mod2.GV " & Err.Number & " " & N & " " & TypeName(GV)
  Err.Clear
  R.V = 5
  Erase R.V
  Console.WriteLine "holds 5 " & Err.Number & " " & TypeName(R.V) & " " & R.V
  Err.Clear
  RA(0).V = "text"
  Erase RA(0).V
  Console.WriteLine "holds text " & Err.Number & " " & TypeName(RA(0).V) & " " & RA(0).V
  Err.Clear
  R.V = Array(1, 2)
  ReDim Preserve R.V(3)
  Console.WriteLine "ReDim after " & Err.Number & " " & UBound(R.V)
  Err.Clear
  H.Fill
  H.Clear
  Console.WriteLine "class " & Err.Number & " " & H.Report
End Sub
