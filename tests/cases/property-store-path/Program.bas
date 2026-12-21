Attribute VB_Name = "Program"
' Stores through a path of names (0.0.290): each name is resolved in turn, as VB6 does, and the last one may be a
' property with arguments reached through an element, a record, a call, more than one dot, With, Me, a module's
' name or late binding. VB6 measured 2026-12-21 (the same program): the same output. Before 0.0.290 each of these
' was refused as "not built yet" or with an untrue message.
Option Explicit
Public GH As Holder
Dim A(2) As Holder
Type TR
  K As Kid
  KA(2) As Kid
  V As Variant
  H As Holder
End Type
Function MakeH() As Holder
  Console.WriteLine "makeh"
  Set MakeH = New Holder
  Set MakeH.K = New Kid
End Function
Sub Main()
  Dim R(2) As TR
  Dim S As TR
  Dim B(2) As Kid
  Dim H As New Holder
  Dim C As New Holder
  Dim O As Object
  Dim V(1) As Variant
  Dim K As New Kid
  Console.Show
  On Error Resume Next
  Set R(1).K = New Kid
  R(1).K.P2(2) = 3
  Console.WriteLine "a01 " & Err.Number & " " & R(1).K.M: Err.Clear
  Set R(1).KA(1) = New Kid
  R(1).KA(1).P2(1) = 7
  Console.WriteLine "a02 " & Err.Number & " " & R(1).KA(1).M: Err.Clear
  Set A(1) = New Holder
  Program.A(1).W("x") = 1
  Console.WriteLine "a03 " & Err.Number & " " & A(1).M: Err.Clear
  MakeH.W("a") = 1
  MakeH.K.W("a") = 1
  MakeH().K.W("a") = 1
  Console.WriteLine "a04 " & Err.Number: Err.Clear
  Set S.K = New Kid
  S.K.P2(2) = 3
  Console.WriteLine "a05 " & Err.Number & " " & S.K.M: Err.Clear
  Set GH = New Holder
  Program.GH.P2(2) = 3
  Console.WriteLine "a06 " & Err.Number & " " & GH.M: Err.Clear
  Set B(1) = New Kid
  B(1).W(J:="x") = 2
  Console.WriteLine "a07 " & Err.Number & " " & B(1).M & B(1).LastJ: Err.Clear
  Set A(1).K = New Kid
  A(1).K.W(2) = 1
  Console.WriteLine "a08 " & Err.Number & " " & A(1).K.M & A(1).K.LastJ: Err.Clear
  Set H.K = New Kid
  H.K.W(2) = 1
  Console.WriteLine "a09 " & Err.Number & " " & H.K.M & H.K.LastJ: Err.Clear
  Set C.K = New Kid
  With C
    .K.W(3) = 1
  End With
  Console.WriteLine "a10 " & Err.Number & " " & C.K.M & C.K.LastJ: Err.Clear
  Set O = H
  O.K.W(4) = 5
  Console.WriteLine "a11 " & Err.Number & " " & H.K.M & H.K.LastJ: Err.Clear
  Set V(0) = K
  V(0).W(5) = 6
  Console.WriteLine "a12 " & Err.Number & " " & K.M & K.LastJ: Err.Clear
  Set S.V = H
  S.V.K.W(6) = 7
  Console.WriteLine "a13 " & Err.Number & " " & H.K.M & H.K.LastJ: Err.Clear
  Set H.K.OK(3) = New Kid
  Console.WriteLine "a22 " & Err.Number & " " & H.K.M & (H.K.KK Is Nothing): Err.Clear
  Set B(1).OK(4) = New Kid
  Console.WriteLine "a23 " & Err.Number & " " & B(1).M: Err.Clear
  Set R(1).K.OK(5) = New Kid
  Console.WriteLine "a24 " & Err.Number & " " & R(1).K.M: Err.Clear
  Set MakeH.K.OK(5) = New Kid
  Set MakeH().K.OK(5) = New Kid
  Console.WriteLine "a25 " & Err.Number: Err.Clear
  Set O = H
  Set O.K.OK(6) = New Kid
  Console.WriteLine "a26 " & Err.Number & " " & H.K.M: Err.Clear
  Set V(0) = K
  Set V(0).OK(7) = New Kid
  Console.WriteLine "a28 " & Err.Number & " " & K.M: Err.Clear
  Set GH = New Holder
  Set GH.K = New Kid
  With GH
    With .K
      .W("x") = 4
    End With
  End With
  Console.WriteLine "a29 " & Err.Number & " " & GH.K.M & GH.K.LastJ: Err.Clear
  Set R(2).H = New Holder
  Set R(2).H.K = New Kid
  With R(2)
    .H.K.W(5) = 2
  End With
  Console.WriteLine "a31 " & Err.Number & " " & R(2).H.K.M & R(2).H.K.LastJ: Err.Clear
  H.Inner
  H.MeChain
  Console.WriteLine "a32 " & Err.Number: Err.Clear
  Set GH = Nothing
  GH.K.W(1) = 2
  Console.WriteLine "n1 " & Err.Number: Err.Clear
  Set O = Nothing
  O.K.W(1) = 2
  Console.WriteLine "n2 " & Err.Number: Err.Clear
End Sub
