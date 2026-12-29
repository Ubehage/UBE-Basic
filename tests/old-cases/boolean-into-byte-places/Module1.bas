Attribute VB_Name = "Module1"
' True into a Byte is 255 in every place that stores (VB6, measured 2026-12-13): a ByVal parameter, a Function's
' value, an Optional default, elements, a record's member, a Const, a Boolean Const, Boolean And, CByte of a
' Variant; a number (-T is 1, T + 0 is -1) as any number. (0.0.138)
Option Explicit

Private Type Holder
  Small As Byte
End Type

Private Const KB As Byte = True
Private Const KT As Boolean = True

Private Function Take(ByVal B As Byte) As Long
  Take = B
End Function

Private Function TakeDefault(Optional ByVal B As Byte = True) As Long
  TakeDefault = B
End Function

Private Function Give(ByVal F As Boolean) As Byte
  Give = F
End Function

Sub Main()
  Dim A(1 To 2) As Byte
  Dim D() As Byte
  Dim H As Holder
  Dim B As Byte
  Dim T As Boolean
  Dim V As Variant
  Console.Show
  On Error Resume Next
  T = True
  Err.Clear: Console.WriteLine "Take " & Take(T) & " " & Err.Number
  Err.Clear: Console.WriteLine "Give " & Give(T) & " " & Err.Number
  Err.Clear: A(1) = T: Console.WriteLine "A(1) " & A(1) & " " & Err.Number
  ReDim D(0 To 1)
  Err.Clear: D(1) = (2 > 1): Console.WriteLine "D(1) " & D(1) & " " & Err.Number
  Err.Clear: H.Small = T: Console.WriteLine "H.Small " & H.Small & " " & Err.Number
  Err.Clear: Console.WriteLine "KB " & KB & " " & Err.Number
  Err.Clear: B = 9: B = T And True: Console.WriteLine "T And True " & B & " " & Err.Number
  Err.Clear: B = 9: B = -T: Console.WriteLine "-T " & B & " " & Err.Number
  Err.Clear: B = 9: B = T + 0: Console.WriteLine "T + 0 " & B & " " & Err.Number
  Err.Clear: B = 9: B = KT: Console.WriteLine "B=KT " & B & " " & Err.Number
  Err.Clear: Console.WriteLine "TakeDefault " & TakeDefault() & " " & Err.Number
  Err.Clear: V = CByte(T): Console.WriteLine "V=CByte(T) " & V & " " & VarType(V) & " " & Err.Number
  Err.Clear: V = T: B = 9: B = CByte(V): Console.WriteLine "CByte(V) " & B & " " & Err.Number
End Sub
