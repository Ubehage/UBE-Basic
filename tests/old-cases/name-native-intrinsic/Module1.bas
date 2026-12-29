Attribute VB_Name = "Module1"
' Native and Intrinsic are names, as in VB6 (owner, 2026-12-18, T41 part 2: the planned additions `Native Type`
' and `Intrinsic` procedures were dropped, so the words are no longer reserved): variables, an array, a
' parameter, a record's member, a constant, a Sub and a Function.
Option Explicit

Private Type Holder
  Native As Long
  Intrinsic As String
End Type

Private Const Base As Long = 40

Sub Main()
  Dim Native As Long
  Dim R As Holder
  Dim Values(2) As Long

  Console.Show
  Native = 3
  Console.WriteLine "1 " & Native
  R.Native = 5
  R.Intrinsic = "x"
  Console.WriteLine "2 " & R.Native & R.Intrinsic
  Values(1) = Twice(Native)
  Console.WriteLine "3 " & Values(1)
  Intrinsic 7
  Console.WriteLine "5 " & Arrays()
End Sub

Sub Intrinsic(ByVal Native As Long)
  Console.WriteLine "4 " & (Native + Base)
End Sub

Function Twice(ByVal Value As Long) As Long
  Twice = Value * 2
End Function

Function Arrays() As Long
  Dim Native(3) As Long
  Native(2) = 11
  Arrays = Native(2) + UBound(Native)
End Function
