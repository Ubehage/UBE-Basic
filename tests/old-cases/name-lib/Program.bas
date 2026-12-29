' Lib is a name as in VB6 (0.0.178): a module's variable beside a Declare, a local array, a record's member
' and a Sub.
Option Explicit

Private Declare Function GetTickCount Lib "kernel32" () As Long

Private Type Holder
  Lib As Long
End Type

Dim Lib As Long

Sub Main()
  Dim R As Holder

  Console.Show
  Lib = 2
  Console.WriteLine "1 " & Lib & " " & (GetTickCount() <> 0)
  R.Lib = 3
  Console.WriteLine "2 " & R.Lib
  Arrays
  Library 4
End Sub

Sub Arrays()
  Dim Lib(2) As String
  Lib(1) = "x"
  Console.WriteLine "3 " & Lib(1) & " " & UBound(Lib)
End Sub

Sub Library(ByVal Lib As Long)
  Console.WriteLine "4 " & Lib
End Sub
