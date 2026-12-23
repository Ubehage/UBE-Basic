Attribute VB_Name = "Program"
Option Explicit
#Const A = 1
Type T
  X As Long
#If A Then
  Y As Long
#Else
  Y As String
#End If
End Type
Sub Main()
  Dim V As T
  Dim N As Long
  Console.Show
  N = 2
  V.Y = 7
  Select Case N
#If A Then
    Case 2
      Console.WriteLine "case 2"
#Else
    Case 3
#End If
    Case Else
      Console.WriteLine "else"
  End Select
  With V
#If A Then
    Console.WriteLine CStr(.Y)
#End If
  End With
End Sub
