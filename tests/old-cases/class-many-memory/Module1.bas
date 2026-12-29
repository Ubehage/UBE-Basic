Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long

Private Sub One()
  Dim X As Class1
  Set X = New Class1
End Sub

Function Main() As Long
  Console.Show
  Dim X As Class1
  Dim Y As Class1
  Dim I As Long
  For I = 1 To 1000000
    Set X = New Class1
  Next I
  Console.WriteLine Made & " made, " & Ended & " ended"
  For I = 1 To 1000000
    Set Y = X
    Set Y = Nothing
  Next I
  Console.WriteLine Made & " made, " & Ended & " ended"
  For I = 1 To 1000000
    One
  Next I
  Console.WriteLine Made & " made, " & Ended & " ended"
  If (Made <> 2000000) Or (Ended <> 1999999) Then Main = 1
End Function
