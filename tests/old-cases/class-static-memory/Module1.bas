Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long

Function Main() As Long
  Dim X As Class1
  Dim I As Long
  Dim Text As String

  Console.Show
  Text = String$(100, "x")
  For I = 1 To 1000000
    Set X = New Class1
    X.Keep Text & CStr(I)
  Next I
  Console.WriteLine Made & " made, " & Ended & " ended"
  If (Made <> 1000000) Or (Ended <> 999999) Then Main = 1
  For I = 1 To 1000000
    Set X = New Class1
    X.Hold Text & CStr(I)
  Next I
  If (Made <> 2000000) Or (Ended < 1900000) Then Main = (Main + 2)
End Function
