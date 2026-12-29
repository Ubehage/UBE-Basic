VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Wide"
'A class whose Class_Terminate has a frame of 640 KB (40 records of 16 KB), runs under On Error Resume Next,
'lets go of the object it holds and raises an error with a text of 200 characters.
Option Explicit
Public Loud As Boolean
Public Inner As Small
Public Text As String

Private Sub Class_Terminate()
  On Error Resume Next
  Dim Z As Long
  Dim S As String
  Dim Before As Long
  Dim F1 As TG
  Dim F2 As TG
  Dim F3 As TG
  Dim F4 As TG
  Dim F5 As TG
  Dim F6 As TG
  Dim F7 As TG
  Dim F8 As TG
  Dim F9 As TG
  Dim F10 As TG
  Dim F11 As TG
  Dim F12 As TG
  Dim F13 As TG
  Dim F14 As TG
  Dim F15 As TG
  Dim F16 As TG
  Dim F17 As TG
  Dim F18 As TG
  Dim F19 As TG
  Dim F20 As TG
  Dim F21 As TG
  Dim F22 As TG
  Dim F23 As TG
  Dim F24 As TG
  Dim F25 As TG
  Dim F26 As TG
  Dim F27 As TG
  Dim F28 As TG
  Dim F29 As TG
  Dim F30 As TG
  Dim F31 As TG
  Dim F32 As TG
  Dim F33 As TG
  Dim F34 As TG
  Dim F35 As TG
  Dim F36 As TG
  Dim F37 As TG
  Dim F38 As TG
  Dim F39 As TG
  Dim F40 As TG
  F1.P.P.P.P.P.A = 1
  F2.P.P.P.P.P.A = F1.P.P.P.P.P.A + 1
  F3.P.P.P.P.P.A = F2.P.P.P.P.P.A + 1
  F4.P.P.P.P.P.A = F3.P.P.P.P.P.A + 1
  F5.P.P.P.P.P.A = F4.P.P.P.P.P.A + 1
  F6.P.P.P.P.P.A = F5.P.P.P.P.P.A + 1
  F7.P.P.P.P.P.A = F6.P.P.P.P.P.A + 1
  F8.P.P.P.P.P.A = F7.P.P.P.P.P.A + 1
  F9.P.P.P.P.P.A = F8.P.P.P.P.P.A + 1
  F10.P.P.P.P.P.A = F9.P.P.P.P.P.A + 1
  F11.P.P.P.P.P.A = F10.P.P.P.P.P.A + 1
  F12.P.P.P.P.P.A = F11.P.P.P.P.P.A + 1
  F13.P.P.P.P.P.A = F12.P.P.P.P.P.A + 1
  F14.P.P.P.P.P.A = F13.P.P.P.P.P.A + 1
  F15.P.P.P.P.P.A = F14.P.P.P.P.P.A + 1
  F16.P.P.P.P.P.A = F15.P.P.P.P.P.A + 1
  F17.P.P.P.P.P.A = F16.P.P.P.P.P.A + 1
  F18.P.P.P.P.P.A = F17.P.P.P.P.P.A + 1
  F19.P.P.P.P.P.A = F18.P.P.P.P.P.A + 1
  F20.P.P.P.P.P.A = F19.P.P.P.P.P.A + 1
  F21.P.P.P.P.P.A = F20.P.P.P.P.P.A + 1
  F22.P.P.P.P.P.A = F21.P.P.P.P.P.A + 1
  F23.P.P.P.P.P.A = F22.P.P.P.P.P.A + 1
  F24.P.P.P.P.P.A = F23.P.P.P.P.P.A + 1
  F25.P.P.P.P.P.A = F24.P.P.P.P.P.A + 1
  F26.P.P.P.P.P.A = F25.P.P.P.P.P.A + 1
  F27.P.P.P.P.P.A = F26.P.P.P.P.P.A + 1
  F28.P.P.P.P.P.A = F27.P.P.P.P.P.A + 1
  F29.P.P.P.P.P.A = F28.P.P.P.P.P.A + 1
  F30.P.P.P.P.P.A = F29.P.P.P.P.P.A + 1
  F31.P.P.P.P.P.A = F30.P.P.P.P.P.A + 1
  F32.P.P.P.P.P.A = F31.P.P.P.P.P.A + 1
  F33.P.P.P.P.P.A = F32.P.P.P.P.P.A + 1
  F34.P.P.P.P.P.A = F33.P.P.P.P.P.A + 1
  F35.P.P.P.P.P.A = F34.P.P.P.P.P.A + 1
  F36.P.P.P.P.P.A = F35.P.P.P.P.P.A + 1
  F37.P.P.P.P.P.A = F36.P.P.P.P.P.A + 1
  F38.P.P.P.P.P.A = F37.P.P.P.P.P.A + 1
  F39.P.P.P.P.P.A = F38.P.P.P.P.P.A + 1
  F40.P.P.P.P.P.A = F39.P.P.P.P.P.A + 1
  Z = F40.P.P.P.P.P.A
  Set Inner = Nothing
  Err.Raise 1001, , String$(200, "t")
  Ended = Ended + 1
End Sub
