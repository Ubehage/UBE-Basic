Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long

'A million objects whose fields hold arrays, records and Variants with Strings, a quarter of them holding
'four more objects in those fields; each ends at the next round.
Function Main() As Long
  Dim I As Long
  Dim X As Class1
  Dim Total As Long
  For I = 1 To 1000000
    Set X = New Class1
    X.Fill ((I Mod 4) = 0)
    If ((I Mod 4) <> 0) Then Total = (Total + X.Size)
  Next I
  Set X = Nothing
  If (Made <> 2000000) Then
    Main = 1
    Exit Function
  End If
  If (Made <> Ended) Then
    Main = 2
    Exit Function
  End If
  If (Total < 1000000) Then Main = 3
End Function
