Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long

Private Type Note
  N As Long
  S As String
End Type

Private Function MakeNote(ByVal N As Long) As Note
  MakeNote.N = N
  MakeNote.S = "note " & N
End Function

Function Main() As Long
  Dim I As Long
  Dim Total As Long
  Dim V As Variant
  Dim R As Note
  For I = 1 To 2000000
    With New Tick
      Total = (Total + .Size)
    End With
  Next I
  If (Made <> 2000000) Or (Ended <> 2000000) Then
    Main = 1
    Exit Function
  End If
  For I = 1 To 1000000
    Set V = New Tick
    With V
      Set V = Nothing
      Total = (Total + .Size)
    End With
  Next I
  If (Ended <> 3000000) Then
    Main = 2
    Exit Function
  End If
  For I = 1 To 1000000
    With MakeNote(I)
      Total = (Total + Len(.S))
    End With
    With R
      .N = (.N + 1)
      .S = "r"
    End With
  Next I
  If (R.N <> 1000000) Then
    Main = 3
    Exit Function
  End If
  If (Total < 1) Then Main = 4
End Function
