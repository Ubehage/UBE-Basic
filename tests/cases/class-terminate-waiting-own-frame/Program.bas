'A recursion to error 28 whose handler, with the stack nearly used up, lets the last reference to an object go whose
'Class_Terminate has a frame of 192 KB; on the way back each level makes and ends a small object.
Option Explicit

Public Type TB
  A As LongLong
  B As LongLong
End Type
Public Type TC
  P As TB
  Q As TB
  R As TB
  S As TB
End Type
Public Type TD
  P As TC
  Q As TC
  R As TC
  S As TC
End Type
Public Type TE
  P As TD
  Q As TD
  R As TD
  S As TD
End Type
Public Type TF
  P As TE
  Q As TE
  R As TE
  S As TE
End Type
Public Type TG
  P As TF
  Q As TF
  R As TF
  S As TF
End Type
Public Type TH
  P As TG
  Q As TG
  R As TG
  S As TG
End Type

Public Ended As Long
Dim O As Huge
Dim Hit As Boolean

Sub R(ByVal N As Long)
  Dim T As Tiny
  On Error GoTo H
  R N + 1
  Set T = New Tiny
  Set T = Nothing
  Exit Sub
H:
  If Err.Number = 28 Then
    If Not Hit Then
      Hit = True
      Console.WriteLine "28"
      Set O = Nothing
      Console.WriteLine "after"
    End If
  End If
End Sub

Sub Main()
  Console.Show
  Set O = New Huge
  R 1
  Console.WriteLine "back " & (Ended > 1000)
  Console.WriteLine "end"
End Sub
