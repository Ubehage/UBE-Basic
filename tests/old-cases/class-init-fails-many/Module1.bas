Attribute VB_Name = "Module1"
Option Explicit

Public Mode As Long
Public Slot As Long
Public Ended As Long
Public Keep As Kid
Public Keeps(1 To 1000) As Kid

Function Main() As Long
  Dim K As Kid
  Dim I As Long

  On Error Resume Next
  Mode = 1
  For I = 1 To 100000
    Set K = New Kid
    If Not (K Is Nothing) Then Main = 1
    If (Keep Is Nothing) Then Main = 2
    Set Keep = Nothing
  Next I
  Mode = 2
  For I = 1 To 1000
    Slot = I
    Set K = New Kid
  Next I
  For I = 1 To 1000
    If (Keeps(I) Is Nothing) Then Main = 3
    Set Keeps(I) = Nothing
  Next I
  If (Ended <> 0) Then Main = 4
  Mode = 0
  For I = 1 To 100000
    Set K = New Kid
  Next I
  Set K = Nothing
  If (Ended <> 100000) Then Main = 5
  Mode = 3
  For I = 1 To 300000
    Set K = New Kid
  Next I
  If (Ended <> 100000) Then Main = 6
  If (Err.Number <> 5) Then Main = 7
End Function
