Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long

Private Function Make(ByVal Start As Long) As Class1
  Set Make = New Class1
  Make.Value = Start
End Function

'Ten million Lets and Gets through one object.
Private Function Counting() As Long
  Dim X As Class1
  Dim I As Long
  Set X = New Class1
  For I = 1 To 10000000
    X.Value = (X.Value + 1)
  Next I
  Counting = X.Value
End Function

'A million objects, each made by a Function and given a value through it, then dropped.
Private Function Dropping() As Long
  Dim I As Long
  For I = 1 To 1000000
    Make(I).Value = (I + 1)
  Next I
  Dropping = Made
End Function

'A million Sets through a property, each letting go of the object before, and a million Lets that fail.
Private Function Linking() As Long
  Dim X As Class1
  Dim I As Long
  Set X = New Class1
  For I = 1 To 1000000
    Set X.NextOne = New Class1
  Next I
  Set X.NextOne = Nothing
  On Error Resume Next
  For I = 1 To 1000000
    X.Value = -I
  Next I
  Linking = Err.Number
End Function

Function Main() As Long
  Dim X As Class1
  Dim I As Long
  Dim J As Long
  If (Counting() <> 10000000) Then
    Main = 1
    Exit Function
  End If
  If (Dropping() <> 1000001) Then
    Main = 2
    Exit Function
  End If
  If (Made <> Ended) Then
    Main = 3
    Exit Function
  End If
  If (Linking() <> 5) Then
    Main = 4
    Exit Function
  End If
  If (Made <> Ended) Then
    Main = 5
    Exit Function
  End If
  Set X = New Class1
  For I = 1 To 1000
    For J = 1 To 1000
      X.Cell(I, J) = 1
    Next J
  Next I
  If (X.Value <> 1000) Then
    Main = 6
    Exit Function
  End If
End Function
