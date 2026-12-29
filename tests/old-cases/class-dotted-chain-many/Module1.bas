Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long
Private Head As Class1

Private Function Fresh() As Class1
  Set Fresh = New Class1
  Set Fresh.NextOne = New Class1
End Function

Private Function Top() As Class1
  Set Top = Head
End Function

'A million rounds through chains of fields, Property Gets and a Function without parentheses.
Private Function Walking() As Long
  Dim I As Long
  Dim N As Long
  For I = 1 To 1000000
    Head.NextOne.NextOne.Value = I
    N = (N + Head.Kid.Kid.Value - I)
    Top.NextOne.Name = "n"
    N = (N + Top.Kid.Twice(1) - 2)
    Set Top.NextOne.NextOne.NextOne = Nothing
  Next I
  Walking = N
End Function

'A million objects made by a Function without parentheses, given values through chains, and ended.
Private Function Making() As Long
  Dim I As Long
  For I = 1 To 1000000
    Fresh.NextOne.Name = "x"
    Fresh.Kid.Value = I
  Next I
  Making = Made
End Function

Function Main() As Long
  Set Head = New Class1
  Set Head.NextOne = New Class1
  Set Head.NextOne.NextOne = New Class1
  If (Walking() <> 0) Then
    Main = 1
    Exit Function
  End If
  If (Head.NextOne.NextOne.Value <> 1000000) Then
    Main = 2
    Exit Function
  End If
  If (Making() <> 4000003) Then
    Main = 3
    Exit Function
  End If
  Set Head = Nothing
  If (Made <> Ended) Then
    Main = 4
    Exit Function
  End If
End Function
