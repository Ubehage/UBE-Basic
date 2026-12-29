VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Class1"
Option Explicit

Private Type Pair
  Label As String
  Who As Class1
  Items() As String
End Type

Public Value As Variant
Private mFixed(1 To 4) As String
Private mDyn() As String
Private mKids(1 To 2) As Class1
Private mPair As Pair
Private mPairs() As Pair
Private mThing As Variant

Private Sub Class_Initialize()
  Made = (Made + 1)
End Sub

Public Sub Fill(ByVal Deep As Boolean)
  mFixed(2) = "fixed" & CStr(Made)
  ReDim mDyn(1 To 3)
  mDyn(3) = "dyn" & CStr(Made)
  mPair.Label = "label" & CStr(Made)
  ReDim mPair.Items(0 To 1)
  mPair.Items(1) = "item" & CStr(Made)
  ReDim mPairs(1 To 2)
  mPairs(2).Label = "pairs" & CStr(Made)
  mThing = "thing" & CStr(Made)
  Value = "value" & CStr(Made)
  If Deep Then
    Set mKids(1) = New Class1
    mKids(1).Fill False
    Set mPair.Who = New Class1
    Set mPairs(1).Who = New Class1
    Set mThing = New Class1
  End If
End Sub

Public Function Size() As Long
  Size = Len(mFixed(2)) + Len(mDyn(3)) + Len(mPair.Label) + Len(mPair.Items(1)) + Len(mPairs(2).Label) + Len(mThing) + Len(Value)
End Function

Private Sub Class_Terminate()
  Ended = (Ended + 1)
End Sub
