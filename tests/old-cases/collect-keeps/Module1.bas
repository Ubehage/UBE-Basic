Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long
Public Ended As Long
Public Root As Kid

Private Type Pair
  N As Long
  K As Kid
End Type

Public Sub Garbage(ByVal Count As Long)
  Dim I As Long
  Dim A As Kid
  Dim B As Kid
  For I = 1 To Count
    Set A = New Kid
    Set B = New Kid
    Set A.Partner = B
    Set B.Partner = A
  Next I
  Set A = Nothing
  Set B = Nothing
End Sub

Private Function Ring(ByVal Size As Long) As Kid
  Dim First As Kid
  Dim Last As Kid
  Dim K As Kid
  Dim I As Long
  Set First = New Kid
  Set Last = First
  For I = 2 To Size
    Set K = New Kid
    Set Last.Partner = K
    Set Last = K
  Next I
  Set Last.Partner = First
  Set Ring = First
End Function

Private Function Intact(ByVal First As Kid, ByVal Size As Long) As Boolean
  Dim K As Kid
  Dim I As Long
  Set K = First
  For I = 1 To Size
    If (K.Name = "ended") Then Exit Function
    Set K = K.Partner
  Next I
  Intact = (K Is First)
End Function

Function Main() As Long
  Dim Local1 As Kid
  Dim V As Variant
  Dim A(1 To 3) As Kid
  Dim D() As Kid
  Dim R As Pair
  Dim Count As Long
  Set Root = Ring(1000)
  Set Local1 = Ring(500)
  Set V = Ring(300)
  Set A(2) = Ring(200)
  ReDim D(1 To 2)
  Set D(2) = Ring(100)
  Set R.K = Ring(50)
  Set Root.Held = Ring(40)
  Count = 2
  Garbage 30000
  Count = (Count + 60000)
  If Not Ring(2).Work(30000) Then Main = 1
  Count = (Count + 60000)
  With Ring(2)
    Garbage 30000
    Count = (Count + 60000)
    If Not Intact(.Partner, 2) Then Main = 2
  End With
  Count = (Count + 2)
  Garbage 30000
  Count = (Count + 60000)
  If Not Intact(Root, 1000) Then Main = 3
  If Not Intact(Local1, 500) Then Main = 4
  If Not Intact(V, 300) Then Main = 5
  If Not Intact(A(2), 200) Then Main = 6
  If Not Intact(D(2), 100) Then Main = 7
  If Not Intact(R.K, 50) Then Main = 8
  If Not Intact(Root.Held, 40) Then Main = 9
  If (Main = 0) Then
    If (Ended < (Count - 20000)) Then Main = 10
    If (Ended > Count) Then Main = 11
  End If
End Function
