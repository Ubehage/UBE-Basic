VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Bag"
Option Explicit

Private Type Pair
  Count As Long
  Label As String
  Who As Kid
End Type

Public Value As Variant
Public Title As String
Private mFixed(1 To 3) As Long
Private mNames() As String
Private mKid As Kid
Private mKids(1 To 2) As Kid
Private mThing As Variant
Private mPair As Pair
Private mDyn() As Kid
Private mPairs(0 To 1) As Pair
Private mWide(1 To 2) As Double
Private mHolder As Holder

Private Function MakeKid(ByVal Name As String) As Kid
  On Error Resume Next
  Dim K As Kid
  Set K = New Kid
  K.Name = Name
  Set MakeKid = K
End Function

Public Sub Fill()
  On Error Resume Next
  Dim I As Long
  For I = 1 To 3
    mFixed(I) = (I * 10)
  Next I
  ReDim mNames(0 To 2)
  mNames(0) = "x"
  mNames(1) = "y"
  mNames(2) = "z"
  Set mKid = MakeKid("a")
  Set mKids(1) = MakeKid("b1")
  Set mKids(2) = MakeKid("b2")
  Set mThing = MakeKid("c")
  mPair.Count = 7
  mPair.Label = "seven"
  Set mPair.Who = MakeKid("d")
  ReDim mDyn(1 To 2)
  Set mDyn(1) = MakeKid("e1")
  Set mDyn(2) = MakeKid("e2")
  mPairs(1).Label = "p1"
  Set mPairs(1).Who = MakeKid("f")
  mWide(2) = 2.5
  mHolder.Name = "held"
  ReDim mHolder.Items(1 To 2)
  mHolder.Items(2) = "item2"
  Title = "bag"
End Sub

Private Function Sum(Items() As Long) As Long
  On Error Resume Next
  Dim I As Long
  For I = LBound(Items) To UBound(Items)
    Sum = (Sum + Items(I))
  Next I
End Function

Public Function Total() As Long
  On Error Resume Next
  Total = Sum(mFixed)
End Function

Public Function Names() As String
  On Error Resume Next
  Dim I As Long
  For I = LBound(mNames) To UBound(mNames)
    Names = Names & mNames(I)
  Next I
End Function

Public Sub Grow()
  On Error Resume Next
  ReDim Preserve mNames(0 To 4)
  mNames(4) = "w"
End Sub

Public Function Show() As String
  On Error Resume Next
  Show = mPair.Count & " " & mPair.Label & " " & mPair.Who.Name & " " & mKids(2).Name & " " & mDyn(1).Name & " " & mPairs(1).Label & " " & mPairs(1).Who.Name & " " & mWide(2) & " " & mHolder.Name & mHolder.Items(2) & " " & mKid.Name
End Function

Private Sub Bump(P As Pair)
  On Error Resume Next
  P.Count = (P.Count + 1)
  P.Label = P.Label & "+"
End Sub

Public Sub BumpAll()
  On Error Resume Next
  Bump mPair
  Bump mPairs(1)
  mFixed(2) = (mFixed(2) + 1)
End Sub

Public Sub SetThing(ByVal V As Variant)
  On Error Resume Next
  mThing = V
End Sub

Public Function Thing() As Variant
  On Error Resume Next
  Thing = mThing
End Function

Public Property Get Item(ByVal Index As Long) As Long
  On Error Resume Next
  Item = mFixed(Index)
End Property

Public Property Let Item(ByVal Index As Long, ByVal NewValue As Long)
  On Error Resume Next
  mFixed(Index) = NewValue
End Property

Public Sub Reset()
  On Error Resume Next
  Erase mNames
  ReDim mNames(0 To 0)
  mNames(0) = "again"
  Erase mFixed
End Sub

Public Function CopyPair() As String
  On Error Resume Next
  Dim P As Pair
  P = mPair
  P.Label = "copy"
  CopyPair = P.Label & " " & mPair.Label & " " & P.Who.Name
End Function

Private Sub Class_Terminate()
  On Error Resume Next
  Console.WriteLine "  bag ends " & mPair.Label & " " & mNames(0) & " " & mFixed(1)
End Sub
