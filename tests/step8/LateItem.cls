VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LateItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Something the late-binding tests make many of; it counts how many live (LateUse.Living).
Option Explicit
Implements LateShape

Public Name As String
Public Weight As Decimal
Public Big As Long128
Public Flag As Boolean
Public Day1 As Date
Public Money As Currency
Public Child As Object
Public Mate As LateItem
Public Parts As Collection
Public Data As Variant
Public Auto As New Collection
Private mSize As Double

Private Sub Class_Initialize()
    CountLiving 1
    Set Parts = New Collection
End Sub
Private Sub Class_Terminate()
    CountLiving -1
End Sub

' The default member, with an argument.
Public Property Get Item(ByVal Index As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    If VarType(Index) = vbString Then
        Item = "<" & Index & ">"
    ElseIf IsObject(Parts(Index)) Then
        Set Item = Parts(Index)
    Else
        Item = Parts(Index)
    End If
End Property
Public Property Let Item(ByVal Index As Variant, ByVal Value As Variant)
    Name = Index & "=" & Value
End Property
Public Property Set Item(ByVal Index As Variant, ByVal Value As Variant)
    Parts.Add Value, CStr(Index)
End Property

Public Property Get Items() As Variant
Attribute Items.VB_UserMemId = -4
Attribute Items.VB_MemberFlags = "40"
    Set Items = Parts.[_NewEnum]
End Property

Public Function Add(ByVal Part As Variant, Optional ByVal Key As String = "") As LateItem
    If Key = "" Then Parts.Add Part Else Parts.Add Part, Key
    Set Add = Me
End Function
Public Function Make(ByVal NewName As String) As Object
    Dim t As LateItem
    Set t = New LateItem
    t.Name = NewName
    Set Make = t
End Function
Public Function Pair(ByVal A As Object, ByVal B As String, ByVal N As Long) As String
    If A Is Nothing Then Pair = "Nothing" Else Pair = TypeName(A)
    Pair = Pair & "," & B & "," & N
End Function
Public Function Sum(ByVal A As Byte, ByVal B As Single, ByVal C As Currency, ByVal D As Decimal, ByVal E As LongLong, ByVal F As Date) As Double
    Sum = A + B + CDbl(C) + CDbl(D) + CDbl(E) + CDbl(F)
End Function
Public Sub Change(A As Byte, B As Single, C As Currency, D As Decimal, E As LongLong, F As Date, G As Boolean)
    A = A + 1: B = B + 1: C = C + 1: D = D + 1: E = E + 1: F = F + 1: G = Not G
End Sub
Public Sub Fill(A() As String, ByVal N As Long)
    Dim i As Long
    ReDim A(0 To N)
    For i = 0 To N: A(i) = Name & i: Next
End Sub
Public Sub Swap(A As LateItem, B As LateItem)
    Dim t As LateItem
    Set t = A: Set A = B: Set B = t
End Sub
Public Sub SwapAny(A As Object, B As Object)
    Dim t As Object
    Set t = A: Set A = B: Set B = t
End Sub
Public Sub Break(ByVal Text As String, A As Object)
    Set A = New LateItem
    Err.Raise 1000 + Len(Text), "LateItem", Text
End Sub
Public Function Total(ParamArray N() As Variant) As Long
    Dim v As Variant
    For Each v In N: Total = Total + v: Next
End Function
Public Function Work(ByVal N As Long, ByVal Other As Object) As Long
    Dim i As Long
    For i = 1 To N
        Work = Work + Other.Total(i, 1)
        Other.Money = 2
    Next
End Function
Friend Sub Hidden()
End Sub
Private Sub Secret()
End Sub

Private Function LateShape_Area() As Double
    LateShape_Area = mSize * mSize
End Function
Private Property Let LateShape_Size(ByVal Value As Double)
    mSize = Value
End Property
Private Property Get LateShape_Size() As Double
    LateShape_Size = mSize
End Property
