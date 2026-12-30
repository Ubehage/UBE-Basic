VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Rows"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' Arrays of the component's own classes in every place that others can reach.
Public Type Pair
    One As Cell
    Many() As Cell
End Type

Public Event Passed(ByRef List() As Cell, ByVal Count As Long)

Private mKept() As Cell

Public Property Get Living() As Long
    Living = Alive
End Property

Public Function Make(ByVal Count As Long) As Cell()
    Dim c() As Cell, i As Long
    If Count = 0 Then Exit Function
    ReDim c(1 To Count)
    For i = 1 To Count
        Set c(i) = New Cell
        c(i).Value = i * 10
    Next
    Make = c
End Function

Public Function Total(ByRef List() As Cell) As Long
    Dim i As Long
    For i = LBound(List) To UBound(List)
        If Not List(i) Is Nothing Then Total = Total + List(i).Value
    Next
End Function

' The other way round, and one more at the end.
Public Sub Turn(ByRef List() As Cell)
    Dim i As Long, k As Long, c As Cell
    i = LBound(List): k = UBound(List)
    Do While i < k
        Set c = List(i): Set List(i) = List(k): Set List(k) = c
        i = i + 1: k = k - 1
    Loop
    ReDim Preserve List(LBound(List) To UBound(List) + 1)
    Set List(UBound(List)) = New Cell
    List(UBound(List)).Value = 99
End Sub

Public Sub Grid(ByRef List() As Cell)
    ReDim List(1 To 2, 0 To 1)
    Set List(2, 1) = New Cell
    List(2, 1).Value = 21
    Set List(1, 0) = List(2, 1)
End Sub

Public Property Get Kept() As Cell()
    Kept = mKept
End Property

Public Property Let Kept(ByRef List() As Cell)
    mKept = List
End Property

Public Sub Forget()
    Erase mKept
End Sub

Public Function Paired(ByRef P As Pair) As Pair
    Dim c As Cell
    Set Paired.One = P.Many(UBound(P.Many))
    Paired.Many = P.Many
    Set c = New Cell
    c.Value = P.One.Value + 1
    Set P.One = c
End Function

Public Sub Announce(ByVal Count As Long)
    Dim c() As Cell
    c = Make(Count)
    RaiseEvent Passed(c, Count)
    Alone = UBound(c)
End Sub

Public Property Get Announced() As Long
    Announced = Alone
End Property

' Objects of the caller's own classes that implement Figure.
Public Function Areas(ByRef List() As Figure) As Double
    Dim i As Long
    For i = LBound(List) To UBound(List)
        Areas = Areas + List(i).Area
    Next
End Function

Public Function Same(ByRef List() As Figure) As Figure()
    Same = List
End Function

Public Function Told(ByVal V As Variant) As String
    Told = TypeName(V)
    If IsArray(V) Then Told = Told & " " & LBound(V) & " " & UBound(V) & " " & TypeName(V(LBound(V))) & " " & V(LBound(V)).Value
End Function
