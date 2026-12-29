VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ComPart"
' An object of the program that other programs call (ComUse.bas).
Option Explicit
Public Tag As Variant
Public Name As String
Private mCells(0 To 9) As Variant
Private mItems As Object
Private mList As New Collection

Private Sub Class_Initialize()
    SyncLock Counting
        Made = Made + 1
    End SyncLock
End Sub
Private Sub Class_Terminate()
    SyncLock Counting
        Gone = Gone + 1
    End SyncLock
End Sub
Public Property Get Cell(ByVal i As Long) As Variant
Attribute Cell.VB_UserMemId = 0
    If IsObject(mCells(i)) Then Set Cell = mCells(i) Else Cell = mCells(i)
End Property
Public Property Let Cell(ByVal i As Long, ByVal v As Variant)
    mCells(i) = v
End Property
Public Property Set Cell(ByVal i As Long, ByVal v As Variant)
    Set mCells(i) = v
End Property
Public Sub Change(ByRef v As Variant)
    v = v & "!"
End Sub
Public Sub ChangeLong(ByRef l As Long)
    l = l * 2
End Sub
Public Sub ChangeText(ByRef s As String)
    s = s & "+"
End Sub
Public Sub ChangeArray(ByRef a As Variant)
    a(1) = "changed"
End Sub
Public Function Sum(ParamArray p() As Variant) As Double
    Dim v As Variant
    For Each v In p: Sum = Sum + v: Next
End Function
Public Function Opt(ByVal a As Long, Optional ByVal b As Long = 7, Optional ByVal c As Variant) As String
    Opt = a & "," & b & "," & IsMissing(c)
End Function
Public Function Numbers(ByVal n As Long) As Long()
    Dim a() As Long, i As Long
    ReDim a(0 To n)
    For i = 0 To n: a(i) = i * i: Next
    Numbers = a
End Function
Public Function Me1() As ComPart
    Set Me1 = Me
End Function
Public Sub Fail(ByVal n As Long)
    Err.Raise n, "ComPart", "failed with " & n
End Sub
Public Property Get List() As Collection
    Set List = mList
End Property
Public Property Set Items(ByVal d As Object)
    Set mItems = d
End Property
' For Each over this object goes over the items of the object it was given.
Public Function NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = mItems.[_NewEnum]
End Function
