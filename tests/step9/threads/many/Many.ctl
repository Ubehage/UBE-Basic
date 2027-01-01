VERSION 5.00
Begin VB.UserControl Many
   BackColor       =   &H00C0FFC0&
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1200
   ScaleHeight     =   600
   ScaleWidth      =   1200
End
Attribute VB_Name = "Many"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
' Takes and gives objects in every way that a member can: tests\step9\threads\Abroad.vbp.
Option Explicit
Public Event Changed(ByVal NewValue As Long)
Private mValue As Long
Private mBell As Token

Public Property Get Value() As Long
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    mValue = NewValue
    RaiseEvent Changed(NewValue)
End Property

Public Property Get ThreadNow() As Long
    ThreadNow = App.ThreadID
End Property

' The same token each time.
Public Function Bell() As Token
    If mBell Is Nothing Then Set mBell = Made(60)
    Set Bell = mBell
End Function

Private Function One(ByVal O As Object) As String
    If O Is Nothing Then One = "-": Exit Function
    One = O.Number & IIf(O.Where = App.ThreadID, "h", "w")
End Function

' Number and h (it runs on this thread) or w for each of them.
Public Function Eight(ByVal A As Object, ByVal B As Object, ByVal C As Object, ByVal D As Object, ByVal E As Object, ByVal F As Object, _
    ByVal G As Object, ByVal H As Variant) As String
    Eight = One(A) & One(B) & One(C) & One(D) & One(E) & One(F) & One(G) & One(H)
End Function

Public Function Typed(ByVal A As Token) As String
    Typed = A.Number & IIf(A.Where = App.ThreadID, "h", "w")
End Function

Public Function InVariant(ByVal List As Variant) As String
    Dim k As Long, s As String
    For k = LBound(List) To UBound(List)
        If IsObject(List(k)) Then
            s = s & One(List(k))
        ElseIf IsArray(List(k)) Then
            s = s & "(" & InVariant(List(k)) & ")"
        Else
            s = s & List(k)
        End If
    Next
    InVariant = s
End Function

Public Function InObjects(ByRef List() As Object) As String
    Dim k As Long
    For k = LBound(List) To UBound(List)
        InObjects = InObjects & One(List(k))
    Next
End Function

' The first one gets a token of this thread, the others change places.
Public Sub Turn(ByRef List() As Object)
    Dim o As Object, k As Long
    For k = 1 To (UBound(List) - 1) \ 2
        Set o = List(k): Set List(k) = List(UBound(List) - k + 1): Set List(UBound(List) - k + 1) = o
    Next
    Set List(0) = Made(90)
End Sub

Public Sub TurnVariants(ByRef List() As Variant)
    Dim v As Variant
    Set v = List(1): Set List(1) = List(2): Set List(2) = v
    Set List(0) = Made(91)
End Sub

Public Function Made(ByVal Number As Long) As Token
    Set Made = New Token
    Made.Number = Number
End Function

Public Function Several(ByVal Count As Long) As Variant
    Dim v() As Variant, k As Long
    ReDim v(1 To Count)
    For k = 1 To Count
        Set v(k) = Made(k)
    Next
    Several = v
End Function

Public Function Objects(ByVal Count As Long) As Object()
    Dim v() As Object, k As Long
    ReDim v(1 To Count)
    For k = 1 To Count
        Set v(k) = Made(k)
    Next
    Objects = v
End Function
