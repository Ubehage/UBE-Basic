VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Gauge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Description = "A gauge with a ""needle"""
Option Explicit

Public Enum GaugeColors
    gcRed = 1
    gcGreen = 2
    gcBlue = 7
End Enum

Public Event Changed(ByVal OldValue As Long, ByVal NewValue As Long)
Public Event Asking(ByVal Question As String, ByRef Cancel As Boolean)

Public Label As String
Attribute Label.VB_VarDescription = "What stands on it."
Attribute Label.VB_VarMemberFlags = "40"
Private mValue As Long
Private mColor As GaugeColors
Private mTag As Variant
Private mItems(0 To 9) As Double

Private Sub Class_Initialize()
    mColor = gcGreen
    AtomicAdd gGauges, 1          ' (objects are made on several threads: Loader.cs)
End Sub

Private Sub Class_Terminate()
    AtomicAdd gGauges, -1
End Sub

Public Property Get Value() As Long
Attribute Value.VB_UserMemId = 0
    Value = mValue
End Property

Public Property Let Value(ByVal NewValue As Long)
    Dim no As Boolean, old As Long
    RaiseEvent Asking("to " & NewValue, no)
    If no Then Exit Property
    old = mValue
    mValue = NewValue
    RaiseEvent Changed(old, NewValue)
End Property

Public Property Get Color() As GaugeColors
    Color = mColor
End Property

Public Property Let Color(ByVal NewColor As GaugeColors)
    mColor = NewColor
End Property

Public Property Get Item(ByVal Index As Long) As Double
    Item = mItems(Index)
End Property

Public Property Let Item(ByVal Index As Long, ByVal NewValue As Double)
    mItems(Index) = NewValue
End Property

Public Property Get Tag() As Variant
    If IsObject(mTag) Then Set Tag = mTag Else Tag = mTag
End Property

Public Property Let Tag(ByVal NewTag As Variant)
    mTag = NewTag
End Property

Public Property Set Tag(ByVal NewTag As Variant)
    Set mTag = NewTag
End Property

Public Sub Swap(ByRef A As Long, ByRef B As Long)
    Dim t As Long
    t = A: A = B: B = t
End Sub

Public Sub Upper(ByRef Text As String)
    Text = UCase$(Text)
End Sub

Public Function Sum(ParamArray Parts() As Variant) As Double
    Dim v As Variant
    For Each v In Parts
        Sum = Sum + v
    Next
End Function

Public Function Greet(Optional ByVal Name As String = "world", Optional ByVal Times As Long = 1, Optional ByVal Extra As Variant) As String
Attribute Greet.VB_Description = "Greets, several times when wanted."
Attribute Greet.VB_HelpID = 77
    Dim i As Long
    For i = 1 To Times
        Greet = Greet & "Hello " & Name & "."
    Next
    If Not IsMissing(Extra) Then Greet = Greet & " " & Extra
End Function

Public Sub Fail(ByVal Number As Long)
    Err.Raise Number, "Gauge", "Failed with " & Number
End Sub

Public Function Twin() As Gauge
    Set Twin = New Gauge
    Twin.Label = Label & "2"
    Twin.Value = mValue * 2
End Function

Public Function SameAs(ByVal Other As Gauge) As Boolean
    SameAs = (Other.Value = mValue) And (Other.Label = Label)
End Function

Public Function Numbers(ByVal Count As Long) As Long()
    Dim a() As Long, i As Long
    ReDim a(0 To Count - 1)
    For i = 0 To Count - 1
        a(i) = i * i
    Next
    Numbers = a
End Function

Public Function AddUp(ByRef List() As Long) As Long
    Dim i As Long
    For i = LBound(List) To UBound(List)
        AddUp = AddUp + List(i)
    Next
    List(LBound(List)) = -1
End Function

Public Function Kinds(ByVal B As Byte, ByVal I As Integer, ByVal S As Single, ByVal C As Currency, ByVal D As Date, ByVal F As Boolean) As String
    Kinds = B & "|" & I & "|" & S & "|" & C & "|" & Format$(D, "yyyy-mm-dd hh:nn") & "|" & F
End Function

Public Function BigOne(ByVal X As LongLong) As LongLong
    BigOne = X * 2
End Function

Public Function AreaOf(ByVal S As Figure) As Double
    AreaOf = S.Area
End Function

Friend Sub Inner()
End Sub
