VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Judge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' What a component does with objects that are not its own.
Private mKept As Variant
Private mFigure As Figure

Public Function AreaIn(ByVal V As Variant) As String
    Dim f As Figure
    Set f = V
    AreaIn = TypeName(V) & " " & f.Area & " " & (f Is V)
End Function

Public Function AreaOfObject(ByVal O As Object) As Double
    Dim f As Figure
    If TypeOf O Is Figure Then Set f = O: AreaOfObject = f.Area Else AreaOfObject = -1
End Function

Public Function Same(ByVal A As Figure, ByVal B As Figure) As Boolean
    Same = A Is B
End Function

Public Function RadiusOf(ByVal F As Figure) As Double
    Dim o As Object
    Set o = F
    RadiusOf = o.Radius
End Function

Public Function TitleOf(ByVal F As Figure) As String
    Dim n As Namer
    If Not TypeOf F Is Namer Then TitleOf = "none": Exit Function
    Set n = F
    TitleOf = n.Title
End Function

Public Sub Keep(ByVal F As Figure)
    Set mFigure = F
    Set mKept = F
End Sub

Public Property Get KeptFigure() As Figure
    Set KeptFigure = mFigure
End Property

Public Property Get KeptValue() As Variant
    Set KeptValue = mKept
End Property

Public Property Get KeptObject() As Object
    Set KeptObject = mFigure
End Property

Public Function KeptAre() As String
    KeptAre = TypeName(mKept) & " " & TypeName(mFigure) & " " & (mKept Is mFigure)
End Function

Public Sub Exchange(ByRef F As Figure)
    Dim old As Figure
    Set old = mFigure
    Set mFigure = F
    Set F = old
End Sub

Public Function GrowAll(ByVal List As Collection) As Long
    Dim f As Figure
    For Each f In List
        f.Grow 2
        GrowAll = GrowAll + 1
    Next
End Function

Public Function Describe(ByVal V As Variant) As String
    Dim c As Collection
    If TypeOf V Is Collection Then Set c = V: Describe = c.Count & " " & c(1) Else Describe = "no list"
End Function

Public Function NewList(ByVal Count As Long) As Collection
    Dim i As Long
    Set NewList = New Collection
    For i = 1 To Count
        NewList.Add i * i, "k" & i
    Next
End Function

Public Function Echo(ByVal List As Collection) As Collection
    Set Echo = List
    List.Add "echoed"
End Function

Public Function TotalOf(ByVal List As Object) As Double
    Dim f As Figure
    For Each f In List
        TotalOf = TotalOf + f.Area
    Next
End Function
