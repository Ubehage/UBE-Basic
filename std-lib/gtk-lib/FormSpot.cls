VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FormSpot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A control of the other set that the IDE's designer shows: it stands on a LiveSpot, as in a program without GTK.
Option Explicit
Inherits Spot

Private mOn As LiveSpot

Friend Sub Start(ByVal Host As LongLong, ByVal Id As Long, ByVal Values As PropertyBag)
    Set mOn = New LiveSpot
    mOn.Start Host, Id, Values
End Sub

Friend Property Get Id() As Long
    Id = mOn.Id
End Property

Friend Property Get Watched() As String
    Watched = mOn.Watched
End Property

Friend Property Let Watched(ByVal NewNames As String)
    mOn.Watched = NewNames
End Property

Friend Property Get IsSeen() As Boolean
    IsSeen = mOn.IsSeen
End Property

Friend Property Let IsSeen(ByVal NewSeen As Boolean)
    mOn.IsSeen = NewSeen
End Property

Friend Property Get IsOld() As Boolean
    IsOld = mOn.IsOld
End Property

Friend Property Let IsOld(ByVal NewOld As Boolean)
    mOn.IsOld = NewOld
End Property

Friend Property Get Wide() As Long
    Wide = mOn.Wide
End Property

Friend Property Get High() As Long
    High = mOn.High
End Property

Friend Property Get Held() As Object
    Set Held = mOn.Box
End Property

Friend Property Get Handle() As LongLong
    Handle = mOn.Handle
End Property

Friend Property Get IsClear() As Boolean
    IsClear = mOn.Box.SeesThrough
End Property

Friend Sub TakeAround(ByVal Values As PropertyBag)
    mOn.TakeAround Values
End Sub

Friend Sub Put(ByVal Name As String, ByRef Value As Variant)
    CallByName mOn.Box, Name, IIf(IsObject(Value), VbSet, VbLet), Value
End Sub

Friend Sub Resized(ByVal Wide As Long, ByVal High As Long)
    mOn.Resized Wide, High
End Sub

Friend Sub Renamed(ByVal Name As String, ByVal Index As Long)
    mOn.Renamed Name, Index
End Sub

Friend Function SizedItself() As Boolean
    SizedItself = mOn.SizedItself()
End Function

Friend Function NewLook(b() As Byte) As Boolean
    NewLook = mOn.NewLook(b)
End Function

Friend Sub WriteOwn(ByVal Into As LiveBag)
    mOn.Box.WriteInto Into
End Sub

Friend Sub OpenPages(ByVal Owner As LongLong)
    mOn.Box.PagesOver Owner
End Sub

Friend Sub TearDown()
    If Not mOn Is Nothing Then mOn.TearDown
    Set mOn = Nothing
End Sub
