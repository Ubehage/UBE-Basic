VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Spot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A control that the IDE's designer shows, for Lives.bas in a program with both sets: FormSpot has one of the other set, GtkSpot one of GTK.
Option Explicit

Private mId As Long
Private mWatched As String        ' the properties whose values the IDE shows
Private mSeen As Boolean          ' it is in view
Private mOld As Boolean           ' it may look different since the IDE got its picture
Private mWide As Long             ' its size in pixels
Private mHigh As Long

Friend Sub Start(ByVal Host As LongLong, ByVal Id As Long, ByVal Values As PropertyBag)
End Sub

Friend Sub Begin(ByVal Id As Long, ByVal Values As PropertyBag)
    mId = Id
    mWatched = Values.ReadProperty("watched", "")
    mSeen = Values.ReadProperty("seen", True)
End Sub

Friend Property Get Id() As Long
    Id = mId
End Property

Friend Property Get Watched() As String
    Watched = mWatched
End Property

Friend Property Let Watched(ByVal NewNames As String)
    mWatched = NewNames
End Property

Friend Property Get IsSeen() As Boolean
    IsSeen = mSeen
End Property

Friend Property Let IsSeen(ByVal NewSeen As Boolean)
    mSeen = NewSeen
End Property

Friend Property Get IsOld() As Boolean
    IsOld = mOld And mSeen
End Property

' (The same, for a class that looks elsewhere too.)
Friend Property Get IsMarked() As Boolean
    IsMarked = mOld And mSeen
End Property

Friend Property Let IsOld(ByVal NewOld As Boolean)
    mOld = NewOld
End Property

Friend Property Let IsMarked(ByVal NewOld As Boolean)
    mOld = NewOld
End Property

Friend Property Get Wide() As Long
    Wide = mWide
End Property

Friend Property Get High() As Long
    High = mHigh
End Property

Friend Sub SizeIs(ByVal Wide As Long, ByVal High As Long)
    mWide = Wide: mHigh = High
End Sub

' The control, for its values.
Friend Property Get Held() As Object
End Property

' Its window, 0 when it has none of its own.
Friend Property Get Handle() As LongLong
End Property

' What is behind it is seen through it, and the IDE draws that.
Friend Property Get IsClear() As Boolean
End Property

' The properties of the file that it did not take, with | between them.
Friend Property Get Refused() As String
End Property

Friend Sub TakeAround(ByVal Values As PropertyBag)
End Sub

Friend Sub Put(ByVal Name As String, ByRef Value As Variant)
End Sub

Friend Sub Resized(ByVal Wide As Long, ByVal High As Long)
End Sub

Friend Sub Renamed(ByVal Name As String, ByVal Index As Long)
End Sub

Friend Function SizedItself() As Boolean
End Function

Friend Function NewLook(b() As Byte) As Boolean
End Function

Friend Sub WriteOwn(ByVal Into As LiveBag)
End Sub

Friend Sub OpenPages(ByVal Owner As LongLong)
    RaiseNumber 438
End Sub

Friend Sub TearDown()
End Sub
