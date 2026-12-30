VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GtkOleFace"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What OleCarry.bas sees of a form or control that GTK draws: a source or target of OLE drag and drop like those of the other set. It has nothing of its own.
Option Explicit
Inherits Control

Private mOf As LongLong           ' the GtkVisual; 0 when that is gone (it holds this one)
Private mAtX As Double            ' FromScreen: the place on it, in GTK's units
Private mAtY As Double

Friend Sub Start(ByVal Address As LongLong)
    mOf = Address
End Sub

Friend Function Owner() As GtkVisual
    Set Owner = GtkAt(mOf)
End Function

Friend Property Get IsAway() As Boolean
    IsAway = True
    If mOf <> 0 Then IsAway = Owner.FormOf() Is Nothing
End Property

Friend Property Get DropMode() As Long
    If Not IsAway Then DropMode = Owner.OwnDrops
End Property

Friend Sub FromScreen(P() As Long)
    ToVisual Owner, P(0), P(1), mAtX, mAtY
End Sub

Friend Function MouseX(ByVal Pixels As Long) As Single
    MouseX = Owner.MouseX(mAtX)
End Function

Friend Function MouseY(ByVal Pixels As Long) As Single
    MouseY = Owner.MouseY(mAtY)
End Function

Friend Property Get PointerNow() As Long
    If mOf <> 0 Then PointerNow = Owner.OwnPointer
End Property

Friend Property Get IconNow() As StdPicture
    If mOf <> 0 Then Set IconNow = Owner.OwnIcon
End Property

' OLEDropMode 2. SelfDragged: it is the source too; Moved: the text went to another place in itself.
Friend Function DropsItself(ByVal D As DataObject, P() As Long, ByVal Keys As Long, ByVal May As Long, ByVal Drops As Boolean, ByVal SelfDragged As Boolean, ByRef Moved As Boolean) As Long
    FromScreen P
    DropsItself = GtkControlAt(mOf).OleAutomatic(D, mAtX, mAtY, Keys, May, Drops, SelfDragged, Moved)
End Function

' What the user dragged was moved: it is not here any more.
Friend Sub TakenAway()
    If Not IsAway Then If TypeOf Owner Is GtkControl Then GtkControlAt(mOf).OleTaken
End Sub

Friend Sub RaiseOleStart(ByVal Data As DataObject, ByRef AllowedEffects As Long)
    If mOf <> 0 Then Owner.RaiseOleStart Data, AllowedEffects
End Sub

Friend Sub RaiseOleOver(ByVal Data As DataObject, ByRef Effect As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, _
    ByVal Y As Single, ByVal State As Integer)
    If mOf <> 0 Then Owner.RaiseOleOver Data, Effect, Button, Shift, X, Y, State
End Sub

Friend Sub RaiseOleDrop(ByVal Data As DataObject, ByRef Effect As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mOf <> 0 Then Owner.RaiseOleDrop Data, Effect, Button, Shift, X, Y
End Sub

Friend Sub RaiseOleFeed(ByVal Effect As Long, ByRef DefaultCursors As Boolean)
    If mOf <> 0 Then Owner.RaiseOleFeed Effect, DefaultCursors
End Sub

Friend Sub RaiseOleSet(ByVal Data As DataObject, ByVal DataFormat As Integer)
    If mOf <> 0 Then Owner.RaiseOleSet Data, DataFormat
End Sub

Friend Sub RaiseOleComplete(ByVal Effect As Long)
    If mOf <> 0 Then Owner.RaiseOleComplete Effect
End Sub
