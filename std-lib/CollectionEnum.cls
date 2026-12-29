VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CollectionEnum"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A running For Each over a Collection: it keeps the Collection alive and its place in it (Collections.bas); or over an object of
' another program: then the place holds that object's enumerator, and mOwner is Nothing.
Option Explicit

Private mOwner As Collection
Private mPlace As LongLong

Friend Sub Attach(ByRef Owner As Collection)
    mPlace = Owner.EnterEach()
    Set mOwner = Owner
End Sub

' Enumerator: an IEnumVARIANT, whose count this object takes over.
Friend Sub AttachForeign(ByVal Enumerator As LongLong)
    mPlace = EachForeign(Enumerator)
End Sub

Friend Property Get Place() As LongLong
    Place = mPlace
End Property

Private Sub Class_Terminate()
    If mPlace = 0 Then Exit Sub
    If mOwner Is Nothing Then EachForeignEnd mPlace Else mOwner.LeaveEach mPlace
End Sub
