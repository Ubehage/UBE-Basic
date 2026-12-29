VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DocBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What a UserDocument stands on: as VBControlExtender for a UserControl.
Option Explicit
Inherits VBControlExtender

Public Title As String            ' the window's, when it is left
Private mNew As UserDocument      ' until it is loaded
Private mDoc As LongLong          ' its address
Private mLast As LongLong         ' the control on it that had the focus when something else got it

Friend Sub TakeDocument(ByVal Doc As UserDocument)
    Set mNew = Doc
    mDoc = ObjPtr(Doc)
End Sub

Friend Function [@inner]() As UserControl
    Set [@inner] = mNew
    Set mNew = Nothing
End Function

Friend Property Get Doc() As UserDocument
    Set Doc = VisualAt(mDoc)
End Property

' Something else in the window has the focus now.
Friend Sub Leaves()
    If mDoc = 0 Then Exit Sub
    KeepFocus
    Doc.Forget
End Sub

Friend Sub KeepFocus()
    If Doc.FocusedAt <> 0 Then mLast = Doc.FocusedAt
End Sub

' The user comes back to it: what had the focus gets it again.
Friend Sub EnterAgain()
    Dim c As Control
    For Each c In Doc.Items
        If ObjPtr(c) = mLast Then If c.CanFocus() Then c.Enter False: Exit Sub
    Next
    If CanFocus() Then Enter False
End Sub

' (the first Resize already has the size that the window gives it)
Friend Sub Settle()
    Dim f As DocumentFrame, d As UserDocument
    Set f = FormObject(FormAddress): Set d = Doc
    TakeBag ReadDocumentFile(d.FileName, "")
    f.Arrives Me
    d.LayOut True
    SettleInside
    d.Unchanged
End Sub

Friend Sub Closing()
    Dim f As DocumentFrame, d As UserDocument
    If mDoc = 0 Then CloseInside: Exit Sub
    Set f = FormObject(FormAddress)
    Set d = Doc
    f.Leaves Me
    CloseInside
    mDoc = 0
    d.[@drop]
End Sub
