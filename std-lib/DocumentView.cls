VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DocumentView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The part of a document's window that the documents are in, with the scroll bars.
Option Explicit
Inherits PictureBox

' Bar 0 (across) or 1 (down): the document has Whole pixels, Page of them are seen from At on.
Friend Sub PutBar(ByVal Bar As Long, ByVal Seen As Boolean, ByVal Whole As Long, ByVal Page As Long, ByVal At As Long)
    Dim i(0 To 6) As Long                          ' SCROLLINFO
    i(0) = 28: i(1) = 7                            ' SIF_RANGE, SIF_PAGE, SIF_POS
    If Seen Then i(3) = Whole - 1: i(4) = Page: i(5) = At
    Win32.SetScrollInfo Handle, Bar, VarPtr(i(0)), 1
End Sub

Friend Sub MoveBar(ByVal Bar As Long, ByVal At As Long)
    Dim i(0 To 6) As Long
    i(0) = 28: i(1) = 4: i(5) = At                 ' SIF_POS
    Win32.SetScrollInfo Handle, Bar, VarPtr(i(0)), 1
End Sub

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim f As DocumentFrame, i(0 To 6) As Long
    Set f = FormOf()
    If f Is Nothing Then Exit Function
    If Not f.Doc Is Nothing Then
        Select Case Msg
        Case 276, 277                              ' WM_HSCROLL, WM_VSCROLL
            If L = 0 Then
                i(0) = 28: i(1) = 16               ' SIF_TRACKPOS
                Win32.GetScrollInfo Handle, Msg - 276, VarPtr(i(0))
                f.Doc.BarMoved Msg = 277, W And 65535, i(6)
                OnMessage = True
                Exit Function
            End If
        Case 522, 526                              ' WM_MOUSEWHEEL, WM_MOUSEHWHEEL
            OnMessage = f.Doc.Wheeled(Msg = 526, Turned(W))
            Exit Function
        End Select
    End If
    OnMessage = PictureMessage(Msg, W, L, Result)
End Function
