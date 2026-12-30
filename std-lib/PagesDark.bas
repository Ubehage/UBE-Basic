Attribute VB_Name = "PagesDark"
' The dialog of property pages in the IDE's dark theme (compiler/DESIGN.md "Property pages"): in the IDE itself and in the process that has a project's
' controls (Lives.bas). Other programs carry nothing of it. A program sees one name of it, that nobody writes by chance.
Option Explicit

' Colors: behind text, text, thin lines, the dialog, what is chosen, with a "|" between them; "": as the system has it.
Public Sub [@DarkPages](ByVal Colors As String)
    Dim w() As String, k As Long
    PagesDress = 0
    If Colors = "" Then Exit Sub
    w = Split(Colors, "|")
    For k = 0 To 4
        PagesColor(k) = CLng(w(k))
    Next
    PagesDress = AddressOf DressPages
End Sub

' Colors of the system get their dark counterparts; those that a page chose itself stay. (ObjDefault gives the thread's block first.)
Public Function DressPages(ByVal Block As LongLong, ByVal At As LongLong, ByVal Unused As LongLong) As Long
    Dim f As Form, v As Visual, kind As Long
    Set f = VisualAt(At)
    Recolor f
    Styles.DarkWindow f.Handle, 0
    For Each v In f.Items
        Recolor v
        kind = 1
        If TypeOf v Is ComboBox Then kind = 2
        If TypeOf v Is DriveListBox Then kind = 2
        If TypeOf v Is TextBox Then If (Win32.GetWindowLongPtrW(v.Handle, -16) And 4) = 0 Then kind = 2        ' GWL_STYLE, ES_MULTILINE
        Styles.DarkWindow v.Handle, kind
    Next
End Function

Private Sub Recolor(ByVal V As Visual)
    Dim c As Long
    On Error Resume Next                       ' (some have no such color)
    c = Dark(V.BackColor)
    If Err.Number = 0 Then If c <> V.BackColor Then V.BackColor = c
    Err.Clear
    c = Dark(V.ForeColor)
    If Err.Number = 0 Then If c <> V.ForeColor Then V.ForeColor = c
End Sub

Private Function Dark(ByVal Color As Long) As Long
    Dark = Color
    Select Case Color
    Case vbWindowBackground: Dark = PagesColor(0)
    Case vbWindowText, vbButtonText: Dark = PagesColor(1)
    Case vbButtonFace: Dark = PagesColor(3)
    End Select
End Function
