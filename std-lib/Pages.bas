Attribute VB_Name = "Pages"
' Property pages (compiler/DESIGN.md "Property pages"): what the program's own dialog and those of other programs (Ports.bas) both need.
Option Explicit

Public PagesPlace(0 To 3) As Long            ' where the dialog comes up when no window waits for it: over this one of another program, in pixels

Public PagesDress As LongLong                ' PagesDark.DressPages in the IDE's dark theme, else 0,
Public PagesColor(0 To 4) As Long            ' and its colors: behind text, text, lines, the dialog, what is chosen

' The dialog, one of its pages or the box for a picture's file is made: the dark theme.
Public Sub DressPage(ByVal F As Form)
    If PagesDress <> 0 Then ObjDefault PagesDress, ObjPtr(F), 0
End Sub

' A new page of that name: one of the program's (in Runtime.ProjectClasses with "%" before the name), or a standard one; else Nothing.
Public Function NewPage(ByVal Name As String) As PropertyPage
    Dim v As UserControl
    Name = LCase$(Name)
    ObjFromProgram "%" & Name, VarPtr(v)
    If v Is Nothing Then
        Select Case Name
        Case "standardfont": Set v = New FontPage
        Case "standardcolor": Set v = New ColorPage
        Case "standardpicture": Set v = New PicturePage
        Case "standarddataformat": Set v = New FormatPage
        End Select
    End If
    Set NewPage = v
End Function

' The window with a frame that the window H is in.
Public Function TopWindowOf(ByVal H As LongLong) As LongLong
    TopWindowOf = Win32.GetAncestor(H, 2)
End Function

' A page of the dialog Frame says that Changed is another one (PropertyPage.Watch).
Public Function PageTells(ByVal Frame As LongLong, ByVal IsChanged As LongLong) As LongLong
    Dim f As PageFrame
    MemLongLong(VarPtr(f)) = Frame
    f.PageChanged
    MemLongLong(VarPtr(f)) = 0
End Function

' The properties of one kind (font, color, picture, format) in Looks, "font:Font|color:BackColor|...", into the list Box.
Public Sub ListProperties(ByVal Looks As String, ByVal Kind As String, ByVal Box As ListBox)
    Dim all() As String, i As Long
    Box.Clear
    all = Split(Looks, "|")
    For i = 0 To UBound(all)
        If Left$(all(i), Len(Kind) + 1) = Kind & ":" Then Box.AddItem Mid$(all(i), Len(Kind) + 2)
    Next
End Sub
