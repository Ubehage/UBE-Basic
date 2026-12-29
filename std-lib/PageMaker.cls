VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PageMaker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' See PageOpener.
Option Explicit
Inherits PageOpener

Friend Function OpenPages(ByVal Inside As UserControl, ByVal Owner As LongLong) As Boolean
    Dim f As PageFrame, list As Collection, names() As String, i As Long, p As PropertyPage
    Set list = New Collection
    names = Split(Inside.PageNames, "|")
    For i = 0 To UBound(names)
        Set p = NewPage(names(i))
        If Not p Is Nothing Then list.Add p
    Next
    If list.Count = 0 Then Exit Function
    Set f = New PageFrame
    f.OpenFor Inside, list, Owner
    OpenPages = True
End Function
