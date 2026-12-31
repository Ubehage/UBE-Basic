Attribute VB_Name = "GtkSeen"
' For the IDE, which has nothing of GTK itself: a name that nobody writes by chance. Only a program that calls it carries it.
Option Explicit

' "": GTK 4 is there for a program that is started in Folder. Else the name of the file that is missing: GTK's own, or one that it needs. Nothing is
' loaded; whether GTK then works, only a program that uses it can say.
Public Function [@GtkMissing](ByVal Folder As String) As String
    Dim names() As String, i As Long
    names = Split(GtkPlace.GtkFiles("gtk"), "|")
    For i = 0 To UBound(names)
        [@GtkMissing] = GtkPlace.MissingFile(names(i), Folder)
        If [@GtkMissing] <> names(i) Then Exit Function
    Next
    [@GtkMissing] = names(0)
End Function
