Attribute VB_Name = "TextMain"
' The project's copies: Left (Strings.bas) and Collection.Add (Collection.cls) are changed, and of Formats.bas only the private helper LocalDay.
Option Explicit

Public Notes As Long                   ' (the copies count in it)

Public Sub Note(ByVal Text As String)
    Notes = Notes + 1
    Console.WriteLine "  noted: " & Text
End Sub

Sub Main()
    Dim v As Variant, c As Collection, o As Object, x As Variant, t As Thread, nm As String, d As Date
    Console.Show
    Console.WriteLine Left("hello", 2) & " " & Left$("hello", -1) & " " & VBA.Left("hello", 3) & " " & Strings.Left(Length:=1, String:="named")
    v = "variant": Console.WriteLine Left(v, 3)
    v = Null: Console.WriteLine IsNull(Left(v, 3))
    ' the library's own work keeps its Left: Environ finds the name with it
    Console.WriteLine "the library's own: " & (Environ$("PATH") <> "") & " " & Replace("a-b", "-", "+")
    ' the helper LocalDay, one day further, is reached through Format, which has no copy
    d = DateSerial(2026, 3, 2)
    v = d
    Console.WriteLine "the helper: " & (InStr(" Tuesday tirsdag ", " " & Format$(d, "dddd") & " ") > 0) & " " & (InStr(" Tue ti ti. tir ", " " & Format(v, "ddd") & " ") > 0)
    Set c = New Collection
    c.Add "early"
    Set o = c
    o.Add "late"
    v = Empty: Set v = c
    v.Add "variant"
    CallByName c, "Add", vbMethod, "by name"
    nm = "ADD": CallByName c, nm, vbMethod, "by a name"
    Set t = CallNew c.Add("thread")
    t.Wait
    For Each x In c
        Console.WriteLine "  " & x
    Next
    Console.WriteLine c.Count
    Set o = New Holder
    CallByName o, "Add", vbMethod, "holder"
    CallByName o, nm, vbMethod, "holder"
    o.Add "holder"
    Console.WriteLine Notes & " notes"
End Sub
