Attribute VB_Name = "KindMain"
Option Explicit

Sub Main()
    Console.Show
    Dim a As String, n As Long
    a = "one two"
    n = 3
    Console.WriteLine InStr(a, "two") & " " & InStr(a, "x") & " " & InStr(1, a, "x") & " " & InStr(n, a, "ONE", vbTextCompare)
    Console.WriteLine LTrim("  two") & " " & LTrim$("none") & " " & Strings.LTrim(" module")
    ' Split, Replace and Trim keep the library's own InStr, LTrim and Space
    Console.WriteLine UBound(Split("a b", "x")) & " " & Replace("aXb", "z", "") & " [" & Trim("  both  ") & "]"
    Console.WriteLine ("ABC" Like "a*") & " " & ("ABC" Like "b*")
    Console.WriteLine "[" & Space(3) & "] [" & Space$(2) & "]"
    On Error Resume Next
    a = Space(10)
    Console.WriteLine Err.Number & " " & Err.Source & ": " & Err.Description
End Sub
