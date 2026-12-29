Attribute VB_Name = "BomAnsi"
Option Explicit
' A byte order mark, then text that is not UTF-8 (é is one byte): read in the ANSI code page
' without the mark, on Windows and on Linux alike.

Sub Main(): Console.Show
    Console.WriteLine AscW("é") & " " & Len("aéb")
End Sub
