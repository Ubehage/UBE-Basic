Attribute VB_Name = "Utf8Src"
Option Explicit
' A source file in UTF-8 without a byte order mark (é is two bytes, € three): every compiler
' reads it as UTF-8, the seed too.

Sub Main(): Console.Show
    Console.WriteLine AscW("é") & " " & AscW("€") & " " & Len("aé€b")
    Console.WriteLine "café"
End Sub
