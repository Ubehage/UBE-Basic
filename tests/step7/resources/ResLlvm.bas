Attribute VB_Name = "ResLlvm"
' A .res file as llvm-rc and rc write it: names, languages, an icon with number 1 in a program without a form.
Option Explicit

Sub Main()
    Console.Show
    Dim b() As Byte, p As StdPicture
    Console.WriteLine LoadResString(5)
    b = LoadResData("names", 10)
    Console.WriteLine UBound(b) + 1
    b = LoadResData("Custom", "mytype")
    Console.WriteLine StrConv(b, vbUnicode)
    Set p = LoadResPicture(101, vbResBitmap)
    Console.WriteLine p.Type & " " & p.Width & " x " & p.Height
    Set p = LoadResPicture(1, vbResIcon)
    Console.WriteLine p.Type & " " & p.Width & " x " & p.Height
End Sub
