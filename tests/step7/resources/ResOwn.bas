Attribute VB_Name = "ResOwn"
' What the compiler puts among the resources itself: the program's icon and its version, on both systems.
Option Explicit

Sub Main()
    Dim b() As Byte, p As StdPicture
    Console.Show
    Set p = LoadResPicture(1, vbResIcon)
    Console.WriteLine p.Type & " " & p.Width & " x " & p.Height
    b = LoadResData(1, 14)
    Console.WriteLine "images: " & b(4) & ", the first is number " & b(18) + b(19) * 256&
    b = LoadResData(1, 16)
    Console.WriteLine "version " & b(50) & "." & b(48) & "." & b(52)
    b = LoadResData(1, 10)
    Console.WriteLine StrConv(b, vbUnicode)
End Sub
