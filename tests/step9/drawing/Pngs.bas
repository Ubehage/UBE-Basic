Attribute VB_Name = "Pngs"
Option Explicit
Option Console
' Every kind of PNG: Name-Off.png and Name-On.png (interlaced) are the same picture; a sum of its pixels says which.
Private Sub Pixels(ByVal F As String, b() As Byte)
    Dim n As Integer
    SavePicture LoadPicture(F), App.Path & "\png.tmp"
    n = FreeFile
    Open App.Path & "\png.tmp" For Binary As #n
    ReDim b(0 To LOF(n) - 1)
    Get #n, , b
    Close #n
End Sub

Sub Main()
    Dim v As Variant, a() As Byte, b() As Byte, i As Long, sum As Long, same As Boolean, p As StdPicture
    Console.Show
    For Each v In Array("Indexed1", "Indexed2", "Indexed4", "Indexed8", "BlackWhite", "Gray2", "Gray4", "Gray8", "Gray16", "Bgr24", "Rgb48", "Rgba64", "Bgra32")
        Pixels App.Path & "\png\" & v & "-Off.png", a
        Pixels App.Path & "\png\" & v & "-On.png", b
        same = UBound(a) = UBound(b): sum = 0
        For i = 0 To UBound(a)
            If same Then same = a(i) = b(i)
            sum = (sum * 31 + a(i)) Mod 1000003
        Next
        Console.WriteLine v & " " & UBound(a) + 1 & " " & same & " " & sum
    Next
    Kill App.Path & "\png.tmp"
End Sub
