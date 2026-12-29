Attribute VB_Name = "ResThreads"
' Resources read by eight threads at once, and how fast. ResUse.res is the file of ResUse.ube.
Option Explicit

Private Wrong As Long
Private Text(101 To 102) As String

Private Sub Reader(ByVal Number As Long)
    Dim i As Long, b() As Byte, p As StdPicture, n As Long
    For i = 1 To 20000
        n = 101 + (i And 1)
        If LoadResString(n) <> Text(n) Then n = AtomicAdd(Wrong, 1)
        b = LoadResData("NOTES", 10)
        If UBound(b) <> 9 Or b(9) <> 115 Then n = AtomicAdd(Wrong, 1)
        If LoadResData(1, "mydata")(8) <> 49 Then n = AtomicAdd(Wrong, 1)
        If i Mod 100 = 0 Then
            Set p = LoadResPicture("PHOTO", vbResBitmap)
            If p.Width <> 979 Then n = AtomicAdd(Wrong, 1)
            Set p = LoadResPicture(201, vbResIcon)
            If p.Type <> vbPicTypeIcon Then n = AtomicAdd(Wrong, 1)
        End If
    Next
End Sub

Sub Main()
    Console.Show
    Dim t(1 To 8) As Thread, i As Long, ok As Boolean, s As Double, x As String
    Text(101) = LoadResString(101): Text(102) = LoadResString(102)
    Console.WriteLine Text(101) & ", " & Text(102)
    For i = 1 To 8
        Set t(i) = CallNew Reader(i)
    Next
    For i = 1 To 8
        ok = t(i).Wait
    Next
    Console.WriteLine "threads done, " & Wrong & " wrong"
    s = Timer
    For i = 1 To 1000000
        x = LoadResString(101)
    Next
    s = Timer - s
    Console.WriteLine "a million strings in less than two seconds: " & (s < 2)
    If Command$ = "time" Then Console.WriteLine s
End Sub
