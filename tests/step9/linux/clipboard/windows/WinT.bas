Attribute VB_Name = "WinT"
Option Explicit
Private Declare Function SHCreateDataObject Lib "shell32" (ByVal a As LongPtr, ByVal b As Long, ByVal c As LongPtr, ByVal d As LongPtr, ByVal iid As LongPtr, ByVal out As LongPtr) As Long
Private Declare Function CLSIDFromString Lib "ole32" (ByVal s As LongPtr, ByVal o As LongPtr) As Long
Private Declare Function GetPixel Lib "gdi32" (ByVal dc As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Private Declare Function GetDC Lib "user32" (ByVal w As LongPtr) As LongPtr
Private Declare Function GetThreadDesktop Lib "user32" (ByVal t As Long) As LongPtr
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function GetUserObjectInformationW Lib "user32" (ByVal h As LongPtr, ByVal i As Long, ByVal p As LongPtr, ByVal n As Long, ByVal need As LongPtr) As Long
Public Sub Say(ByVal s As String): Print #1, s: End Sub
Private Function Pack(ByVal x As Long, ByVal y As Long) As LongLong
    Pack = x + y * 4294967296^
End Function
Private Sub Drive(ByVal d As LongLong, ByVal x As Long, ByVal y As Long, ByVal keys As Long)
    Dim e As Long, r As Long
    e = 3: r = OleDrag.TargetEnter(0, d, 1, Pack(x, y), VarPtr(e)): Say "enter -> " & e
    e = 3: r = OleDrag.TargetOver(0, keys, Pack(x + 1, y), VarPtr(e)): Say "over -> " & e & " " & Marks()
    e = 7: r = OleDrag.TargetOver(0, keys, Pack(x + 2, y + 1), VarPtr(e)): Say "over -> " & e
    r = OleDrag.TargetLeave(0): Say "left " & Marks()
    e = 3: r = OleDrag.TargetEnter(0, d, 1, Pack(x, y), VarPtr(e))
    e = 3: r = OleDrag.TargetDrop(0, d, keys, Pack(x, y), VarPtr(e)): Say "drop -> " & e & " [" & WinF.Txt.Text & "] " & WinF.Txt.SelStart & "," & WinF.Txt.SelLength
End Sub
' what the mark did to the pixels of the box and the picture
Private Function Marks() As String
    Dim dc As LongLong, x As Long, k As Long, w As Variant
    For Each w In Array(WinF.Txt.hWnd, WinF.Pic.hWnd)
        dc = GetDC(w)
        k = 0
        For x = 0 To 50: k = (k * 7 + GetPixel(dc, x, 5)) And &HFFFFF: Next
        Marks = Marks & k & " "
    Next
End Function
Sub Main()
    Dim p As StdPicture, c As Variant, h As LongLong, v As Variant, n() As String, b() As Byte, d As LongLong, iid(0 To 1) As LongLong, i As Long, s As String
    Dim nm As String, nd As Long
    Open "out.txt" For Output As #1
    nm = String$(40, vbNullChar): GetUserObjectInformationW GetThreadDesktop(GetCurrentThreadId()), 2, StrPtr(nm), 80, VarPtr(nd)
    Say "desktop " & Left$(nm, 9): If Left$(nm, 9) <> "UbeHidden" Then End
    On Error Resume Next
    For Each c In Array(1, 2, 13, 0, -16639, vbCFLink, vbCFRTF, 49152, 65535, 7, 100000)
        Say c & ": " & (FormatCode(c) >= 49152) & " " & IsFormat(FormatCode(c)) & IsTextFormat(FormatCode(c)) & IsPictureFormat(FormatCode(c)) & " " & FormatGiven(FormatCode(c)) & " " & Err.Number: Err.Clear
    Next
    For Each c In Array("rgb24.bmp", "shape.wmf", "shape.emf")
        Set p = LoadPicture(c)
        For i = 0 To 14
            h = i: v = Empty
            Err.Clear: Set v = Fitting(p, i): Say c & " fits " & h & " " & i & " " & Err.Number: i = h
        Next
        Err.Clear
        For Each v In Array(8, 2, 3, 14)
            If (v = 8 Or v = 2) = (p.Type = 1) And (v <> 3 Or p.Type = 2) And (v <> 14 Or p.Type = 4) Then Say " " & v & " " & PicSum(ValueOf(HandleOf(p, v), v)) & " " & Err.Number: Err.Clear
        Next
    Next
    Say "text " & TextOf(HandleOf("aé€" & vbNullChar & "x", 13)) & "|" & ValueOf(HandleOf("aé", 1), 1) & "|" & ValueOf(HandleOf("{\rtf", FormatCode(vbCFRTF)), FormatCode(vbCFRTF)) & " " & Err.Number
    b = StrConv("12345", vbFromUnicode): b = ValueOf(HandleOf(b, 777), 777): Say Sum(b)
    ReDim n(0 To 1): n(0) = "C:\a b.txt": n(1) = "D:\é€": i = FilesOf(FilesHandle(n, 2), n): Say i & " " & n(0) & " " & n(1)
    v = Fitting(5, i): i = 0: Say "5: " & Fitting(5, i) & " " & Err.Number: Err.Clear: i = 777: v = Fitting(5, i): Say Err.Number: Err.Clear: i = 8: v = Fitting("a", i): Say Err.Number: Err.Clear
    WinF.Move 0, 0: WinF.Show: DoEvents
    CLSIDFromString StrPtr("{0000010e-0000-0000-C000-000000000046}"), VarPtr(iid(0))
    OleDrag.OleMessage WinF.hWnd, 2, 0, 0
    Err.Clear: i = SHCreateDataObject(0, 0, 0, 0, VarPtr(iid(0)), VarPtr(d)): Say "object " & Hex$(i) & " " & (d <> 0) & " " & Err.Number: Err.Clear
    PutIn d, 13, HandleOf("dragged é€", 13): Say "err " & Err.Number: Err.Clear: PutIn d, FormatCode(vbCFRTF), HandleOf("{\rtf1 q}", FormatCode(vbCFRTF)): Say "err " & Err.Number: Err.Clear: PutIn d, 8, HandleOf(LoadPicture("rgb24.bmp"), 8)
    PutIn d, 3, HandleOf(LoadPicture("shape.wmf"), 3): n(0) = "C:\a b.txt": n(1) = "D:\é€": Say "err " & Err.Number: Err.Clear: PutIn d, 15, FilesHandle(n, 2)
    Say "ready " & Err.Number: Err.Clear
    Drive d, 10, 10, 1: Drive d, 10, 10, 1 + 4 + 8 + 2: Drive d, 20, 58, 1: Drive d, 40, 58, 1 + 8: Drive d, 20, 120, 1: Drive d, 250, 180, 1: Drive d, 900, 600, 1
    Say "done " & Err.Number
    End
End Sub
