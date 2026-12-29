Attribute VB_Name = "ListIcons"
' The small pictures in a DriveListBox and a DirListBox: 16 pixels wide, 13 high. A letter is a color, a point lets the ground through.
Option Explicit

Private Const FOLDER_SHUT As String = "..bbbbb........./.bllllyb......../.bllllyybbbbbb../.byyyyyyyyyyyyb./.bllllllllllllb./.blyyyyyyyyyyob./" & _
    ".blyyyyyyyyyyob./.blyyyyyyyyyyob./.blyyyyyyyyyyob./.blyyyyyyyyyyob./.blyyyyyyyyyyob./.boooooooooooob./..bbbbbbbbbbbb.."
Private Const FOLDER_OPEN As String = "..bbbbb........./.bllllyb......../.byyyyybbbbbb.../.byyyyyyyyyyyb../.byyyyyyyyyyyb../.byybbbbbbbbbbbb/.bybllllllllllyb/" & _
    ".bybllyyyyyyyob./.bblyyyyyyyyyob./.bblyyyyyyyyob../.blyyyyyyyyyob../.blooooooooob.../..bbbbbbbbbbb..."
Private Const DISK_FIXED As String = "................/................/..gggggggggggg../.gwwwwwwwwwwwwg./gwwwwwwwwwwwwwwg/gggggggggggggggg/gssssssssssssssg/" & _
    "gskkkkkkkkssNNsg/gssssssssssssssg/gddddddddddddddg/.gggggggggggggg./................/................"
Private Const DISK_NET As String = "..gggggggggggg../.gwwwwwwwwwwwwg./gwwwwwwwwwwwwwwg/gggggggggggggggg/gskkkkkkkkssNNsg/gssssssssssssssg/gddddddddddddddg/" & _
    ".gggggggggggggg./.......gg......./.......gg......./......gNNg....../ggggggNNNNgggggg/......gggg......"
Private Const DISK_CD As String = ".....gggggg...../...ggwwwwwwgg.../..gwwwccwwwwwg../.gwwccccwwwwwwg./.gwccccwwwwwwwg./gwwccwwggwwwwwwg/gwwwwwg..gwwwwwg/" & _
    "gwwwwwwggwwyywwg/.gwwwwwwwyyyywg./.gwwwwwwyyyywwg./..gwwwwwyywwwg../...ggwwwwwwgg.../.....gggggg....."
Private Const DISK_OUT As String = "................/..ggggggggggg.../..gddwwwwwwddg../..gddwwwwggddg../..gddwwwwggddg../..gdddddddddddg./..gdddddddddddg./" & _
    "..gdwwwwwwwwwdg./..gdwssssssswdg./..gdwwwwwwwwwdg./..gdwssssssswdg./..gdwwwwwwwwwdg./..ggggggggggggg."

Public Sub FolderIcon(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal IsOpened As Boolean)
    Paint Dc, X, Y, IIf(IsOpened, FOLDER_OPEN, FOLDER_SHUT)
End Sub

' Kind: 2 removable, 3 fixed, 4 network, 5 CD, 6 memory.
Public Sub DriveIcon(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Kind As Long)
    Paint Dc, X, Y, Choose(Kind - 1, DISK_OUT, DISK_FIXED, DISK_NET, DISK_CD, DISK_FIXED)
End Sub

Private Function ColorOf(ByVal Letter As String) As Long
    Select Case Letter
    Case "b": ColorOf = RGB(150, 112, 24)
    Case "l": ColorOf = RGB(255, 242, 190)
    Case "y": ColorOf = RGB(255, 214, 98)
    Case "o": ColorOf = RGB(232, 180, 66)
    Case "g": ColorOf = RGB(100, 104, 112)
    Case "w": ColorOf = RGB(240, 242, 245)
    Case "s": ColorOf = RGB(200, 204, 210)
    Case "d": ColorOf = RGB(150, 156, 166)
    Case "k": ColorOf = RGB(70, 74, 82)
    Case "N": ColorOf = RGB(40, 180, 70)
    Case "c": ColorOf = RGB(120, 200, 255)
    End Select
End Function

' Pixels of one color beside each other are one rectangle.
Private Sub Paint(ByVal Dc As LongLong, ByVal X As Long, ByVal Y As Long, ByVal Dots As String)
    Dim line() As String, i As Long, k As Long, n As Long, c As String, r(0 To 3) As Long, brush As LongLong
    line = Split(Dots, "/")
    For i = 0 To UBound(line)
        k = 1
        Do While k <= Len(line(i))
            c = Mid$(line(i), k, 1)
            n = 1
            Do While Mid$(line(i), k + n, 1) = c
                n = n + 1
            Loop
            If c <> "." Then
                r(0) = X + k - 1: r(1) = Y + i: r(2) = r(0) + n: r(3) = r(1) + 1
                brush = Win32.CreateSolidBrush(ColorOf(c))
                Win32.FillRect Dc, VarPtr(r(0)), brush
                Win32.DeleteObject brush
            End If
            k = k + n
        Loop
    Next
End Sub
