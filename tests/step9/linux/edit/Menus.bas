Attribute VB_Name = "Menus"
Option Explicit
' Menus: the menu of the right mouse button, on the hidden desktop, with the pretended clipboard. Pictures in out/menu*.bmp.
Private Declare Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal Id As LongPtr, ByVal Ms As Long, ByVal Proc As LongPtr) As LongPtr
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal Id As LongPtr) As Long
Private Declare Function PostMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As Long
Private Declare Function FindWindowW Lib "user32" (ByVal Class As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare Function GetMenuItemCount Lib "user32" (ByVal Menu As LongPtr) As Long
Private Declare Function GetMenuState Lib "user32" (ByVal Menu As LongPtr, ByVal Id As Long, ByVal Flags As Long) As Long
Private Declare Function GetMenuStringW Lib "user32" (ByVal Menu As LongPtr, ByVal Id As Long, ByVal Text As LongPtr, ByVal N As Long, ByVal Flags As Long) As Long
Private mTicks As Long, mKeys As String, mShot As Long, mSeen As String, mTimer As LongLong

Sub Main()
    PlayStart
    Choose "all of it", "make 80 0 200 24 1 hello world", "b 0 5", "clip more", "d d d"        ' Undo is gray but the keys stop on it
    Choose "cut", "make 80 0 200 24 1 hello world", "b 0 5", "clip more", "t"
    Choose "copy", "make 80 0 200 24 1 hello world", "b 0 5", "clip more", "c"
    Choose "paste", "make 80 0 200 24 1 hello world", "b 0 5", "clip more", "p"
    Choose "delete", "make 80 0 200 24 1 hello world", "b 0 5", "clip more", "d"
    Choose "select all", "make 80 0 200 24 1 hello world", "b 2 3", "clip more", "a"
    Choose "select all, several lines", "make 44 0 200 60 1 hello\r\nworld", "b 2 3", "clip more", "a"
    Choose "undo", "make 80 0 200 24 1 hello world", "t C2 1 abc", "clip more", "u"
    Choose "read-only: paste does nothing", "make 880 0 200 24 1 hello world", "b 0 5", "clip more", "p"
    Choose "password: copy does nothing", "make A0 0 200 24 1 hello world", "b 0 5", "clip more", "c"
    Choose "all selected, empty clipboard", "make 80 0 200 24 1 hello world", "b 0 11", "clip ", "a"
    Choose "empty box", "make 80 0 200 24 1 ", "f 1", "clip ", "p"
End Sub

Private Sub Choose(ByVal What As String, ByVal Make As String, ByVal Step1 As String, ByVal Step2 As String, ByVal Keys As String)
    PlayStep "UBE.Edit", Make
    PlayStep "UBE.Edit", Step1
    PlayStep "UBE.Edit", Step2
    mTicks = 0: mSeen = "(no menu)"
    mKeys = Keys
    mTimer = SetTimer(0, 0, 60, AddressOf Tick)
    Console.WriteLine "---- " & What
    ProbeW.SendMessageW PlayWnd, 123, PlayWnd, -1
    KillTimer 0, mTimer
    Console.WriteLine "  " & mSeen
    Console.WriteLine "  " & Mid$(PlayStep("UBE.Edit", "h 0"), 1, 40) & " text " & TextOfIt() & " clipboard " & EditPretended
End Sub

Private Sub Tick(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal Id As LongPtr, ByVal Ticks As Long)
    Dim menu As LongLong, h As LongLong, i As Long, s As String, k As String
    mTicks = mTicks + 1
    h = FindWindowW(StrPtr("#32768"), 0)
    If h = 0 Then Exit Sub
    If mTicks = 3 Then
        menu = ProbeW.SendMessageW(h, &H1E1, 0, 0)                       ' MN_GETHMENU
        mSeen = ""
        For i = 0 To GetMenuItemCount(menu) - 1
            s = String$(40, 0)
            GetMenuStringW menu, i, StrPtr(s), 40, &H400
            s = Left$(s, InStr(s, Chr$(0)) - 1)
            If GetMenuState(menu, i, &H400) And 3 Then s = "(" & s & ")"
            mSeen = mSeen & s & " | "
        Next
        ShotOf h, "temp/lx/edit/out/menu" & mShot & ".bmp"
        mShot = mShot + 1
    ElseIf mTicks > 3 And mKeys <> "" Then
        k = Left$(mKeys, 1): mKeys = Mid$(mKeys, 2)
        If k <> " " Then PostMessageW h, 258, Asc(k), 1
    ElseIf mTicks > 14 Then
        PostMessageW h, 256, 27, 1
    End If
End Sub
