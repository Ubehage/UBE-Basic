Attribute VB_Name = "Looks"
' How windows, dialogs and their controls look: the system's own font for messages, the dark theme, and the message box of the dark theme (ide/DESIGN.md "Looks").
Option Explicit

Private mBar As Boolean                  ' the main window's menu bar is watched

#If Linux Then

' (the library's own: compiler/DESIGN.md "The look of the controls")
Private Declare Function SetWindowTheme Lib "uxtheme" (ByVal hWnd As LongPtr, ByVal App As LongPtr, ByVal Ids As LongPtr) As Long

Public Sub FindFont(ByRef Face As String, ByRef Points As Single)
    Face = UI_FACE: Points = UI_POINTS
End Sub

' The title bar and the menus.
Public Sub DressFrame(ByVal hWnd As LongPtr)
    If IsDark Then DressWindow hWnd, "DarkMode_Explorer" Else SetWindowTheme hWnd, 0, 0
End Sub

Private Sub DressWindow(ByVal hWnd As LongPtr, ByVal Name As String)
    On Error Resume Next
    SetWindowTheme hWnd, StrPtr(Name), 0
End Sub

Public Sub WatchBar(ByVal hWnd As LongPtr)
End Sub

' A control of a form that is designed, whose program has the looks of old Windows.
Public Sub MakeClassic(ByVal hWnd As LongPtr)
    DressWindow hWnd, " "
End Sub

#Else

Private Declare Function SystemParametersInfoW Lib "user32" (ByVal Action As Long, ByVal Number As Long, ByVal Data As LongPtr, ByVal Flags As Long) As Long
Private Declare Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hWnd As LongPtr, ByVal Which As Long, ByRef Value As Long, ByVal Size As Long) As Long
Private Declare Function SetWindowTheme Lib "uxtheme" (ByVal hWnd As LongPtr, ByVal App As LongPtr, ByVal Ids As LongPtr) As Long
Private Declare Function SetPreferredAppMode Lib "uxtheme" Alias "#135" (ByVal Mode As Long) As Long
Private Declare Function AllowDarkModeForWindow Lib "uxtheme" Alias "#133" (ByVal hWnd As LongPtr, ByVal Allow As Long) As Long
Private Declare Sub FlushMenuThemes Lib "uxtheme" Alias "#136" ()
Private Declare Sub RefreshImmersiveColorPolicyState Lib "uxtheme" Alias "#104" ()
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
Private Declare Function GetActiveWindow Lib "user32" () As LongPtr
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Sub RtlGetNtVersionNumbers Lib "ntdll" (ByRef Major As Long, ByRef Minor As Long, ByRef Build As Long)
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal After As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Flags As Long) As Long
Private Declare Function DrawMenuBar Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal Which As Long) As LongPtr
Private Declare Function GetComboBoxInfo Lib "user32" (ByVal hWnd As LongPtr, ByRef Info As Any) As Long
Private Declare Function SetWindowSubclass Lib "comctl32" (ByVal hWnd As LongPtr, ByVal Proc As LongPtr, ByVal Id As LongPtr, ByVal Data As LongPtr) As Long
Private Declare Function DefSubclassProc Lib "comctl32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Target As Any, ByVal Source As LongPtr, ByVal Size As LongPtr)
Private Declare Function CreateSolidBrush Lib "gdi32" (ByVal Color As Long) As LongPtr
Private Declare Function CreateFontIndirectW Lib "gdi32" (ByRef Font As Any) As LongPtr
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As LongPtr, ByVal Handle As LongPtr) As LongPtr
Private Declare Function DeleteObject Lib "gdi32" (ByVal Handle As LongPtr) As Long
Private Declare Function SetBkMode Lib "gdi32" (ByVal hDC As LongPtr, ByVal Mode As Long) As Long
Private Declare Function SetTextColor Lib "gdi32" (ByVal hDC As LongPtr, ByVal Color As Long) As Long
Private Declare Function FillRect Lib "user32" (ByVal hDC As LongPtr, ByRef Rect As Any, ByVal Brush As LongPtr) As Long
Private Declare Function DrawTextW Lib "user32" (ByVal hDC As LongPtr, ByVal Text As LongPtr, ByVal Size As Long, ByRef Rect As Any, ByVal Flags As Long) As Long
Private Declare Function GetMenuStringW Lib "user32" (ByVal hMenu As LongPtr, ByVal Item As Long, ByVal Text As LongPtr, ByVal Size As Long, ByVal Flags As Long) As Long
Private Declare Function GetMenuBarInfo Lib "user32" (ByVal hWnd As LongPtr, ByVal What As Long, ByVal Item As Long, ByRef Info As Any) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByRef Rect As Any) As Long
Private Declare Function GetWindowDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long

Private mBuild As Long
Private mMenuFont As LongPtr

' The number of the Windows version: 17763 is the first with dark windows.
Private Function BuildNumber() As Long
    Dim a As Long, b As Long
    If mBuild = 0 Then RtlGetNtVersionNumbers a, b, mBuild: mBuild = mBuild And &HFFFF&
    BuildNumber = mBuild
End Function

' The font that Windows uses for messages.
Public Sub FindFont(ByRef Face As String, ByRef Points As Single)
    Dim n(0 To 125) As Long, s As String
    Face = UI_FACE: Points = UI_POINTS
    n(0) = 504
    If SystemParametersInfoW(41, 504, VarPtr(n(0)), 0) = 0 Then Exit Sub        ' SPI_GETNONCLIENTMETRICS: lfMessageFont at 408, lfMenuFont at 224
    s = String$(32, 0)
    CopyMemory ByVal StrPtr(s), VarPtr(n(109)), 64
    s = Left$(s, InStr(s & vbNullChar, vbNullChar) - 1)
    If s = "" Or n(102) >= 0 Then Exit Sub
    Face = s
    Points = -n(102) * 72 * Screen.TwipsPerPixelY / 1440
    If mMenuFont <> 0 Then DeleteObject mMenuFont
    mMenuFont = CreateFontIndirectW(n(56))
End Sub

' The title bar of a window, and the menus of the program.
Public Sub DressFrame(ByVal hWnd As LongPtr)
    Dim yes As Long
    If BuildNumber() < 17763 Then Exit Sub
    yes = Abs(IsDark)
    On Error Resume Next                    ' (a Windows without one of them)
    SetPreferredAppMode IIf(IsDark, 2, 3)   ' ForceDark, ForceLight
    FlushMenuThemes
    RefreshImmersiveColorPolicyState        ' (for the system's own dialogs)
    AllowDarkModeForWindow hWnd, yes
    If DwmSetWindowAttribute(hWnd, 20, yes, 4) <> 0 Then DwmSetWindowAttribute hWnd, 19, yes, 4        ' DWMWA_USE_IMMERSIVE_DARK_MODE
    SetWindowPos hWnd, 0, 0, 0, 0, 0, &H37                                                             ' FRAMECHANGED, and nothing else
    If BuildNumber() < 22000 And IsWindowVisible(hWnd) <> 0 Then     ' Windows 10 leaves the title bar half in the old colours until it changes to active or back
        yes = Abs(GetActiveWindow() = hWnd)
        SendMessageW hWnd, 134, 1 - yes, 0  ' WM_NCACTIVATE
        SendMessageW hWnd, 134, yes, 0
    End If
    If mBar Then DrawMenuBar hWnd
End Sub

Private Sub DressWindow(ByVal hWnd As LongPtr, ByVal Name As String)
    Dim n(0 To 15) As Long, h As LongPtr
    If BuildNumber() < 17763 Or hWnd = 0 Then Exit Sub
    On Error Resume Next
    AllowDarkModeForWindow hWnd, 1
    SetWindowTheme hWnd, StrPtr(Name), 0
    If Name = "DarkMode_CFD" Then
        n(0) = 64                           ' COMBOBOXINFO: hwndList at 56
        If GetComboBoxInfo(hWnd, n(0)) <> 0 Then CopyMemory h, VarPtr(n(14)), 8: If h <> 0 Then AllowDarkModeForWindow h, 1: SetWindowTheme h, StrPtr("DarkMode_Explorer"), 0
    End If
End Sub

' A control of a form that is designed, whose program has the looks of old Windows.
Public Sub MakeClassic(ByVal hWnd As LongPtr)
    Dim h As LongPtr, none As String
    none = " "
    SetWindowTheme hWnd, StrPtr(none), StrPtr(none)
    h = GetWindow(hWnd, 5)                  ' GW_CHILD, GW_HWNDNEXT
    Do While h <> 0
        SetWindowTheme h, StrPtr(none), StrPtr(none)
        h = GetWindow(h, 2)
    Loop
End Sub

' Windows has no dark menu bar: it asks the window to draw it (messages 145 and 146) and the IDE does it in the dark theme.
Public Sub WatchBar(ByVal hWnd As LongPtr)
    If BuildNumber() < 17763 Or mBar Then Exit Sub
    mBar = SetWindowSubclass(hWnd, AddressOf BarProc, 1, 0) <> 0
End Sub

Private Function BarProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr, ByVal Id As LongPtr, ByVal Data As LongPtr) As LongPtr
    If IsDark Then
        Select Case Msg
        Case 145: DrawBar hWnd, L: Exit Function
        Case 146: DrawBarItem L: Exit Function
        Case 133, 134                       ' WM_NCPAINT, WM_NCACTIVATE: a white line stands under the bar
            BarProc = DefSubclassProc(hWnd, Msg, W, L)
            DrawBarLine hWnd
            Exit Function
        End Select
    End If
    BarProc = DefSubclassProc(hWnd, Msg, W, L)
End Function

Private Sub Paint(ByVal hDC As LongPtr, R() As Long, ByVal Color As Long)
    Dim b As LongPtr
    b = CreateSolidBrush(Color)
    FillRect hDC, R(0), b
    DeleteObject b
End Sub

' MENUBARINFO: the bar's rectangle on the screen at 4. False: there is none.
Private Function BarPlace(ByVal hWnd As LongPtr, R() As Long) As Boolean
    Dim n(0 To 11) As Long, o(0 To 3) As Long, k As Long
    n(0) = 48
    If GetMenuBarInfo(hWnd, -3, 0, n(0)) = 0 Then Exit Function
    GetWindowRect hWnd, o(0)
    For k = 0 To 3: R(k) = n(k + 1) - o(k And 1): Next
    BarPlace = True
End Function

Private Sub DrawBar(ByVal hWnd As LongPtr, ByVal At As LongPtr)
    Dim r(0 To 3) As Long, dc As LongPtr
    CopyMemory dc, At + 8, 8
    If BarPlace(hWnd, r) Then Paint dc, r, cFace
End Sub

Private Sub DrawBarLine(ByVal hWnd As LongPtr)
    Dim r(0 To 3) As Long, dc As LongPtr
    If Not BarPlace(hWnd, r) Then Exit Sub
    r(1) = r(3): r(3) = r(3) + 1
    dc = GetWindowDC(hWnd)
    Paint dc, r, cFace
    ReleaseDC hWnd, dc
End Sub

' At: a DRAWITEMSTRUCT, the menu at 64 and the number of the item at 88.
Private Sub DrawBarItem(ByVal At As LongPtr)
    Dim r(0 To 3) As Long, dc As LongPtr, menu As LongPtr, item As Long, state As Long, s As String, n As Long, old As LongPtr
    CopyMemory state, At + 16, 4
    CopyMemory dc, At + 32, 8
    CopyMemory r(0), At + 40, 16
    CopyMemory menu, At + 64, 8
    CopyMemory item, At + 88, 4
    s = String$(256, 0)
    n = GetMenuStringW(menu, item, StrPtr(s), 256, &H400)                       ' MF_BYPOSITION
    Paint dc, r, IIf((state And &H41) <> 0, cHover, cFace)                      ' ODS_SELECTED, ODS_HOTLIGHT
    If mMenuFont <> 0 Then old = SelectObject(dc, mMenuFont)
    SetBkMode dc, 1
    SetTextColor dc, IIf((state And 6) <> 0, cSoft, cInk)                       ' ODS_GRAYED, ODS_DISABLED
    DrawTextW dc, StrPtr(s), n, r(0), &H25 Or IIf((state And &H100) <> 0, &H100000, 0)      ' DT_CENTER, VCENTER, SINGLELINE; ODS_NOACCEL: DT_HIDEPREFIX
    If old <> 0 Then SelectObject dc, old
End Sub

#End If

' A dialog before it is filled and shown: the system's font (and all sizes with it, when the user has made that larger), and the dark theme.
Public Sub Dress(ByVal Box As Form, Optional ByVal AsMessage As Boolean)
    Dim c As Control, f As Double, dark As Boolean
    On Error Resume Next                    ' (controls without one of the properties)
    dark = IsDark And Not AsMessage
    f = UiPoints / UI_POINTS
    If f > 1.05 Then Box.Move Box.Left, Box.Top, Box.Width - Box.ScaleWidth + Box.ScaleWidth * f, Box.Height - Box.ScaleHeight + Box.ScaleHeight * f
    If dark Then Box.BackColor = cFace: Box.ForeColor = cInk
    If Not AsMessage Then DressFrame Box.hWnd
    For Each c In Box.Controls
        If TypeOf c Is TabRow Then
            If f > 1.05 Then c.Move c.Left * f, c.Top * f, c.Width * f, c.Height * f
            c.Draw
        Else
            c.Font.Name = UiFace
            c.Font.Size = UiPoints
            If f > 1.05 Then c.Move c.Left * f, c.Top * f, c.Width * f: c.Height = c.Height * f
            If dark Then DressDark c
        End If
    Next
End Sub

Private Sub DressDark(ByVal C As Control)
    On Error Resume Next
    If TypeOf C Is TextBox Then
        C.BackColor = cPaper: C.ForeColor = cInk
        DressWindow C.hWnd, IIf(C.MultiLine, "DarkMode_Explorer", "DarkMode_CFD")
    ElseIf TypeOf C Is ListBox Then
        C.BackColor = cPaper: C.ForeColor = cInk
        DressWindow C.hWnd, "DarkMode_Explorer"
    ElseIf TypeOf C Is ComboBox Then
        C.BackColor = cPaper: C.ForeColor = cInk
        DressWindow C.hWnd, "DarkMode_CFD"
    Else
        C.BackColor = cFace: C.ForeColor = cInk
        If Not TypeOf C Is Label Then DressWindow C.hWnd, "DarkMode_Explorer"
    End If
End Sub

Public Function InputBox(ByVal Prompt As String, ByVal Title As String, ByVal Default As String) As String
    Dim b As AskBox
    Set b = New AskBox
    InputBox = b.AskText(Prompt, Title, Default)
    Unload b
End Function

' The window that a question belongs to: the dialog that is open, else the main window.
Public Function Asker() As Form
    On Error Resume Next
    Set Asker = Screen.ActiveForm
    If Asker Is Nothing Then Set Asker = MainWindow
End Function
