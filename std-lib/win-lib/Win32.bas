Attribute VB_Name = "Win32"
' The part of the Windows API that forms and controls are written against (compiler/DESIGN.md "Forms"). Only std-lib sees these
' names (Internal= in WinLib.ube), always as Win32.Name. On Windows they are Windows' own; lin-lib's module of the same name has
' procedures that do the same over X11.
Option Explicit

Public Declare Function RegisterClassExW Lib "user32" (ByVal lpwcx As LongPtr) As Integer
Public Declare Function CreateWindowExW Lib "user32" (ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, _
    ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As LongPtr, _
    ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Public Declare Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare Function DefWindowProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Public Declare Function CallWindowProcW Lib "user32" (ByVal lpPrevWndFunc As LongPtr, ByVal hWnd As LongPtr, ByVal Msg As Long, _
    ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Public Declare Function SetWindowLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
Public Declare Function GetWindowLongPtrW Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
Public Declare Function SetPropW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal hData As LongPtr) As Long
Public Declare Function GetPropW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As LongPtr
Public Declare Function RemovePropW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As LongPtr
Public Declare Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Public Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, _
    ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
Public Declare Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByVal lpRect As LongPtr) As Long
Public Declare Function GetClientRect Lib "user32" (ByVal hWnd As LongPtr, ByVal lpRect As LongPtr) As Long
Public Declare Function AdjustWindowRectEx Lib "user32" (ByVal lpRect As LongPtr, ByVal dwStyle As Long, ByVal bMenu As Long, ByVal dwExStyle As Long) As Long
Public Declare Function SetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As Long
Public Declare Function GetWindowTextLengthW Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare Function GetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal nMaxCount As Long) As Long
Public Declare Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Public Declare Function PostMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
Public Declare Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpClassName As LongPtr, ByVal nMaxCount As Long) As Long
Private Declare Function EndDialog Lib "user32" (ByVal hDlg As LongPtr, ByVal nResult As LongPtr) As Long
Public Declare Function GetObjectW Lib "gdi32" (ByVal h As LongPtr, ByVal c As Long, ByVal pv As LongPtr) As Long
Public Declare Function ImmGetContext Lib "imm32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare Function ImmReleaseContext Lib "imm32" (ByVal hWnd As LongPtr, ByVal hIMC As LongPtr) As Long
Public Declare Function ImmGetCompositionStringW Lib "imm32" (ByVal hIMC As LongPtr, ByVal dwIndex As Long, ByVal lpBuf As LongPtr, ByVal dwBufLen As Long) As Long
Public Declare Function ImmSetCompositionWindow Lib "imm32" (ByVal hIMC As LongPtr, ByVal lpCompForm As LongPtr) As Long
Public Declare Function ImmSetCompositionFontW Lib "imm32" (ByVal hIMC As LongPtr, ByVal lplf As LongPtr) As Long
Public Declare Function GetGestureInfo Lib "user32" (ByVal hGestureInfo As LongPtr, ByVal pGestureInfo As LongPtr) As Long
Public Declare Function CloseGestureInfoHandle Lib "user32" (ByVal hGestureInfo As LongPtr) As Long
Public Declare Function SetGestureConfig Lib "user32" (ByVal hWnd As LongPtr, ByVal dwReserved As Long, ByVal cIDs As Long, _
    ByVal pGestureConfig As LongPtr, ByVal cbSize As Long) As Long
Private Declare Function GetPointerType Lib "user32" (ByVal pointerId As Long, ByVal pointerType As LongPtr) As Long
Private Declare Function GetPointerTouchInfo Lib "user32" (ByVal pointerId As Long, ByVal touchInfo As LongPtr) As Long
Private Declare Function GetPointerPenInfo Lib "user32" (ByVal pointerId As Long, ByVal penInfo As LongPtr) As Long
Public Declare Function PeekMessageW Lib "user32" (ByVal lpMsg As LongPtr, ByVal hWnd As LongPtr, ByVal wMsgFilterMin As Long, _
    ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Public Declare Function WaitMessage Lib "user32" () As Long
Public Declare Sub PostQuitMessage Lib "user32" (ByVal nExitCode As Long)
Public Declare Function MsgWaitForMultipleObjects Lib "user32" (ByVal nCount As Long, ByVal pHandles As LongPtr, ByVal bWaitAll As Long, _
    ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long) As Long
Public Declare Function TranslateMessage Lib "user32" (ByVal lpMsg As LongPtr) As Long
Public Declare Function DispatchMessageW Lib "user32" (ByVal lpMsg As LongPtr) As LongPtr
Public Declare Function SetFocus Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare Function GetFocus Lib "user32" () As LongPtr
Public Declare Function GetActiveWindow Lib "user32" () As LongPtr
Public Declare Function SetActiveWindow Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare Function EnableWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal bEnable As Long) As Long
Public Declare Function IsWindowEnabled Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare Function DefFrameProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndMDIClient As LongPtr, ByVal uMsg As Long, _
    ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Public Declare Function DefMDIChildProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Public Declare Function TranslateMDISysAccel Lib "user32" (ByVal hWndClient As LongPtr, ByVal lpMsg As LongPtr) As Long
Public Declare Function PrintWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr, ByVal nFlags As Long) As Long
Public Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare Function IsIconic Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare Function IsZoomed Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare Function InvalidateRect Lib "user32" (ByVal hWnd As LongPtr, ByVal lpRect As LongPtr, ByVal bErase As Long) As Long
Public Declare Function RedrawWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal lprcUpdate As LongPtr, ByVal hrgnUpdate As LongPtr, ByVal flags As Long) As Long
Public Declare Function GetWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal uCmd As Long) As LongPtr
Public Declare Function SetWindowRgn Lib "user32" (ByVal hWnd As LongPtr, ByVal hRgn As LongPtr, ByVal bRedraw As Long) As Long
Public Declare Function RegisterWindowMessageW Lib "user32" (ByVal lpString As LongPtr) As Long
Public Declare Function CreateRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long) As LongPtr
Public Declare Function CombineRgn Lib "gdi32" (ByVal hrgnDst As LongPtr, ByVal hrgnSrc1 As LongPtr, ByVal hrgnSrc2 As LongPtr, ByVal iMode As Long) As Long
Public Declare Function SelectClipRgn Lib "gdi32" (ByVal hdc As LongPtr, ByVal hrgn As LongPtr) As Long
Public Declare Function UpdateWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare Function GetUpdateRect Lib "user32" (ByVal hWnd As LongPtr, ByVal lpRect As LongPtr, ByVal bErase As Long) As Long
Public Declare Function GetParent Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare Function BeginPaint Lib "user32" (ByVal hWnd As LongPtr, ByVal lpPaint As LongPtr) As LongPtr
Public Declare Function EndPaint Lib "user32" (ByVal hWnd As LongPtr, ByVal lpPaint As LongPtr) As Long
Public Declare Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
Public Declare Function FillRect Lib "user32" (ByVal hDC As LongPtr, ByVal lprc As LongPtr, ByVal hbr As LongPtr) As Long
Public Declare Function DrawEdge Lib "user32" (ByVal hDC As LongPtr, ByVal qrc As LongPtr, ByVal edge As Long, ByVal grfFlags As Long) As Long
Public Declare Function DrawFrameControl Lib "user32" (ByVal hDC As LongPtr, ByVal lprc As LongPtr, ByVal uType As Long, ByVal uState As Long) As Long
Public Declare Function FrameRect Lib "user32" (ByVal hDC As LongPtr, ByVal lprc As LongPtr, ByVal hbr As LongPtr) As Long
Public Declare Function DrawTextW Lib "user32" (ByVal hDC As LongPtr, ByVal lpchText As LongPtr, ByVal cchText As Long, ByVal lprc As LongPtr, _
    ByVal format As Long) As Long
Public Declare Function DrawFocusRect Lib "user32" (ByVal hDC As LongPtr, ByVal lprc As LongPtr) As Long
Public Declare Function CreateMenu Lib "user32" () As LongPtr
Public Declare Function CreatePopupMenu Lib "user32" () As LongPtr
Public Declare Function DestroyMenu Lib "user32" (ByVal hMenu As LongPtr) As Long
Public Declare Function GetMenu Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare Function GetSubMenu Lib "user32" (ByVal hMenu As LongPtr, ByVal nPos As Long) As LongPtr
Public Declare Function SetMenu Lib "user32" (ByVal hWnd As LongPtr, ByVal hMenu As LongPtr) As Long
Public Declare Function DrawMenuBar Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare Function GetMenuItemCount Lib "user32" (ByVal hMenu As LongPtr) As Long
Public Declare Function RemoveMenu Lib "user32" (ByVal hMenu As LongPtr, ByVal uPosition As Long, ByVal uFlags As Long) As Long
Public Declare Function InsertMenuItemW Lib "user32" (ByVal hMenu As LongPtr, ByVal item As Long, ByVal fByPosition As Long, ByVal lpmi As LongPtr) As Long
Public Declare Function SetMenuItemInfoW Lib "user32" (ByVal hMenu As LongPtr, ByVal item As Long, ByVal fByPosition As Long, ByVal lpmi As LongPtr) As Long
Public Declare Function SetMenuDefaultItem Lib "user32" (ByVal hMenu As LongPtr, ByVal uItem As Long, ByVal fByPos As Long) As Long
Public Declare Function TrackPopupMenu Lib "user32" (ByVal hMenu As LongPtr, ByVal uFlags As Long, ByVal X As Long, ByVal Y As Long, _
    ByVal nReserved As Long, ByVal hWnd As LongPtr, ByVal prcRect As LongPtr) As Long
Public Declare Function GetSysColor Lib "user32" (ByVal nIndex As Long) As Long
Public Declare Function GetSysColorBrush Lib "user32" (ByVal nIndex As Long) As LongPtr
Public Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Public Declare Function SystemParametersInfoW Lib "user32" (ByVal uiAction As Long, ByVal uiParam As Long, ByVal pvParam As LongPtr, ByVal fWinIni As Long) As Long
Public Declare Function SetProcessDPIAware Lib "user32" () As Long
Public Declare Function LoadCursorW Lib "user32" (ByVal hInstance As LongPtr, ByVal lpCursorName As LongPtr) As LongPtr
Public Declare Function SetCursor Lib "user32" (ByVal hCursor As LongPtr) As LongPtr
Public Declare Function LoadImageW Lib "user32" (ByVal hInst As LongPtr, ByVal name As LongPtr, ByVal uType As Long, ByVal cx As Long, ByVal cy As Long, ByVal fuLoad As Long) As LongPtr
Public Declare Function LoadIconW Lib "user32" (ByVal hInstance As LongPtr, ByVal lpIconName As LongPtr) As LongPtr
Public Declare Function GetCursorPos Lib "user32" (ByVal lpPoint As LongPtr) As Long
Public Declare Function ClientToScreen Lib "user32" (ByVal hWnd As LongPtr, ByVal lpPoint As LongPtr) As Long
Public Declare Function ScreenToClient Lib "user32" (ByVal hWnd As LongPtr, ByVal lpPoint As LongPtr) As Long
Public Declare Function WindowFromPoint Lib "user32" (ByVal Point As LongLong) As LongPtr
Public Declare Function SetCapture Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
Public Declare Function ReleaseCapture Lib "user32" () As Long
Public Declare Function GetCapture Lib "user32" () As LongPtr
Public Declare Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Public Declare Function SetLayeredWindowAttributes Lib "user32" (ByVal hWnd As LongPtr, ByVal crKey As Long, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
Public Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Public Declare Function CreateAcceleratorTableW Lib "user32" (ByVal paccel As LongPtr, ByVal cAccel As Long) As LongPtr
Public Declare Function CopyAcceleratorTableW Lib "user32" (ByVal hAccelSrc As LongPtr, ByVal lpAccelDst As LongPtr, ByVal cAccelEntries As Long) As Long
Public Declare Function DestroyAcceleratorTable Lib "user32" (ByVal hAccel As LongPtr) As Long
Public Declare Function MapVirtualKeyW Lib "user32" (ByVal uCode As Long, ByVal uMapType As Long) As Long
Public Declare Function MessageBeep Lib "user32" (ByVal uType As Long) As Long
Public Declare Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Public Declare Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal uIDEvent As LongPtr) As Long
Public Declare Function SetScrollInfo Lib "user32" (ByVal hWnd As LongPtr, ByVal nBar As Long, ByVal lpsi As LongPtr, ByVal redraw As Long) As Long
Public Declare Function GetScrollInfo Lib "user32" (ByVal hWnd As LongPtr, ByVal nBar As Long, ByVal lpsi As LongPtr) As Long
Public Declare Function TrackMouseEvent Lib "user32" (ByVal lpEventTrack As LongPtr) As Long
Public Declare Function GetComboBoxInfo Lib "user32" (ByVal hwndCombo As LongPtr, ByVal pcbi As LongPtr) As Long
Public Declare Function GetMessageTime Lib "user32" () As Long
Public Declare Function InSendMessage Lib "user32" () As Long
Public Declare Sub InitCommonControls Lib "comctl32" ()
Public Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function EnumThreadWindows Lib "user32" (ByVal dwThreadId As Long, ByVal lpfn As LongPtr, ByVal lParam As LongPtr) As Long

Public Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal index As Long) As Long
Public Declare Function CreateSolidBrush Lib "gdi32" (ByVal color As Long) As LongPtr
Public Declare Function DeleteObject Lib "gdi32" (ByVal ho As LongPtr) As Long
Public Declare Function SelectObject Lib "gdi32" (ByVal hDC As LongPtr, ByVal h As LongPtr) As LongPtr
Public Declare Function SetTextColor Lib "gdi32" (ByVal hDC As LongPtr, ByVal color As Long) As Long
Public Declare Function SetBkColor Lib "gdi32" (ByVal hDC As LongPtr, ByVal color As Long) As Long
Public Declare Function SetBkMode Lib "gdi32" (ByVal hDC As LongPtr, ByVal mode As Long) As Long
Public Declare Function GetStockObject Lib "gdi32" (ByVal i As Long) As LongPtr
Public Declare Function CreatePen Lib "gdi32" (ByVal iStyle As Long, ByVal cWidth As Long, ByVal color As Long) As LongPtr
Public Declare Function CreateBitmap Lib "gdi32" (ByVal nWidth As Long, ByVal nHeight As Long, ByVal nPlanes As Long, ByVal nBitCount As Long, _
    ByVal lpBits As LongPtr) As LongPtr
Public Declare Function CreatePatternBrush Lib "gdi32" (ByVal hbm As LongPtr) As LongPtr
Public Declare Function CreateHatchBrush Lib "gdi32" (ByVal iHatch As Long, ByVal color As Long) As LongPtr
Public Declare Function SetROP2 Lib "gdi32" (ByVal hDC As LongPtr, ByVal rop2 As Long) As Long
Public Declare Function MoveToEx Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lppt As LongPtr) As Long
Public Declare Function LineTo Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Public Declare Function Rectangle Lib "gdi32" (ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long) As Long
Public Declare Function RoundRect Lib "gdi32" (ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long, _
    ByVal width As Long, ByVal height As Long) As Long
Public Declare Function Ellipse Lib "gdi32" (ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long) As Long
Public Declare Function Arc Lib "gdi32" (ByVal hDC As LongPtr, ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, _
    ByVal x3 As Long, ByVal y3 As Long, ByVal x4 As Long, ByVal y4 As Long) As Long
Public Declare Function Pie Lib "gdi32" (ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long, _
    ByVal xr1 As Long, ByVal yr1 As Long, ByVal xr2 As Long, ByVal yr2 As Long) As Long
Public Declare Function GetPixel Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long) As Long
Public Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As LongPtr) As LongPtr
Public Declare Function DeleteDC Lib "gdi32" (ByVal hDC As LongPtr) As Long
Public Declare Function LPtoDP Lib "gdi32" (ByVal hDC As LongPtr, ByVal lppt As LongPtr, ByVal c As Long) As Long
Public Declare Function GetAncestor Lib "user32" (ByVal hWnd As LongPtr, ByVal gaFlags As Long) As LongPtr
Public Declare Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hWnd As LongPtr, ByVal dwAttribute As Long, ByVal pvAttribute As LongPtr, ByVal cbAttribute As Long) As Long
Public Declare Function SaveDC Lib "gdi32" (ByVal hDC As LongPtr) As Long
Public Declare Function RestoreDC Lib "gdi32" (ByVal hDC As LongPtr, ByVal nSavedDC As Long) As Long
Public Declare Function CreateDIBSection Lib "gdi32" (ByVal hDC As LongPtr, ByVal pbmi As LongPtr, ByVal usage As Long, ByVal ppvBits As LongPtr, _
    ByVal hSection As LongPtr, ByVal offset As Long) As LongPtr
Public Declare Function BitBlt Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, _
    ByVal hdcSrc As LongPtr, ByVal x1 As Long, ByVal y1 As Long, ByVal rop As Long) As Long
Public Declare Function StretchBlt Lib "gdi32" (ByVal hdcDest As LongPtr, ByVal xDest As Long, ByVal yDest As Long, ByVal wDest As Long, _
    ByVal hDest As Long, ByVal hdcSrc As LongPtr, ByVal xSrc As Long, ByVal ySrc As Long, ByVal wSrc As Long, ByVal hSrc As Long, ByVal rop As Long) As Long
Public Declare Function SetStretchBltMode Lib "gdi32" (ByVal hDC As LongPtr, ByVal mode As Long) As Long
Public Declare Function GdiAlphaBlend Lib "gdi32" (ByVal hdcDest As LongPtr, ByVal xoriginDest As Long, ByVal yoriginDest As Long, ByVal wDest As Long, _
    ByVal hDest As Long, ByVal hdcSrc As LongPtr, ByVal xoriginSrc As Long, ByVal yoriginSrc As Long, ByVal wSrc As Long, ByVal hSrc As Long, ByVal ftn As Long) As Long
Public Declare Function GdiFlush Lib "gdi32" () As Long
Public Declare Function IntersectClipRect Lib "gdi32" (ByVal hDC As LongPtr, ByVal left As Long, ByVal top As Long, ByVal right As Long, ByVal bottom As Long) As Long
Public Declare Function SetMapMode Lib "gdi32" (ByVal hDC As LongPtr, ByVal iMode As Long) As Long
Public Declare Function SetViewportOrgEx Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lppt As LongPtr) As Long
Public Declare Function SetViewportExtEx Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpsz As LongPtr) As Long
Public Declare Function SetMetaFileBitsEx Lib "gdi32" (ByVal cbBuffer As Long, ByVal lpData As LongPtr) As LongPtr
Public Declare Function PlayMetaFile Lib "gdi32" (ByVal hDC As LongPtr, ByVal hmf As LongPtr) As Long
Public Declare Function DeleteMetaFile Lib "gdi32" (ByVal hmf As LongPtr) As Long
Public Declare Function SetEnhMetaFileBits Lib "gdi32" (ByVal nSize As Long, ByVal pb As LongPtr) As LongPtr
Public Declare Function PlayEnhMetaFile Lib "gdi32" (ByVal hDC As LongPtr, ByVal hmf As LongPtr, ByVal lprect As LongPtr) As Long
Public Declare Function DeleteEnhMetaFile Lib "gdi32" (ByVal hmf As LongPtr) As Long
Public Declare Function CreateIconFromResourceEx Lib "user32" (ByVal presbits As LongPtr, ByVal dwResSize As Long, ByVal fIcon As Long, ByVal dwVer As Long, _
    ByVal cxDesired As Long, ByVal cyDesired As Long, ByVal Flags As Long) As LongPtr
Public Declare Function DestroyIcon Lib "user32" (ByVal hIcon As LongPtr) As Long
Public Declare Function DrawIconEx Lib "user32" (ByVal hDC As LongPtr, ByVal xLeft As Long, ByVal yTop As Long, ByVal hIcon As LongPtr, ByVal cxWidth As Long, _
    ByVal cyWidth As Long, ByVal istepIfAniCur As Long, ByVal hbrFlickerFreeDraw As LongPtr, ByVal diFlags As Long) As Long
Public Declare Function SetParent Lib "user32" (ByVal hWndChild As LongPtr, ByVal hWndNewParent As LongPtr) As LongPtr
Public Declare Function IsChild Lib "user32" (ByVal hWndParent As LongPtr, ByVal hWnd As LongPtr) As Long
Public Declare Function TextOutW Lib "gdi32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpString As LongPtr, ByVal c As Long) As Long
Public Declare Function GetTextExtentPoint32W Lib "gdi32" (ByVal hDC As LongPtr, ByVal lpString As LongPtr, ByVal c As Long, ByVal psizl As LongPtr) As Long
Public Declare Function TabbedTextOutW Lib "user32" (ByVal hDC As LongPtr, ByVal x As Long, ByVal y As Long, ByVal lpString As LongPtr, _
    ByVal chCount As Long, ByVal nTabPositions As Long, ByVal lpnTabStopPositions As LongPtr, ByVal nTabOrigin As Long) As Long
Public Declare Function GetTabbedTextExtentW Lib "user32" (ByVal hDC As LongPtr, ByVal lpString As LongPtr, ByVal chCount As Long, _
    ByVal nTabPositions As Long, ByVal lpnTabStopPositions As LongPtr) As Long
Public Declare Function CreateFontW Lib "gdi32" (ByVal cHeight As Long, ByVal cWidth As Long, ByVal cEscapement As Long, ByVal cOrientation As Long, _
    ByVal cWeight As Long, ByVal bItalic As Long, ByVal bUnderline As Long, ByVal bStrikeOut As Long, ByVal iCharSet As Long, _
    ByVal iOutPrecision As Long, ByVal iClipPrecision As Long, ByVal iQuality As Long, ByVal iPitchAndFamily As Long, _
    ByVal pszFaceName As LongPtr) As LongPtr
Public Declare Function GetTextMetricsW Lib "gdi32" (ByVal hDC As LongPtr, ByVal lptm As LongPtr) As Long
Public Declare Function GetTextFaceW Lib "gdi32" (ByVal hDC As LongPtr, ByVal c As Long, ByVal lpName As LongPtr) As Long

' ---------------------------------------------------------------- the names of Windows' own kinds of window

Public Function ButtonClass() As String
    ButtonClass = "BUTTON"
End Function

Public Function EditClass() As String
    EditClass = "EDIT"
End Function

Public Function ListClass() As String
    ListClass = "LISTBOX"
End Function

Public Function ComboClass() As String
    ComboClass = "COMBOBOX"
End Function

Public Function ScrollClass() As String
    ScrollClass = "SCROLLBAR"
End Function

Public Function StaticClass() As String
    StaticClass = "STATIC"
End Function

Public Function MdiClass() As String
    MdiClass = "MDICLIENT"
End Function

Public Function TipClass() As String
    InitCommonControls
    TipClass = "tooltips_class32"
End Function

' A pointer of WM_POINTER...: a finger or a pen? Force: how hard it presses, 0 to 1; 0 when that is not known.
' An input method's text in the making (8), or the one that came of it (&H800).
Public Function CompositionPart(ByVal What As Long) As String
    Dim c As LongPtr, h As LongPtr, n As Long
    h = GetFocus()
    c = ImmGetContext(h)
    If c = 0 Then Exit Function
    n = ImmGetCompositionStringW(c, What, 0, 0)
    If n > 1 Then
        CompositionPart = Space$(n \ 2)
        ImmGetCompositionStringW c, What, StrPtr(CompositionPart), n
    End If
    ImmReleaseContext h, c
End Function

' How many of its characters are before the caret.
Public Function CompositionCursor() As Long
    Dim c As LongPtr, h As LongPtr
    h = GetFocus()
    c = ImmGetContext(h)
    If c = 0 Then Exit Function
    CompositionCursor = ImmGetCompositionStringW(c, 128, 0, 0) And 65535
    ImmReleaseContext h, c
End Function

' Where the text is shown in the window that has the focus.
Public Sub CompositionAt(ByVal X As Long, ByVal Y As Long, ByVal Font As LongPtr)
    Dim c As LongPtr, h As LongPtr, f(0 To 6) As Long, l(0 To 22) As Long
    h = GetFocus()
    c = ImmGetContext(h)
    If c = 0 Then Exit Sub
    f(0) = 2: f(1) = X: f(2) = Y                         ' COMPOSITIONFORM: CFS_POINT
    ImmSetCompositionWindow c, VarPtr(f(0))
    If GetObjectW(Font, 92, VarPtr(l(0))) <> 0 Then ImmSetCompositionFontW c, VarPtr(l(0))
    ImmReleaseContext h, c
End Sub

Public Function PointerIsTouch(ByVal Id As Long, ByRef IsPen As Boolean, ByRef Force As Single) As Boolean
    Dim kind As Long, i(0 To 17) As LongLong
    If GetPointerType(Id, VarPtr(kind)) = 0 Then Exit Function
    If kind = 3 Then                                     ' PT_PEN: POINTER_PEN_INFO
        IsPen = True: PointerIsTouch = True
        If GetPointerPenInfo(Id, VarPtr(i(0))) <> 0 Then If (MemLong(VarPtr(i(0)) + 100) And 1) <> 0 Then Force = MemLong(VarPtr(i(0)) + 104) / 1024
    ElseIf kind = 2 Then                                 ' PT_TOUCH: POINTER_TOUCH_INFO
        PointerIsTouch = True
        If GetPointerTouchInfo(Id, VarPtr(i(0))) <> 0 Then If (MemLong(VarPtr(i(0)) + 100) And 4) <> 0 Then Force = MemLong(VarPtr(i(0)) + 140) / 1024
    End If
End Function

' The program ends. 0: the windows of this thread hear it, as Windows tells them, and its boxes close.
Public Sub EndWindows(ByVal What As LongLong)
    Dim rc As Long
    If What = 0 Then rc = EnumThreadWindows(GetCurrentThreadId(), AddressOf EndWindow, 0)
End Sub

Private Function EndWindow(ByVal hWnd As LongPtr, ByVal A As LongPtr) As Long
    Dim r As LongPtr, c(0 To 7) As Integer
    EndWindow = 1
    r = SendMessageW(hWnd, 22, 1, 1)                     ' WM_ENDSESSION, ENDSESSION_CLOSEAPP
    ' (a box closes with its owner, but one whose owner is a window of GTK's thread does not)
    If GetClassNameW(hWnd, VarPtr(c(0)), 8) = 6 Then If MemLongLong(VarPtr(c(0))) = &H37003200330023^ And c(4) = 55 Then r = EndDialog(hWnd, 0)          ' #32770
End Function
