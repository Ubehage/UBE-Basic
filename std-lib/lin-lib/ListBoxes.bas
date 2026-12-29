Attribute VB_Name = "ListBoxes"
' Windows' kinds of window LISTBOX and COMBOLBOX (compiler/DESIGN.md "Forms on Linux"): the window procedure. ListState.cls does the work.
Option Explicit

Public Function ListProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim s As ListState
    If Msg = 129 Then                              ' WM_NCCREATE
        Set s = New ListState
        ObjAddRef ObjPtr(s)
        Win32.SetWindowLongPtrW hWnd, 0, ObjPtr(s)
        s.Start hWnd, L
    Else
        Set s = ListAt(Win32.GetWindowLongPtrW(hWnd, 0))
    End If
    If s Is Nothing Then ListProc = Win32.DefWindowProcW(hWnd, Msg, W, L): Exit Function
    ListProc = s.Message(Msg, W, L)
    If Msg = 130 Then                              ' WM_NCDESTROY
        Win32.SetWindowLongPtrW hWnd, 0, 0
        ObjRelease ObjPtr(s)
    End If
End Function

Public Function ListAt(ByVal Address As LongLong) As ListState
    Dim s As ListState
    If Address = 0 Then Exit Function
    MemLongLong(VarPtr(s)) = Address               ' borrowed
    Set ListAt = s
    MemLongLong(VarPtr(s)) = 0
End Function
