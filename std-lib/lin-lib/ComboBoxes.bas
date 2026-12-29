Attribute VB_Name = "ComboBoxes"
' Windows' kind of window COMBOBOX (compiler/DESIGN.md "Forms on Linux"): the window procedures. ComboState.cls does the work.
Option Explicit

' The kinds of window that the parts are.
Public ComboEditClass As String
Public ComboListClass As String

Public Function ComboProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim s As ComboState
    If Msg = 129 Then                              ' WM_NCCREATE
        If ComboEditClass = "" Then ComboEditClass = "Edit"
        If ComboListClass = "" Then ComboListClass = "ComboLBox"
        Set s = New ComboState
        ObjAddRef ObjPtr(s)
        Win32.SetWindowLongPtrW hWnd, 0, ObjPtr(s)
        s.Start hWnd, L
        ComboProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
        Exit Function
    End If
    Set s = ComboAt(hWnd)
    If s Is Nothing Then ComboProc = Win32.DefWindowProcW(hWnd, Msg, W, L): Exit Function
    ComboProc = s.Message(Msg, W, L)
    If Msg = 130 Then                              ' WM_NCDESTROY
        Win32.SetWindowLongPtrW hWnd, 0, 0
        ObjRelease ObjPtr(s)
    End If
End Function

' The window procedure of the text part: some keys are for the list.
Public Function ComboEditProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    ComboEditProc = ComboAt(Win32.GetAncestor(hWnd, 1)).EditMessage(Msg, W, L)
End Function

Public Function GetComboBoxInfo(ByVal hWndCombo As LongPtr, ByVal Info As LongPtr) As Long
    GetComboBoxInfo = Win32.SendMessageW(hWndCombo, &H164, 0, Info)        ' CB_GETCOMBOBOXINFO
End Function

Private Function ComboAt(ByVal hWnd As LongLong) As ComboState
    Dim s As ComboState, address As LongLong
    address = Win32.GetWindowLongPtrW(hWnd, 0)
    If address = 0 Then Exit Function
    MemLongLong(VarPtr(s)) = address               ' borrowed
    Set ComboAt = s
    MemLongLong(VarPtr(s)) = 0
End Function
