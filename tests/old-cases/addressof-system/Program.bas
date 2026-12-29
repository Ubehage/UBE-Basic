'AddressOf (T42): callbacks from Windows itself. EnumWindows calls back for each window until the callback gives
'0 (VB6, measured 2026-12-18: 5 calls); a window procedure set in a record (WNDCLASSW) gets its messages from
'CreateWindowExW and SendMessageW (a message-only window: never shown) and from CallWindowProcW; SetTimer's
'procedure is called through a message loop (DispatchMessageW).
Option Explicit

Private Type WNDCLASSW
  Style As Long
  WndProc As LongPtr
  ClassExtra As Long
  WndExtra As Long
  Instance As LongPtr
  Icon As LongPtr
  Cursor As LongPtr
  Background As LongPtr
  MenuName As LongPtr
  ClassName As LongPtr
End Type

Private Type MSG
  Window As LongPtr
  Message As Long
  WParam As LongPtr
  LParam As LongPtr
  Time As Long
  X As Long
  Y As Long
  Extra As Long
End Type

Private Declare Function EnumWindows Lib "user32" (ByVal Proc As LongPtr, ByVal Param As LongPtr) As Long
Private Declare Function RegisterClassW Lib "user32" (ByRef Class As WNDCLASSW) As Integer
Private Declare Function UnregisterClassW Lib "user32" (ByVal ClassName As LongPtr, ByVal Instance As LongPtr) As Long
Private Declare Function CreateWindowExW Lib "user32" (ByVal ExStyle As Long, ByVal ClassName As LongPtr, ByVal WindowName As LongPtr, ByVal Style As Long, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Parent As LongPtr, ByVal Menu As LongPtr, ByVal Instance As LongPtr, ByVal Param As LongPtr) As LongPtr
Private Declare Function DestroyWindow Lib "user32" (ByVal Window As LongPtr) As Long
Private Declare Function DefWindowProcW Lib "user32" (ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
Private Declare Function SendMessageW Lib "user32" (ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
Private Declare Function CallWindowProcW Lib "user32" (ByVal Proc As LongPtr, ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
Private Declare Function SetTimer Lib "user32" (ByVal Window As LongPtr, ByVal Id As LongPtr, ByVal Elapse As Long, ByVal Proc As LongPtr) As LongPtr
Private Declare Function KillTimer Lib "user32" (ByVal Window As LongPtr, ByVal Id As LongPtr) As Long
Private Declare Function GetMessageW Lib "user32" (ByRef Message As MSG, ByVal Window As LongPtr, ByVal First As Long, ByVal Last As Long) As Long
Private Declare Function DispatchMessageW Lib "user32" (ByRef Message As MSG) As LongPtr
Private Declare Function GetModuleHandleW Lib "kernel32" (ByVal Name As LongPtr) As LongPtr

Private Const WM_CREATE As Long = 1
Private Const WM_USER As Long = &H400
Private Const HWND_MESSAGE As LongPtr = -3

Private Calls As Long
Private Seen As LongPtr
Private Created As Long
Private Ticks As Long

Private Function EachWindow(ByVal Window As LongPtr, ByVal Param As LongPtr) As Long
  Calls = Calls + 1
  Seen = Param
  If Calls < 5 Then EachWindow = 1
End Function

Private Function WindowProcedure(ByVal Window As LongPtr, ByVal Message As Long, ByVal WParam As LongPtr, ByVal LParam As LongPtr) As LongPtr
  If Message = WM_CREATE Then Created = Created + 1
  If Message = (WM_USER + 1) Then
    WindowProcedure = WParam * LParam
  Else
    WindowProcedure = DefWindowProcW(Window, Message, WParam, LParam)
  End If
End Function

Private Sub Tick(ByVal Window As LongPtr, ByVal Message As Long, ByVal Id As LongPtr, ByVal Stamp As Long)
  Ticks = Ticks + 1
End Sub

Private Function YesNo(ByVal B As Boolean) As String
  If B Then YesNo = "yes" Else YesNo = "no"
End Function

Function Main() As Long
  Dim Result As Long
  Dim Class As WNDCLASSW
  Dim ClassName As String
  Dim Window As LongPtr
  Dim TimerId As LongPtr
  Dim Message As MSG
  Console.Show
  Result = EnumWindows(AddressOf EachWindow, 77)
  Console.WriteLine "enum " & Calls & " " & Seen & " " & Result
  ClassName = "UBE AddressOf test"
  Class.WndProc = AddressOf WindowProcedure
  Class.Instance = GetModuleHandleW(0)
  Class.ClassName = StrPtr(ClassName)
  Console.WriteLine "class " & YesNo(RegisterClassW(Class) <> 0)
  Window = CreateWindowExW(0, StrPtr(ClassName), 0, 0, 0, 0, 0, 0, HWND_MESSAGE, 0, Class.Instance, 0)
  Console.WriteLine "window " & YesNo(Window <> 0) & " " & Created & " " & SendMessageW(Window, WM_USER + 1, 6, 7)
  Console.WriteLine "direct " & CallWindowProcW(AddressOf WindowProcedure, Window, WM_USER + 1, 3, 4)
  Console.WriteLine "destroyed " & YesNo(DestroyWindow(Window) <> 0) & " " & YesNo(UnregisterClassW(StrPtr(ClassName), Class.Instance) <> 0)
  TimerId = SetTimer(0, 0, 10, AddressOf Tick)
  Do While (Ticks < 3)
    If GetMessageW(Message, 0, 0, 0) <= 0 Then Exit Do
    Call DispatchMessageW(Message)
  Loop
  Console.WriteLine "timer " & YesNo(TimerId <> 0) & " " & Ticks & " " & YesNo(KillTimer(0, TimerId) <> 0) & " " & Err.Number
End Function
