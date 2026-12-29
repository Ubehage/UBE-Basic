Attribute VB_Name = "FormTest"
' SysInfo on a form, in a control array, on an MDI form, made while the program runs. No window is shown.
Option Explicit
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
Private Declare Function FindWindowExW Lib "user32" (ByVal Parent As LongPtr, ByVal After As LongPtr, ByVal Class As LongPtr, ByVal Name As LongPtr) As LongPtr
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByVal Process As LongPtr) As Long
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private mNotes As String
Private mBad As Long, mGood As Long

Public Sub Note(ByVal Text As String)
    mNotes = mNotes & Text & "; "
End Sub

Private Function Hidden() As LongPtr
    Dim c As String
    c = "UBE.SysInfo"
    Do
        Hidden = FindWindowExW(0, Hidden, StrPtr(c), 0)
        If Hidden = 0 Then Exit Function
    Loop Until GetWindowThreadProcessId(Hidden, 0) = GetCurrentThreadId()
End Function

Private Sub Expect(ByVal What As String, ByVal Wanted As String)
    If mNotes = Wanted Then mGood = mGood + 1 Else mBad = mBad + 1
    Console.WriteLine IIf(mNotes = Wanted, "ok   ", "BAD  ") & What & ": " & mNotes & IIf(mNotes = Wanted, "", " wanted " & Wanted)
    mNotes = ""
End Sub

Sub Main()
    Dim c As Control, o As Object, r As LongPtr, d(0 To 31) As Long, n() As Byte, i As Long
    Console.Show
    Load InfoForm
    Expect "loaded", "Load; "
    r = SendMessageW(Hidden(), 30, 0, 0)
    Expect "time", "One; Many0; Many3; "
    Note InfoForm.One.Name & " " & InfoForm.One.Tag & " " & InfoForm.One.Parent.Name & " " & TypeName(InfoForm.One.Object) & " " & InfoForm.Many(3).Index & " " & InfoForm.Many.Count
    Expect "members", "One first InfoForm SysInfo 3 2; "
    For Each c In InfoForm.Controls
        Note c.Name & " " & TypeName(c) & " " & (TypeOf c Is SysInfoLib.SysInfo)
    Next
    Expect "Controls", "One SysInfo True; Many SysInfo True; Many SysInfo True; "
    d(0) = 40: d(1) = 2: d(3) = 32: d(4) = 1
    r = SendMessageW(Hidden(), 537, 32768, VarPtr(d(0)))
    Expect "VB6's own handler", "DeviceArrival 2 32  1; "
    n = StrConv("Abc" & vbNullChar & "xyz", vbFromUnicode)
    d(3) = n(0) + n(1) * 256& + n(2) * 65536: d(4) = 7: d(1) = 0
    r = SendMessageW(Hidden(), 537, 65535, VarPtr(d(0)))
    Expect "a pointer As Long", "DeviceOtherEvent 0 Abc True; "
    r = SendMessageW(InfoForm.hWnd, 81, 0, 0): r = SendMessageW(InfoForm.hWnd, 81, 0, 0)
    DoEvents
    Expect "WM_INPUTLANGCHANGE of a form", "Layout; "
    Load InfoForm.Many(5)
    r = SendMessageW(Hidden(), 30, 0, 0)
    Expect "one more", "One; Many0; Many3; Many5; "
    Unload InfoForm.Many(5)
    r = SendMessageW(Hidden(), 30, 0, 0)
    Expect "unloaded", "One; Many0; Many3; "
    r = SendMessageW(Hidden(), 17, 0, 0)
    Note r
    Expect "ending", "Ending0; Ending3; 0; "
    Set o = InfoForm.Controls.Add("SysInfo.SysInfo", "Extra")
    Note TypeName(o) & " " & o.OSPlatform & " " & (o.OSBuild > 0)
    Expect "Controls.Add", "SysInfo 2 True; "
    Load InfoMdi
    r = SendMessageW(Hidden(), 30, 0, 0)
    Expect "on an MDI form", "One; Many0; Many3; Mdi; "
    Unload InfoMdi
    Unload InfoForm
    Expect "unload", "Unload; "
    r = SendMessageW(Hidden(), 30, 0, 0)
    Expect "no form is loaded", ""
    Load InfoForm
    r = SendMessageW(Hidden(), 30, 0, 0)
    Expect "loaded again", "Load; One; Many0; Many3; "
    Unload InfoForm
    Set o = Nothing: Set c = Nothing
    Set InfoForm = Nothing: Set InfoMdi = Nothing
    DoEvents
    If Hidden() <> 0 Then Note "the window is still there"
    Expect "gone", "Unload; "
    Console.WriteLine mGood & " good, " & mBad & " bad"
End Sub
