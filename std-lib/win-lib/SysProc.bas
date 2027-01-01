Attribute VB_Name = "SysProc"
' The Windows side of Interaction: the environment, programs, settings, the keyboard's language. Only std-lib sees these names
' (Internal= in WinLib.ube). lin-lib has a module with the same procedures.
Option Explicit

Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As LongPtr, ByVal lpCommandLine As LongPtr, _
    ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, ByVal bInheritHandles As Long, _
    ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, ByVal lpCurrentDirectory As LongPtr, _
    ByVal lpStartupInfo As LongPtr, ByVal lpProcessInformation As LongPtr) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As LongPtr) As LongPtr
Private Declare Function GetModuleFileNameW Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare Function CreateMutexW Lib "kernel32" (ByVal lpMutexAttributes As LongPtr, ByVal bInitialOwner As Long, _
    ByVal lpName As LongPtr) As LongPtr
Private Declare Function RegisterEventSourceW Lib "advapi32" (ByVal lpUNCServerName As LongPtr, ByVal lpSourceName As LongPtr) As LongPtr
Private Declare Function DeregisterEventSource Lib "advapi32" (ByVal hEventLog As LongPtr) As Long
Private Declare Function ReportEventW Lib "advapi32" (ByVal hEventLog As LongPtr, ByVal wType As Long, ByVal wCategory As Long, _
    ByVal dwEventID As Long, ByVal lpUserSid As LongPtr, ByVal wNumStrings As Long, ByVal dwDataSize As Long, _
    ByVal lpStrings As LongPtr, ByVal lpRawData As LongPtr) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function GetLastError Lib "kernel32" () As Long
Private Declare Function GetUserDefaultLCID Lib "kernel32" () As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function WaitForInputIdle Lib "user32" (ByVal hProcess As LongPtr, ByVal dwMilliseconds As Long) As Long
Private Declare Function GetActiveProcessorCount Lib "kernel32" (ByVal GroupNumber As Integer) As Long
Private Declare Function MessageBeep Lib "user32" (ByVal uType As Long) As Long
Private Declare Function PeekMessageW Lib "user32" (ByVal lpMsg As LongPtr, ByVal hWnd As LongPtr, ByVal wMsgFilterMin As Long, _
    ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Private Declare Function TranslateMessage Lib "user32" (ByVal lpMsg As LongPtr) As Long
Private Declare Function DispatchMessageW Lib "user32" (ByVal lpMsg As LongPtr) As LongPtr
Private Declare Sub PostQuitMessage Lib "user32" (ByVal nExitCode As Long)
Private Declare Function GetFocus Lib "user32" () As LongPtr
Private Declare Function GetKeyboardLayout Lib "user32" (ByVal idThread As Long) As LongPtr
Private Declare Function ImmGetContext Lib "imm32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare Function ImmReleaseContext Lib "imm32" (ByVal hWnd As LongPtr, ByVal hIMC As LongPtr) As Long
Private Declare Function ImmIsIME Lib "imm32" (ByVal hKL As LongPtr) As Long
Private Declare Function ImmGetOpenStatus Lib "imm32" (ByVal hIMC As LongPtr) As Long
Private Declare Function ImmGetConversionStatus Lib "imm32" (ByVal hIMC As LongPtr, ByVal lpConversion As LongPtr, _
    ByVal lpSentence As LongPtr) As Long
Private Declare Function RegCreateKeyExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal Reserved As Long, _
    ByVal lpClass As LongPtr, ByVal dwOptions As Long, ByVal samDesired As Long, ByVal lpSecurityAttributes As LongPtr, _
    ByVal phkResult As LongPtr, ByVal lpdwDisposition As LongPtr) As Long
Private Declare Function RegOpenKeyExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal ulOptions As Long, _
    ByVal samDesired As Long, ByVal phkResult As LongPtr) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As LongPtr) As Long
Private Declare Function RegQueryValueExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, _
    ByVal lpReserved As LongPtr, ByVal lpType As LongPtr, ByVal lpData As LongPtr, ByVal lpcbData As LongPtr) As Long
Private Declare Function RegSetValueExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, ByVal Reserved As Long, _
    ByVal dwType As Long, ByVal lpData As LongPtr, ByVal cbData As Long) As Long
Private Declare Function RegEnumValueW Lib "advapi32" (ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpValueName As LongPtr, _
    ByVal lpcchValueName As LongPtr, ByVal lpReserved As LongPtr, ByVal lpType As LongPtr, ByVal lpData As LongPtr, _
    ByVal lpcbData As LongPtr) As Long
Private Declare Function RegDeleteValueW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr) As Long
Private Declare Function RegDeleteTreeW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr) As Long

Private Const HKEY_CURRENT_USER As LongLong = &H80000001^
Private Const KEY_READ As Long = &H20019
Private Const KEY_WRITE As Long = &H20006
Private Const REG_SZ As Long = 1
Private Const NAME_UNITS As Long = 16384           ' the longest name of a value, with its end

' ---------------------------------------------------------------- the program itself

' How many processors the program may use.
Public Function SysProcessorCount() As Long
    SysProcessorCount = GetActiveProcessorCount(-1)
    If SysProcessorCount < 1 Then SysProcessorCount = 1
End Function

' The whole path of the program's file (of a component: its own).
Public Function SysExePath() As String
    Dim room As Long, n As Long
    room = 260
    Do
        SysExePath = StrRepeatUnit(room, 32)
        n = GetModuleFileNameW(ServeInstance, StrPtr(SysExePath), room)
        If n < room Or room > 32768 Then Exit Do
        room = room * 2
    Loop
    SysExePath = Left$(SysExePath, n)
End Function

Public Function SysProcessId() As Long
    SysProcessId = GetCurrentProcessId()
End Function

' Where the program is in memory.
Public Function SysInstance() As LongLong
    SysInstance = ServeInstance
    If SysInstance = 0 Then SysInstance = GetModuleHandleW(0)
End Function

' Marks this program as running, under Name, until it ends. True when another one of the user's had the mark already.
Public Function SysMarkInstance(ByVal Name As String) As Boolean
    Dim h As LongLong
    Name = "Local\" & Name
    h = CreateMutexW(0, 0, StrPtr(Name))
    SysMarkInstance = (GetLastError() = 183)       ' ERROR_ALREADY_EXISTS (a new one gives 0)
End Function

' An entry in Windows' log of programs, as VB6 makes it: Kind 1 an error, 2 a warning, 4 information.
Public Sub SysLogEntry(ByVal Kind As Long, ByVal Who As String, ByVal Text As String)
    Dim h As LongLong, p As LongLong
    If Len(Text) > 31839 Then Text = Left$(Text, 31839)      ' the longest Windows takes
    h = RegisterEventSourceW(0, StrPtr("VBRuntime"))
    If h = 0 Then Exit Sub
    p = StrPtr(Text)
    ReportEventW h, Kind, 0, 1, 0, 1, 0, VarPtr(p), 0
    DeregisterEventSource h
End Sub

' ---------------------------------------------------------------- the environment

' The entries NAME=value that the program was started with, one with each call: At starts as 0. "" after the last one.
Public Function SysEnvNext(ByRef At As LongLong) As String
    Dim p As LongLong, n As LongLong
    If At = 0 Then At = SysEnvBlock()
    If At = 0 Then Exit Function
    p = At
    Do While MemInteger(p + n * 2) <> 0
        n = n + 1
    Loop
    If n = 0 Then Exit Function
    SysEnvNext = StrTake(StrOf(p, n))
    At = p + n * 2 + 2
End Function

' The names are the same in small letters and capitals.
Public Function SysEnvCased() As Boolean
End Function

Private Function StrOf(ByVal Address As LongLong, ByVal Units As LongLong) As LongLong
    StrOf = StrAlloc(Units * 2)
    If Units > 0 Then MemCopy StrOf, Address, Units * 2
End Function

' ---------------------------------------------------------------- programs

' Starts the program of a command line, with its window as Style says (SW_*): 0 and its process id, or VB6's error number.
Public Function SysShell(ByVal CommandLine As String, ByVal Style As Long, ByRef Id As LongLong) As Long
    Dim si(0 To 12) As LongLong, pi(0 To 2) As LongLong, rc As Long
    si(0) = 104                                    ' STARTUPINFOW: cb; dwFlags at 60, wShowWindow at 64
    MemLong(VarPtr(si(0)) + 60) = 1                ' STARTF_USESHOWWINDOW
    MemInteger(VarPtr(si(0)) + 64) = Style
    CommandLine = CommandLine & ""                 ' (CreateProcessW writes into it: its own copy)
    If CreateProcessW(0, StrPtr(CommandLine), 0, 0, 0, 0, 0, 0, VarPtr(si(0)), VarPtr(pi(0))) = 0 Then
        Select Case GetLastError()
        Case 2: SysShell = 53
        Case 3: SysShell = 76
        Case 8, 14: SysShell = 7
        Case Else: SysShell = 5
        End Select
        Exit Function
    End If
    rc = WaitForInputIdle(pi(0), 10000)
    rc = CloseHandle(pi(1))
    rc = CloseHandle(pi(0))
    Id = MemLong(VarPtr(pi(2))) And 4294967295^
End Function

Public Sub SysBeep()
    Dim rc As Long
    rc = MessageBeep(0)
End Sub

' Handles the messages that wait for this thread, and lets other programs run.
Public Sub SysDoEvents()
    Dim msg(0 To 5) As LongLong, r As LongLong     ' MSG: 48 bytes, message at 8, wParam at 16
    Do While PeekMessageW(VarPtr(msg(0)), 0, 0, 0, 1) <> 0
        If MemLong(VarPtr(msg(1))) = 18 Then       ' WM_QUIT is for the loop that the program waits in
            PostQuitMessage MemLong(VarPtr(msg(2)))
            Exit Do
        End If
        If FormMessage <> 0 Then
            ObjDefault FormMessage, VarPtr(msg(0)), 0
        Else
            r = TranslateMessage(VarPtr(msg(0)))
            r = DispatchMessageW(VarPtr(msg(0)))
        End If
    Loop
    Sleep 0
End Sub

' What the keyboard's input method is set to (vb6-RE section 8 "IMEStatus"); 0 when the user's language needs none.
Public Function SysIme() As Long
    Dim w As LongLong, c As LongLong, tongue As Long, isOpen As Boolean, mode As Long, sentence As Long, rc As Long
    tongue = GetUserDefaultLCID() And 1023
    If tongue <> 4 And tongue <> 17 And tongue <> 18 Then Exit Function
    w = GetFocus()
    c = ImmGetContext(w)
    If c = 0 And tongue = 17 Then SysIme = 3: Exit Function
    If c <> 0 Then
        If ImmIsIME(GetKeyboardLayout(0)) <> 0 Then isOpen = (ImmGetOpenStatus(c) <> 0)
        If isOpen Then
            If ImmGetConversionStatus(c, VarPtr(mode), VarPtr(sentence)) = 0 Then SysIme = -1
        End If
        rc = ImmReleaseContext(w, c)
        If SysIme = -1 Then Exit Function
    End If
    ' the mode: 1 the language's own letters, 2 Katakana, 8 full width
    Select Case tongue
    Case 17
        If Not isOpen Then
            SysIme = 2
        ElseIf (mode And 1) <> 0 Then
            If (mode And 2) = 0 Then SysIme = 4 Else If (mode And 8) <> 0 Then SysIme = 5 Else SysIme = 6
        Else
            If (mode And 8) <> 0 Then SysIme = 7 Else SysIme = 8
        End If
    Case 18
        If Not isOpen Then
            SysIme = 8
        ElseIf (mode And 1) <> 0 Then
            If (mode And 8) <> 0 Then SysIme = 9 Else SysIme = 10
        Else
            If (mode And 8) <> 0 Then SysIme = 7 Else SysIme = 8
        End If
    Case 4
        If isOpen And (mode And 1) <> 0 Then SysIme = 1 Else SysIme = 2
    End Select
End Function

' ---------------------------------------------------------------- settings
' Where VB6 has them: values of HKEY_CURRENT_USER\Software\VB and VBA Program Settings\App\Section.

Private Function SettingsPath(App As String, Section As String) As String
    SettingsPath = "Software\VB and VBA Program Settings\" & App
    If Section <> "" Then SettingsPath = SettingsPath & "\" & Section
End Function

Private Function OpenSection(App As String, Section As String, ByVal Access As Long) As LongLong
    Dim p As String
    p = SettingsPath(App, Section)
    If RegOpenKeyExW(HKEY_CURRENT_USER, StrPtr(p), 0, Access, VarPtr(OpenSection)) <> 0 Then OpenSection = 0
End Function

' The text of a setting: 0, 1 when there is none, 5 when it cannot be read or is no text.
Public Function SysSettingGet(App As String, Section As String, Key As String, ByRef Value As String) As Long
    Dim h As LongLong, rc As Long
    h = OpenSection(App, Section, KEY_READ)
    If h = 0 Then SysSettingGet = 1: Exit Function
    SysSettingGet = ReadValue(h, Key, Value)
    rc = RegCloseKey(h)
End Function

Private Function ReadValue(ByVal Handle As LongLong, Key As String, ByRef Value As String) As Long
    Dim kind As Long, bytes As Long, s As LongLong, n As Long
    Do
        bytes = 0
        If RegQueryValueExW(Handle, StrPtr(Key), 0, VarPtr(kind), 0, VarPtr(bytes)) <> 0 Then ReadValue = 1: Exit Function
        If kind <> REG_SZ Then ReadValue = 5: Exit Function
        bytes = (bytes + 1) And -2
        s = StrAlloc(bytes)
        n = RegQueryValueExW(Handle, StrPtr(Key), 0, VarPtr(kind), s, VarPtr(bytes))
        If n = 0 Then Exit Do
        StrFree s
        If n <> 234 Then ReadValue = 5: Exit Function          ' (234: it grew between the two)
    Loop
    n = bytes \ 2
    If n > 0 Then
        If MemInteger(s + n * 2 - 2) = 0 Then n = n - 1        ' the end that programs store with it
    End If
    Value = StrTake(StrOf(s, n))
    StrFree s
End Function

Public Function SysSettingSave(App As String, Section As String, Key As String, Value As String) As Boolean
    Dim p As String, h As LongLong, rc As Long, none As Long, bytes As LongLong
    p = SettingsPath(App, Section)
    bytes = Len(Value) * 2 + 2
    If bytes > 2147483647 Then Exit Function
    If RegCreateKeyExW(HKEY_CURRENT_USER, StrPtr(p), 0, 0, 0, KEY_WRITE, 0, VarPtr(h), 0) <> 0 Then Exit Function
    If bytes = 2 Then
        rc = RegSetValueExW(h, StrPtr(Key), 0, REG_SZ, VarPtr(none), 2)
    Else
        rc = RegSetValueExW(h, StrPtr(Key), 0, REG_SZ, StrPtr(Value), bytes)
    End If
    SysSettingSave = (rc = 0)
    rc = RegCloseKey(h)
End Function

' Deletes a setting, or a section (Key ""), or all the program's (Section "" too). False when it was not there.
Public Function SysSettingDelete(App As String, Section As String, Key As String) As Boolean
    Dim h As LongLong, p As String, rc As Long
    p = SettingsPath(App, Section)
    ' a name that ends or starts with "\" would mean the key above
    If InStr(1, p & "\", "\\") > 0 Then Exit Function
    If Key = "" Then
        SysSettingDelete = (RegDeleteTreeW(HKEY_CURRENT_USER, StrPtr(p)) = 0)
    Else
        h = OpenSection(App, Section, KEY_WRITE)
        If h = 0 Then Exit Function
        SysSettingDelete = (RegDeleteValueW(h, StrPtr(Key)) = 0)
        rc = RegCloseKey(h)
    End If
End Function

' The names (column 0) and texts (column 1) of a section's settings; Count is 0 when there are none. False for one that is no text.
Public Function SysSettingAll(App As String, Section As String, ByRef All() As String, ByRef Count As LongLong) As Boolean
    Dim h As LongLong, buf As LongLong, names() As String, k As Long, units As Long, rc As Long, i As LongLong
    Count = 0
    SysSettingAll = True
    h = OpenSection(App, Section, KEY_READ)
    If h = 0 Then Exit Function
    ReDim names(0 To 15)
    buf = StrAlloc(NAME_UNITS * 2)
    Do
        units = NAME_UNITS
        If RegEnumValueW(h, k, buf, VarPtr(units), 0, 0, 0, 0) <> 0 Then Exit Do
        If k > UBound(names) Then ReDim Preserve names(0 To k * 2)
        names(k) = StrTake(StrOf(buf, units))
        k = k + 1
    Loop
    StrFree buf
    If k > 0 Then
        ReDim All(0 To k - 1, 0 To 1)
        For i = 0 To k - 1
            All(i, 0) = names(i)
            If ReadValue(h, names(i), All(i, 1)) = 5 Then SysSettingAll = False
        Next
    End If
    Count = k
    rc = RegCloseKey(h)
End Function
