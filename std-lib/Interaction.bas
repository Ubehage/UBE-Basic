Attribute VB_Name = "Interaction"
' VB6's Interaction module (14-interaction-info-errors.md). The system's part of it is in SysProc.bas.
Option Explicit

Public Enum VbAppWinStyle
    vbHide = 0
    vbNormalFocus = 1
    vbMinimizedFocus = 2
    vbMaximizedFocus = 3
    vbNormalNoFocus = 4
    vbMinimizedNoFocus = 6
End Enum

Public Enum VbMsgBoxStyle
    vbOKOnly = 0
    vbOKCancel = 1
    vbAbortRetryIgnore = 2
    vbYesNoCancel = 3
    vbYesNo = 4
    vbRetryCancel = 5
    vbCritical = 16
    vbQuestion = 32
    vbExclamation = 48
    vbInformation = 64
    vbDefaultButton1 = 0
    vbDefaultButton2 = 256
    vbDefaultButton3 = 512
    vbDefaultButton4 = 768
    vbApplicationModal = 0
    vbSystemModal = 4096
    vbMsgBoxHelpButton = 16384
    vbMsgBoxSetForeground = 65536
    vbMsgBoxRight = 524288
    vbMsgBoxRtlReading = 1048576
End Enum

Public Enum VbMsgBoxResult
    vbOK = 1
    vbCancel = 2
    vbAbort = 3
    vbRetry = 4
    vbIgnore = 5
    vbYes = 6
    vbNo = 7
End Enum

Public Enum VbCallType
    VbMethod = 1
    VbGet = 2
    VbLet = 4
    VbSet = 8
End Enum

Private Const MAXLL As LongLong = 9223372036854775807^

' A member of an object, by its name: a method, or the Get, Let or Set of a property (the value is the last argument).
Public Function CallByName(ByVal Object As Object, ByVal ProcName As String, ByVal CallType As VbCallType, ParamArray Args() As Variant) As Variant
    Dim n As Long, p As LongLong, nm As String
    nm = LCase$(ProcName)
    n = UBound(Args) + 1
    If n > 0 Then p = VarPtr(Args(0))
    LateByName ObjPtr(Object), StrPtr(nm), StrPtr(ProcName), CallType, p, n, VarPtr(CallByName)
End Function

' A new object of the class Class ("Project.Class"): one of the program's own, or one of another program (Windows only: SysCom).
Public Function CreateObject(ByVal Class As String, Optional ByVal ServerName As String) As Object
    If ServerName = "" Then
        If CreateOwn(LCase$(Class), VarPtr(CreateObject)) Then Exit Function
    End If
    MemLongLong(VarPtr(CreateObject)) = SysComCreate(Class, ServerName)
End Function

' The object that PathName names (a file, a moniker), of the class Class when it is given; with an empty PathName a new one, without
' any the one that is running.
Public Function GetObject(Optional ByVal PathName As Variant, Optional ByVal Class As Variant) As Object
    Dim path As String, cls As String
    If IsMissing(PathName) And IsMissing(Class) Then RaiseNumber 13
    If Not IsMissing(PathName) Then path = PathName
    If Not IsMissing(Class) Then
        cls = Class
        If Not IsMissing(PathName) And path = "" Then
            If CreateOwn(LCase$(cls), VarPtr(GetObject)) Then Exit Function
        End If
    End If
    MemLongLong(VarPtr(GetObject)) = SysComGet(path, Not IsMissing(PathName), cls, Not IsMissing(Class))
End Function

' A new object of the program's class Name (in lower case) into the object variable at Out; False when there is no such class.
' ProjectClasses: how many, then for each its name and the procedure that makes one (CodeGen.WriteClassNames).
Private Function CreateOwn(ByVal Name As String, ByVal Out As LongLong) As Boolean
    Dim p As LongLong, k As LongLong, nm As String
    p = ProjectClasses
    For k = 1 To MemLongLong(p)
        nm = StrTake(StrCopy(MemLongLong(p + 16 * k - 8)))
        If nm = Name Then
            ObjDefault MemLongLong(p + 16 * k), Out, 0
            CreateOwn = True
            Exit Function
        End If
    Next
End Function

' Starts a program and gives its process id.
Public Function Shell(PathName As Variant, Optional ByVal WindowStyle As VbAppWinStyle = vbMinimizedFocus) As Double
    Dim line As String, e As Long, id As LongLong
    If WindowStyle < 0 Or WindowStyle > 9 Then RaiseNumber 5
    line = PathName
    If line = "" Then RaiseNumber 5
    e = SysShell(line, WindowStyle, id)
    If e <> 0 Then RaiseNumber e
    Shell = id
End Function

Public Sub Beep()
    SysBeep
End Sub

' Handles waiting messages and lets other programs run; the number of visible forms.
Public Function DoEvents() As Integer
    SysDoEvents
    DoEvents = VisibleForms
End Function

Public Function MacScript(ByVal Script As String) As String
    RaiseNumber 5
End Function

' ---------------------------------------------------------------- the environment

' The value of the variable with this name, or (for a number) the whole entry with that number, from 1.
Public Function Environ(Expression As Variant) As String
    Dim at As LongLong, e As String, n As LongLong, name As String, i As LongLong, isFound As Boolean
    If VarType(Expression) = vbString Then
        name = Trim$(Expression)
        If name = "" Then RaiseNumber 5
        Do
            e = SysEnvNext(at)
            If e = "" Then Exit Function
            i = InStr(2, e, "=")             ' (Windows has entries as =C:=C:\folder)
            If i = Len(name) + 1 Then
                ' the same name exactly, or else the first that is the same but for capitals
                If Left$(e, i - 1) = name Then Environ = Mid$(e, i + 1): Exit Function
                If Not isFound Then
                    If UCase$(Left$(e, i - 1)) = UCase$(name) Then
                        Environ = Mid$(e, i + 1)
                        isFound = True
                        If Not SysEnvCased() Then Exit Function
                    End If
                End If
            End If
        Loop
    End If
    n = Expression
    If n < 1 Then RaiseNumber 5
    Do
        e = SysEnvNext(at)
        If e = "" Then Exit Function
        If Left$(e, 1) <> "=" Then n = n - 1
    Loop While n > 0
    Environ = e
End Function

' ---------------------------------------------------------------- settings

Private Sub MustHave(Name As String)
    If Name = "" Then RaiseNumber 5
End Sub

Public Function GetSetting(AppName As String, Section As String, Key As String, Optional Default As Variant) As String
    MustHave AppName
    MustHave Section
    MustHave Key
    Select Case SysSettingGet(AppName, Section, Key, GetSetting)
    Case 1: If Not IsMissing(Default) Then GetSetting = Default
    Case 5: RaiseNumber 5
    End Select
End Function

Public Sub SaveSetting(AppName As String, Section As String, Key As String, Setting As String)
    MustHave AppName
    MustHave Section
    MustHave Key
    If Not SysSettingSave(AppName, Section, Key, Setting) Then RaiseNumber 5
End Sub

' Deletes a setting, a whole section, or everything of the program.
Public Sub DeleteSetting(AppName As String, Optional Section As Variant, Optional Key As Variant)
    Dim s As String, k As String
    MustHave AppName
    If Not IsMissing(Section) Then s = Section: MustHave s
    If Not IsMissing(Key) Then k = Key: MustHave k: MustHave s
    If Not SysSettingDelete(AppName, s, k) Then RaiseNumber 5
End Sub

' A String array (0 To count - 1, 0 To 1) with the names and the texts, or Empty when there are none.
Public Function GetAllSettings(AppName As String, Section As String) As Variant
    Dim a() As String, n As LongLong
    MustHave AppName
    MustHave Section
    If Not SysSettingAll(AppName, Section, a, n) Then RaiseNumber 5
    If n > 0 Then GetAllSettings = a
End Function

' ---------------------------------------------------------------- choosing

' Array(values) is made by the compiler (GenArrayFn); this is its name.
Public Function Array() As Variant
End Function

' Command$ (00-foundations.md "Command$"): the program's command line without the program's own name.
Public Function Command() As String
    Command = SysCommandLine()
End Function

' Both parts are worked out before the call. Null counts as False. The part chosen is copied, an object as an object.
Public Function IIf(Expression As Variant, TruePart As Variant, FalsePart As Variant) As Variant
    If Expression Then VarCopy VarPtr(IIf), VarPtr(TruePart) Else VarCopy VarPtr(IIf), VarPtr(FalsePart)
End Function

' The choice with the number Index (without its fraction, as VB6 does it), Null when there is none.
Public Function Choose(ByVal Index As Single, ParamArray Choice() As Variant) As Variant
    Dim k As LongLong
    Choose = Null
    If Index < 1 Or Index >= 2147483648# Then Exit Function
    k = Int(Index)
    If k > UBound(Choice) + 1 Then Exit Function
    VarCopy VarPtr(Choose), VarPtr(Choice(k - 1))
End Function

' The value after the first expression that is True, Null when none is.
Public Function Switch(ParamArray VarExpr() As Variant) As Variant
    Dim i As LongLong
    Switch = Null
    If UBound(VarExpr) Mod 2 = 0 Then RaiseNumber 5
    For i = 0 To UBound(VarExpr) Step 2
        If VarExpr(i) Then VarCopy VarPtr(Switch), VarPtr(VarExpr(i + 1)): Exit Function
    Next
End Function

' "lower:upper", the range of Interval numbers that Number is in, both as wide as the widest.
Public Function Partition(Number As Variant, Start As Variant, [Stop] As Variant, Interval As Variant) As Variant
    Dim n As LongLong, a As LongLong, z As LongLong, k As LongLong, lower As String, upper As String, w As LongLong, lo As LongLong
    If IsNull(Number) Or IsNull(Start) Or IsNull([Stop]) Or IsNull(Interval) Then Partition = Null: Exit Function
    n = Number
    a = Start
    z = [Stop]
    k = Interval
    If z <= a Or k < 1 Or a < 0 Then RaiseNumber 5
    If n < a Then
        upper = a - 1
    ElseIf n > z Then
        lower = z + 1
    Else
        lo = a + ((n - a) \ k) * k
        lower = lo
        If k - 1 > z - lo Then upper = z Else upper = lo + k - 1
    End If
    w = Len(CStr(a - 1))
    If Len(CStr(z)) > w Then w = Len(CStr(z))
    If z < MAXLL Then
        If Len(CStr(z + 1)) > w Then w = Len(CStr(z + 1))
    End If
    Partition = Space(w - Len(lower)) & lower & ":" & Space(w - Len(upper)) & upper
End Function
