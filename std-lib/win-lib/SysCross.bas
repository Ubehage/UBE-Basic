Attribute VB_Name = "SysCross"
' Objects of other programs in the arguments and results of a carried call (Carry; compiler/DESIGN.md "Forms and threads"). COM wants such an object to be used by
' the threads of its apartment only: the first thread and the library's own for windows are each one, all others share one. So such an object is sent to the
' other side as COM sends it, which gives there what may be used there: often a proxy, and the object itself when it is of there.
Option Explicit

Private Declare Function CoMarshalInterThreadInterfaceInStream Lib "ole32" (ByVal riid As LongPtr, ByVal pUnk As LongPtr, ByVal ppStm As LongPtr) As Long
Private Declare Function CoGetInterfaceAndReleaseStream Lib "ole32" (ByVal pStm As LongPtr, ByVal riid As LongPtr, ByVal ppv As LongPtr) As Long
Private Declare Function FindWindowExW Lib "user32" (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByVal lpdwProcessId As LongPtr) As Long
Private Declare Function GetClassNameW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpClassName As LongPtr, ByVal nMaxCount As Long) As Long
Private Declare Function PeekMessageW Lib "user32" (ByVal lpMsg As LongPtr, ByVal hWnd As LongPtr, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, _
    ByVal wRemoveMsg As Long) As Long
Private Declare Function DispatchMessageW Lib "user32" (ByVal lpMsg As LongPtr) As LongPtr

Private Const IID_TAIL As LongLong = &H46000000000000C0^

' A record for each argument that may be an object: what the caller had there (0: nothing to do), the stream it travels in, what the other side got.
Private Const RE_WAS As Long = 0
Private Const RE_STREAM As Long = 8
Private Const RE_THERE As Long = 16
Private Const RE_SIZE As Long = 24

Private mCalls As LongLong               ' the hidden window where COM's calls for the windows' thread arrive
Private mCallsOf As Long                 ' that thread

' (Carry.CrossProc) What: CROSS_ a step of a call, for the frame At. Shape: a byte for each such argument, its place in the frame / 8 and * 32 its kind (Compilation's
' CR_ constants). CROSS_WAIT: the windows' thread waits, and does a call of COM that has come; 1: it did.
Public Function CrossObjects(ByVal What As Long, ByVal Shape As LongLong, ByVal At As LongLong, ByVal Records As LongLong) As Long
    Dim k As Long, r As LongLong, s As LongLong, p As LongLong, kind As Long
    If What = CROSS_WAIT Then CrossObjects = OneCall(): Exit Function
    If What = CROSS_TELLS Then CrossObjects = Tells(At): Exit Function
    r = Records
    Do While Shape <> 0
        k = Shape And 255
        Shape = Shape \ 256
        kind = k \ 32
        s = At + 8 * (k And 31)
        ' (where the object's address is: in the frame itself, or where the frame says)
        If kind <> CROSS_VALUE Then s = MemLongLong(s)
        If kind = CROSS_VARIANT Or kind = CROSS_REFVARIANT Or kind = CROSS_RESULTVARIANT Then s = InVariant(s)
        p = 0
        If s <> 0 Then p = MemLongLong(s)
        Select Case What
        Case CROSS_SEND
            MemLongLong(r + RE_WAS) = 0: MemLongLong(r + RE_STREAM) = 0: MemLongLong(r + RE_THERE) = 0
            If kind < CROSS_RESULT Then If p <> 0 Then If ObjForeign(p) Then MemLongLong(r + RE_STREAM) = Sent(p): If MemLongLong(r + RE_STREAM) <> 0 Then MemLongLong(r + RE_WAS) = p
        Case CROSS_TAKE
            If MemLongLong(r + RE_STREAM) <> 0 Then
                p = Taken(MemLongLong(r + RE_STREAM))
                MemLongLong(r + RE_STREAM) = 0
                MemLongLong(r + RE_THERE) = p
                MemLongLong(s) = p
            End If
        Case CROSS_RETURN
            If kind = CROSS_REF Or kind = CROSS_REFVARIANT Or kind >= CROSS_RESULT Then
                If p <> 0 And p = MemLongLong(r + RE_THERE) Then
                    ' (it is still the same one: the caller keeps its own)
                    ObjRelease p
                    MemLongLong(s) = MemLongLong(r + RE_WAS)
                    MemLongLong(r + RE_WAS) = 0
                ElseIf p <> 0 Then
                    If ObjForeign(p) Then
                        MemLongLong(r + RE_STREAM) = Sent(p)
                        If MemLongLong(r + RE_STREAM) <> 0 Then ObjRelease p: MemLongLong(s) = 0
                    End If
                End If
            End If
        Case CROSS_HAVE
            If MemLongLong(r + RE_WAS) <> 0 Then ObjRelease MemLongLong(r + RE_WAS)
            If MemLongLong(r + RE_STREAM) <> 0 Then If s <> 0 Then MemLongLong(s) = Taken(MemLongLong(r + RE_STREAM))
        End Select
        r = r + RE_SIZE
    Loop
End Function

' Where the Variant at V has the address of an object, 0: it has none.
Private Function InVariant(ByVal V As LongLong) As LongLong
    Select Case MemInteger(V)
    Case 9, 13: InVariant = V + 8
    Case &H4009, &H400D: InVariant = MemLongLong(V + 8)
    End Select
End Function

' The stream in which P goes to another apartment; 0: it cannot (it is used as it is then).
Private Function Sent(ByVal P As LongLong) As LongLong
    Dim id As Guid
    OleStart
    id.Lo = &H20400: id.Hi = IID_TAIL                                       ' IDispatch
    If CoMarshalInterThreadInterfaceInStream(VarPtr(id), P, VarPtr(Sent)) >= 0 Then Exit Function
    id.Lo = 0
    If CoMarshalInterThreadInterfaceInStream(VarPtr(id), P, VarPtr(Sent)) < 0 Then Sent = 0
End Function

Private Function Taken(ByVal Stream As LongLong) As LongLong
    Dim id As Guid
    OleStart
    ' (it was sent as IDispatch where it has that)
    id.Lo = &H20400: id.Hi = IID_TAIL
    If CoGetInterfaceAndReleaseStream(Stream, VarPtr(id), VarPtr(Taken)) < 0 Then Taken = 0
End Function

' The window through which ADO tells a thread of what others did with its Recordset.
Private Function Tells(ByVal hWnd As LongLong) As Long
    Dim s As String, n As Long
    s = Space$(40)
    n = GetClassNameW(hWnd, StrPtr(s), 40)
    If LCase$(Left$(s, 3)) = "ado" Then Tells = 1
End Function

' A call of COM for this thread is done, when one waits.
Private Function OneCall() As Long
    Dim h As LongLong, msg(0 To 5) As LongLong, r As LongLong, name As String
    If mCallsOf <> SysThreadId() Or mCalls = 0 Then
        mCalls = 0
        mCallsOf = SysThreadId()
        name = "OleMainThreadWndClass"
        Do
            h = FindWindowExW(-3, h, StrPtr(name), 0)                       ' HWND_MESSAGE
            If h = 0 Then Exit Function
        Loop Until GetWindowThreadProcessId(h, 0) = mCallsOf
        mCalls = h
    End If
    If PeekMessageW(VarPtr(msg(0)), mCalls, 0, 0, 1) = 0 Then Exit Function
    If MemLong(VarPtr(msg(1))) = 18 Then Exit Function
    r = DispatchMessageW(VarPtr(msg(0)))
    OneCall = 1
End Function
