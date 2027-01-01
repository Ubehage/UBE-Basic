Attribute VB_Name = "DataSets"
' What a program gets as Data1.Recordset (compiler/DESIGN.md "The Data control"): an object with the interface that DAO describes for its Recordset. Each
' member calls the same one of DAO's own object; those that leave or change the current record do that between DataSet.Before and After. +0 is the
' table, +8 the address of the DataSet, which counts the references.
Option Explicit

Private Const TAIL As LongLong = &H46000000000000C0^
Private Const RS_LO As LongLong = &H0010000000000031^               ' {00000031-0000-0010-8000-00AA006D2EA4}
Private Const RS_HI As LongLong = &HA42E6D00AA000080^
Private Const QUESTION As LongLong = &H6574536144554245^            ' (UBE's own question: which DataSet is it?)
Private Const DISP_E_EXCEPTION As Long = &H80020009

Private RsTable(0 To 90) As LongLong
Private PerFormThread mLoose() As LongLong      ' the DataSets that Look watches
Private PerFormThread mLooseCount As Long

Public Function FaceTable() As LongLong
    If ProjectCarried Then
        If AtomicAdd(RsTable(90), 0^) = 0 Then FillTable                         ' (the last one: another thread may be at it)
    Else
        If RsTable(0) = 0 Then FillTable
    End If
    FaceTable = VarPtr(RsTable(0))
End Function

Private Function SetOf(ByVal This As LongLong) As DataSet
    ObjAddRef MemLongLong(This + 8)
    MemLongLong(VarPtr(SetOf)) = MemLongLong(This + 8)
End Function

Private Function RealOf(ByVal This As LongLong) As LongLong
    RealOf = ObjPtr(SetOf(This).Real)
End Function

' The interface of DAO's Recordset that Obj has, counted, or 0.
Public Function SetFace(ByVal Obj As Object) As LongLong
    Dim g As Guid
    If Not ObjForeign(ObjPtr(Obj)) Then Exit Function
    g.Lo = RS_LO: g.Hi = RS_HI
    If ComCall(ObjPtr(Obj), 0, VarPtr(g), VarPtr(SetFace)) < 0 Then SetFace = 0
End Function

' The DataSet whose face Obj is, or Nothing.
Public Function SetBehind(ByVal Obj As Object) As DataSet
    Dim g As Guid, p As LongLong
    If Obj Is Nothing Then Exit Function
    If Not ObjForeign(ObjPtr(Obj)) Then Exit Function
    g.Lo = QUESTION: g.Hi = QUESTION
    If ComCall(ObjPtr(Obj), 0, VarPtr(g), VarPtr(p)) < 0 Or p = 0 Then Exit Function
    MemLongLong(VarPtr(SetBehind)) = p
End Function

' ---------------------------------------------------------------- recordsets that the program may move by itself

Public Sub WatchSet(ByVal At As LongLong)
    If mLooseCount = 0 Then ReDim mLoose(0 To 3) Else If mLooseCount > UBound(mLoose) Then ReDim Preserve mLoose(0 To 2 * mLooseCount)
    mLoose(mLooseCount) = At
    mLooseCount = mLooseCount + 1
End Sub

Public Sub UnwatchSet(ByVal At As LongLong)
    Dim i As Long, k As Long
    For i = 0 To mLooseCount - 1
        If mLoose(i) <> At Then mLoose(k) = mLoose(i): k = k + 1
    Next
    mLooseCount = k
End Sub

Public Sub LookAll()
    Dim i As Long, g As DataSet, p As LongLong
    For i = mLooseCount - 1 To 0 Step -1
        If i < mLooseCount Then
            p = mLoose(i)
            ObjAddRef p
            MemLongLong(VarPtr(g)) = p
            g.Look
            Set g = Nothing
        End If
    Next
End Sub

' ---------------------------------------------------------------- the members

Public Function RsQuery(ByVal This As LongLong, ByVal Iid As LongLong, ByVal Out As LongLong) As Long
    Dim lo As LongLong, hi As LongLong
    lo = MemLongLong(Iid): hi = MemLongLong(Iid + 8)
    If ProjectCarried Then
        If hi = TAIL And (lo = 3 Or lo = &H18 Or lo = &H19) Then
            ' (IMarshal and the like: it goes to another thread itself, not DAO's object)
            MemLongLong(Out) = 0
            RsQuery = &H80004002
            Exit Function
        End If
    End If
    If (hi = TAIL And (lo = 0 Or lo = &H20400)) Or (hi = RS_HI And (lo = RS_LO Or lo = &H001000000000000A^) And SetOf(This).Whole) Then
        MemLongLong(Out) = This
        ObjAddRef MemLongLong(This + 8)
    ElseIf lo = QUESTION And hi = QUESTION Then
        MemLongLong(Out) = MemLongLong(This + 8)
        ObjAddRef MemLongLong(This + 8)
    Else
        RsQuery = ComCall(RealOf(This), 0, Iid, Out)
    End If
End Function

Public Function RsAddRef(ByVal This As LongLong) As Long
    ObjAddRef MemLongLong(This + 8)
    RsAddRef = 1
End Function

Public Function RsRelease(ByVal This As LongLong) As Long
    ObjRelease MemLongLong(This + 8)
End Function

Private Function Around(ByVal This As LongLong, ByVal Action As Long, ByVal Slot As Long, ByVal A As LongLong, ByVal B As LongLong) As Long
    Dim g As DataSet, k As Long, other As Long
    Set g = SetOf(This)
    On Error GoTo Failed
    k = Begun(g, Action, other)
    If k = 2 Then Exit Function
    If other = 0 Then Around = ComCall(RealOf(This), Slot, A, B) Else g.DoAction other: Action = other
    If Around >= 0 And k = 0 Then g.After Action
    Exit Function
Failed:
    Around = ComTell(RS_LO, RS_HI)
End Function

' As DataSet.Before; nothing is asked for CancelUpdate, and Requery is like Close.
Private Function Begun(ByVal G As DataSet, ByVal Action As Long, ByRef Other As Long) As Long
    If Action <> 12 Then Begun = G.Before(IIf(Action = 13, 10, Action), Other)
    If Action > 5 Then Other = 0
End Function

' The action of the member Id, 0: only passed on.
Private Function ActionOf(ByVal Id As Long, ByVal Flags As Long) As Long
    If (Flags And 12) <> 0 Then
        Select Case Id
        Case 102: ActionOf = 9
        Case 123: ActionOf = 28
        Case 124: ActionOf = 29
        End Select
        Exit Function
    End If
    Select Case Id
    Case 131, 167: ActionOf = 12
    Case 132: ActionOf = 5
    Case 133: ActionOf = 10
    Case 135: ActionOf = 7
    Case 137 To 140, 145: ActionOf = 8
    Case 141: ActionOf = 1
    Case 142, 169: ActionOf = 4
    Case 143: ActionOf = 3
    Case 144: ActionOf = 2
    Case 146, 168: ActionOf = 6
    Case 148: ActionOf = 13
    Case 149: ActionOf = 15
    End Select
End Function

Public Function RsInvoke(ByVal This As LongLong, ByVal Id As Long, ByVal Iid As LongLong, ByVal Lcid As Long, ByVal Flags As Long, _
    ByVal Params As LongLong, ByVal Result As LongLong, ByVal Trouble1 As LongLong, ByVal WrongAt As LongLong) As Long
    Dim g As DataSet, k As Long, other As Long, a As Long
    a = ActionOf(Id, Flags)
    If a = 0 Then
        RsInvoke = ComCall(RealOf(This), 6, Id, Iid, Lcid, Flags, Params, Result, Trouble1, WrongAt)
        Exit Function
    End If
    Set g = SetOf(This)
    On Error GoTo Failed
    k = Begun(g, a, other)
    If k = 2 Then Exit Function
    If other = 0 Then
        RsInvoke = ComCall(RealOf(This), 6, Id, Iid, Lcid, Flags, Params, Result, Trouble1, WrongAt)
    Else
        g.DoAction other
        a = other
    End If
    If RsInvoke >= 0 And k = 0 Then g.After a
    Exit Function
Failed:
    ComTrouble Trouble1
    RsInvoke = DISP_E_EXCEPTION
End Function

Private Sub FillTable()
    RsTable(0) = AddressOf RsQuery: RsTable(1) = AddressOf RsAddRef: RsTable(2) = AddressOf RsRelease: RsTable(6) = AddressOf RsInvoke
    RsTable(3) = AddressOf Rs3: RsTable(4) = AddressOf Rs4: RsTable(5) = AddressOf Rs5: RsTable(7) = AddressOf Rs7
    RsTable(8) = AddressOf Rs8: RsTable(9) = AddressOf Rs9: RsTable(10) = AddressOf Rs10: RsTable(11) = AddressOf Rs11
    RsTable(12) = AddressOf Rs12: RsTable(13) = AddressOf Rs13: RsTable(14) = AddressOf Rs14: RsTable(15) = AddressOf Rs15
    RsTable(16) = AddressOf Rs16: RsTable(17) = AddressOf Rs17: RsTable(18) = AddressOf Rs18: RsTable(19) = AddressOf Rs19
    RsTable(20) = AddressOf Rs20: RsTable(21) = AddressOf Rs21: RsTable(22) = AddressOf Rs22: RsTable(23) = AddressOf Rs23
    RsTable(24) = AddressOf Rs24: RsTable(25) = AddressOf Rs25: RsTable(26) = AddressOf Rs26: RsTable(27) = AddressOf Rs27
    RsTable(28) = AddressOf Rs28: RsTable(29) = AddressOf Rs29: RsTable(30) = AddressOf Rs30: RsTable(31) = AddressOf Rs31
    RsTable(32) = AddressOf Rs32: RsTable(33) = AddressOf Rs33: RsTable(34) = AddressOf Rs34: RsTable(35) = AddressOf Rs35
    RsTable(36) = AddressOf Rs36: RsTable(37) = AddressOf Rs37: RsTable(38) = AddressOf Rs38: RsTable(39) = AddressOf Rs39
    RsTable(40) = AddressOf Rs40: RsTable(41) = AddressOf Rs41: RsTable(42) = AddressOf Rs42: RsTable(43) = AddressOf Rs43
    RsTable(44) = AddressOf Rs44: RsTable(45) = AddressOf Rs45: RsTable(46) = AddressOf Rs46: RsTable(47) = AddressOf Rs47
    RsTable(48) = AddressOf Rs48: RsTable(49) = AddressOf Rs49: RsTable(50) = AddressOf Rs50: RsTable(51) = AddressOf Rs51
    RsTable(52) = AddressOf Rs52: RsTable(53) = AddressOf Rs53: RsTable(54) = AddressOf Rs54: RsTable(55) = AddressOf Rs55
    RsTable(56) = AddressOf Rs56: RsTable(57) = AddressOf Rs57: RsTable(58) = AddressOf Rs58: RsTable(59) = AddressOf Rs59
    RsTable(60) = AddressOf Rs60: RsTable(61) = AddressOf Rs61: RsTable(62) = AddressOf Rs62: RsTable(63) = AddressOf Rs63
    RsTable(64) = AddressOf Rs64: RsTable(65) = AddressOf Rs65: RsTable(66) = AddressOf Rs66: RsTable(67) = AddressOf Rs67
    RsTable(68) = AddressOf Rs68: RsTable(69) = AddressOf Rs69: RsTable(70) = AddressOf Rs70: RsTable(71) = AddressOf Rs71
    RsTable(72) = AddressOf Rs72: RsTable(73) = AddressOf Rs73: RsTable(74) = AddressOf Rs74: RsTable(75) = AddressOf Rs75
    RsTable(76) = AddressOf Rs76: RsTable(77) = AddressOf Rs77: RsTable(78) = AddressOf Rs78: RsTable(79) = AddressOf Rs79
    RsTable(80) = AddressOf Rs80: RsTable(81) = AddressOf Rs81: RsTable(82) = AddressOf Rs82: RsTable(83) = AddressOf Rs83
    RsTable(84) = AddressOf Rs84: RsTable(85) = AddressOf Rs85: RsTable(86) = AddressOf Rs86: RsTable(87) = AddressOf Rs87
    RsTable(88) = AddressOf Rs88: RsTable(89) = AddressOf Rs89
    If ProjectCarried Then AtomicExchange RsTable(90), AddressOf Rs90 Else RsTable(90) = AddressOf Rs90
End Sub

Public Function Rs3(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs3 = ComCall(RealOf(This), 3, A, B, C)
End Function

Public Function Rs4(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs4 = ComCall(RealOf(This), 4, A, B, C)
End Function

Public Function Rs5(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong, ByVal D As LongLong, ByVal E As LongLong) As Long
    Rs5 = ComCall(RealOf(This), 5, A, B, C, D, E)
End Function

Public Function Rs7(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs7 = ComCall(RealOf(This), 7, A, B, C)
End Function

Public Function Rs8(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs8 = ComCall(RealOf(This), 8, A, B, C)
End Function

Public Function Rs9(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs9 = ComCall(RealOf(This), 9, A, B, C)
End Function

Public Function Rs10(ByVal This As LongLong, ByVal A As LongLong) As Long
    Rs10 = Around(This, 9, 10, A, 0)
End Function

Public Function Rs11(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs11 = ComCall(RealOf(This), 11, A, B, C)
End Function

Public Function Rs12(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs12 = ComCall(RealOf(This), 12, A, B, C)
End Function

Public Function Rs13(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs13 = ComCall(RealOf(This), 13, A, B, C)
End Function

Public Function Rs14(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs14 = ComCall(RealOf(This), 14, A, B, C)
End Function

Public Function Rs15(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs15 = ComCall(RealOf(This), 15, A, B, C)
End Function

Public Function Rs16(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs16 = ComCall(RealOf(This), 16, A, B, C)
End Function

Public Function Rs17(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs17 = ComCall(RealOf(This), 17, A, B, C)
End Function

Public Function Rs18(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs18 = ComCall(RealOf(This), 18, A, B, C)
End Function

Public Function Rs19(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs19 = ComCall(RealOf(This), 19, A, B, C)
End Function

Public Function Rs20(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs20 = ComCall(RealOf(This), 20, A, B, C)
End Function

Public Function Rs21(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs21 = ComCall(RealOf(This), 21, A, B, C)
End Function

Public Function Rs22(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs22 = ComCall(RealOf(This), 22, A, B, C)
End Function

Public Function Rs23(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs23 = ComCall(RealOf(This), 23, A, B, C)
End Function

Public Function Rs24(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs24 = ComCall(RealOf(This), 24, A, B, C)
End Function

Public Function Rs25(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs25 = ComCall(RealOf(This), 25, A, B, C)
End Function

Public Function Rs26(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs26 = ComCall(RealOf(This), 26, A, B, C)
End Function

Public Function Rs27(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs27 = ComCall(RealOf(This), 27, A, B, C)
End Function

Public Function Rs28(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs28 = ComCall(RealOf(This), 28, A, B, C)
End Function

Public Function Rs29(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs29 = ComCall(RealOf(This), 29, A, B, C)
End Function

Public Function Rs30(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs30 = ComCall(RealOf(This), 30, A, B, C)
End Function

Public Function Rs31(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs31 = ComCall(RealOf(This), 31, A, B, C)
End Function

Public Function Rs32(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs32 = ComCall(RealOf(This), 32, A, B, C)
End Function

Public Function Rs33(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs33 = ComCall(RealOf(This), 33, A, B, C)
End Function

Public Function Rs34(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs34 = ComCall(RealOf(This), 34, A, B, C)
End Function

Public Function Rs35(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs35 = ComCall(RealOf(This), 35, A, B, C)
End Function

Public Function Rs36(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs36 = ComCall(RealOf(This), 36, A, B, C)
End Function

Public Function Rs37(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs37 = ComCall(RealOf(This), 37, A, B, C)
End Function

Public Function Rs38(ByVal This As LongLong, ByVal NewPlace As Single) As Long
    Dim g As DataSet, k As Long, other As Long
    Set g = SetOf(This)
    On Error GoTo Failed
    k = g.Before(28, other)
    If k = 2 Then Exit Function
    g.Real.PercentPosition = NewPlace
    If k = 0 Then g.After 28
    Exit Function
Failed:
    Rs38 = ComTell(RS_LO, RS_HI)
End Function

Public Function Rs39(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs39 = ComCall(RealOf(This), 39, A, B, C)
End Function

Public Function Rs40(ByVal This As LongLong, ByVal A As LongLong) As Long
    Rs40 = Around(This, 29, 40, A, 0)
End Function

Public Function Rs41(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs41 = ComCall(RealOf(This), 41, A, B, C)
End Function

Public Function Rs42(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs42 = ComCall(RealOf(This), 42, A, B, C)
End Function

Public Function Rs43(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs43 = ComCall(RealOf(This), 43, A, B, C)
End Function

Public Function Rs44(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs44 = ComCall(RealOf(This), 44, A, B, C)
End Function

Public Function Rs45(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs45 = ComCall(RealOf(This), 45, A, B, C)
End Function

Public Function Rs46(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs46 = ComCall(RealOf(This), 46, A, B, C)
End Function

Public Function Rs47(ByVal This As LongLong) As Long
    Rs47 = Around(This, 12, 47, 0, 0)
End Function

Public Function Rs48(ByVal This As LongLong) As Long
    Rs48 = Around(This, 5, 48, 0, 0)
End Function

Public Function Rs49(ByVal This As LongLong) As Long
    Rs49 = Around(This, 10, 49, 0, 0)
End Function

Public Function Rs50(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs50 = ComCall(RealOf(This), 50, A, B, C)
End Function

Public Function Rs51(ByVal This As LongLong) As Long
    Rs51 = Around(This, 7, 51, 0, 0)
End Function

Public Function Rs52(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs52 = ComCall(RealOf(This), 52, A, B, C)
End Function

Public Function Rs53(ByVal This As LongLong, ByVal A As LongLong) As Long
    Rs53 = Around(This, 8, 53, A, 0)
End Function

Public Function Rs54(ByVal This As LongLong, ByVal A As LongLong) As Long
    Rs54 = Around(This, 8, 54, A, 0)
End Function

Public Function Rs55(ByVal This As LongLong, ByVal A As LongLong) As Long
    Rs55 = Around(This, 8, 55, A, 0)
End Function

Public Function Rs56(ByVal This As LongLong, ByVal A As LongLong) As Long
    Rs56 = Around(This, 8, 56, A, 0)
End Function

Public Function Rs57(ByVal This As LongLong) As Long
    Rs57 = Around(This, 1, 57, 0, 0)
End Function

Public Function Rs58(ByVal This As LongLong) As Long
    Rs58 = Around(This, 4, 58, 0, 0)
End Function

Public Function Rs59(ByVal This As LongLong) As Long
    Rs59 = Around(This, 3, 59, 0, 0)
End Function

Public Function Rs60(ByVal This As LongLong) As Long
    Rs60 = Around(This, 2, 60, 0, 0)
End Function

Public Function Rs61(ByVal This As LongLong, ByVal A1 As LongLong, ByVal A2 As LongLong, ByVal A3 As LongLong, ByVal A4 As LongLong, ByVal A5 As LongLong, ByVal A6 As LongLong, ByVal A7 As LongLong, _
    ByVal A8 As LongLong, ByVal A9 As LongLong, ByVal A10 As LongLong, ByVal A11 As LongLong, ByVal A12 As LongLong, ByVal A13 As LongLong, ByVal A14 As LongLong) As Long
    Dim k As Long, other As Long
    On Error GoTo Failed
    k = SetOf(This).Before(8, other)
    If k = 2 Then Exit Function
    Rs61 = ComCall(RealOf(This), 61, A1, A2, A3, A4, A5, A6, A7, A8, A9, A10, A11, A12, A13, A14)
    If Rs61 >= 0 And k = 0 Then SetOf(This).After 8
    Exit Function
Failed:
    Rs61 = ComTell(RS_LO, RS_HI)
End Function

Public Function Rs62(ByVal This As LongLong) As Long
    Rs62 = Around(This, 6, 62, 0, 0)
End Function

Public Function Rs63(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs63 = ComCall(RealOf(This), 63, A, B, C)
End Function

Public Function Rs64(ByVal This As LongLong, ByVal A As LongLong) As Long
    Rs64 = Around(This, 13, 64, A, 0)
End Function

Public Function Rs65(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Rs65 = Around(This, 15, 65, A, B)
End Function

Public Function Rs66(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs66 = ComCall(RealOf(This), 66, A, B, C)
End Function

Public Function Rs67(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs67 = ComCall(RealOf(This), 67, A, B, C)
End Function

Public Function Rs68(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs68 = ComCall(RealOf(This), 68, A, B, C)
End Function

Public Function Rs69(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs69 = ComCall(RealOf(This), 69, A, B, C)
End Function

Public Function Rs70(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs70 = ComCall(RealOf(This), 70, A, B, C)
End Function

Public Function Rs71(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs71 = ComCall(RealOf(This), 71, A, B, C)
End Function

Public Function Rs72(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs72 = ComCall(RealOf(This), 72, A, B, C)
End Function

Public Function Rs73(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs73 = ComCall(RealOf(This), 73, A, B, C)
End Function

Public Function Rs74(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs74 = ComCall(RealOf(This), 74, A, B, C)
End Function

Public Function Rs75(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs75 = ComCall(RealOf(This), 75, A, B, C)
End Function

Public Function Rs76(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs76 = ComCall(RealOf(This), 76, A, B, C)
End Function

Public Function Rs77(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs77 = ComCall(RealOf(This), 77, A, B, C)
End Function

Public Function Rs78(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs78 = ComCall(RealOf(This), 78, A, B, C)
End Function

Public Function Rs79(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs79 = ComCall(RealOf(This), 79, A, B, C)
End Function

Public Function Rs80(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs80 = ComCall(RealOf(This), 80, A, B, C)
End Function

Public Function Rs81(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs81 = ComCall(RealOf(This), 81, A, B, C)
End Function

Public Function Rs82(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs82 = ComCall(RealOf(This), 82, A, B, C)
End Function

Public Function Rs83(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs83 = ComCall(RealOf(This), 83, A, B, C)
End Function

Public Function Rs84(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs84 = ComCall(RealOf(This), 84, A, B, C)
End Function

Public Function Rs85(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs85 = ComCall(RealOf(This), 85, A, B, C)
End Function

Public Function Rs86(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs86 = ComCall(RealOf(This), 86, A, B, C)
End Function

Public Function Rs87(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong, ByVal C As LongLong) As Long
    Rs87 = ComCall(RealOf(This), 87, A, B, C)
End Function

Public Function Rs88(ByVal This As LongLong, ByVal A As LongLong) As Long
    Rs88 = Around(This, 12, 88, A, 0)
End Function

Public Function Rs89(ByVal This As LongLong, ByVal A As LongLong, ByVal B As LongLong) As Long
    Rs89 = Around(This, 6, 89, A, B)
End Function

Public Function Rs90(ByVal This As LongLong, ByVal A As LongLong) As Long
    Rs90 = Around(This, 4, 90, A, 0)
End Function


