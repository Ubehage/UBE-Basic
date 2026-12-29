Attribute VB_Name = "EditBox"
' Windows' text box (class EDIT) for systems that have none: the window procedure. What a box is and does is in EditState.cls.
Option Explicit

' The kind of each character for EditBreak: a letter for the kind (A is 0), then how many characters in a row have it, 1 when no number is there.
Private Const KINDS0 As String = "F32CDEFGHFEIJFGKLK2M10K2F3DF27IGJF29IBNFA6BA26OFHG3F5EFBF2HGF2PF6EF524PF3PF18PF32Q79RQ12R7Q13F14KF260Q7F255KBF4GF2928R25" & _
    "6F3008Q13RQ46RQ3F509PF2C11SA4BOB2TF3E2IE3IEF2KFU3BCBA5CH8FE2FV2F6KINV3F12BHB4FB2CWF5A10F13INF14INF17G7HG14HG4HG2HGHG15Q3" & _
    "3F18HF5HF12GF251G2F219UF24ININF14X2F13INF197X4F544X2F6X3F26X3F44XF22XF61X12F4XFX3FX2F3X2F2XF2X3F8XF6X5FX4F2X4F9X4F77E6FD" & _
    "2F4INININININININF79INF31INININININF403INININININININININININF63ININF32INF1026E14B8FBIBF2E2F2E2ININININB4DFB2FB2F5T2B3FB" & _
    "2IB8FBFB2F3D2IJIJIJIJBF34X26FX89F12X214F26X16BNVX2VX2INININININX2ININININVIN2X10Q4Y2X5QX5V2X3FVXVXVXVXVX25VX31VXVXVX6VX6" & _
    "V2F2Q2V4XV2XVXVXVXVX25VX31VXVXVX6VX6V2X4V4XF5X43FR94FX86F9XV16R31FX40F8X16R32X6976F64X20992F3072R11172F12R23F4R49F8452X3" & _
    "66F2X106F806Q16N3V2D2INUF6RQRQRQR2QRQRQROQX5ININININININININX2INX7N2VFV4XINININX8FXGHXF147WFVX2GHX2INX2NXVX11V2X3VX27IXN" & _
    "X29IXNXINVIN2VXV10X45V2R31F3R6F2R6F2R6F2R3F3HGX3G2F18A3BF3"
' For each kind, 7 hexadecimal digits: bit k is set when a row may begin between it and one of kind k.
Private Const BREAKS As String = "08881C0098D1E01B8D9F309891E0000000008881C001880C009880C00000000098810009881C0098D1E00888900" & _
    "09891200000000000000008881C000000000F8FFFB09091E008891E009891E0000000008891600000000"
Private mKinds(0 To 65535) As Byte
Private mBreaks(0 To 24) As Long

' Tests set EditPretend: the clipboard is then the text in EditPretended, and the real one is not touched.
Public EditPretend As Boolean
Public EditPretended As String

Public Function EditProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr
    Dim e As EditState, p As LongLong
    p = Win32.GetWindowLongPtrW(hWnd, 0)
    If p = 0 Then
        If Msg = 129 Then                                                ' WM_NCCREATE
            Set e = New EditState
            ObjAddRef ObjPtr(e)
            Win32.SetWindowLongPtrW hWnd, 0, ObjPtr(e)
            e.Start hWnd, L
        End If
        EditProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
        Exit Function
    End If
    Set e = StateAt(p)                                                   ' (held: a program may destroy the window in an event)
    If Msg = 130 Then                                                    ' WM_NCDESTROY
        Win32.SetWindowLongPtrW hWnd, 0, 0
        e.Finish
        ObjRelease p
    ElseIf e.Message(Msg, W, L, EditProc) Then
        Exit Function
    End If
    EditProc = Win32.DefWindowProcW(hWnd, Msg, W, L)
End Function

Private Function StateAt(ByVal Address As LongLong) As EditState
    Dim e As EditState
    MemLongLong(VarPtr(e)) = Address      ' borrowed
    Set StateAt = e
    MemLongLong(VarPtr(e)) = 0
End Function

' The clipboard's text. When another program keeps the clipboard, nothing happens.
Public Function EditClip() As String
    If EditPretend Then EditClip = EditPretended: Exit Function
    On Error Resume Next
    If SysClip.ClipHas(13) Then EditClip = SysClip.ClipText(13)          ' CF_UNICODETEXT
End Function

Public Sub SetEditClip(ByVal Text As String)
    If EditPretend Then EditPretended = Text: Exit Sub
    On Error Resume Next
    SysClip.ClipOpen
    If Err.Number <> 0 Then Exit Sub
    SysClip.ClipEmpty
    SysClip.ClipClose
    SysClip.ClipSetText Text
End Sub

Public Function EditCanPaste() As Boolean
    If EditPretend Then EditCanPaste = EditPretended <> "" Else EditCanPaste = SysClip.ClipHas(13)
End Function

' May a row, or a word, begin between these two characters? (As Windows has it, by the rules of Unicode's line breaking; not for the scripts
' that need a dictionary.)
Public Function EditBreak(ByVal A As Long, ByVal B As Long) As Boolean
    If mBreaks(0) = 0 Then ReadKinds
    EditBreak = (mBreaks(mKinds(A)) And 2 ^ mKinds(B)) <> 0
End Function

Private Sub ReadKinds()
    Dim s As String, i As Long, c As Long, n As Long, kind As Long, code As Long
    s = KINDS0 & "A"
    kind = -1
    For i = 1 To Len(s)
        c = Asc(Mid$(s, i, 1))
        If c < 65 Then
            n = n * 10 + c - 48
        Else
            If n = 0 Then n = 1
            If kind >= 0 Then
                For code = code To code + n - 1: mKinds(code) = kind: Next
            End If
            kind = c - 65: n = 0
        End If
    Next
    For i = &HD800& To &HDFFF&: mKinds(i) = mKinds(&H4E00): Next          ' (what stands there is mostly pictures)
    For i = 24 To 0 Step -1: mBreaks(i) = CLng("&H" & Mid$(BREAKS, i * 7 + 1, 7)): Next
End Sub

' Does the character belong to the one before it (accents and the like)?
Public Function EditJoins(ByVal Code As Long) As Boolean
    Select Case Code
    Case &H300 To &H36F, &H483 To &H489, &H1AB0 To &H1AFF, &H1DC0 To &H1DFF, &H20D0& To &H20F0&, &H302A& To &H302D&, _
        &H3099&, &H309A&, &HFE00& To &HFE0F&, &HFE20& To &HFE2F&
        EditJoins = True
    End Select
End Function
