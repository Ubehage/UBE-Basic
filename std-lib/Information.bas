Attribute VB_Name = "Information"
' VB6's Information module: Err, and what a Variant holds (14-interaction-info-errors.md "Information about
' values"). A typed argument comes in a Variant of its type.
Option Explicit

' What VarType gives (vbLongLong is VBA's name).
Public Enum VbVarType
    vbEmpty = 0
    vbNull = 1
    vbInteger = 2
    vbLong = 3
    vbSingle = 4
    vbDouble = 5
    vbCurrency = 6
    vbDate = 7
    vbString = 8
    vbObject = 9
    vbError = 10
    vbBoolean = 11
    vbVariant = 12
    vbDataObject = 13
    vbDecimal = 14
    vbByte = 17
    vbLongLong = 20
    vbLong128 = 128
    vbUserDefinedType = 36
    vbArray = 8192
End Enum

Private Type Box
    Word As LongLong
    Value As LongLong
    More As LongLong
End Type

Public Enum VbIMEStatus
    vbIMENoOp = 0
    vbIMEModeNoControl = 0
    vbIMEOn = 1
    vbIMEModeOn = 1
    vbIMEOff = 2
    vbIMEModeOff = 2
    vbIMEDisable = 3
    vbIMEModeDisable = 3
    vbIMEHiragana = 4
    vbIMEModeHiragana = 4
    vbIMEKatakanaDbl = 5
    vbIMEModeKatakana = 5
    vbIMEKatakanaSng = 6
    vbIMEModeKatakanaHalf = 6
    vbIMEAlphaDbl = 7
    vbIMEModeAlphaFull = 7
    vbIMEAlphaSng = 8
    vbIMEModeAlpha = 8
    vbIMEModeHangulFull = 9
    vbIMEModeHangul = 10
End Enum

Private Instance As New ErrObject   ' made on first use (safe on threads), kept for the whole program
Private LastInstance As New LastErrorObject

' The error of the running thread, as VB6's ErrObject.
Public Function Err() As ErrObject
    Set Err = Instance
End Function

' The last error raised on the running thread, also after Err was cleared.
Public Function LastError() As LastErrorObject
    Set LastError = LastInstance
End Function

' The last line number before the statement that failed (CodeGen.SetErl), 0 without one.
Public Function Erl() As Long
    Erl = ErrLine()
End Function

' QBasic's sixteen colours.
Public Function QBColor(ByVal Color As Long) As Long
    Select Case Color
    Case 0
    Case 1: QBColor = &H800000
    Case 2: QBColor = &H8000&
    Case 3: QBColor = &H808000
    Case 4: QBColor = &H80
    Case 5: QBColor = &H800080
    Case 6: QBColor = &H8080&
    Case 7: QBColor = &HC0C0C0
    Case 8: QBColor = &H808080
    Case 9: QBColor = &HFF0000
    Case 10: QBColor = &HFF00&
    Case 11: QBColor = &HFFFF00
    Case 12: QBColor = &HFF
    Case 13: QBColor = &HFF00FF
    Case 14: QBColor = &HFFFF&
    Case 15: QBColor = &HFFFFFF
    Case Else: RaiseNumber 5
    End Select
End Function

' More than 255 counts as 255.
Public Function RGB(ByVal Red As Long, ByVal Green As Long, ByVal Blue As Long) As Long
    If Red < 0 Or Green < 0 Or Blue < 0 Then RaiseNumber 5
    If Red > 255 Then Red = 255
    If Green > 255 Then Green = 255
    If Blue > 255 Then Blue = 255
    RGB = Red + Green * 256 + Blue * 65536
End Function

' The state of the keyboard's input method (Chinese, Japanese, Korean), else 0.
Public Function IMEStatus() As VbIMEStatus
    IMEStatus = SysIme()
End Function

Public Function VarType(VarName As Variant) As Long
    Dim b As Box
    VarType = VarTypeNumber(VarSeen(VarPtr(VarName), VarPtr(b)))
End Function

Public Function TypeName(VarName As Variant) As String
    Dim b As Box
    TypeName = VarTypeText(VarSeen(VarPtr(VarName), VarPtr(b)))
End Function

Public Function IsEmpty(Expression As Variant) As Boolean
    Dim b As Box
    IsEmpty = (VarTypeNumber(VarSeen(VarPtr(Expression), VarPtr(b))) = 0)
End Function

Public Function IsNull(Expression As Variant) As Boolean
    Dim b As Box
    IsNull = (VarTypeNumber(VarSeen(VarPtr(Expression), VarPtr(b))) = 1)
End Function

Public Function IsNumeric(Expression As Variant) As Boolean
    Dim b As Box
    IsNumeric = VarIsNumeric(VarSeen(VarPtr(Expression), VarPtr(b)))
End Function

' A Date, or text that reads as a date or a time (a number of days does not).
Public Function IsDate(Expression As Variant) As Boolean
    Dim b As Box
    IsDate = VarIsDate(VarSeen(VarPtr(Expression), VarPtr(b)))
End Function

Public Function IsObject(Expression As Variant) As Boolean
    Dim b As Box
    IsObject = (MemInteger(VarSeen(VarPtr(Expression), VarPtr(b))) = 9)
End Function

Public Function IsError(Expression As Variant) As Boolean
    Dim b As Box
    IsError = (VarTypeNumber(VarSeen(VarPtr(Expression), VarPtr(b))) = 10)
End Function

Public Function IsArray(VarName As Variant) As Boolean
    Dim b As Box
    IsArray = (MemInteger(VarSeen(VarPtr(VarName), VarPtr(b))) >= 8192)
End Function

' An Optional Variant parameter that was not given. (Of a ParamArray the compiler looks whether it is empty.)
Public Function IsMissing(ArgName As Variant) As Boolean
    Dim b As Box, v As LongLong
    v = VarSeen(VarPtr(ArgName), VarPtr(b))
    If MemInteger(v) = 10 Then IsMissing = (MemLong(v + 8) = &H80020004)
End Function
