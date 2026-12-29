VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CondTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Compiler constants: the predefined ones, the project's CondComp, -d on the command line, and a
' module's #Const (vb6-lang/01-language.md "Conditional compilation"). A value is a whole number
' (CK_NUMBER), a Boolean (CK_BOOLEAN, -1 or 0), a String (CK_STRING) or a Double (CK_DOUBLE). After it is filled, a table
' is only read, so the modules of a program may share one table on several threads.
Option Explicit

Private mName() As String       ' lower case
Private mKind() As Long
Private mNum() As Long
Private mStr() As String
Private mCount As Long

Private Sub Class_Initialize()
    ReDim mName(0 To 7): ReDim mKind(0 To 7): ReDim mNum(0 To 7): ReDim mStr(0 To 7)
End Sub

Private Function IndexOf(ByVal Name As String) As Long
    Dim i As Long
    Name = LCase$(Name)
    For i = 0 To mCount - 1
        If mName(i) = Name Then IndexOf = i: Exit Function
    Next
    IndexOf = -1
End Function

' Defines Name, or gives it a new value.
Public Sub SetConst(ByVal Name As String, ByVal Kind As Long, ByVal Num As Long, ByVal TextOf As String)
    Dim i As Long, k As Long
    i = IndexOf(Name)
    If i < 0 Then
        If mCount > UBound(mName) Then
            k = mCount * 2 + 1
            ReDim Preserve mName(0 To k): ReDim Preserve mKind(0 To k)
            ReDim Preserve mNum(0 To k): ReDim Preserve mStr(0 To k)
        End If
        i = mCount
        mCount = mCount + 1
        mName(i) = LCase$(Name)
    End If
    mKind(i) = Kind
    mNum(i) = Num
    mStr(i) = TextOf
End Sub

' The value of Name, if it is defined.
Public Function Find(ByVal Name As String, ByRef Kind As Long, ByRef Num As Long, ByRef TextOf As String) As Boolean
    Dim i As Long
    i = IndexOf(Name)
    If i < 0 Then Exit Function
    Kind = mKind(i)
    Num = mNum(i)
    TextOf = mStr(i)
    Find = True
End Function

' Adds the constants of a list as VB6 writes it, "A = 1 : B = -2" (CondComp=, -d). The values are
' whole numbers, as VB6 takes them there. Returns "" or what is wrong.
Public Function AddList(ByVal Text As String) As String
    Dim parts() As String, i As Long, p As Long, nm As String, vt As String, v As Long
    If Trim$(Text) = "" Then Exit Function
    parts = Split(Text, ":")
    For i = 0 To UBound(parts)
        If Trim$(parts(i)) <> "" Then
            p = InStr(parts(i), "=")
            If p = 0 Then AddList = "the compiler constant " & Trim$(parts(i)) & " has no ""= value""": Exit Function
            nm = Trim$(Left$(parts(i), p - 1))
            vt = Trim$(Mid$(parts(i), p + 1))
            If Not IsName(nm) Then AddList = "'" & nm & "' is not a name for a compiler constant": Exit Function
            If Not WholeNumber(vt, v) Then
                AddList = "the compiler constant " & nm & " needs a whole number (as in VB6), not '" & vt & "'"
                Exit Function
            End If
            SetConst nm, CK_NUMBER, v, ""
        End If
    Next
End Function

Private Function IsName(ByVal S As String) As Boolean
    Dim i As Long, c As String
    If S = "" Then Exit Function
    For i = 1 To Len(S)
        c = Mid$(S, i, 1)
        If Not ((c >= "A" And c <= "Z") Or (c >= "a" And c <= "z") Or c = "_" Or (i > 1 And c >= "0" And c <= "9")) Then
            Exit Function
        End If
    Next
    IsName = True
End Function

' An optional sign and decimal digits that fit a Long.
Private Function WholeNumber(ByVal S As String, ByRef V As Long) As Boolean
    Dim i As Long, neg As Boolean, c As String, d As Long
    On Error GoTo TooLarge
    V = 0
    If Left$(S, 1) = "-" Or Left$(S, 1) = "+" Then
        neg = (Left$(S, 1) = "-")
        S = Trim$(Mid$(S, 2))
    End If
    If S = "" Then Exit Function
    For i = 1 To Len(S)
        c = Mid$(S, i, 1)
        If c < "0" Or c > "9" Then Exit Function
        d = AscW(c) - 48
        If neg Then V = V * 10 - d Else V = V * 10 + d
    Next
    WholeNumber = True
    Exit Function
TooLarge:
End Function
