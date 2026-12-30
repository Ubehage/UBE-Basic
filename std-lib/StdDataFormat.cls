VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StdDataFormat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "?"
' How a bound control shows the value of its field, and how what it holds becomes that value again (vb6-lang/23-components.md "DataFormat"): the
' class of VB6's component MSSTDFMT.DLL. Controls may share one. A change is seen when the next record is shown, as in VB6.
Option Explicit

Public Event Changed()
Public Event Format(ByVal DataValue As StdDataValue)
Public Event UnFormat(ByVal DataValue As StdDataValue)

Private mType As FormatType
Private mFormat As String
Private mTrue As Variant
Private mFalse As Variant
Private mNull As Variant
Private mDay As FirstDayOfWeek
Private mWeek As FirstWeekOfYear

Private Sub Class_Initialize()
    mTrue = True
    mFalse = False
    mNull = ""
End Sub

Public Property Get [Type]() As FormatType
    [Type] = mType
End Property

Public Property Let [Type](ByVal NewType As FormatType)
    If NewType < 0 Or NewType > 6 Then RaiseNumber 5
    If NewType = mType Then Exit Property
    mType = NewType
    RaiseEvent Changed
End Property

' (Of a general one it makes a custom one.)
Public Property Get Format() As String
    Format = mFormat
End Property

Public Property Let Format(ByVal NewFormat As String)
    mFormat = NewFormat
    If mType = fmtGeneral Then mType = fmtCustom
    RaiseEvent Changed
End Property

Public Property Get TrueValue() As Variant
    TrueValue = mTrue
End Property

Public Property Let TrueValue(ByVal NewValue As Variant)
    mTrue = NewValue
    RaiseEvent Changed
End Property

Public Property Get FalseValue() As Variant
    FalseValue = mFalse
End Property

Public Property Let FalseValue(ByVal NewValue As Variant)
    mFalse = NewValue
    RaiseEvent Changed
End Property

Public Property Get NullValue() As Variant
    NullValue = mNull
End Property

Public Property Let NullValue(ByVal NewValue As Variant)
    mNull = NewValue
    RaiseEvent Changed
End Property

Public Property Get FirstDayOfWeek() As FirstDayOfWeek
    FirstDayOfWeek = mDay
End Property

Public Property Let FirstDayOfWeek(ByVal NewDay As FirstDayOfWeek)
    If NewDay < 0 Or NewDay > 7 Then RaiseNumber 5
    mDay = NewDay
    RaiseEvent Changed
End Property

Public Property Get FirstWeekOfYear() As FirstWeekOfYear
    FirstWeekOfYear = mWeek
End Property

Public Property Let FirstWeekOfYear(ByVal NewWeek As FirstWeekOfYear)
    If NewWeek < 0 Or NewWeek > 3 Then RaiseNumber 5
    mWeek = NewWeek
    RaiseEvent Changed
End Property

' What a .frm says of it.
Friend Sub FromFile(ByVal Kind As Long, ByVal Text As String, ByVal Has As Boolean, ByVal ForTrue As Variant, ByVal ForFalse As Variant, _
    ByVal ForNull As Variant, ByVal Day As Long, ByVal Week As Long)
    If Kind >= 0 And Kind <= 6 Then mType = Kind
    mFormat = Text
    If Has Then mTrue = ForTrue: mFalse = ForFalse: mNull = ForNull
    If Day >= 0 And Day <= 7 Then mDay = Day
    If Week >= 0 And Week <= 3 Then mWeek = Week
End Sub

Friend Sub CopyOf(ByVal Other As StdDataFormat)
    FromFile Other.Type, Other.Format, Other.HasValues, Other.TrueValue, Other.FalseValue, Other.NullValue, Other.FirstDayOfWeek, Other.FirstWeekOfYear
End Sub

' The program gave one of these three.
Friend Property Get HasValues() As Boolean
    HasValues = True
    If VarType(mTrue) <> vbBoolean Or VarType(mFalse) <> vbBoolean Or IsText(mNull) Then Exit Property
    HasValues = Not mTrue Or mFalse
End Property

' ---------------------------------------------------------------- for DataBinding

' The value V of a field as Target shows it, in V. False: it cannot have this format.
Friend Function Shown(ByRef V As Variant, ByVal Target As Object) As Boolean
    Dim d As StdDataValue, none As Boolean
    none = IsNull(V)
    On Error GoTo Unfit
    If mType = fmtCustom And mFormat <> "" Then
        If none And IsText(mNull) Then V = mNull Else V = Strings.Format(V, mFormat, mDay, mWeek)
        none = False
    ElseIf mType = fmtBoolean And HasValues Then
        If none Then
            V = mNull
        ElseIf CBool(V) Then
            V = mTrue
        Else
            V = mFalse
        End If
        none = False
    End If
    On Error GoTo 0
    Set d = New StdDataValue
    If Not none Then d.Value = V
    Set d.TargetObject = Target
    RaiseEvent Format(d)
    V = d.Value
    If none And IsEmpty(V) Then V = Null
    Shown = True
Unfit:
End Function

' The value V of Target as it goes into its field, whose values have the type Kind (0: that is not known).
Friend Function Unshown(ByVal V As Variant, ByVal Target As Object, ByVal Kind As Long) As Variant
    Dim d As StdDataValue, n As Variant, t As Date
    Set d = New StdDataValue
    d.Value = V
    Set d.TargetObject = Target
    RaiseEvent UnFormat(d)
    V = d.Value
    If mType <> fmtGeneral And Not (IsNull(V) Or IsObject(V) Or IsArray(V)) Then
        If mType = fmtBoolean And HasValues Then
            If IsLike(V, mTrue) Then
                V = True
            ElseIf IsLike(V, mFalse) Then
                V = False
            ElseIf IsLike(V, mNull) Then
                V = Null
            Else
                RaiseNumber 13
            End If
        ElseIf IsLike(V, mNull) Then
            V = Null
        ElseIf VarType(V) = vbString Then
            Select Case Kind
            Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte, vbLongLong
                If NumberFrom(V, n) Then V = n Else If DateFrom(V, t) Then V = CDbl(t) Else RaiseNumber 13
                If Kind = vbSingle Or Kind = vbDouble Then V = CDbl(V)
            Case vbDate
                If DateFrom(V, t) Then V = t Else If NumberFrom(V, n) Then V = CDate(CDbl(n)) Else RaiseNumber 13
            Case vbBoolean
                V = CBool(V)
            End Select
        End If
    End If
    Unshown = V
End Function

Private Function IsText(ByVal V As Variant) As Boolean
    If Not (IsEmpty(V) Or IsNull(V)) Then IsText = (CStr(V) <> "")
End Function

Private Function IsLike(ByVal V As Variant, ByVal Given As Variant) As Boolean
    If IsNull(Given) Then Exit Function
    IsLike = (StrComp(CStr(V), CStr(Given), vbTextCompare) = 0)
End Function
