VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FarBag"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' The PropertyBag of an ActiveX control whose container has the values by name (IPropertyBag): a web page, a form file.
Option Explicit
Inherits PropertyBag

Private mFar As LongLong          ' its IPropertyBag, as long as the event runs
Private mLog As LongLong
Private mAll As Boolean           ' values that are the same as the default are to be written too

Friend Sub Start(ByVal Bag As LongLong, ByVal Log As LongLong, ByVal All As Boolean)
    mFar = Bag: mLog = Log: mAll = All
End Sub

Friend Sub Finish()
    mFar = 0
End Sub

' The value Name as the container has it, Kind the VT_ that is wanted (0: any). False: it has none.
Friend Function Fetch(ByVal Name As String, ByVal Kind As Long, ByRef Value As Variant) As Boolean
    Dim v(0 To 2) As LongLong, b As PropertyBag, a As Variant, d() As Byte
    If mFar = 0 Then FormError 398
    v(0) = Kind
    If ComCall(mFar, 3, StrPtr(Name), VarPtr(v(0)), mLog) < 0 Then Exit Function
    If (v(0) And 65535) = 0 Then Exit Function
    ValueIn VarPtr(a), VarPtr(v(0))
    ValueDrop VarPtr(v(0))
    If VarType(a) = vbArray + vbByte Then
        ' (a font or a picture: PutOut wrote it)
        d = a
        If UBound(d) > 8 Then
            If d(0) = &H93 And d(1) = &HB2 And d(2) = 0 And d(3) = 0 Then
                Set b = New PropertyBag
                b.Contents = d
                Set Value = b.ReadProperty("o", Nothing)
                Fetch = True
                Exit Function
            End If
        End If
    End If
    If IsObject(a) Then Set Value = a Else Value = a
    Fetch = True
End Function

Friend Sub PutOut(ByVal Name As String, ByVal Value As Variant)
    Dim v(0 To 2) As LongLong, b As PropertyBag, a As Variant, hr As Long
    If mFar = 0 Then FormError 398
    If IsObject(Value) Then
        Set b = New PropertyBag
        b.WriteProperty "o", Value
        a = b.Contents
    Else
        a = Value
    End If
    ValueOut VarPtr(v(0)), VarPtr(a)
    hr = ComCall(mFar, 4, StrPtr(Name), VarPtr(v(0)))
    ValueDrop VarPtr(v(0))
End Sub

Public Function ReadProperty(ByVal Name As String, Optional ByVal DefaultValue As Variant) As Variant
    Dim k As Long, v As Variant
    If Name = "" Then RaiseNumber 5
    If Not IsMissing(DefaultValue) Then If Not IsObject(DefaultValue) Then k = VarType(DefaultValue)
    If k = 1 Or k >= vbArray Then k = 0
    If Not Fetch(Name, k, v) Then
        If IsMissing(DefaultValue) Then Err.Raise 327, , "Data value named '" & Name & "' not found"
        If IsObject(DefaultValue) Then Set ReadProperty = DefaultValue Else ReadProperty = DefaultValue
    ElseIf IsObject(v) Then
        Set ReadProperty = v
    Else
        ReadProperty = v
    End If
End Function

Public Sub WriteProperty(ByVal Name As String, ByVal Value As Variant, Optional ByVal DefaultValue As Variant)
    If Name = "" Then RaiseNumber 5
    If Not mAll And Not IsMissing(DefaultValue) Then If IsSame(Value, DefaultValue) Then Exit Sub
    PutOut Name, Value
End Sub
