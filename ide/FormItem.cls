VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FormItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A form, a control or a menu in the head of a form's file: its lines as they stand there, and what is on it (ide/DESIGN.md "The designer").
' A line that nobody changes stays as it is, also one that the IDE does not know.
Option Explicit

Public Class As String              ' as written: VB.TextBox, Project1.Meter
Public Name As String
Public Parent As FormItem           ' Nothing: the form itself
Public Kids As Collection           ' in the order of the file: the one in front first, the ones without a window after those that have one, then the menus
Public Tail As String               ' what stands after the name on its Begin line (VB6: a blank)
Public Tag As Long                  ' for the one who looks at the tree
Public Live As PropertyBag          ' of a control of the project or a library: what the live one said last (LiveDesk); Nothing: nothing yet

Private mKey() As String            ' per line, or block of lines, the property in small letters
Private mRaw() As String            ' and its text without the indentation of the item, with the line ends
Private mCount As Long

Private Sub Class_Initialize()
    Set Kids = New Collection
    ReDim mKey(0 To 15): ReDim mRaw(0 To 15)
    Tail = " "
End Sub

' TextBox; "" when it is not one of VB's own.
Public Property Get OwnClass1() As String
    OwnClass1 = OwnClass(Class)
End Property

Public Property Get FullName() As String
    Dim s As String
    s = Value("Index")
    FullName = Name & IIf(s = "", "", "(" & s & ")")
End Property

Public Property Get Count() As Long
    Count = mCount
End Property

Public Property Get Key(ByVal Index As Long) As String
    Key = mKey(Index)
End Property

Public Property Get Raw(ByVal Index As Long) As String
    Raw = mRaw(Index)
End Property

' A line (or a block) read from a file, at the end.
Public Sub AddRaw(ByVal Name As String, ByVal Text As String)
    If mCount > UBound(mKey) Then ReDim Preserve mKey(0 To mCount * 2): ReDim Preserve mRaw(0 To mCount * 2)
    mKey(mCount) = LCase$(Name)
    mRaw(mCount) = Text
    mCount = mCount + 1
End Sub

Private Function Find(ByVal Name As String) As Long
    Dim k As Long
    Name = LCase$(Name)
    Find = -1
    For k = 0 To mCount - 1
        If mKey(k) = Name Then Find = k: Exit Function
    Next
End Function

Public Function Has(ByVal Name As String) As Boolean
    Has = Find(Name) >= 0
End Function

' What stands after the "=" without the remark; "" when there is no such line. (Of a block: "".)
Public Function Value(ByVal Name As String) As String
    Dim k As Long
    k = Find(Name)
    If k < 0 Then Exit Function
    Value = ValueIn(mRaw(k))
End Function

' The value of the line Sub in the block Name: Part("Font", "Size").
Public Function Part(ByVal Name As String, ByVal Inner As String) As String
    Dim k As Long, w() As String, i As Long
    k = Find(Name)
    If k < 0 Then Exit Function
    w = Split(mRaw(k), vbLf)
    For i = 1 To UBound(w)
        If LCase$(NameIn(w(i))) = LCase$(Inner) Then Part = ValueIn(w(i)): Exit Function
    Next
End Function

' Writes the line: Text as it goes into the file, with the remark Note. "": takes the line away.
Public Sub PutValue(ByVal Name As String, ByVal Text As String, Optional ByVal Note As String, Optional ByVal LineEnd As String = vbCrLf)
    If Text = "" Then PutRaw Name, "" Else PutRaw Name, FileLine(Name, Text, Note) & LineEnd
End Sub

' "Caption         =   "Text"": as VB6 writes a line.
Public Function FileLine(ByVal Name As String, ByVal Text As String, ByVal Note As String) As String
    FileLine = Name & Space$(IIf(Len(Name) < 16, 16 - Len(Name), 0)) & "=   " & Text
    If Note <> "" Then FileLine = FileLine & IIf(Text = "0" And Note = "False", "   '", "  '") & Note
End Function

' The same for a whole block, whose lines have no indentation of the item.
Public Sub PutRaw(ByVal Name As String, ByVal Text As String)
    Dim k As Long, i As Long, isOwn As Boolean, isCommon As Boolean
    k = Find(Name)
    If Text = "" Then
        If k < 0 Then Exit Sub
        For i = k To mCount - 2
            mKey(i) = mKey(i + 1): mRaw(i) = mRaw(i + 1)
        Next
        mCount = mCount - 1
        Exit Sub
    End If
    If k >= 0 Then mRaw(k) = Text: Exit Sub
    ' where the alphabet puts it. What a control of a library writes itself comes after what every control has.
    isOwn = (OwnClass(Class) <> "")
    If Not isOwn Then isCommon = IsShared(LCase$(Name))
    For k = 0 To mCount - 1
        If isOwn Then
            If mKey(k) > LCase$(Name) Then Exit For
        ElseIf IsShared(mKey(k)) Then
            If isCommon And mKey(k) > LCase$(Name) Then Exit For
        Else
            If isCommon Or mKey(k) > LCase$(Name) Then Exit For
        End If
    Next
    AddRaw "", ""
    For i = mCount - 1 To k + 1 Step -1
        mKey(i) = mKey(i - 1): mRaw(i) = mRaw(i - 1)
    Next
    mKey(k) = LCase$(Name): mRaw(k) = Text
End Sub

' Every control on a form has it, also one of a library.
Private Function IsShared(ByVal Key As String) As Boolean
    Dim info As PropInfo
    IsShared = FindProp("*", Key, info)
End Function

Public Property Get Num(ByVal Name As String, ByVal Default As Double) As Double
    Dim s As String
    s = Value(Name)
    If s = "" Then Num = Default Else If UCase$(Left$(s, 2)) = "&H" Then Num = Val(Replace(s, "&H", "&H")) Else Num = Val(s)
End Property

' The lines that only its control knows, for the one that is made to be shown; without what a component writes of itself (_ExtentX).
Public Function IsOwnLine(ByVal Index As Long) As Boolean
    If OwnClass(Class) <> "" Or Left$(mKey(Index), 1) = "_" Then Exit Function
    IsOwnLine = Not IsShared(mKey(Index))
End Function

' A copy with all that is on it.
Public Function Copy() As FormItem
    Dim k As Long, c As FormItem, d As FormItem
    Set Copy = New FormItem
    Copy.Class = Class: Copy.Name = Name: Copy.Tail = Tail
    For k = 0 To mCount - 1
        Copy.AddRaw mKey(k), mRaw(k)
    Next
    For Each c In Kids
        Set d = c.Copy()
        Set d.Parent = Copy
        Copy.Kids.Add d
    Next
End Function

Private Function NameIn(ByVal Line As String) As String
    Dim p As Long
    p = InStr(Line, "=")
    If p > 0 Then NameIn = Trim$(Replace(Left$(Line, p - 1), vbTab, " "))
End Function

Private Function ValueIn(ByVal Line As String) As String
    Dim p As Long, i As Long, quoted As Boolean
    If LCase$(Left$(LTrim$(Line), 14)) = "beginproperty " Then Exit Function
    p = InStr(Line, "=")
    If p = 0 Then Exit Function
    Line = Trim$(Replace(Replace(Replace(Mid$(Line, p + 1), vbCr, ""), vbLf, ""), vbTab, IIf(InStr(Line, """") > 0, vbTab, " ")))
    For i = 1 To Len(Line)
        If Mid$(Line, i, 1) = """" Then
            quoted = Not quoted
        ElseIf Mid$(Line, i, 1) = "'" And Not quoted Then
            Exit For
        End If
    Next
    ValueIn = Trim$(Left$(Line, i - 1))
End Function
