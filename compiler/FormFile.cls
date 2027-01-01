VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FormFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A form's file (.frm; compiler/DESIGN.md "Forms"): what its header says becomes UBE source after the user's own code, so no
' program carries a reader of form files. The header's lines become empty ones: the user's code keeps its line numbers. Names in
' the made code that a program must not hit are in brackets and start with "@"; "~" before a class means std-lib's.
Option Explicit

Public BaseClass As String       ' what the form is: Form, MDIForm, UserControl, PropertyPage or UserDocument
Public IsControl As Boolean      ' it is a UserControl's file (.ctl)
Public IsPage As Boolean         ' it is a PropertyPage's file (.pag)
Public IsDocument As Boolean     ' it is a UserDocument's file (.dob)
Public DocNames As String        ' "name|name|": the program's UserDocuments
Public PageNames As String       ' of a UserControl: its property pages, with | between them
Public LookNames As String       ' and its properties that the standard pages show: in small letters, with | after each
Public BoundNames As String      ' and those that can show a field of a record, in the same way
Public OwnPages As String        ' "|name|name|": and its property pages, in small letters
Public OwnControls As String     ' "|name|name|": the program's UserControls
Public HasGtk As Boolean         ' the project has GtkControls=1
Public HostLines As String       ' the Object= lines of its header, a line each: the number of the line, a blank, what it says
Public FarControls As String     ' "|Library.Class|...": the ActiveX controls on it
Public Predeclared As Boolean    ' Attribute VB_PredeclaredId = True
Public Exposed As Boolean        ' Attribute VB_Exposed = True
Public NotCreatable As Boolean   ' Attribute VB_Creatable = False
Public Description As String     ' Attribute VB_Description

Private mDiag As Diagnostics
Private mFile As String
Private mFolder As String           ' the folder of the form's file, with its separator
Private mFrx As String              ' the .frx file read last, and its bytes
Private mFrxBytes() As Byte
Private mFrxSize As Long
Private mData() As Byte             ' what the made code takes from .frx files, one after another; each has a start and a size
Private mDataEnd As Long
Private mDataStart() As Long
Private mDataCount As Long
Private mIconData As Long           ' the number of the form's own icon among them, or -1
Private mToolData As Long           ' and that of a UserControl's ToolboxBitmap
Private mMaps As String             ' and the pages that single properties have: "property:page|..."
Private mOwn As String              ' a UserControl's own properties in the header that are True: |name| of each
Private mLines() As String
Private mAt As Long                 ' the line being read (from 0)
Private mOut As TextBuilder
Private mOutLine() As Long          ' per made line the line of the header it comes from (from 1)
Private mOutCount As Long
Private mDecls As String            ' the made variables, a line each, with the header's lines in mDeclLine
Private mDeclLine() As Long
Private mDeclCount As Long
Private Const MAKE_LINES As Long = 200        ' of a part of @make
Private mSets As TextBuilder        ' @make so far, with its lines in mSetLine
Private mSetLine() As Long
Private mSetCount As Long
Private mNames As String            ' the names of the controls, "|" after each
Private mArrays As String           ' those of the control arrays, each with "=" and its class
Private mElements As String      ' the elements of control arrays so far: |Name(Index)| of each
Private mJoins As Boolean           ' a control has a DataSource
Private mGtk As Boolean             ' the form is one that GTK draws
Private mArrayNew As String         ' and the lines of @new for them

Private Sub Class_Initialize()
    mArrays = "|"
    ReDim mOutLine(0 To 255): ReDim mSetLine(0 To 255): ReDim mDeclLine(0 To 63)
    ReDim mData(0 To 1023): ReDim mDataStart(0 To 15)
    mIconData = -1
    mToolData = -1
    Set mOut = New TextBuilder
    Set mSets = New TextBuilder
End Sub

' The source to compile for the form file Text.
Public Function Convert(ByVal Text As String, ByVal FileName As String, ByVal Diag As Diagnostics) As String
    Dim i As Long, w As String, code As TextBuilder, sc As String
    Set mDiag = Diag
    mFile = FileName
    i = InStrRev(FileName, PathSeparator())
    If PathSeparator() = "\" Then If InStrRev(FileName, "/") > i Then i = InStrRev(FileName, "/")
    mFolder = Left$(FileName, i)
    Text = Replace(Text, vbCrLf, vbLf)
    Text = Replace(Text, vbCr, vbLf)
    If Right$(Text, 1) = vbLf Then Text = Left$(Text, Len(Text) - 1)
    mLines = Split(Text, vbLf)
    Do While mAt <= UBound(mLines)
        w = LCase$(Trim$(mLines(mAt)))
        If Left$(w, 6) = "begin " Then
            ReadForm
        ElseIf Left$(w, 10) = "attribute " Then
            w = Replace(w, " ", "")
            If w = "attributevb_predeclaredid=true" Then Predeclared = True
            If w = "attributevb_exposed=true" Then Exposed = True
            If w = "attributevb_creatable=false" Then NotCreatable = True
            If Left$(w, 24) = "attributevb_description=" Then
                w = Trim$(Mid$(mLines(mAt), InStr(mLines(mAt), "=") + 1))
                If Len(w) > 2 Then Description = Replace(Mid$(w, 2, Len(w) - 2), """""", """")
            End If
        ElseIf Left$(w, 8) = "version " Or w = "" Then
        ElseIf Left$(w, 6) = "object" And InStr(w, "=") > 0 Then
            HostLines = HostLines & CStr(mAt + 1) & " " & Trim$(Mid$(mLines(mAt), InStr(mLines(mAt), "=") + 1)) & vbLf
        Else
            Exit Do
        End If
        mAt = mAt + 1
    Loop
    If BaseClass = "" Then
        BaseClass = "Form"
        If IsControl Then BaseClass = "UserControl"
        If IsPage Then BaseClass = "PropertyPage"
        If IsDocument Then BaseClass = "UserDocument"
        If mDiag.Count = 0 Then mDiag.Add mFile, 1, "this is not a " & BaseClass & "'s file (it has no line that begins with Begin VB." & BaseClass & ")"
    End If
    If IsDocument Then Predeclared = True          ' (a program opens it by its name, as a form)
    Set code = New TextBuilder
    For i = 0 To UBound(mLines)
        If i >= mAt Then code.Append mLines(i)
        code.Append vbLf
    Next
    code.Append mOut.ToText()
    Convert = code.ToText()
End Function

' How many lines the file itself has; those after them are made.
Public Property Get CodeLines() As Long
    CodeLines = UBound(mLines) + 1
End Property

Public Property Get MadeCount() As Long
    MadeCount = mOutCount
End Property

' The line of the header that made line i (from 0) comes from.
Public Property Get MadeLine(ByVal i As Long) As Long
    MadeLine = mOutLine(i)
End Property

' The data of .frx files: how many pieces, where piece i starts (piece DataCount: the end), the bytes.
Public Property Get DataCount() As Long
    DataCount = mDataCount
End Property

Public Property Get DataStart(ByVal i As Long) As Long
    If i = mDataCount Then DataStart = mDataEnd Else DataStart = mDataStart(i)
End Property

Public Property Get DataByte(ByVal At As Long) As Long
    DataByte = mData(At)
End Property

' The piece that is the form's icon, or -1.
Public Property Get IconData() As Long
    IconData = mIconData
End Property

' The same for a UserControl's ToolboxBitmap.
Public Property Get ToolData() As Long
    ToolData = mToolData
End Property

' The header says that the UserControl's own property Name is Value ("True" or "False").
Public Function Says(ByVal Name As String, ByVal Value As String) As Boolean
    Says = InStr(mOwn, "|" & LCase$(Name & "=" & Value) & "|") > 0
End Function

Private Sub Bad(ByVal Message As String)
    mDiag.Add mFile, mAt + 1, Message
End Sub

' ---------------------------------------------------------------- made text

Private Sub Out(ByVal Text As String, ByVal LineNo As Long)
    If mOutCount > UBound(mOutLine) Then ReDim Preserve mOutLine(0 To mOutCount * 2)
    mOutLine(mOutCount) = LineNo
    mOutCount = mOutCount + 1
    mOut.Append Text & vbLf
End Sub

' A line of @make.
Private Sub Make(ByVal Text As String)
    If mSetCount > UBound(mSetLine) Then ReDim Preserve mSetLine(0 To mSetCount * 2)
    mSetLine(mSetCount) = mAt + 1
    mSetCount = mSetCount + 1
    mSets.Append Text & vbLf
End Sub

' ---------------------------------------------------------------- the header

' The form that begins at this line says MDIChild.
Private Function IsMdiChild() As Boolean
    Dim k As Long, w As String
    For k = mAt + 1 To UBound(mLines)
        w = Replace(LCase$(mLines(k)), " ", "")
        If Left$(w, 5) = "begin" And Left$(w, 13) <> "beginproperty" Or w = "end" Then Exit Function
        If Left$(w, 9) = "mdichild=" Then IsMdiChild = (Val(Mid$(w, 10)) <> 0): Exit Function
    Next
End Function

' Begin VB.Form Name ... End
Private Sub ReadForm()
    Dim cls As String, isChild As Boolean, nm As String, first As Long, made() As String, i As Long, parts As Long, size As Long, depth As Long, w As String
    first = mAt + 1
    If BaseClass <> "" Then Bad "a form file holds one form": Exit Sub
    BeginLine cls, nm
    If IsControl Then
        BaseClass = "UserControl"
        If LCase$(cls) <> "usercontrol" Then Bad "a control's file holds a VB.UserControl, not " & cls: Exit Sub
    ElseIf IsPage Then
        BaseClass = "PropertyPage"
        If LCase$(cls) <> "propertypage" Then Bad "a property page's file holds a VB.PropertyPage, not " & cls: Exit Sub
    ElseIf IsDocument Then
        BaseClass = "UserDocument"
        If LCase$(cls) <> "userdocument" Then Bad "a document's file holds a VB.UserDocument, not " & cls: Exit Sub
    Else
        If LCase$(cls) = "gtkform" Then
            cls = "GtkForm"
            mGtk = True
            If Not HasGtk Then Bad "a GtkForm needs the line GtkControls=1 in the project": BaseClass = "Form": Exit Sub
        End If
        If LCase$(cls) <> "form" And LCase$(cls) <> "mdiform" And Not mGtk Then Bad "a form file holds a VB.Form or a VB.MDIForm, not " & cls: BaseClass = "Form": Exit Sub
        BaseClass = cls
    End If
    If LCase$(cls) = "form" Then isChild = IsMdiChild()
    Out "Inherits [~" & IIf(isChild, "ChildForm", cls) & "]", first
    Out "Friend Sub [@props]()", first
    ' (its own members may have the names of those that it extends)
    Out "With " & IIf(IsControl Or IsPage Or IsDocument, BaseClass, "Me"), first
    Out ".OwnName = """ & nm & """", first
    ReadItems "Me", True, 0
    If mJoins And Not mGtk Then Make "[~Feeds].JoinAll Me"            ' (there is no Data control among GTK's)
    If IsControl Then ReadBinds first
    Out "End With", first
    Out "End Sub", first
    ' (in parts: LLVM takes very long over the one long procedure that a form with hundreds of controls and menus would have)
    made = Split(mSets.ToText(), vbLf)
    For i = 0 To mSetCount - 1
        If size = 0 Then Out "Friend Sub [@make" & parts & "]()", first
        Out made(i), mSetLine(i)
        size = size + 1
        w = LCase$(Left$(LTrim$(made(i)), 8))
        If Left$(w, 5) = "with " Then depth = depth + 1
        If w = "end with" Then depth = depth - 1
        If (size >= MAKE_LINES And depth = 0) Or i = mSetCount - 1 Then Out "End Sub", first: size = 0: parts = parts + 1
    Next
    Out "Friend Sub [@make]()", first
    For i = 0 To parts - 1
        Out "[@make" & i & "]", first
    Next
    Out "End Sub", first
    If isChild Then
        Out "Friend Function [@mdi]() As [~Form]", first
        Out "Set [@mdi] = [@MDIForm]", first
        Out "End Function", first
    End If
    If IsDocument Then WriteDocument nm, first
    made = Split(mDecls, vbLf)
    For i = 0 To mDeclCount - 1
        Out made(i), mDeclLine(i)
    Next
    If mArrayNew = "" Then Exit Sub
    Out "Friend Function [@new](ByVal Name As String) As [~" & IIf(mGtk, "GtkControl", "Control") & "]", first
    Out "Select Case Name", first
    made = Split(mArrayNew, vbLf)
    For i = 0 To UBound(made) - 1
        Out made(i), first
    Next
    Out "End Select", first
    Out "End Function", first
End Sub

' What std-lib's UserDocument.cls asks a document: that it begins (Compilation.ClassEvent), the program's document Name (Fresh: another one
' than the one that has its name), and that its name is to mean a new one from now on.
Private Sub WriteDocument(ByVal Name As String, ByVal LineNo As Long)
    Dim all() As String, i As Long
    Out "Private Sub [@born]()", LineNo
    Out "Me.BeginLife", LineNo
    Out "End Sub", LineNo
    Out "Friend Function [@doc](ByVal Name As String, ByVal Fresh As Boolean) As [~UserDocument]", LineNo
    Out "Select Case Name", LineNo
    all = Split(DocNames, "|")
    For i = 0 To UBound(all) - 1
        Out "Case """ & LCase$(all(i)) & """: If Fresh Then Set [@doc] = New [" & all(i) & "] Else Set [@doc] = [" & all(i) & "]", LineNo
    Next
    Out "End Select", LineNo
    Out "End Function", LineNo
    Out "Friend Sub [@drop]()", LineNo
    Out "If [" & Name & "] Is Me Then Set [" & Name & "] = Nothing", LineNo
    Out "End Sub", LineNo
End Sub

' The class (without "VB.", also of a component that is built in) and the name on a Begin line.
Private Sub BeginLine(ByRef Class As String, ByRef Name As String)
    Dim w As String, p As Long
    w = Trim$(Mid$(Trim$(mLines(mAt)), 6))
    p = InStr(w, " ")
    If p = 0 Then Bad "expected Begin Class Name": Class = w: Exit Sub
    Class = Left$(w, p - 1)
    Name = Trim$(Mid$(w, p + 1))
    If LCase$(Left$(Class, 3)) = "vb." Then Class = Mid$(Class, 4)
    If LCase$(Class) = "sysinfolib.sysinfo" Then Class = "SysInfo"      ' (a component that is built in)
End Sub

' The lines up to End: properties, and controls that stand in Owner (how the made code names it).
' Kept: it is a UserControl of the program (1) or an ActiveX control (2), which reads its own properties from a PropertyBag.
Private Sub ReadItems(ByVal Owner As String, ByVal IsForm As Boolean, ByVal Kept As Long)
    Dim ln As String, w As String, ownScale As Boolean, k As Long, built As Boolean, start As Long
    start = mAt + 1
    ' the size of the drawing area counts only when its scale is the user's own
    For k = mAt + 1 To UBound(mLines)
        w = LCase$(Trim$(mLines(k)))
        If Left$(w, 6) = "begin " Or w = "end" Then Exit For
        If Left$(Replace(w, " ", ""), 11) = "scalemode=0" Then ownScale = True
    Next
    Do
        mAt = mAt + 1
        If mAt > UBound(mLines) Then mAt = UBound(mLines): mDiag.Add mFile, start, "this Begin has no End": Exit Sub
        ln = Spaced(mLines(mAt))
        w = LCase$(ln)
        If w = "end" Then
            If Not IsForm And Not built Then Make ".Built": Make "End With"
            Exit Sub
        ElseIf Left$(w, 6) = "begin " Then
            If Not IsForm And Not built Then Make ".Built": Make "End With"
            built = True
            ReadControl Owner
        ElseIf Left$(w, 14) = "beginproperty " Then
            If Kept <> 0 Then ReadKeptBlock Trim$(Mid$(ln, 15)), Kept Else ReadPropertyBlock Trim$(Mid$(ln, 15)), IsForm
        ElseIf w <> "" Then
            If Kept <> 0 Then ReadKept ln, Kept Else ReadProperty ln, IsForm, ownScale
        End If
    Loop
End Sub

' A line of the declarations.
Private Sub Declare1(ByVal Text As String)
    If mDeclCount > UBound(mDeclLine) Then ReDim Preserve mDeclLine(0 To mDeclCount * 2)
    mDeclLine(mDeclCount) = mAt + 1
    mDeclCount = mDeclCount + 1
    mDecls = mDecls & Text & vbLf
End Sub

' The value of the Index line of the control that begins at this line: it is an element of a control array. "": it has none.
Private Function IndexLine() As String
    Dim k As Long, w As String, inside As Long
    For k = mAt + 1 To UBound(mLines)
        w = LCase$(Spaced(mLines(k)))
        If Left$(w, 14) = "beginproperty " Then
            inside = inside + 1
        ElseIf w = "endproperty" Then
            inside = inside - 1
        ElseIf Left$(w, 6) = "begin " Or w = "end" Then
            Exit Function
        ElseIf inside = 0 And Left$(Replace(w, " ", ""), 6) = "index=" Then
            IndexLine = WithoutRemark(Trim$(Mid$(w, InStr(w, "=") + 1)))
            If Not IsNumeric(IndexLine) Or Val(IndexLine) < 0 Or Val(IndexLine) > 32767 Then Bad "the Index of a control is a number from 0 to 32767": IndexLine = "0"
            Exit Function
        End If
    Next
End Function

' An element of the control array Name (std-lib's ControlArray.cls). The property Name@ gives an element as what it is: the compiler
' reads Name(i) as that (CodeGen.WriteDefault).
Private Sub ReadElement(ByVal Class As String, ByVal Name As String, ByVal Index As String, ByVal Owner As String)
    Dim p As Long, n As String, ty As String
    n = "[" & Name & "]"
    ty = TypeOfClass(Class)
    p = InStr(1, mArrays, "|" & Name & "=", vbTextCompare)
    If p = 0 Then
        mArrays = mArrays & Name & "=" & Class & "|"
        mNames = mNames & Name & "|"
        Declare1 "Public " & n & " As [~" & IIf(mGtk, "GtkControlArray", "ControlArray") & "]"
        Declare1 "Friend Property Get [" & Name & "@](ByVal Index As Integer) As " & ty
        Declare1 "Me.Ready"
        Declare1 "Set [" & Name & "@] = " & n & ".Item(Index)"
        Declare1 "End Property"
        mArrayNew = mArrayNew & "Case """ & Name & """: Set [@new] = New " & ty & vbLf
    ElseIf InStr(1, mArrays, "|" & Name & "=" & Class & "|", vbTextCompare) = 0 Then
        Bad "the controls of the array " & Name & " are of different kinds"
    End If
    Make "If " & n & " Is Nothing Then Set " & n & " = [~" & IIf(mGtk, "GtkData", "FormData") & "].NewArray(Me, """ & Name & """, [@Table](""" & Name & """), [@Offset](""" & Name & """))"
    If InStr(1, mElements, "|" & Name & "(" & Val(Index) & ")|", vbTextCompare) > 0 Then Bad "two controls " & Name & " have the Index " & Val(Index)
    mElements = mElements & "|" & Name & "(" & Val(Index) & ")|"
    Make n & ".Attach " & Index & ", " & Owner & ", False"
    Make "With [" & Name & "@](" & Index & ")"
    ReadItems "[" & Name & "@](" & Index & ")", False, KindOf(Class)
End Sub

' Begin VB.CommandButton Command1 ... End
Private Sub ReadControl(ByVal Owner As String)
    Dim cls As String, nm As String, ix As String
    BeginLine cls, nm
    If nm = "" Then Exit Sub
    If mGtk <> (LCase$(Left$(cls, 3)) = "gtk" And InStr(cls, ".") = 0) Then
        If mGtk Then Bad "a GtkForm holds only controls that GTK draws (VB.GtkCommandButton ...), not " & cls Else Bad cls & " stands only on a GtkForm"
        SkipControl
        Exit Sub
    End If
    If LCase$(BaseClass) = "mdiform" And Owner = "Me" And InStr(cls, ".") = 0 Then
        If InStr("|menu|timer|picturebox|data|sysinfo|", "|" & LCase$(cls) & "|") = 0 Then Bad "a " & cls & " cannot stand on an MDI form itself, only on a PictureBox there"
    End If
    ix = IndexLine()
    If InStr(1, mArrays, "|" & nm & "=", vbTextCompare) = 0 Or ix = "" Then
        If InStr(1, "|" & mNames, "|" & nm & "|", vbTextCompare) > 0 Then Bad "two controls are named " & nm & ", and not each has an Index"
    End If
    If ix <> "" Then ReadElement cls, nm, ix, Owner: Exit Sub
    If InStr(1, "|" & mNames, "|" & nm & "|", vbTextCompare) = 0 Then
        mNames = mNames & nm & "|"
        Declare1 "Public WithEvents [" & nm & "] As " & TypeOfClass(cls)
    End If
    ' (the objects stay when the form is unloaded: a program may keep a control, and using it loads the form again)
    Make "If [" & nm & "] Is Nothing Then Set [" & nm & "] = New " & TypeOfClass(cls)
    Make "With [" & nm & "]"
    Make ".Attach " & Owner & ", """ & nm & """"
    ReadItems "[" & nm & "]", False, KindOf(cls)
End Sub

' The control that begins at this line is not read, nor what stands on it.
Private Sub SkipControl()
    Dim depth As Long, w As String, start As Long
    start = mAt + 1
    depth = 1
    Do While depth > 0
        mAt = mAt + 1
        If mAt > UBound(mLines) Then mAt = UBound(mLines): mDiag.Add mFile, start, "this Begin has no End": Exit Sub
        w = LCase$(Spaced(mLines(mAt)))
        If Left$(w, 6) = "begin " Then depth = depth + 1 Else If w = "end" Then depth = depth - 1
    Loop
End Sub

' As it stands in the source: std-lib's own class, or Library.Class.
Private Function TypeOfClass(ByVal Class As String) As String
    If IsOwn(Class) Then
        TypeOfClass = "[" & Mid$(Class, InStrRev(Class, ".") + 1) & "@]"
    ElseIf InStr(Class, ".") > 0 Then
        TypeOfClass = Class
        If InStr(1, FarControls, "|" & Class & "|", vbTextCompare) = 0 Then FarControls = FarControls & "|" & Class & "|"
    Else
        TypeOfClass = "[~" & Class & "]"
    End If
End Function

' Project.Name is a UserControl of the program.
Private Function IsOwn(ByVal Class As String) As Boolean
    Dim p As Long
    p = InStrRev(Class, ".")
    If p > 0 Then IsOwn = InStr(1, OwnControls, "|" & Mid$(Class, p + 1) & "|", vbTextCompare) > 0
End Function

' 1: a UserControl of the program, 2: an ActiveX control, 0: one of std-lib's.
Private Function KindOf(ByVal Class As String) As Long
    If IsOwn(Class) Then KindOf = 1 Else If InStr(Class, ".") > 0 Then KindOf = 2
End Function

' The properties of a UserControl that can show a field: those whose Attribute Name.VB_MemberFlags says that they are bindable (4), the default one
' (20, hexadecimal) first.
Private Sub ReadBinds(ByVal First As Long)
    Dim i As Long, w As String, nm As String, n As Long, front As String, rest As String
    For i = mAt To UBound(mLines)
        w = Spaced(mLines(i))
        If LCase$(w) Like "attribute *.vb_memberflags*=*""*""" Then
            nm = Trim$(Mid$(w, 11, InStr(w, ".") - 11))
            n = Val("&H" & Mid$(w, InStr(w, """") + 1))
            If (n And &H20) <> 0 Then front = nm & "|" Else If (n And 4) <> 0 Then rest = rest & nm & "|"
        End If
    Next
    BoundNames = LCase$(front & rest)
    If front & rest <> "" Then Out ".BindNames = """ & front & rest & """", First
End Sub

' BeginProperty DataBindings ... of a UserControl or an ActiveX control: for each bound property a block with its name, field, source and member.
Private Sub ReadBindings()
    Dim ln As String, depth As Long, start As Long, p As Long, v As String, had(0 To 3) As String, k As Long, form As String
    start = mAt + 1
    For k = 0 To 3: had(k) = """""": Next
    Do
        mAt = mAt + 1
        If mAt > UBound(mLines) Then mAt = UBound(mLines): mDiag.Add mFile, start, "this BeginProperty has no EndProperty": Exit Sub
        ln = Spaced(mLines(mAt))
        If LCase$(ln) = "endproperty" Then
            If had(0) <> """""" And (had(2) <> """""" Or form <> "") Then
                Make "With .FileBind(" & had(0) & ")"
                Make ".FromFile " & had(1) & ", " & had(2) & ", " & had(3)
                If form <> "" Then Make ".DataFormat.FromFile " & form
                Make "End With"
                If had(2) <> """""" Then mJoins = True
            End If
            form = ""
            For k = 0 To 3: had(k) = """""": Next
            If depth = 0 Then Exit Sub
            depth = depth - 1
        ElseIf LCase$(ln) Like "beginproperty dataformat*" Then
            form = ReadFormat()
        ElseIf LCase$(Left$(ln, 14)) = "beginproperty " Then
            depth = depth + 1
        Else
            p = InStr(ln, "=")
            If p > 1 Then
                v = WithoutRemark(Trim$(Mid$(ln, p + 1)))
                Select Case LCase$(Trim$(Left$(ln, p - 1)))
                Case "propertyname": had(0) = v
                Case "datafield": had(1) = v
                Case "datasource": had(2) = v
                Case "datamember": had(3) = v
                End Select
            End If
        End If
    Loop
End Sub

' BeginProperty DataFormat: the arguments of StdDataFormat.FromFile. (LCID and SubFormatType are for VB6's own dialog.)
Private Function ReadFormat() As String
    Dim ln As String, p As Long, v As String, had(0 To 7) As String, k As Long, start As Long
    had(0) = "0": had(1) = """""": had(2) = "0": had(3) = "True": had(4) = "False": had(5) = """""": had(6) = "0": had(7) = "0"
    start = mAt + 1
    Do
        mAt = mAt + 1
        If mAt > UBound(mLines) Then mAt = UBound(mLines): mDiag.Add mFile, start, "this BeginProperty has no EndProperty": Exit Function
        ln = Spaced(mLines(mAt))
        If LCase$(ln) = "endproperty" Then Exit Do
        p = InStr(ln, "=")
        If p > 1 Then
            v = WithoutRemark(Trim$(Mid$(ln, p + 1)))
            k = InStr("|type             |format           |havetruefalsenull|truevalue        |falsevalue       |nullvalue        |firstdayofweek   |firstweekofyear  |", _
                "|" & Left$(LCase$(Trim$(Left$(ln, p - 1))) & Space$(17), 17) & "|")
            If k > 0 And v <> "" Then had((k - 1) \ 18) = v
        End If
    Loop
    ReadFormat = Join(had, ", ")
End Function

' A property of a UserControl: what every control has is set, all others go into the bag that its ReadProperties gets.
' (An ActiveX control also gets what VB6 wrote about it: _ExtentX, _Version and such.)
Private Sub ReadKept(ByVal Line As String, ByVal Kept As Long)
    Dim p As Long, nm As String, v As String
    p = InStr(Line, "=")
    If p < 2 Then Bad "expected Property = value": Exit Sub
    nm = Trim$(Left$(Line, p - 1))
    If Left$(nm, 1) = "_" And Kept = 1 Then Exit Sub
    If Kept < 3 And InStr(" left top width height tabindex tabstop tag tooltiptext visible helpcontextid whatsthishelpid causesvalidation dragicon dragmode index " & _
        "align default cancel negotiate ", " " & LCase$(nm) & " ") > 0 Then ReadProperty Line, False, True: Exit Sub
    v = WithoutRemark(Trim$(Mid$(Line, p + 1)))
    If Kept < 3 And InStr(" datafield datasource datamember ", " " & LCase$(nm) & " ") > 0 Then
        Make ".BindFirst """ & nm & """, " & v
        If LCase$(nm) = "datasource" Then mJoins = True
        Exit Sub
    End If
    If InStr(1, v, ".frx"":", vbTextCompare) > 0 Then
        If Kept > 1 Then v = FrxBytes(nm, v) Else v = FrxValue("", v)
    ElseIf v = "" Then
        Bad nm & " has no value"
    ElseIf Left$(v, 1) <> """" Then
        v = KeptNumber(v)
    End If
    If v <> "" Then Make ".Keep """ & nm & """, " & v
End Sub

' A number of the type that VB6 reads it as: Integer, Long, Currency, Double.
Private Function KeptNumber(ByVal Text As String) As String
    Dim d As Double
    KeptNumber = Text
    If Left$(Text, 1) = "&" Then
        d = Val(Text)
        If d >= -32768 And d <= 32767 Then KeptNumber = CStr(d)
    ElseIf InStr(Text, ".") > 0 And InStr(1, Text, "e", vbTextCompare) = 0 And Len(Text) - InStr(Text, ".") <= 4 And Len(Text) < 19 Then
        KeptNumber = Text & "@"
    End If
End Function

' BeginProperty Font {...} of one: the bag gets the object. (Kept 3: it is inside another object's.)
Private Sub ReadKeptBlock(ByVal Name As String, ByVal Kept As Long)
    Dim start As Long, ln As String
    start = mAt + 1
    If LCase$(Name) Like "dataformat*" Then Make ".FormatHere.FromFile " & ReadFormat(): Exit Sub
    If LCase$(Name) Like "databindings*" Then ReadBindings: Exit Sub
    If Kept > 1 And InStr(Name, "{") > 0 And InStr(1, Name, "{0BE35203-8F91-11CE-9DE3-00AA004BB851}", vbTextCompare) = 0 Then
        Make "With .KeepObject(""" & Left$(Name, InStr(Name & " ", " ") - 1) & """, """ & Mid$(Name, InStr(Name, "{"), 38) & """)"
        Do
            mAt = mAt + 1
            If mAt > UBound(mLines) Then mAt = UBound(mLines): mDiag.Add mFile, start, "this BeginProperty has no EndProperty": Exit Sub
            ln = Spaced(mLines(mAt))
            If LCase$(ln) = "endproperty" Then Exit Do
            If LCase$(Left$(ln, 14)) = "beginproperty " Then ReadKeptBlock Trim$(Mid$(ln, 15)), 3 Else If ln <> "" Then ReadKept ln, 3
        Loop
        Make "End With"
        Exit Sub
    End If
    If InStr(1, Name, "{0BE35203-8F91-11CE-9DE3-00AA004BB851}", vbTextCompare) = 0 Then
        Bad "only a font can be read as a property here, not " & Name
        Do
            mAt = mAt + 1
            If mAt > UBound(mLines) Then mAt = UBound(mLines): Exit Sub
            ln = LCase$(Spaced(mLines(mAt)))
        Loop Until ln = "endproperty"
        Exit Sub
    End If
    Make "With .KeepFont(""" & Left$(Name, InStr(Name & " ", " ") - 1) & """)"
    Do
        mAt = mAt + 1
        If mAt > UBound(mLines) Then mAt = UBound(mLines): mDiag.Add mFile, start, "this BeginProperty has no EndProperty": Exit Sub
        ln = Spaced(mLines(mAt))
        If LCase$(ln) = "endproperty" Then Exit Do
        If ln <> "" Then ReadProperty ln, False, True
    Loop
    Make "End With"
End Sub

Private Sub ReadProperty(ByVal Line As String, ByVal IsForm As Boolean, ByVal OwnScale As Boolean)
    Dim p As Long, nm As String, v As String
    p = InStr(Line, "=")
    If p < 2 Then Bad "expected Property = value": Exit Sub
    nm = Trim$(Left$(Line, p - 1))
    v = WithoutRemark(Trim$(Mid$(Line, p + 1)))
    Select Case LCase$(nm)
    Case "index"
        If Not IsForm Then Exit Sub
    Case "toolboxbitmap"
        If IsControl And IsForm Then ReadToolbox v: Exit Sub
    Case "propertypages"
        If IsControl And IsForm Then ReadPages v: Exit Sub
    Case "_extentx", "_extenty", "_version"
        Exit Sub                                   ' what a component writes about itself
    Case "lockcontrols"
        Exit Sub                                   ' for the designer
    Case "negotiate"
        If Not IsForm Then Exit Sub                ' of the bars of an OLE object
    Case "datasource"
        nm = "DataSourceName": mJoins = True
    Case "scalewidth", "scaleheight", "scaleleft", "scaletop"
        If Not OwnScale Then Exit Sub
    End Select
    v = ValueText(nm, v)
    If v = "" Then Exit Sub
    If IsControl And IsForm Then mOwn = mOwn & "|" & LCase$(nm) & "=" & IIf(Val(v) = 0 And LCase$(v) <> "true", "false", "true") & "|"
    If Left$(v, 1) = "." Then Make v: Exit Sub
    If IsForm Then Out "." & nm & " = " & v, mAt + 1 Else Make "." & nm & " = " & v
End Sub

' The picture for the toolbox of a designer: only the description of an ActiveX control has it, so one that is missing does not matter.
Private Sub ReadToolbox(ByVal Value As String)
    Dim p As Long, f As String, made As String
    p = InStrRev(Value, """")
    If p < 2 Or Left$(Value, 1) <> """" Then Exit Sub
    f = Mid$(Value, 2, p - 2)
    If PathSeparator() = "/" Then f = Replace(f, "\", "/")
    If Not FileExists(PieceAt(mFolder & f)) Then Exit Sub
    p = mDataCount
    made = FrxValue("ToolboxBitmap", Value)
    If mDataCount > p Then mToolData = p
End Sub

' The file File beside the form, which has the value of the property Name, is in mFrxBytes. False: it is missing or cannot be read (another program has it), and that is said.
Private Function HasPieces(ByVal File As String, ByVal Name As String) As Boolean
    HasPieces = True
    If mFrx = File And File <> "" Then Exit Function
    HasPieces = False
    If Not FileExists(PieceAt(mFolder & File)) Then Bad "the file " & File & " is missing (" & Name & " is in it)": Exit Function
    mFrx = ""
    On Error GoTo Unread
    mFrxSize = ReadBytesFile(PieceAt(mFolder & File), mFrxBytes)
    mFrx = File
    HasPieces = True
    Exit Function
Unread:
    Bad "the file " & File & " cannot be read (" & Name & " is in it): " & Err.Description
End Function

' The names of a UserControl's property pages: how many, then each with its length in two bytes and a zero at its end.
Private Sub ReadPages(ByVal Value As String)
    Dim p As Long, q As Long, f As String, at As Long, n As Long, i As Long, k As Long, size As Long, s As String, ch As Long
    q = InStrRev(Value, """")
    If q < 2 Or Left$(Value, 1) <> """" Then Exit Sub
    f = Mid$(Value, 2, q - 2)
    If PathSeparator() = "/" Then f = Replace(f, "\", "/")
    If Not HasPieces(f, "PropertyPages") Then Exit Sub
    at = Val("&H" & Trim$(Mid$(Value, q + 2)) & "&")
    n = FrxNumber(at, 4)
    p = at + 4
    For i = 1 To n
        size = FrxNumber(p, 2)
        If size < 1 Or p + 2 + size > mFrxSize Then Bad "the names of PropertyPages are not in " & f: Exit Sub
        s = ""
        For k = 0 To size - 1
            ch = mFrxBytes(p + 2 + k)
            If ch <> 0 Then s = s & Chr$(ch)
        Next
        If InStr("|standardfont|standardcolor|standardpicture|standarddataformat|" & OwnPages, "|" & LCase$(s) & "|") = 0 And s <> "" Then
            mDiag.Warn mFile, mAt + 1, "PropertyPages names " & s & ", which is no property page of the project" & ": it is left out"
        End If
        If s <> "" Then PageNames = PageNames & IIf(PageNames = "", "", "|") & s
        p = p + 2 + size
    Next
    If PageNames <> "" Then Out ".PagesAre """ & PageNames & """, """ & LooksOfCode() & """, """ & mMaps & """", mAt + 1
End Sub

' "font:Name|color:Name|picture:Name|format:Name...": the properties of the UserControl that the standard pages show. They are Public, without
' arguments, can be written, and have the type of a font, a color, a picture or a data format.
Private Function LooksOfCode() As String
    Dim i As Long, k As Long, w As String, nm As String, kind As String, writes As String, found As String, all() As String, isVar As Boolean
    writes = "|"
    For i = mAt To UBound(mLines)
        w = PlainLine(mLines(i))
        If w Like "attribute *.vb_procdata.vb_invoke_property*=*""*""" Then
            ' ("page;category")
            nm = Trim$(Mid$(w, 10))
            kind = Mid$(w, InStr(w, """") + 1)
            kind = Left$(kind, Len(kind) - 1)
            If InStr(kind, ";") > 0 Then kind = Left$(kind, InStr(kind, ";") - 1)
            If kind <> "" Then mMaps = mMaps & IIf(mMaps = "", "", "|") & Left$(nm, InStr(nm, ".") - 1) & ":" & kind
        End If
        If w Like "property [ls]et *(*" Then
            w = Trim$(Mid$(w, 14))
            writes = writes & LCase$(Trim$(Left$(w, InStr(w, "(") - 1))) & "|"
        End If
    Next
    For i = mAt To UBound(mLines)
        w = PlainLine(mLines(i))
        isVar = False
        If w Like "property get *" Then
            nm = Trim$(Mid$(w, 14))
        ElseIf LCase$(Left$(Trim$(mLines(i)), 7)) = "public " And w Like "* as *" And Not (w Like "* function *" Or w Like "* sub *" Or w Like "* const *") Then
            nm = w: isVar = True
        Else
            nm = ""
        End If
        k = InStrRev(nm, " as ")
        If k > 0 Then
            w = Trim$(Mid$(nm, k + 4))
            If Left$(w, 4) = "new " Then w = Trim$(Mid$(w, 5))
            If InStrRev(w, ".") > 0 Then w = Mid$(w, InStrRev(w, ".") + 1)
            nm = Trim$(Left$(nm, k - 1))
            If Right$(nm, 2) = "()" And Not isVar Then nm = Trim$(Left$(nm, Len(nm) - 2))
            kind = ""
            Select Case w
            Case "ole_color": kind = "color"
            Case "font", "stdfont", "ifontdisp": kind = "font"
            Case "picture", "stdpicture", "ipicturedisp": kind = "picture"
            Case "stddataformat", "istddataformatdisp": kind = "format"
            End Select
            If kind <> "" And InStr(nm, "(") = 0 And InStr(nm, " ") = 0 And InStr(nm, ",") = 0 Then
                If isVar Or InStr(writes, "|" & nm & "|") > 0 Then
                    ' (as the user writes it)
                    k = InStr(1, mLines(i), " " & nm, vbTextCompare) + 1
                    LookNames = LookNames & nm & "|"
                    found = found & IIf(found = "", "", "|") & kind & ":" & Mid$(mLines(i), k, Len(nm))
                End If
            End If
        End If
    Next
    LooksOfCode = found
End Function

' A line of the header without the blanks around it, its tabs as spaces; those in a string stay (the caption of a menu may have one).
Private Function Spaced(ByVal Line As String) As String
    Dim i As Long, quoted As Boolean
    If InStr(Line, vbTab) = 0 Then Spaced = Trim$(Line): Exit Function
    For i = 1 To Len(Line)
        If Mid$(Line, i, 1) = """" Then quoted = Not quoted
        If Mid$(Line, i, 1) = vbTab And Not quoted Then Mid$(Line, i, 1) = " "
    Next
    Spaced = Trim$(Line)
End Function

' A line of code in small letters, without a remark, and without Public and Static.
Private Function PlainLine(ByVal Line As String) As String
    PlainLine = LCase$(WithoutRemark(Spaced(Line)))
    If Left$(PlainLine, 7) = "public " Then PlainLine = Trim$(Mid$(PlainLine, 8))
    If Left$(PlainLine, 7) = "static " Then PlainLine = Trim$(Mid$(PlainLine, 8))
    Do While InStr(PlainLine, "  ") > 0
        PlainLine = Replace(PlainLine, "  ", " ")
    Loop
End Function

' BeginProperty Font ... EndProperty: the properties of an object that the control has.
Private Sub ReadPropertyBlock(ByVal Name As String, ByVal IsForm As Boolean)
    Dim ln As String, start As Long
    If LCase$(Name) Like "dataformat*" Then Make ".FormatHere.FromFile " & ReadFormat(): Exit Sub
    start = mAt + 1
    If InStr(Name, " ") > 0 Then Name = Left$(Name, InStr(Name, " ") - 1)
    If IsForm Then Out "With ." & Name, start Else Make "With ." & Name
    Do
        mAt = mAt + 1
        If mAt > UBound(mLines) Then mAt = UBound(mLines): mDiag.Add mFile, start, "this BeginProperty has no EndProperty": Exit Sub
        ln = Spaced(mLines(mAt))
        If LCase$(ln) = "endproperty" Then Exit Do
        If LCase$(Left$(ln, 14)) = "beginproperty " Then
            ReadPropertyBlock Trim$(Mid$(ln, 15)), IsForm
        ElseIf ln <> "" Then
            ReadProperty ln, IsForm, True
        End If
    Loop
    If IsForm Then Out "End With", mAt + 1 Else Make "End With"
End Sub

' What stands after "=" as UBE writes it, or "" after an error.
Private Function ValueText(ByVal Name As String, ByVal Value As String) As String
    If InStr(1, Value, ".frx"":", vbTextCompare) > 0 Or (IsControl And InStr(1, Value, ".ctx"":", vbTextCompare) > 0) _
        Or (IsPage And InStr(1, Value, ".pgx"":", vbTextCompare) > 0) Or (IsDocument And InStr(1, Value, ".dox"":", vbTextCompare) > 0) Then
        ValueText = FrxValue(Name, Value)
    ElseIf LCase$(Name) = "shortcut" Then
        ValueText = CStr(ShortcutOf(UCase$(Value)))
        If ValueText = "0" Then Bad "unknown Shortcut: " & Value: ValueText = ""
    ElseIf Value = "" Then
        Bad Name & " has no value"
    Else
        ValueText = Value
    End If
End Function

' The Shortcut of a menu, such as ^N, {F5} or +^{F2} (+ is Shift, ^ Ctrl, % Alt), as MenuAccelConstants count them; 0: there is none such.
Private Function ShortcutOf(ByVal Keys As String) As Long
    Dim held As Long, n As Long
    Do
        Select Case Left$(Keys, 1)
        Case "+": held = held Or 1
        Case "^": held = held Or 2
        Case "%": held = held Or 4
        Case Else: Exit Do
        End Select
        Keys = Mid$(Keys, 2)
    Loop
    If Len(Keys) = 1 Then
        If held = 2 And Keys >= "A" And Keys <= "Z" Then ShortcutOf = Asc(Keys) - 64
    ElseIf Left$(Keys, 2) = "{F" And held < 4 Then
        n = Val(Mid$(Keys, 3))
        If n < 1 Or n > 12 Or n = 10 Then Exit Function
        If n > 10 Then n = n - 1
        If held = 2 Then n = n + 11
        If held = 1 Then n = n + 22
        If held = 3 Then n = n + 33
        ShortcutOf = 26 + n
    ElseIf Left$(Keys, 4) = "{INS" Then
        If held = 2 Then ShortcutOf = 71
        If held = 1 Then ShortcutOf = 72
    ElseIf Left$(Keys, 4) = "{DEL" Then
        If held < 2 Then ShortcutOf = 73 + held
    ElseIf Left$(Keys, 2) = "{B" Then
        If held = 4 Then ShortcutOf = 75
    End If
End Function

' "Form1.frx":000C as an expression: the bytes at that place become a constant of the program. A picture starts with its size and
' "lt"; a text with its length, in a byte or in 255 and two bytes. $"Form1.frx":000C is a text with a length of four bytes that
' ends at a zero. The items of a list and their numbers are no expression but a call.
Private Function FrxValue(ByVal Name As String, ByVal Value As String) As String
    Dim p As Long, q As Long, isText As Boolean, f As String, at As Long, n As Long, k As Long, s As String
    isText = (Left$(Value, 1) = "$")
    p = InStr(Value, """")
    q = InStrRev(Value, """")
    f = Mid$(Value, p + 1, q - p - 1)
    s = Trim$(Mid$(Value, q + 2))
    For k = 1 To Len(s)
        If InStr("0123456789ABCDEFabcdef", Mid$(s, k, 1)) = 0 Then s = ""
    Next
    If s = "" Or Len(s) > 8 Then Bad "expected ""File.frx"":Place after " & Name & " =": Exit Function
    at = Val("&H" & s & "&")
    If PathSeparator() = "/" Then f = Replace(f, "\", "/")
    If Not HasPieces(f, Name) Then Exit Function
    If isText Then
        n = FrxNumber(at, 4)
        FrxValue = FrxText(Name, f, at + 4, n, True)
        Exit Function
    End If
    Select Case LCase$(Name)
    Case "list": FrxValue = FrxList(Name, f, at, ".FirstItems "): Exit Function
    Case "itemdata": FrxValue = FrxList(Name, f, at, ".FirstData "): Exit Function
    End Select
    If LCase$(Name) = "oleobjectblob" Then
        ' the object of an OLE container: a head of 24 bytes (that size, the length of the rest, two times, 0) and a file of OLE's
        n = FrxNumber(at + 2, 4)
        If FrxNumber(at, 2) <> 24 Or n < 0 Or at + 24 + n > mFrxSize Then Bad "the object of the OLE container is not in " & f: Exit Function
        FrxValue = "[~Pictures].DataBytes([@Data](" & AddData(at, n + 24) & "))"
        Exit Function
    End If
    If Name = "{bytes}" Then
        n = FrxNumber(at, 4)
        If n < 0 Or n > mFrxSize - at - 4 Then Bad "the data are not in " & f: Exit Function
        FrxValue = "[~Pictures].DataBytes([@Data](" & AddData(at + 4, n) & "))"
        Exit Function
    End If
    n = FrxNumber(at + 8, 4)
    If FrxNumber(at + 4, 4) <> &H746C& Or n < 0 Or FrxNumber(at, 4) <> n + 8 Then
        n = FrxNumber(at, 1)
        If n = 255 Then FrxValue = FrxText(Name, f, at + 3, FrxNumber(at + 1, 2), False) Else FrxValue = FrxText(Name, f, at + 1, n, False)
        Exit Function
    End If
    If n = 0 Then FrxValue = "[~Pictures].NoPicture()": Exit Function
    If at + 12 + n > mFrxSize Then Bad "the picture of " & Name & " is not in " & f: Exit Function
    FrxValue = "[~Pictures].PictureData([@Data](" & AddData(at + 12, n) & "))"
    If mSetCount = 0 And LCase$(Name) = "icon" Then mIconData = mDataCount - 1
End Function

' A value of an ActiveX control in a .frx: a picture, a text ($), or for OleObjectBlob, all that such a control wrote itself, the bytes.
Private Function FrxBytes(ByVal Name As String, ByVal Value As String) As String
    FrxBytes = FrxValue(IIf(LCase$(Name) = "oleobjectblob", "{bytes}", ""), Value)
End Function

' The items at At: how many (two bytes), two bytes more, and each with its length in two bytes.
Private Function FrxList(ByVal Name As String, ByVal FileName As String, ByVal At As Long, ByVal Member As String) As String
    Dim n As Long, i As Long, k As Long, p As Long
    n = FrxNumber(At, 2)
    p = At + 4
    For i = 1 To n
        k = FrxNumber(p, 2)
        If k < 0 Then n = -1: Exit For
        p = p + 2 + k
    Next
    If n < 0 Or p > mFrxSize Then Bad "the " & Name & " is not in " & FileName: Exit Function
    FrxList = Member & "[@Data](" & AddData(At, p - At) & ")"
End Function

' The text of Count characters at At.
Private Function FrxText(ByVal Name As String, ByVal FileName As String, ByVal At As Long, ByVal Count As Long, ByVal ToZero As Boolean) As String
    Dim k As Long
    If Count < 0 Or Count > mFrxSize - At Then Bad "the text of " & Name & " is not in " & FileName: Exit Function
    If ToZero Then
        For k = 0 To Count - 1
            If mFrxBytes(At + k) = 0 Then Count = k: Exit For
        Next
    End If
    FrxText = "[~Pictures].TextData([@Data](" & AddData(At, Count) & "))"
End Function

' Count bytes of the .frx as a number, the lowest first; -1 when they are not there.
Private Function FrxNumber(ByVal At As Long, ByVal Count As Long) As Long
    Dim k As Long
    If At < 0 Or At + Count > mFrxSize Then FrxNumber = -1: Exit Function
    If Count = 4 Then If mFrxBytes(At + 3) > 127 Then FrxNumber = -1: Exit Function
    For k = Count - 1 To 0 Step -1
        FrxNumber = FrxNumber * 256 + mFrxBytes(At + k)
    Next
End Function

' Keeps bytes of the .frx for the program and gives their number.
Private Function AddData(ByVal At As Long, ByVal Count As Long) As Long
    Dim k As Long
    If mDataCount > UBound(mDataStart) Then ReDim Preserve mDataStart(0 To mDataCount * 2)
    If mDataEnd + Count > UBound(mData) Then ReDim Preserve mData(0 To (mDataEnd + Count) * 2)
    For k = 0 To Count - 1
        mData(mDataEnd + k) = mFrxBytes(At + k)
    Next
    mDataStart(mDataCount) = mDataEnd
    mDataEnd = mDataEnd + Count
    AddData = mDataCount
    mDataCount = mDataCount + 1
End Function

' Text without a remark at its end (an ' outside a text in quotes).
Private Function WithoutRemark(ByVal Text As String) As String
    Dim i As Long, quoted As Boolean
    For i = 1 To Len(Text)
        If Mid$(Text, i, 1) = """" Then
            quoted = Not quoted
        ElseIf Mid$(Text, i, 1) = "'" And Not quoted Then
            Exit For
        End If
    Next
    WithoutRemark = Trim$(Left$(Text, i - 1))
End Function
