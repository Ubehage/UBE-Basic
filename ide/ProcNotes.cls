VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ProcNotes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What the lines "Attribute Name.VB_... = " tell about the public members of a module: read from its text, changed, and written again where
' VB6 has them, right after the member's first header. Tools > Procedure Attributes shows it.
Option Explicit

Public Enum NoteFlag
    nfBindable = 4
    nfRequestEdit = 8
    nfDisplayBind = &H10
    nfDefaultBind = &H20
    nfHidden = &H40
    nfUIDefault = &H200
    nfNonBrowsable = &H400
    nfImmediate = &H1000
End Enum

Private Type Member
    Name As String
    Kind As String            ' sub, function, property get, property let, property set, event, variable
    Description As String
    HelpId As String
    Page As String            ' Page;Category
    Id As String              ' "": none
    Flags As Long
    Changed As Boolean
End Type

Private mList() As Member
Private mCount As Long
Private mBuffer As TextBuffer

Public Sub Load(ByVal Buffer As TextBuffer)
    Dim k As Long, kind As String, nm As String, inBody As Boolean, wasProc As Boolean, v As Variant
    Set mBuffer = Buffer
    mCount = 0
    ReDim mList(0 To 15)
    Do While k < Buffer.Count
        If inBody Then
            If IsProcEnd(Buffer.Item(k)) Then inBody = False
        Else
            nm = ""
            kind = ProcStart(Buffer.Item(k), nm)
            If kind <> "" Then
                inBody = True: wasProc = True
                If IsSeen(Buffer.Item(k)) Then Add nm, kind
            ElseIf Not wasProc Then
                Declared WholeLine(k)
            End If
        End If
        k = HeadEnd(k) + 1
    Loop
    For k = 0 To Buffer.Count - 1
        ReadLine Buffer.Item(k)
        If HeadEnd(k) = k Then
            For Each v In Split(Buffer.Notes(k), vbLf): ReadLine Replace(v, vbCr, ""): Next
        End If
    Next
End Sub

' Not Private: the line begins with another word.
Private Function IsSeen(ByVal Text As String) As Boolean
    Dim p() As Piece, n As Long, k As Long
    n = Pieces(Text, p)
    For k = 0 To n - 1
        If LCase$(Mid$(Text, p(k).At, p(k).Size)) = "private" Then Exit Function
        If p(k).Kind <> PC_WORD Then Exit For
    Next
    IsSeen = True
End Function

' The last line of the statement that begins at line L.
Private Function HeadEnd(ByVal L As Long) As Long
    Do While L < mBuffer.Count - 1
        If Not GoesOn(mBuffer.Item(L)) Then Exit Do
        L = L + 1
    Loop
    HeadEnd = L
End Function

Private Function WholeLine(ByVal L As Long) As String
    Dim e As Long, s As String
    e = HeadEnd(L)
    Do While L < e
        s = mBuffer.Item(L)
        WholeLine = WholeLine & Left$(s, Len(s) - 1)
        L = L + 1
    Loop
    WholeLine = WholeLine & mBuffer.Item(e)
End Function

' Adds the event or the public variables that a line of the declarations names.
Private Sub Declared(ByVal Text As String)
    Dim p() As Piece, n As Long, k As Long, w As String, depth As Long, wanted As Boolean
    n = Pieces(Text, p)
    If n < 2 Then Exit Sub
    w = LCase$(Mid$(Text, p(0).At, p(0).Size))
    If w = "event" Then Add Mid$(Text, p(1).At, p(1).Size), "event": Exit Sub
    If w <> "public" Then Exit Sub
    w = LCase$(Mid$(Text, p(1).At, p(1).Size))
    If w = "event" Then
        If n > 2 Then Add Mid$(Text, p(2).At, p(2).Size), "event"
        Exit Sub
    End If
    If InStr(" const enum type declare ", " " & w & " ") > 0 Then Exit Sub
    wanted = True
    For k = 1 To n - 1
        w = Mid$(Text, p(k).At, p(k).Size)
        Select Case p(k).Kind
        Case PC_COMMENT: Exit For
        Case PC_SIGN
            If w = "(" Then depth = depth + 1
            If w = ")" Then depth = depth - 1
            If w = "," And depth = 0 Then wanted = True
        Case Else
            If wanted And LCase$(w) <> "withevents" And LCase$(w) <> "perthread" Then Add w, "variable": wanted = False
        End Select
    Next
End Sub

Private Sub Add(ByVal Name As String, ByVal Kind As String)
    If Len(Name) > 1 Then If InStr("%&!#@$", Right$(Name, 1)) > 0 Then Name = Left$(Name, Len(Name) - 1)
    If Left$(Name, 1) = "[" Then Name = Mid$(Name, 2, Len(Name) - 2)
    If Find(Name) >= 0 Then Exit Sub
    If mCount > UBound(mList) Then ReDim Preserve mList(0 To 2 * mCount)
    mList(mCount).Name = Name: mList(mCount).Kind = Kind
    mCount = mCount + 1
End Sub

' The key of an Attribute line about a member, in small letters and without the "Var" of variables, and the text of its value; "": another line.
Private Function KeyOf(ByVal Text As String, ByRef Name As String, ByRef Value As String) As String
    Dim p As Long, e As Long, s As String
    s = LTrim$(Text)
    If LCase$(Left$(s, 10)) <> "attribute " Then Exit Function
    s = LTrim$(Mid$(s, 11))
    p = InStr(1, s, ".VB_", vbTextCompare)
    e = InStr(s, "=")
    If p < 2 Or e < p Then Exit Function
    Name = Left$(s, p - 1)
    If Left$(Name, 1) = "[" Then Name = Mid$(Name, 2, Len(Name) - 2)
    KeyOf = Replace(LCase$(Trim$(Mid$(s, p + 1, e - p - 1))), "vb_var", "vb_")
    Value = Trim$(Mid$(s, e + 1))
    If Left$(Value, 1) = """" And Len(Value) > 1 Then Value = Replace(Mid$(Value, 2, Len(Value) - 2), """""", """")
End Function

Private Function IsOurs(ByVal Key As String) As Boolean
    Select Case Key
    Case "vb_description", "vb_helpid", "vb_usermemid", "vb_memberflags", "vb_procdata", "vb_procdata.vb_invoke_property", "vb_procdata.vb_invoke_propertyput", "vb_procdata.vb_invoke_propertyputref": IsOurs = True
    End Select
End Function

Private Sub ReadLine(ByVal Text As String)
    Dim nm As String, v As String, key As String, k As Long
    key = KeyOf(Text, nm, v)
    If Not IsOurs(key) Then Exit Sub
    k = Find(nm)
    If k < 0 Then Exit Sub
    With mList(k)
        Select Case key
        Case "vb_description": .Description = v
        Case "vb_helpid": .HelpId = v
        Case "vb_usermemid": .Id = v
        Case "vb_memberflags": .Flags = Val("&H" & v & "&")
        Case Else: .Page = v
        End Select
    End With
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

Public Function Find(ByVal Name As String) As Long
    Dim k As Long
    For k = 0 To mCount - 1
        If StrComp(mList(k).Name, Name, vbTextCompare) = 0 Then Find = k: Exit Function
    Next
    Find = -1
End Function

Public Property Get Name(ByVal Index As Long) As String
    Name = mList(Index).Name
End Property

Public Property Get Kind(ByVal Index As Long) As String
    Kind = mList(Index).Kind
End Property

' Whether the member can have a category, a page and data binding.
Public Property Get IsProperty(ByVal Index As Long) As Boolean
    IsProperty = Left$(mList(Index).Kind, 8) = "property" Or mList(Index).Kind = "variable"
End Property

Public Property Get Description(ByVal Index As Long) As String
    Description = mList(Index).Description
End Property

Public Property Let Description(ByVal Index As Long, ByVal Text As String)
    Text = Replace(Replace(Text, vbCr, ""), vbLf, " ")
    If mList(Index).Description <> Text Then mList(Index).Description = Text: mList(Index).Changed = True
End Property

Public Property Get HelpId(ByVal Index As Long) As String
    HelpId = mList(Index).HelpId
End Property

Public Property Let HelpId(ByVal Index As Long, ByVal Text As String)
    If Text = "0" Then Text = ""
    If mList(Index).HelpId <> Text Then mList(Index).HelpId = Text: mList(Index).Changed = True
End Property

Public Property Get Page(ByVal Index As Long) As String
    Page = Left$(mList(Index).Page, InStr(mList(Index).Page & ";", ";") - 1)
End Property

Public Property Get Category(ByVal Index As Long) As String
    Category = Mid$(mList(Index).Page, Len(Page(Index)) + 2)
End Property

Public Sub PutPage(ByVal Index As Long, ByVal Page As String, ByVal Category As String)
    Dim s As String
    s = Page & IIf(Category = "", "", ";" & Category)
    If Me.Page(Index) & ";" & Me.Category(Index) <> Page & ";" & Category Then mList(Index).Page = s: mList(Index).Changed = True
End Sub

' The number of the member as text: "0" the default member, "-4" the enumerator; "": none.
Public Property Get Id(ByVal Index As Long) As String
    Id = mList(Index).Id
End Property

' A number belongs to one member: another that had it loses it.
Public Property Let Id(ByVal Index As Long, ByVal Text As String)
    Dim k As Long
    If mList(Index).Id = Text Then Exit Property
    If Text <> "" Then
        For k = 0 To mCount - 1
            If mList(k).Id = Text Then mList(k).Id = "": mList(k).Changed = True
        Next
    End If
    mList(Index).Id = Text: mList(Index).Changed = True
End Property

Public Property Get Flags(ByVal Index As Long) As Long
    Flags = mList(Index).Flags
End Property

' One member only is the default of the user interface (of the properties one, of the events one), and one binds to DataField.
Public Property Let Flags(ByVal Index As Long, ByVal Value As Long)
    Dim k As Long, bit As Long
    If mList(Index).Flags = Value Then Exit Property
    For k = 0 To mCount - 1
        If k <> Index And (mList(k).Kind = "event") = (mList(Index).Kind = "event") Then
            bit = mList(k).Flags And Value And (nfUIDefault Or nfDefaultBind)
            If bit <> 0 Then mList(k).Flags = mList(k).Flags And Not bit: mList(k).Changed = True
        End If
    Next
    mList(Index).Flags = Value: mList(Index).Changed = True
End Property

Public Property Get Changed() As Boolean
    Dim k As Long
    For k = 0 To mCount - 1
        If mList(k).Changed Then Changed = True
    Next
End Property

' Writes the lines of what was changed; one step for Undo.
Public Sub Apply()
    Dim k As Long, L As Long, s As String, at As Long
    If Not Changed Then Exit Sub
    mBuffer.BeginGroup
    ' (from the last to the first: the variables of one line keep their order)
    For k = mCount - 1 To 0 Step -1
        If mList(k).Changed Then
            For L = mBuffer.Count - 1 To 0 Step -1
                If IsLineOf(mBuffer.Item(L), mList(k).Name) Then
                    mBuffer.Change L, 0, L + 1, 0, ""
                ElseIf HeadEnd(L) = L Then
                    mBuffer.Notes(L) = Others(mBuffer.Notes(L), mList(k).Name)
                End If
            Next
            at = PlaceOf(k)
            s = LinesOf(k)
            If at >= 0 And s <> "" Then
                If mBuffer.HidesNotes Then
                    mBuffer.Notes(at) = Replace(Mid$(s, 2), vbLf, mBuffer.LineEnd) & mBuffer.LineEnd & mBuffer.Notes(at)
                Else
                    mBuffer.Change at, Len(mBuffer.Item(at)), at, Len(mBuffer.Item(at)), s
                End If
            End If
            mList(k).Changed = False
        End If
    Next
    mBuffer.EndGroup
End Sub

' The hidden lines without those that the dialog writes for Name.
Private Function Others(ByVal Text As String, ByVal Name As String) As String
    Dim v As Variant, s As String
    For Each v In Split(Text, vbLf)
        If v <> "" Then If Not IsLineOf(Replace(v, vbCr, ""), Name) Then s = s & v & vbLf
    Next
    Others = s
End Function

Private Function IsLineOf(ByVal Text As String, ByVal Name As String) As Boolean
    Dim nm As String, v As String, key As String
    key = KeyOf(Text, nm, v)
    If key <> "" Then If IsOurs(key) Then IsLineOf = StrComp(nm, Name, vbTextCompare) = 0
End Function

' The last line of the header of member K.
Private Function PlaceOf(ByVal K As Long) As Long
    Dim L As Long, nm As String, was As Long, keep As ProcNotes
    PlaceOf = -1
    If mList(K).Kind = "event" Or mList(K).Kind = "variable" Then
        ' the line of the declarations that names it: what a list of that line alone finds
        Do While L < mBuffer.Count
            If ProcStart(mBuffer.Item(L)) <> "" Then Exit Function
            Set keep = New ProcNotes
            If keep.Names(WholeLine(L), mList(K).Name) Then PlaceOf = HeadEnd(L): Exit Function
            L = HeadEnd(L) + 1
        Loop
    Else
        For L = 0 To mBuffer.Count - 1
            nm = ""
            If ProcStart(mBuffer.Item(L), nm) <> "" Then If StrComp(nm, mList(K).Name, vbTextCompare) = 0 Then PlaceOf = HeadEnd(L): Exit Function
        Next
    End If
End Function

' Whether a line of the declarations names this event or variable.
Friend Function Names(ByVal Text As String, ByVal Name As String) As Boolean
    ReDim mList(0 To 15)
    mCount = 0
    Declared Text
    Names = Find(Name) >= 0
End Function

Private Function LinesOf(ByVal K As Long) As String
    Dim w As String, v As String, s As String
    With mList(K)
        w = vbLf & "Attribute " & .Name & ".VB_"
        If .Kind = "variable" Then v = "Var"
        If .Description <> "" Then s = s & w & v & "Description = " & Quoted(.Description)
        If .HelpId <> "" Then s = s & w & v & "HelpID = " & .HelpId
        If .Page <> "" Then
            Select Case .Kind
            Case "variable": s = s & w & "VarProcData = " & Quoted(.Page)
            Case "property let": s = s & w & "ProcData.VB_Invoke_PropertyPut = " & Quoted(.Page)
            Case "property set": s = s & w & "ProcData.VB_Invoke_PropertyPutRef = " & Quoted(.Page)
            Case Else: s = s & w & "ProcData.VB_Invoke_Property = " & Quoted(.Page)
            End Select
        End If
        If .Id <> "" Then s = s & w & v & "UserMemId = " & .Id
        If .Flags <> 0 Then s = s & w & v & "MemberFlags = " & Quoted(LCase$(Hex$(.Flags)))
    End With
    LinesOf = s
End Function

Private Function Quoted(ByVal Text As String) As String
    Quoted = """" & Replace(Text, """", """""") & """"
End Function
