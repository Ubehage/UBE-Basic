VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "OLE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' VB6's OLE container (vb6-lang/22-controls-b.md "OLE container control"): shows an object of another program, a document or a part of one, embedded
' or linked, and lets that program edit it, in its own window or in place. What Windows has for that is in win-lib/OleBox.bas. On Linux there is no
' OLE: the control keeps its settings, and what needs an object gives error 429.
Option Explicit
Inherits Control
Hides ForeColor Font FontName FontSize FontBold FontItalic FontUnderline FontStrikethru RightToLeft ToolTipText hWnd
Hides OLEDragMode OLEDropMode OLEDrag OLEStartDrag OLEDragOver OLEDragDrop OLEGiveFeedback OLESetData OLECompleteDrag
Shows DataSource DataField DataChanged

Public Event ObjectMove(Left As Single, Top As Single, Width As Single, Height As Single)
Public Event Resize(HeightNew As Single, WidthNew As Single)
Public Event Updated(Code As Integer)

Private Const NEWS As Long = 34638                ' the control's own message: there are things to tell with Updated
Private Const STORAGE_MARK As LongLong = &HE11AB1A1E011CFD0^

Private mClass As String
Private mDoc As String            ' SourceDoc
Private mPart As String           ' SourceItem
Private mHost As String           ' HostName
Private mFormat As String
Private mBorder As Long
Private mSees As Long             ' BackStyle
Private mSize As Long             ' SizeMode
Private mStarts As Long           ' AutoActivate
Private mVerbMenu As Boolean      ' AutoVerbMenu
Private mShows As Long            ' DisplayType: 1 as an icon
Private mAllowed As Long          ' OLETypeAllowed
Private mRenews As Long           ' UpdateOptions
Private mVerb As Long
Private mFile As Long             ' FileNumber
Private mMisc As Long             ' MiscFlags
Private mDrops As Boolean         ' OLEDropAllowed

Private mObj As LongLong          ' the object (its IOleObject), 0: there is none
Private mKind As Long             ' OLEType: 0 linked, 1 embedded, 3 none
Private mStg As LongLong          ' the storage that it lives in
Private mSite As LongLong         ' what it calls (OleBox.BoxSite)
Private mAdvice As Long
Private mAspect As Long           ' 1 its content is shown, 4 an icon
Private mExtent(0 To 1) As Long   ' its size, in hundredths of a millimeter
Private mBorn As LongLong         ' when it was made
Private mMaking As Boolean        ' it is being made: what it tells is not for the program
Private mOpen As Boolean          ' it is open in a window of its own program
Private mPlace As LongLong        ' while it is active in place: IOleInPlaceObject,
Private mAct As LongLong          ' and IOleInPlaceActiveObject
Private mGoing As Boolean         ' it is being activated
Private mVerbs() As String
Private mVerbIds() As Long
Private mVerbFlags() As Long
Private mVerbCount As Long
Private mData(0 To 2) As LongLong ' what Data gave last (a STGMEDIUM)
Private mTold As String           ' the numbers that Updated has not had yet
Private mBlob As Variant          ' the object of the .frm, until the control is built

' ---------------------------------------------------------------- its life

Friend Sub Reset()
    ResetShared vbWindowText, vbWindowBackground
    mClass = "": mDoc = "": mPart = "": mHost = "": mFormat = "": mBorder = 1: mSees = 1: mSize = 0: mStarts = 2: mVerbMenu = True: mShows = 0
    mAllowed = 2: mRenews = 0: mVerb = 0: mFile = 0: mMisc = 0: mDrops = False
    mKind = 3: mAspect = 1: mTold = "": mBlob = Empty
End Sub

Friend Sub StartSize()
    StartAs 3000, 1125
End Sub

Friend Sub CopyFrom(ByVal Other As Control)
    Dim o As OLE
    CopyControl Other
    Set o = Other
    mClass = o.Class: mDoc = o.SourceDoc: mPart = o.SourceItem: mHost = o.HostName: mFormat = o.Format: mBorder = o.BorderStyle: mSees = o.BackStyle
    mSize = o.SizeMode: mStarts = o.AutoActivate: mVerbMenu = o.AutoVerbMenu: mShows = o.DisplayType: mAllowed = o.OLETypeAllowed
    mRenews = o.UpdateOptions: mVerb = o.Verb: mFile = o.FileNumber: mMisc = o.MiscFlags: mDrops = o.OLEDropAllowed
End Sub

Friend Sub Build()
    Dim style As Long, ex As Long
    Frame style, ex
    MakeWindow PLAIN_CLASS, style Or &H2000000, ex, "", True                ' WS_CLIPCHILDREN
    If mDrops Then OLEDropAllowed = True
    If IsEmpty(mBlob) Then Exit Sub
    LoadBlob
    mBlob = Empty
End Sub

' The object that the form was drawn with. (One that cannot be loaded leaves the control empty.)
Private Sub LoadBlob()
    Dim b() As Byte, used As LongLong, k As Long, doc As String
    If Not BoxStart() Then Exit Sub
    b = mBlob
    If UBound(b) < 31 Then Exit Sub
    doc = mDoc
    mMaking = True
    k = LoadBytes(b, 0, used)
    mMaking = False
    If doc <> "" Then mDoc = doc
End Sub

Friend Property Let OleObjectBlob(ByVal Bytes As Variant)
    mBlob = Bytes
End Property

' The class and the source of an object that is set while the form is made are only what they say.
Private Function Empties() As Boolean
    Empties = (mObj <> 0 And Not IsRaw)
End Function

Friend Sub FormGone()
    Clear1
    DropWindow
    If ByCode Then IsGone = True
End Sub

Friend Sub Closing()
    Clear1
    DropWindow
End Sub

Friend Sub Vanish()
    Dim h As LongLong
    Clear1
    h = Handle
    If OwnShown Then OwnShown = False: ShownChanged
    DropWindow
    If h <> 0 Then Win32.DestroyWindow h
    VisualAt(BoxAddress).BoxGone ObjPtr(Me)
    IsGone = True
End Sub

Private Sub Class_Terminate()
    Clear1
End Sub

Private Sub LetGo(ByRef P As LongLong)
    Dim q As LongLong
    q = P
    P = 0
    If q <> 0 Then ObjRelease q
End Sub

' There is no object any more. (Class and SourceDoc stay as they are.)
Private Sub Clear1()
    Dim o As LongLong
    If mObj = 0 Then Exit Sub
    LeavePlace
    BoxDrop mData
    o = mObj
    mObj = 0
    mMaking = True
    BoxPart o, mAdvice, mAspect
    mMaking = False
    BoxSiteEnd mSite
    mSite = 0
    LetGo mPlace: LetGo mAct: LetGo mStg
    mKind = 3: mAdvice = 0: mVerbCount = 0: mOpen = False: mTold = ""
End Sub

' ---------------------------------------------------------------- errors

Private Sub Fail(ByVal Number As Long, Optional ByVal Hr As Long)
    Dim s As String
    Select Case Number
    Case 31004: s = "No object"
    Case 31007: s = "Can't paste"
    Case 31009: s = "Can't copy"
    Case 31017: s = "Invalid format"
    Case 31018: s = "Class is not set"
    Case 31019: s = "Source document is not set"
    Case 31021: s = "Invalid Action"
    Case 31023: s = "Invalid or unknown Class"
    Case 31024: s = "Unable to create link"
    Case 31031: s = "Invalid source for link"
    Case 31032: s = "Unable to create embedded object"
    Case 31034: s = "Invalid Verb index"
    Case 31036: s = "Error saving to file"
    Case 31037: s = "Error loading from file"
    Case 31039: s = "Unable to access source document"
    End Select
    If Hr <> 0 Then s = "System Error &H" & Hex$(Hr) & " (" & Hr & ").  " & OleErrorText(Hr)
    Err.Raise Number, , s
End Sub

Private Sub Need()
    Ready
    If Not BoxStart() Then RaiseNumber 429
End Sub

Private Sub NeedObject()
    Need
    If mObj = 0 Then Fail 31004
End Sub

' ---------------------------------------------------------------- making it

' What, Text, Item, Source: as OleBox.BoxMake. The number of the error, 0: it is there.
Private Function Make(ByVal What As Long, ByVal Text As String, ByVal Item As String, ByVal Id As LongLong, ByVal Source As LongLong) As Long
    Dim o As LongLong
    Clear1
    mAspect = IIf(mShows = 1, 4, 1)
    If What <> 6 Then mStg = BoxStorage()
    mSite = BoxSite(ObjPtr(Me))
    mMaking = True
    Make = BoxMake(What, Text, Item, Id, Source, mAspect, mSite, mStg, o)
    If Make < 0 Or o = 0 Then
        If Make >= 0 Then Make = &H80004005
        BoxSiteEnd mSite
        mSite = 0
        LetGo mStg
        mMaking = False
        Exit Function
    End If
    Make = 0
    mObj = o
    mKind = IIf(BoxIsLink(mObj), 0, 1)
    mBorn = BoxTime()
    mAdvice = BoxJoin(mObj, HostText(), OwnName, mAspect, mSite)
    If mKind = 0 Then BoxLinkHow mObj, IIf(mRenews = 0, 1, 3)
    mClass = BoxClass(mObj)
    ReadVerbs
    If Not BoxExtent(mObj, mAspect, mExtent) Then mExtent(0) = ToMetric(InnerWide()): mExtent(1) = ToMetric(InnerHigh())
    mMaking = False
End Function

Private Function HostText() As String
    HostText = IIf(mHost = "", App.Title, mHost)
End Function

' A new object is there: the program hears how large it would be.
Private Sub Arrived()
    TellSize
    LooksChanged
    Altered
End Sub

Private Sub TellSize()
    Dim w As Single, h As Single
    OwnSize w, h
    RaiseEvent Resize(h, w)
    If mSize = 2 And w > 0 And h > 0 Then PutSize TwipsLeft, TwipsTop, w, h
End Sub

' The size of the control in which the whole object is seen.
Private Sub OwnSize(ByRef W As Single, ByRef H As Single)
    W = ToTwips(FromMetric(mExtent(0)) + 2 * Edge()): H = ToTwips(FromMetric(mExtent(1)) + 2 * Edge())
End Sub

Private Sub ReadVerbs()
    ReDim mVerbs(0 To 7), mVerbIds(0 To 7), mVerbFlags(0 To 7)
    mVerbCount = BoxVerbs(mObj, mVerbs, mVerbIds, mVerbFlags)
    If mVerbCount = 0 Then mVerbCount = 1: mVerbs(0) = "Activate Object": mVerbIds(0) = 0: mVerbFlags(0) = 0
End Sub

Private Sub Embed(ByVal File As String, ByVal Id As LongLong)
    Dim hr As Long
    If mAllowed = 0 Then Err.Raise 31032, , "Cannot create embedded object, 'OleTypeAllowed' property of '" & OwnName & "' control is set to 'Linked'"
    If File <> "" Then
        Clear1
        If Not FileThere(File) Then Fail 31039
        hr = Make(2, File, "", 0, 0)
    Else
        hr = Make(1, "", "", Id, 0)
    End If
    If hr <> 0 Then Err.Raise 31032, , "Unable to create embedded object: " & OleErrorText(hr)
    mDoc = File: mPart = ""
    Arrived
End Sub

Private Function FileThere(ByVal File As String) As Boolean
    On Error GoTo None
    FileThere = (GetAttr(File) And vbDirectory) = 0
None:
End Function

Public Sub CreateEmbed(ByVal SourceDoc As String, Optional ByVal Class As Variant)
    Dim id As Guid, nm As String
    Need
    If SourceDoc = "" Then
        Clear1
        If Not IsMissing(Class) Then nm = CStr(Class)
        If nm = "" Then Fail 31018
        If Not BoxClassId(nm, VarPtr(id)) Then Fail 31023
    End If
    Embed SourceDoc, VarPtr(id)
End Sub

Public Sub CreateLink(ByVal SourceDoc As String, Optional ByVal SourceItem As Variant)
    Dim hr As Long, part As String
    Need
    If mAllowed = 1 Then Err.Raise 31024, , "Cannot create linked object, 'OleTypeAllowed' property of '" & OwnName & "' control is set to 'Embedded'"
    Clear1
    If SourceDoc = "" Then Fail 31019
    If Not IsMissing(SourceItem) Then part = CStr(SourceItem)
    If Not FileThere(SourceDoc) Then Fail 31031
    hr = Make(3, SourceDoc, part, 0, 0)
    If hr <> 0 Then Err.Raise 31024, , "Unable to create link: " & OleErrorText(hr)
    mDoc = SourceDoc: mPart = part
    Arrived
End Sub

' The object that the data (an IDataObject) can become; False: none that is allowed.
Private Function Take(ByVal Source As LongLong, ByVal WantsLink As Boolean) As Boolean
    Dim k As Long, hr As Long
    k = BoxOffer(Source) And Choose(mAllowed + 1, 2, 1, 3)
    If k = 0 Then Exit Function
    If k = 3 Then k = IIf(WantsLink, 2, 1)
    hr = Make(3 + k, "", "", 0, Source)
    If hr <> 0 Then Exit Function
    mDoc = "": mPart = ""
    If mKind = 0 Then mDoc = BoxLinkName(mObj)
    Take = True
    Arrived
End Function

Public Property Get PasteOK() As Boolean
    Dim d As LongLong
    Ready
    If Not BoxStart() Then Exit Property
    d = BoxClip()
    If d = 0 Then Exit Property
    PasteOK = (BoxOffer(d) And Choose(mAllowed + 1, 2, 1, 3)) <> 0
    ObjRelease d
End Property

Public Sub Paste()
    Dim d As LongLong, ok As Boolean
    Need
    d = BoxClip()
    If d = 0 Then Fail 31007
    On Error GoTo Failed
    ok = Take(d, False)
    ObjRelease d
    On Error GoTo 0
    If Not ok Then Fail 31007
    Exit Sub
Failed:
    ObjRelease d
    Err.Raise Err.Number, , Err.Description
End Sub

Public Sub Copy()
    Dim hr As Long
    NeedObject
    hr = BoxCopy(mObj, mAspect, mExtent, SheetNow())
    If hr < 0 Then Fail 31009
End Sub

Public Sub Delete()
    Need
    If mObj = 0 Then Exit Sub
    Clear1
    mClass = ""
    LooksChanged
    Altered
End Sub

Public Sub InsertObjDlg()
    Dim id As Guid, f As String, isIcon As Boolean, k As Long, was As Long
    Need
    k = BoxInsertDialog(TopWindowOf(Handle), mAllowed, VarPtr(id), f, isIcon)
    If k < 0 Then Err.Raise 31032, , "The Insert Object dialog cannot be shown (" & -k & ")"
    If k = 0 Then Exit Sub
    was = mShows
    mShows = -CLng(isIcon)
    On Error GoTo Failed
    If k = 3 Then CreateLink f Else Embed f, VarPtr(id)
    Exit Sub
Failed:
    mShows = was
    Err.Raise Err.Number, , Err.Description
End Sub

Public Sub PasteSpecialDlg()
    Dim d As LongLong, isIcon As Boolean, k As Long, was As Long, ok As Boolean
    Need
    d = BoxClip()
    If BoxOffer(d) = 0 Then
        If d <> 0 Then ObjRelease d
        Fail 31007
    End If
    k = BoxPasteDialog(TopWindowOf(Handle), d, mAllowed, isIcon)
    If k <> 0 Then
        was = mShows
        mShows = -CLng(isIcon)
        On Error Resume Next
        ok = Take(d, k = 2)
        On Error GoTo 0
        If Not ok Then mShows = was
    End If
    ObjRelease d
    If k <> 0 And Not ok Then Fail 31007
End Sub

' ---- something is dropped on it (OleCarry.Automatic)

Friend Property Get OleKind() As Long
    OleKind = 5
End Property

Friend Function OleDropped(ByVal Source As LongLong, ByVal Keys As Long, ByVal May As Long, ByVal Drops As Boolean) As Long
    Dim k As Long, links As Boolean
    If Not BoxStart() Or Source = 0 Then Exit Function
    k = BoxOffer(Source) And Choose(mAllowed + 1, 2, 1, 3)
    If k = 0 Then Exit Function
    links = (k = 2) Or (k = 3 And (Keys And 12) = 12)                       ' (Ctrl and Shift: a link)
    If links Then OleDropped = May And 4 Else OleDropped = May And 1
    If OleDropped = 0 And Not links Then OleDropped = May And 2
    If OleDropped = 0 Or Not Drops Then Exit Function
    If Not Take(Source, links) Then OleDropped = 0
End Function

' ---------------------------------------------------------------- its bytes

' From B(At) on: what SaveToFile writes, what a .frx has, a file of OLE's alone, or OLE 1's. Used: how many bytes that were. The HRESULT, 0: it is there.
Private Function LoadBytes(B() As Byte, ByVal At As LongLong, ByRef Used As LongLong) As Long
    Dim n As LongLong, p As LongLong, front As LongLong, size As LongLong, stg As LongLong, hr As Long, old As Boolean, born As LongLong
    n = UBound(B) + 1 - At
    p = VarPtr(B(0)) + At
    LoadBytes = &H800401C2                                                  ' CONVERT10_E_OLESTREAM_FMT
    If n < 16 Then Exit Function
    If (MemLong(p) And 65535) = 24 And n >= 32 Then
        front = 24: size = MemLong(p + 2): MemCopy VarPtr(born), p + 6, 8
    ElseIf MemLong(p) = 32 And n >= 40 Then
        front = 32: size = MemLong(p + 4): born = MemLongLong(p + 8)
    ElseIf MemLongLong(p) = STORAGE_MARK Then
        size = n
    ElseIf MemLong(p) = &H501 Then
        old = True: size = n
    Else
        Exit Function
    End If
    If size < 8 Or front + size > n Then Exit Function
    If Not old Then If MemLongLong(p + front) <> STORAGE_MARK Then Exit Function
    stg = BoxOpen(p + front, size, old, Used, hr)
    If stg = 0 Then LoadBytes = hr: Exit Function
    Used = Used + front
    Clear1
    mStg = stg
    LoadBytes = Make(6, "", "", 0, 0)
    If LoadBytes <> 0 Then Exit Function
    If born <> 0 Then mBorn = born
    mDoc = "": mPart = ""
    If mKind = 0 Then mDoc = BoxLinkName(mObj)
End Function

Private Sub Save(ByVal FileNum As Integer, ByVal Old As Boolean)
    Dim b() As Byte, hr As Long, front As Long
    NeedObject
    front = IIf(Old, 0, 32)
    hr = BoxBytes(mObj, Old, front, b)
    If hr < 0 Then Fail 31036, hr
    If Not Old Then
        MemLong(VarPtr(b(0))) = 32: MemLong(VarPtr(b(4))) = UBound(b) - 31
        MemLongLong(VarPtr(b(8))) = mBorn: MemLongLong(VarPtr(b(16))) = BoxTime()
    End If
    On Error GoTo Failed
    Put #FileNum, , b
    mFile = FileNum
    Exit Sub
Failed:
    On Error GoTo 0
    Fail 31036
End Sub

Public Sub SaveToFile(ByVal FileNum As Integer)
    Save FileNum, False
End Sub

' As programs for Windows 3 wrote it.
Public Sub SaveToOle1File(ByVal FileNum As Integer)
    Save FileNum, True
End Sub

Public Sub ReadFromFile(ByVal FileNum As Integer)
    Dim b() As Byte, n As LongLong, at As LongLong, used As LongLong, hr As Long
    Need
    On Error GoTo Failed
    at = Seek(FileNum)
    n = LOF(FileNum) - at + 1
    If n < 1 Then hr = &H800401C2: GoTo Failed
    ReDim b(0 To n - 1)
    Get #FileNum, , b
    hr = LoadBytes(b, 0, used)
    If hr <> 0 Then Seek #FileNum, at: GoTo Failed
    Seek #FileNum, at + used
    mFile = FileNum
    On Error GoTo 0
    Arrived
    Exit Sub
Failed:
    On Error GoTo 0
    Fail 31037, hr
End Sub

' The value of a field: the object as Access keeps it, a head with its class and then OLE 1's bytes. (Read is all that LoadBytes knows.)
Friend Property Get BoundValue() As Variant
    Dim b() As Byte, nm As String, h() As Byte, n As Long, p As LongLong
    If mObj = 0 Then BoundValue = Null: Exit Property
    nm = "OLE" & vbNullChar & mClass & vbNullChar
    h = StrConv(nm, vbFromUnicode)
    n = 20 + UBound(h) + 1
    If BoxBytes(mObj, True, n, b) >= 0 Then
        p = VarPtr(b(0))
        MemInteger(p) = &H1C15: MemInteger(p + 2) = n
        MemLong(p + 4) = IIf(mKind = 0, 1, 2)
        MemInteger(p + 8) = 4: MemInteger(p + 10) = UBound(h) + 1 - 4
        MemInteger(p + 12) = 20: MemInteger(p + 14) = 24
        MemLong(p + 16) = -1
        MemCopy p + 20, VarPtr(h(0)), UBound(h) + 1
    ElseIf BoxBytes(mObj, False, 0, b) < 0 Then
        Fail 31036
    End If
    BoundValue = b
End Property

Friend Property Let BoundValue(ByVal NewValue As Variant)
    Dim b() As Byte, at As LongLong, used As LongLong, hr As Long
    If Not BoxStart() Then Exit Property
    hr = -1
    If VarType(NewValue) = vbArray + vbByte Then
        b = NewValue
        If UBound(b) >= 20 Then
            If MemInteger(VarPtr(b(0))) = &H1C15 Then at = MemInteger(VarPtr(b(2))) And 65535
            If at < UBound(b) Then hr = LoadBytes(b, at, used)
        End If
    End If
    If hr = 0 Then TellSize Else Clear1: mClass = ""
    LooksChanged
End Property

' ---------------------------------------------------------------- what the object tells (OleBox)

' It is to be saved in the storage that it lives in.
Friend Function Keep1() As Long
    Keep1 = &H80004005
    If mObj <> 0 And mStg <> 0 Then Keep1 = BoxKeep(mObj, mStg)
End Function

Friend Sub NowOpen(ByVal IsOpen As Boolean)
    mOpen = IsOpen
    LooksChanged
End Sub

' 0 it looks different, 1 it was saved, 2 it was closed, 3 it has another name. The program hears it when the next message comes: now the object is
' in the middle of something.
Friend Sub Told(ByVal Code As Long)
    If mMaking Or Handle = 0 Then Exit Sub
    ' (a closed object tells of its looks once more)
    If Code = 0 Then If Strings.Right$(mTold, 1) = "0" Or InStr(mTold, "2") > 0 Then Exit Sub
    If mTold = "" Then Win32.PostMessageW Handle, NEWS, 0, 0
    mTold = mTold & Code
End Sub

Private Sub TellAll()
    Dim s As String, k As Long, c As Integer, was(0 To 1) As Long
    s = mTold
    mTold = ""
    For k = 1 To Len(s)
        If mObj = 0 Then Exit Sub
        c = CInt(Mid$(s, k, 1))
        If c = 0 Then
            was(0) = mExtent(0): was(1) = mExtent(1)
            If Not BoxExtent(mObj, mAspect, mExtent) Then mExtent(0) = was(0): mExtent(1) = was(1)
            If mPlace = 0 And (FromMetric(was(0)) <> FromMetric(mExtent(0)) Or FromMetric(was(1)) <> FromMetric(mExtent(1))) Then TellSize
            LooksChanged
        ElseIf c = 2 Then
            mOpen = False
            LooksChanged
        ElseIf c = 3 And mKind = 0 Then
            mDoc = BoxLinkName(mObj)
        End If
        If c < 2 Then Altered
        RaiseEvent Updated(c)
    Next
End Sub

' ---------------------------------------------------------------- active in place

Friend Function MayBeInPlace() As Boolean
    MayBeInPlace = (mMisc And 2) = 0 And mAspect = 1
End Function

' Where the object is in the control's window, and the part of that in which it is seen.
Friend Sub PutRects(R() As Long, Clip() As Long)
    Clip(0) = 0: Clip(1) = 0: Clip(2) = InnerWide(): Clip(3) = InnerHigh()
    ContentRect R
End Sub

Friend Sub NowInPlace(ByVal IsIn As Boolean)
    LetGo mPlace
    If IsIn And mObj <> 0 Then mPlace = BoxAs(mObj, &H113)
    If Not IsIn Then LetGo mAct
    LooksChanged
End Sub

Friend Sub TakeActive(ByVal P As LongLong)
    If P <> 0 Then ObjAddRef P
    LetGo mAct
    mAct = P
End Sub

Friend Sub LeavePlace()
    Dim p As LongLong, hr As Long
    If mPlace = 0 Then Exit Sub
    p = mPlace
    ObjAddRef p
    hr = ComCall(p, 5)                                                      ' InPlaceDeactivate
    ObjRelease p
    LetGo mPlace: LetGo mAct
End Sub

Private Sub PutPlace()
    Dim r(0 To 3) As Long, q(0 To 3) As Long, hr As Long
    If mPlace = 0 Then Exit Sub
    PutRects r, q
    hr = ComCall(mPlace, 7, VarPtr(r(0)), VarPtr(q(0)))
End Sub

' The user moved or sized the object: it wants to be at R, in the pixels of the control's window.
Friend Sub WantsPlace(ByVal R As LongLong)
    Dim x As Single, y As Single, w As Single, h As Single, wide As Long, high As Long
    wide = MemLong(R + 8) - MemLong(R): high = MemLong(R + 12) - MemLong(R + 4)
    If wide <= 0 Or high <= 0 Then Exit Sub
    If mSize <> 1 And mSize <> 3 Then mExtent(0) = ToMetric(wide): mExtent(1) = ToMetric(high)
    x = TwipsLeft + ToTwips(MemLong(R)): y = TwipsTop + ToTwips(MemLong(R + 4))
    w = ToTwips(wide + 2 * Edge()): h = ToTwips(high + 2 * Edge())
    RaiseEvent ObjectMove(x, y, w, h)
    If mSize = 2 Then PutSize TwipsLeft, TwipsTop, w, h
    PutPlace
End Sub

' The window at H is in it.
Private Function Holds1(ByVal H As LongLong) As Boolean
    If Handle <> 0 And H <> 0 And H <> Handle Then Holds1 = Win32.IsChild(Handle, H) <> 0
End Function

Friend Sub FocusIn()
    Dim f As Form
    Set f = FormOf()
    If f Is Nothing Or Handle = 0 Then Exit Sub
    If FocusHolder() = ObjPtr(Me) Then Exit Sub
    f.FocusOn Me
    FocusCame Handle
End Sub

Friend Function HasFocus() As Boolean
    Dim h As LongLong
    If Handle = 0 Then Exit Function
    h = Win32.GetFocus()
    HasFocus = (h = Handle) Or Holds1(h)
End Function

Friend Sub RaiseLostFocus()
    LeavePlace
    LooksChanged
    RaiseEvent LostFocus
End Sub

Friend Function TakesKey(ByVal Msg As LongLong) As Boolean
    Dim p As LongLong
    If mAct = 0 Then Exit Function
    p = mAct
    ObjAddRef p
    TakesKey = (ComCall(p, 5, Msg) = 0)
    ObjRelease p
End Function

Friend Function KeepsKey(ByVal Key As Long) As Boolean
    If mPlace <> 0 Then
        KeepsKey = (Win32.SendMessageW(Win32.GetFocus(), 135, Key, 0) And 6) <> 0       ' WM_GETDLGCODE
    Else
        KeepsKey = (Key = 13 And mObj <> 0 And mStarts >= 2)
    End If
End Function

' ---------------------------------------------------------------- verbs

Private Function RunVerb(ByVal Verb As Long, ByVal Msg As LongLong) As Long
    Dim r(0 To 3) As Long, hr As Long, o As LongLong
    If mGoing Then Exit Function
    If Verb = -3 Then If Not BoxRuns(mObj) Then Exit Function               ' (nothing to hide)
    mGoing = True
    ContentRect r
    o = mObj
    ObjAddRef o
    hr = ComCall(o, 11, Verb, Msg, mSite, 0, Handle, VarPtr(r(0)))
    ObjRelease o
    mGoing = False
    RunVerb = hr
    If mObj = 0 Or mPlace = 0 Or hr < 0 Then Exit Function
    PutPlace
    ' (an object that is active has the focus)
    If Verb <> -5 And Not HasFocus() Then Win32.SetFocus Handle
    If HasFocus() Then FocusIn
End Function

' The object is activated by the mouse or a key.
Private Sub Activate(ByVal Msg As Long, ByVal W As LongLong, ByVal L As LongLong)
    Dim m(0 To 5) As LongLong, hr As Long
    m(0) = Handle: MemLong(VarPtr(m(1))) = Msg: m(2) = W: m(3) = L
    hr = RunVerb(0, IIf(Msg = 0, 0, VarPtr(m(0))))
End Sub

Public Sub DoVerb(Optional ByVal Verb As Variant)
    Dim v As Long, hr As Long
    NeedObject
    If Not IsMissing(Verb) Then v = CLng(Verb)
    If v > 0 Then
        If v > mVerbCount Then Fail 31034
        v = mVerbIds(v - 1)
    End If
    hr = RunVerb(v, 0)
    If hr < 0 Then Fail 31027, hr
End Sub

Public Sub FetchVerbs()
    NeedObject
    ReadVerbs
End Sub

Public Property Get ObjectVerbsCount() As Integer
    Ready
    If Not BoxStart() Then Exit Property
    If mObj = 0 Then Fail 31004
    ObjectVerbsCount = mVerbCount + 1
End Property

' Number 0 is the one that a double click runs.
Public Property Get ObjectVerbs(ByVal Index As Integer) As String
    NeedObject
    If Index < 0 Or Index > mVerbCount Then Fail 31034
    ObjectVerbs = mVerbs(IIf(Index = 0, FirstVerb(), Index - 1))
End Property

Public Property Get ObjectVerbFlags(ByVal Index As Integer) As Long
    NeedObject
    If Index < 0 Or Index > mVerbCount Then Fail 31034
    ObjectVerbFlags = mVerbFlags(IIf(Index = 0, FirstVerb(), Index - 1))
End Property

Private Function FirstVerb() As Long
    Dim k As Long
    For k = 0 To mVerbCount - 1
        If mVerbIds(k) = 0 Then FirstVerb = k: Exit Function
    Next
End Function

' The right mouse button: a menu of its verbs.
Private Sub VerbMenu(ByVal L As LongLong)
    Dim h As LongLong, k As Long, i(0 To 9) As LongLong, p(0 To 1) As Long, n As Long, hr As Long
    ReadVerbs
    h = Win32.CreatePopupMenu()
    For k = 0 To mVerbCount - 1
        MemLong(VarPtr(i(0))) = 80: MemLong(VarPtr(i(0)) + 4) = &H143       ' MENUITEMINFO: MIIM_STATE, ID, STRING, FTYPE
        MemLong(VarPtr(i(1))) = mVerbFlags(k) And &H800: MemLong(VarPtr(i(1)) + 4) = mVerbFlags(k) And 11
        i(2) = k + 1
        i(7) = StrPtr(mVerbs(k))
        Win32.InsertMenuItemW h, k, 1, VarPtr(i(0))
    Next
    Win32.SetMenuDefaultItem h, FirstVerb() + 1, 0
    p(0) = PlaceIn(L, 0): p(1) = PlaceIn(L, 16)
    Win32.ClientToScreen Handle, VarPtr(p(0))
    n = Win32.TrackPopupMenu(h, 256, p(0), p(1), 0, Handle, 0)              ' TPM_RETURNCMD
    Win32.DestroyMenu h
    If n > 0 And mObj <> 0 Then hr = RunVerb(mVerbIds(n - 1), 0)
End Sub

Public Sub Update()
    Dim hr As Long
    NeedObject
    hr = ComCall(mObj, 13)
    If hr < 0 Then Fail 31027, hr
End Sub

Public Sub [Close]()
    Dim hr As Long
    NeedObject
    LeavePlace
    hr = ComCall(mObj, 6, 0)                                                ' OLECLOSE_SAVEIFDIRTY
    mOpen = False
    LooksChanged
End Sub

Public Property Get AppIsRunning() As Boolean
    Ready
    If mObj <> 0 Then AppIsRunning = BoxRuns(mObj)
End Property

Public Property Let AppIsRunning(ByVal NewRuns As Boolean)
    Dim hr As Long
    Ready
    If Not NewRuns And Not BoxStart() Then Exit Property
    NeedObject
    If NewRuns Then hr = BoxRun(mObj) Else hr = ComCall(mObj, 6, 0)
    If hr < 0 Then Fail 31027, hr
End Property

' ---------------------------------------------------------------- its look

Private Sub Frame(ByRef Style As Long, ByRef Ex As Long)
    Style = 0: Ex = 0
    If mBorder = 0 Then Exit Sub
    If OwnAppearance = 1 Then Ex = 512 Else Style = &H800000                ' WS_EX_CLIENTEDGE, WS_BORDER
End Sub

Private Function Edge() As Long
    If mBorder = 1 Then Edge = 1 + OwnAppearance
End Function

Private Function InnerWide() As Long
    InnerWide = ToPixels(TwipsWidth) - 2 * Edge()
End Function

Private Function InnerHigh() As Long
    InnerHigh = ToPixels(TwipsHeight) - 2 * Edge()
End Function

Friend Sub AppearanceChanged()
    Dim style As Long, ex As Long
    If Handle = 0 Then Exit Sub
    Frame style, ex
    Win32.SetWindowLongPtrW Handle, -16, (Win32.GetWindowLongPtrW(Handle, -16) And Not &H800000) Or style
    Win32.SetWindowLongPtrW Handle, -20, (Win32.GetWindowLongPtrW(Handle, -20) And Not 512) Or ex
    Win32.SetWindowPos Handle, 0, 0, 0, 0, 0, 55                            ' SWP_FRAMECHANGED and nothing else
    LooksChanged
End Sub

' SizeMode: 0 and 2 its own size, 1 as large as the control, 3 as large as fits.
Private Sub ContentRect(R() As Long)
    Dim w As Double, h As Double, k As Double
    R(0) = 0: R(1) = 0: R(2) = InnerWide(): R(3) = InnerHigh()
    If mSize = 1 Or mExtent(0) = 0 Or mExtent(1) = 0 Then Exit Sub
    w = FromMetric(mExtent(0)): h = FromMetric(mExtent(1))
    If mSize = 3 Then
        k = R(2) / w
        If R(3) / h < k Then k = R(3) / h
        w = w * k: h = h * k
    End If
    R(2) = Int(w + 0.5): R(3) = Int(h + 0.5)
End Sub

Friend Sub LooksChanged()
    If Handle <> 0 Then Win32.InvalidateRect Handle, 0, 1
End Sub

Friend Sub EnabledChanged()
    If Handle = 0 Then Exit Sub
    Win32.EnableWindow Handle, -CLng(IsOn)
    LooksChanged
End Sub

Private Sub PaintIt()
    Dim ps(0 To 8) As LongLong, dc As LongLong, r(0 To 3) As Long, hr As Long, kept As Long
    dc = Win32.BeginPaint(Handle, VarPtr(ps(0)))
    If mObj <> 0 And mPlace = 0 Then
        kept = Win32.SaveDC(dc)
        ContentRect r
        hr = BoxDraw(mObj, mAspect, dc, r, 0)
        Win32.RestoreDC dc, kept
    End If
    r(0) = 0: r(1) = 0: r(2) = InnerWide(): r(3) = InnerHigh()
    If mOpen And mPlace = 0 Then Hatch dc, r
    If mPlace = 0 And Win32.GetFocus() = Handle Then Win32.SetTextColor dc, 0: Win32.SetBkColor dc, &HFFFFFF: Win32.DrawFocusRect dc, VarPtr(r(0))
    Win32.EndPaint Handle, VarPtr(ps(0))
End Sub

' It is open in its own window: lines over the whole control.
Private Sub Hatch(ByVal Dc As LongLong, R() As Long)
    Dim bits(0 To 7) As Integer, k As Long, b As LongLong, brush As LongLong, old As LongLong, pen As LongLong
    For k = 0 To 7: bits(k) = Choose((k And 3) + 1, &HEE, &HDD, &HBB, &H77): Next
    b = Win32.CreateBitmap(8, 8, 1, 1, VarPtr(bits(0)))
    brush = Win32.CreatePatternBrush(b)
    old = Win32.SelectObject(Dc, brush)
    pen = Win32.SelectObject(Dc, Win32.GetStockObject(8))                   ' NULL_PEN
    Win32.SetTextColor Dc, 0
    Win32.SetBkColor Dc, &HFFFFFF
    k = Win32.SetROP2(Dc, 9)                                                ' R2_MASKPEN
    Win32.Rectangle Dc, R(0), R(1), R(2) + 1, R(3) + 1
    Win32.SetROP2 Dc, k
    Win32.SelectObject Dc, pen
    Win32.SelectObject Dc, old
    Win32.DeleteObject brush
    Win32.DeleteObject b
End Sub

' A metafile with what the control shows.
Private Function SheetNow() As LongLong
    Dim r(0 To 3) As Long, all(0 To 3) As Long, hr As Long
    all(2) = InnerWide(): all(3) = InnerHigh()
    SheetNow = BoxSheet(all(2), all(3))
    Win32.FillRect SheetNow, VarPtr(all(0)), BackBrush()
    ContentRect r
    hr = BoxDraw(mObj, mAspect, SheetNow, r, VarPtr(all(0)))
End Function

Public Property Get Picture() As StdPicture
    NeedObject
    Set Picture = BoxPicture(SheetNow(), InnerWide(), InnerHigh())
End Property

Friend Property Get SeesThrough() As Boolean
End Property

Friend Function OnMessage(ByVal Msg As Long, ByRef W As LongPtr, ByVal L As LongPtr, ByRef Result As LongPtr) As Boolean
    Dim r(0 To 3) As Long, here As Boolean
    If FormOf() Is Nothing Then Exit Function
    Select Case Msg
    Case 5                                         ' WM_SIZE
        PutPlace
        LooksChanged
    Case 15                                        ' WM_PAINT
        PaintIt
        OnMessage = True
    Case 20                                        ' WM_ERASEBKGND
        Win32.GetClientRect Handle, VarPtr(r(0))
        If mSees = 1 Then Win32.FillRect W, VarPtr(r(0)), BackBrush() Else Win32.FillRect W, VarPtr(r(0)), VisualAt(BoxAddress).BackBrush()
        Result = 1
        OnMessage = True
    Case NEWS
        TellAll
        OnMessage = True
    Case 7                                         ' WM_SETFOCUS
        OnMessage = NativeMessage(Msg, W, L, Result)
        LooksChanged
        If mObj <> 0 And Not mGoing And Handle <> 0 Then
            If mPlace <> 0 Then GoInside Else If mStarts = 1 Or mStarts = 3 And StartsEarly() Then Activate 0, 0, 0
        End If
    Case 8                                         ' WM_KILLFOCUS
        OnMessage = NativeMessage(Msg, W, L, Result)
        LooksChanged
    Case 513                                       ' WM_LBUTTONDOWN
        OnMessage = NativeMessage(Msg, W, L, Result)
        If OnMessage Or Handle = 0 Then Exit Function
        If CanFocus() Then Win32.SetFocus Handle
        If Handle <> 0 And mPlace = 0 And Win32.GetKeyState(1) < 0 Then Win32.SetCapture Handle
        OnMessage = True
    Case 514                                       ' WM_LBUTTONUP
        If Win32.GetCapture() = Handle Then here = True
        OnMessage = NativeMessage(Msg, W, L, Result)
        If Handle = 0 Or OnMessage Then Exit Function
        If here Then Win32.ReleaseCapture
        Win32.GetClientRect Handle, VarPtr(r(0))
        If here And PlaceIn(L, 0) >= 0 And PlaceIn(L, 0) < r(2) And PlaceIn(L, 16) >= 0 And PlaceIn(L, 16) < r(3) Then RaiseClick
        OnMessage = True
    Case 515                                       ' WM_LBUTTONDBLCLK
        If mObj <> 0 And mStarts >= 2 Then
            ' (then DblClick is not raised)
            If FormOf().MayLeave(Me) Then Activate Msg, W, L
            OnMessage = True
        Else
            OnMessage = NativeMessage(Msg, W, L, Result)
        End If
    Case 516                                       ' WM_RBUTTONDOWN
        If mObj <> 0 And mVerbMenu Then
            If FormOf().MayLeave(Me) Then
                If CanFocus() Then Win32.SetFocus Handle
                If mObj <> 0 And Handle <> 0 Then VerbMenu L
            End If
            OnMessage = True
        Else
            OnMessage = NativeMessage(Msg, W, L, Result)
        End If
    Case 256                                       ' WM_KEYDOWN
        OnMessage = NativeMessage(Msg, W, L, Result)
        If Not OnMessage And Handle <> 0 And W = 13 And mObj <> 0 And mStarts >= 2 Then Activate Msg, W, L: OnMessage = True
    Case Else
        OnMessage = NativeMessage(Msg, W, L, Result)
    End Select
End Function

' The object is one that is active as soon as it can be (OLEMISC_INSIDEOUT, ACTIVATEWHENVISIBLE).
Private Function StartsEarly() As Boolean
    Dim f As Long
    If ComCall(mObj, 22, mAspect, VarPtr(f)) >= 0 Then StartsEarly = (f And &H180) <> 0
End Function

' The object that is active in place gets the focus.
Private Sub GoInside()
    Dim h As LongLong
    If Holds1(Win32.GetFocus()) Then Exit Sub
    If ComCall(mPlace, 3, VarPtr(h)) >= 0 And h <> 0 Then Win32.SetFocus h
End Sub

' ---------------------------------------------------------------- the members

Public Property Let [_Default](ByVal NewAction As Integer)
Attribute [_Default].VB_UserMemId = 0
    Action = NewAction
End Property

' What Visual Basic 3 had instead of methods.
Public Property Let Action(ByVal NewAction As Integer)
    Dim id As Guid
    Ready
    Select Case NewAction
    Case 0
        If mDoc <> "" Then CreateEmbed mDoc Else CreateEmbed "", mClass
    Case 1: CreateLink mDoc, mPart
    Case 4: Copy
    Case 5: Paste
    Case 6: Update
    Case 7: DoVerb mVerb
    Case 9: Me.Close
    Case 10: Delete
    Case 11: SaveToFile mFile
    Case 12: ReadFromFile mFile
    Case 14: InsertObjDlg
    Case 15: PasteSpecialDlg
    Case 17: FetchVerbs
    Case 18: SaveToOle1File mFile
    Case Else: Fail 31021
    End Select
End Property

' The window of an object that is active in place, or 0.
Public Property Get hWnd() As LongPtr
    Ready
    If mPlace <> 0 Then If ComCall(mPlace, 3, VarPtr(hWnd)) < 0 Then hWnd = 0
End Property

Public Property Get OLEType() As Integer
    Ready
    OLEType = mKind
End Property

Public Property Get Class() As String
    Ready
    Class = mClass
End Property

' (Setting it, or SourceDoc or SourceItem, is about another object: the one that is there goes.)
Public Property Let Class(ByVal NewClass As String)
    Ready
    If Empties() Then Clear1: LooksChanged
    mClass = NewClass
End Property

Public Property Get SourceDoc() As String
    Ready
    SourceDoc = mDoc
End Property

Public Property Let SourceDoc(ByVal NewDoc As String)
    Ready
    If Empties() Then Clear1: LooksChanged
    mDoc = NewDoc
End Property

Public Property Get SourceItem() As String
    Ready
    SourceItem = mPart
End Property

Public Property Let SourceItem(ByVal NewItem As String)
    Ready
    If Empties() Then Clear1: LooksChanged
    mPart = NewItem
End Property

Public Property Get HostName() As String
    Ready
    HostName = mHost
End Property

Public Property Let HostName(ByVal NewName As String)
    Ready
    mHost = NewName
    If mObj <> 0 Then BoxNames mObj, HostText(), OwnName
End Property

Public Property Get [Object]() As Object
    Ready
    If Not BoxStart() Then Exit Property
    NeedObject
    Set [Object] = BoxObject(mObj)
End Property

' The address of the object's IOleObject; the program must not release it.
Public Property Get LpOleObject() As LongPtr
    Ready
    LpOleObject = mObj
End Property

Private Function Range(ByVal Value As Long, ByVal Most As Long) As Long
    Ready
    If Value < 0 Or Value > Most Then RaiseNumber 380
    Range = Value
End Function

Public Property Get SizeMode() As Integer
    Ready
    SizeMode = mSize
End Property

Public Property Let SizeMode(ByVal NewMode As Integer)
    Dim w As Single, h As Single
    mSize = Range(NewMode, 3)
    If mSize = 2 And mObj <> 0 Then OwnSize w, h: PutSize TwipsLeft, TwipsTop, w, h
    If Not IsRaw Then PutPlace: LooksChanged
End Property

Public Property Get AutoActivate() As Integer
    Ready
    AutoActivate = mStarts
End Property

Public Property Let AutoActivate(ByVal NewStart As Integer)
    mStarts = Range(NewStart, 3)
End Property

Public Property Get AutoVerbMenu() As Boolean
    Ready
    AutoVerbMenu = mVerbMenu
End Property

Public Property Let AutoVerbMenu(ByVal NewMenu As Boolean)
    Ready
    mVerbMenu = NewMenu
End Property

Public Property Get UpdateOptions() As Integer
    Ready
    UpdateOptions = mRenews
End Property

Public Property Let UpdateOptions(ByVal NewOption As Integer)
    mRenews = Range(NewOption, 2)
    If mObj <> 0 And mKind = 0 Then BoxLinkHow mObj, IIf(mRenews = 0, 1, 3)
End Property

Public Property Get DisplayType() As Integer
    Ready
    DisplayType = mShows
End Property

' (It is for the next object: the one that is there stays as it is.)
Public Property Let DisplayType(ByVal NewType As Integer)
    Dim k As Long
    k = Range(NewType, 1)
    If mObj = 0 Then mShows = k
End Property

Public Property Get OLETypeAllowed() As Integer
    Ready
    OLETypeAllowed = mAllowed
End Property

Public Property Let OLETypeAllowed(ByVal NewType As Integer)
    mAllowed = Range(NewType, 2)
End Property

Public Property Get OLEDropAllowed() As Boolean
    Ready
    OLEDropAllowed = mDrops
End Property

Public Property Let OLEDropAllowed(ByVal NewDrop As Boolean)
    Ready
    mDrops = NewDrop
    If Not IsRaw Or Handle <> 0 Then DropsMode = IIf(mDrops, 2, 0)
End Property

Private Property Let DropsMode(ByVal NewMode As Integer)
    Dim v As Visual
    Set v = Me
    v.OLEDropMode = NewMode
End Property

Public Property Get Verb() As Integer
    Ready
    Verb = mVerb
End Property

Public Property Let Verb(ByVal NewVerb As Integer)
    Ready
    mVerb = NewVerb
End Property

Public Property Get FileNumber() As Integer
    Ready
    FileNumber = mFile
End Property

Public Property Let FileNumber(ByVal NewNumber As Integer)
    Ready
    mFile = NewNumber
End Property

Public Property Get MiscFlags() As Integer
    Ready
    MiscFlags = mMisc
End Property

Public Property Let MiscFlags(ByVal NewFlags As Integer)
    Ready
    mMisc = NewFlags
End Property

Public Property Get BorderStyle() As Integer
    Ready
    BorderStyle = mBorder
End Property

Public Property Let BorderStyle(ByVal NewStyle As Integer)
    mBorder = Range(NewStyle, 1)
    AppearanceChanged
End Property

' 0: the ground of what the control stands on is seen where the object leaves room.
Public Property Get BackStyle() As Integer
    Ready
    BackStyle = mSees
End Property

Public Property Let BackStyle(ByVal NewStyle As Integer)
    mSees = Range(NewStyle, 1)
    LooksChanged
End Property

' ---------------------------------------------------------------- formats and data

' The name of the format that Data and DataText are about.
Public Property Get Format() As String
    Ready
    Format = mFormat
End Property

Public Property Let Format(ByVal NewFormat As String)
    Ready
    mFormat = NewFormat
End Property

Private Function Formats(ByVal Direction As Long, Codes() As Long) As Long
    ReDim Codes(0 To 15)
    If Not BoxStart() Then Exit Function
    If mObj = 0 Then Fail 31004
    Formats = BoxFormats(mObj, Direction, Codes)
    If Formats < 0 Then Fail 31017
End Function

Private Function FormatAt(ByVal Direction As Long, ByVal Index As Long) As String
    Dim c() As Long, n As Long
    NeedObject
    n = Formats(Direction, c)
    If Index < 0 Or Index >= n Then Fail 31017
    FormatAt = BoxFormatName(c(Index))
End Function

Public Property Get ObjectGetFormatsCount() As Integer
    Dim c() As Long
    Ready
    ObjectGetFormatsCount = Formats(1, c)
End Property

Public Property Get ObjectGetFormats(ByVal Index As Integer) As String
    ObjectGetFormats = FormatAt(1, Index)
End Property

Public Property Get ObjectAcceptFormatsCount() As Integer
    Dim c() As Long
    Ready
    ObjectAcceptFormatsCount = Formats(2, c)
End Property

Public Property Get ObjectAcceptFormats(ByVal Index As Integer) As String
    ObjectAcceptFormats = FormatAt(2, Index)
End Property

Private Function Code1() As Long
    NeedObject
    Code1 = BoxFormatCode(mFormat)
    If Code1 = 0 Then Fail 31017
End Function

' The memory or the picture with the data. It is the control's, until Data is asked again or the object goes.
Public Property Get Data() As LongPtr
    Dim c As Long
    c = Code1()
    BoxDrop mData
    If Not BoxData(mObj, c, mData) Then Fail 31017
    Data = mData(1)
End Property

Public Property Let Data(ByVal NewData As LongPtr)
    If BoxGive(mObj, Code1(), NewData) < 0 Then Fail 31017
End Property

Public Property Get DataText() As String
    Dim c As Long, m(0 To 2) As LongLong
    c = Code1()
    If Not BoxData(mObj, c, m) Then Fail 31017
    If (m(0) And 255) = 1 Then DataText = BoxTextIn(m(1), c)
    c = CLng(m(0) And 255)
    BoxDrop m
    If c <> 1 Then Fail 31017
End Property

Public Property Let DataText(ByVal NewText As String)
    If BoxGiveText(mObj, Code1(), NewText) < 0 Then Fail 31017
End Property
