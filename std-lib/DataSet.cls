VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DataSet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "? Class_Terminate"
' The recordset of a Data control (vb6-lang/22-controls-b.md "Data control"; compiler/DESIGN.md "The Data control"). What the program gets as
' Data1.Recordset stands before DAO's own object and gives all calls on to it (DataSets.bas); for those that leave the current record, or change it,
' Before and After raise the events and move the values between the controls and the record. Data controls that got the same recordset share it.
Option Explicit

Private mReal As Object           ' DAO's
Private mFace(0 To 1) As LongLong ' what the program gets: the table of its members, and this object
Private mList() As LongLong       ' the Data controls
Private mCount As Long
Private mBusy As Boolean          ' between Before and After, and while values are written: what the program does then is only passed on
Private mSaves As Boolean         ' the values are written, and the record is being saved
Private mWhole As Boolean        ' it has the interface that DAO describes, not only names that are looked up
Private mLoose As Boolean         ' the program made it, and may move it without this object: it is looked at after each message
Private mWas As String            ' the bookmark that was seen last
Private mError As Long            ' why values could not be written
Private mText As String

Friend Sub Start(ByVal Real As Object, ByVal Loose As Boolean)
    Dim p As LongLong
    Set mReal = Real
    ' (the interface that the program's calls go to: an object can have another as its own, and one in another process may have none)
    p = SetFace(Real)
    If p <> 0 Then Set mReal = Nothing: MemLongLong(VarPtr(mReal)) = p: mWhole = True
    mFace(0) = FaceTable()
    mFace(1) = ObjPtr(Me)
    mLoose = Loose
    If Loose Then WatchSet ObjPtr(Me): mWas = Place()
End Sub

Private Sub Class_Terminate()
    If mLoose Then UnwatchSet ObjPtr(Me)
End Sub

Friend Property Get Whole() As Boolean
    Whole = mWhole
End Property

Friend Property Get Real() As Object
    Set Real = mReal
End Property

Friend Function Face() As Object
    Dim p As LongLong
    p = ObjPtr(Me)
    ObjAddRef p
    MemLongLong(VarPtr(Face)) = VarPtr(mFace(0))
End Function

Friend Sub Join(ByVal One As LongLong)
    If mCount = 0 Then ReDim mList(0 To 3) Else If mCount > UBound(mList) Then ReDim Preserve mList(0 To 2 * mCount)
    mList(mCount) = One
    mCount = mCount + 1
End Sub

' True: nobody has it any more, and it is this library's to close.
Friend Function Leave(ByVal One As LongLong) As Boolean
    Dim i As Long, k As Long
    For i = 0 To mCount - 1
        If mList(i) <> One Then mList(k) = mList(i): k = k + 1
    Next
    mCount = k
    Leave = (k = 0 And Not mLoose)
End Function

Friend Property Get Mode() As Long
    On Error GoTo None
    Mode = mReal.EditMode
None:
End Property

Friend Function HasChanges() As Boolean
    HasChanges = Changed()
End Function

Private Function Changed() As Boolean
    Dim i As Long
    For i = 0 To mCount - 1
        If DataAt(mList(i)).Feed.AnyChanged Then Changed = True: Exit Function
    Next
End Function

' The current record is about to be left or changed: Validate with Action, and what the controls have changed is written. 0: go on, 1: go on without
' After, 2: the program does not want it. Instead: the program wants this action (1 to 5) in its place. Error 3426: a value does not fit.
Friend Function Before(ByVal Action As Long, ByRef Instead As Long) As Long
    Dim i As Long, a As Integer, s As Integer, was As Long, one As Data
    Instead = 0
    If mBusy Then Before = 1: Exit Function
    was = Mode
    If Action = 6 And was = 0 Then Before = 1: Exit Function
    mBusy = True
    On Error GoTo Failed
    For i = 0 To mCount - 1
        Set one = DataAt(mList(i))
        a = Action
        s = one.Feed.AnyChanged
        one.RaiseCheck a, s
        If i >= mCount Then Exit For
        If a = 0 Then mBusy = False: Before = 2: Exit Function
        If a <> Action And a >= 1 And a <= 5 Then Instead = a
        If s = 0 Then one.Feed.Forget
    Next
    If Action <> 7 Then If Changed() Then WriteChanges Action = 6, was
    mBusy = False
    Exit Function
Failed:
    mBusy = False
    RaisePending
End Function

' Only: the program's own Update comes after it.
Private Sub WriteChanges(ByVal Only As Boolean, ByVal Was As Long)
    Dim i As Long
    mSaves = False
    On Error GoTo Failed
    If Was = 0 Then mSaves = True: mReal.Edit: mSaves = False
    For i = 0 To mCount - 1
        DataAt(mList(i)).Feed.WriteAll
    Next
    If Not Only Then
        mSaves = True
        mReal.Update
        For i = 0 To mCount - 1
            DataAt(mList(i)).Feed.Forget
        Next
    End If
    Exit Sub
Failed:
    mError = Err.Number: mText = Err.Description
    Err.Raise 3426, "DAO.Recordset", "This action was cancelled by an associated object."
End Sub

' Why there was error 3426.
Friend Property Get Reason() As Long
    Reason = IIf(mError = 0, 3426, mError)
End Property

Friend Property Get ReasonText() As String
    ReasonText = mText
End Property

' Actions 1 to 5 themselves.
Friend Sub DoAction(ByVal Action As Long)
    Select Case Action
    Case 1: mReal.MoveFirst
    Case 2: mReal.MovePrevious
    Case 3: mReal.MoveNext
    Case 4: mReal.MoveLast
    Case 5: mReal.AddNew
    End Select
End Sub

' It is done (12: CancelUpdate; 13: Requery).
Friend Sub After(ByVal Action As Long)
    Dim i As Long, all() As LongLong, n As Long
    If mLoose Then mWas = Place()
    If mCount = 0 Then Exit Sub
    all = mList
    n = mCount
    Select Case Action
    Case 7, 10
        For i = 0 To n - 1
            DataAt(all(i)).Feed.Forget
        Next
    Case Else
        For i = 0 To n - 1
            DataAt(all(i)).Feed.ShowAll , True
        Next
        If Action = 12 Then Exit Sub
        For i = 0 To n - 1
            If i < mCount Then DataAt(all(i)).RaiseReposition
        Next
    End Select
End Sub

' UpdateRecord: without Validate. Error 524: a value does not fit.
Friend Sub Save()
    Dim i As Long, n As Long, what As String
    If mBusy Then Exit Sub
    mBusy = True
    mSaves = False
    On Error GoTo Failed
    If mReal.EditMode <> 0 Or Changed() Then WriteChanges False, Mode
    mBusy = False
    Exit Sub
Failed:
    mBusy = False
    n = Err.Number: what = Err.Description
    ' (a record that breaks a rule of the table has DAO's own error)
    If n = 3426 Then n = mError: what = mText
    If Not (n = 3426 Or mSaves) Then n = 524
    Err.Raise n, , what
End Sub

' ---------------------------------------------------------------- one that the program made

Private Function Place() As String
    Dim v As Variant, b() As Byte, s As String
    On Error GoTo None
    If mReal.BOF Then Place = "b"
    If mReal.EOF Then Place = Place & "e"
    If Place <> "" Then Exit Function
    v = mReal.Bookmark
    b = v
    s = b
    Place = "m" & s
None:
End Function

' The program moved it by itself: what was changed goes into the record that it left, and the controls show the new one.
Friend Sub Look()
    Dim now1 As String, other As Object, i As Long, a As Integer, s As Integer, b() As Byte, one As Data
    If mBusy Or mCount = 0 Then Exit Sub
    now1 = Place()
    If now1 = mWas Or now1 = "" Then Exit Sub
    mBusy = True
    On Error GoTo Failed
    If Left$(mWas, 1) = "m" Then
        For i = 0 To mCount - 1
            Set one = DataAt(mList(i))
            a = 9
            s = one.Feed.AnyChanged
            one.RaiseCheck a, s
            If a = 0 Or s = 0 Then one.Feed.Forget
        Next
        If Changed() Then
            Set other = mReal.Clone
            b = Mid$(mWas, 2)
            other.Bookmark = b
            other.Edit
            For i = 0 To mCount - 1
                DataAt(mList(i)).Feed.WriteAll other
            Next
            other.Update
        End If
    End If
Shown:
    On Error GoTo 0
    mBusy = False
    After 9
    Exit Sub
Failed:
    DataAt(mList(0)).Report Err.Number, Err.Description
    Resume Shown
End Sub
