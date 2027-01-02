VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Feed"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Records whose current one is shown in controls (compiler/DESIGN.md "Data binding"): those of a Data control, or an ADO Recordset. The DataBindings
' that show them hold it; it knows them only by their addresses.
Option Explicit

Private mSet As Object            ' the recordset itself, Nothing: there is none
Private mList() As LongLong
Private mCount As Long
Private mSink As LongLong         ' of an ADO Recordset: what gets its events (Feeds.SinkNew)
Private mBusy As Boolean          ' it is being written to
Private mFailed As LongLong       ' the DataBinding whose value was refused
Public IsDirect As Boolean        ' an object of the program's own, which tells of no moves: what a control changes goes into the field at once
Private mKey As LongLong          ' the recordset's IUnknown, to find it again

Private Sub Class_Terminate()
    If mSink <> 0 Then Feeds.SinkEnd mSink
    If mKey <> 0 Then Feeds.Forget ObjPtr(Me)
End Sub

' ---------------------------------------------------------------- what shows them

Friend Sub Add(ByVal One As LongLong)
    If mCount = 0 Then ReDim mList(0 To 7) Else If mCount > UBound(mList) Then ReDim Preserve mList(0 To 2 * mCount)
    mList(mCount) = One
    mCount = mCount + 1
End Sub

Friend Sub Drop(ByVal One As LongLong)
    Dim i As Long, k As Long
    For i = 0 To mCount - 1
        If mList(i) <> One Then mList(k) = mList(i): k = k + 1
    Next
    mCount = k
End Sub

Private Function BindingAt(ByVal At As LongLong) As DataBinding
    ObjAddRef At
    MemLongLong(VarPtr(BindingAt)) = At
End Function

Friend Property Get IsShown() As Boolean
    IsShown = (mCount > 0)
End Property

' (While their values come a program may do anything to them.)
Private Function Kept(ByVal One As LongLong) As Boolean
    Dim i As Long
    For i = 0 To mCount - 1
        If mList(i) = One Then Kept = True: Exit Function
    Next
End Function

' All of them (OnlyUnchanged: not those whose value waits to be written) get the current record.
' Blank: one whose field does not exist gets none, instead of error 545.
Friend Sub ShowAll(Optional ByVal OnlyUnchanged As Boolean, Optional ByVal Blank As Boolean)
    Dim all() As LongLong, n As Long, i As Long, here As Boolean, b As DataBinding
    If mCount = 0 Or mSet Is Nothing Then Exit Sub
    all = mList
    n = mCount
    here = HasRecord
    For i = 0 To n - 1
        If Kept(all(i)) Then
            Set b = BindingAt(all(i))
            If Not (OnlyUnchanged And b.DataChanged) Then b.ShowMoved here, Blank, OnlyUnchanged
        End If
    Next
End Sub

' What shows them shows those of Other from now on.
Friend Sub MoveTo(ByVal Other As Feed)
    Dim all() As LongLong, n As Long, i As Long
    If mCount = 0 Then Exit Sub
    all = mList
    n = mCount
    For i = 0 To n - 1
        Set BindingAt(all(i)).Feed = Other
    Next
End Sub

Friend Property Get AnyChanged() As Boolean
    Dim i As Long
    For i = 0 To mCount - 1
        If BindingAt(mList(i)).DataChanged Then AnyChanged = True: Exit Property
    Next
End Property

' What changed is not written.
Friend Sub Forget()
    Dim i As Long
    For i = 0 To mCount - 1
        BindingAt(mList(i)).DataChanged = False
    Next
End Sub

' What changed goes into the current record's fields. Into: another recordset that stands on it.
Friend Sub WriteAll(Optional ByVal Into As Object)
    Dim all() As LongLong, n As Long, i As Long, b As DataBinding, was As Object, code As Long, from As String, what As String
    If mCount = 0 Then Exit Sub
    all = mList
    n = mCount
    Set was = mSet
    mBusy = True
    On Error GoTo Failed
    If Not Into Is Nothing Then Set mSet = Into
    For i = 0 To n - 1
        If Kept(all(i)) Then
            Set b = BindingAt(all(i))
            mFailed = all(i)
            If b.DataChanged Then b.WriteRecord
        End If
    Next
    mFailed = 0
    Set mSet = was
    mBusy = False
    Exit Sub
Failed:
    code = Err.Number: from = Err.Source: what = Err.Description
    Set mSet = was
    mBusy = False
    Err.Raise code, from, what
End Sub

' ---------------------------------------------------------------- the records

Friend Property Get Records() As Object
    Set Records = mSet
End Property

Friend Property Set Records(ByVal NewSet As Object)
    Set mSet = NewSet
End Property

Friend Property Get Key() As LongLong
    Key = mKey
End Property

' It is that of an ADO Recordset, which tells of its moves.
Friend Sub Follow(ByVal Records1 As Object, ByVal Identity As LongLong)
    Set mSet = Records1
    mKey = Identity
    mSink = Feeds.SinkNew(ObjPtr(Me), ObjPtr(mSet))
    If ProjectCarried Then Feeds.MarkNow ObjPtr(Me), mSet
End Sub

Friend Property Get IsOpen() As Boolean
    IsOpen = Not mSet Is Nothing
End Property

' There is a current one: also a new one that is not saved yet.
Friend Property Get HasRecord() As Boolean
    If mSet Is Nothing Then Exit Property
    On Error GoTo None
    If ProjectCarried Then Feeds.ReadBegins
    HasRecord = Not (mSet.BOF Or mSet.EOF)
    If Not HasRecord Then HasRecord = (mSet.EditMode = 2)
None:
    If ProjectCarried Then Feeds.ReadEnds
End Property

' V is the field Name of the current one. False: the record was deleted. Error 545: there is no such field.
Friend Function Take(ByVal Name As String, ByRef V As Variant) As Boolean
    Dim f As Object, b As Boolean
    If ProjectCarried Then Feeds.ReadBegins
    On Error GoTo Unknown
    Set f = mSet.Fields(Name)
    On Error GoTo Gone
    V = f.Value
    Take = True
Gone:
    If ProjectCarried Then Set f = Nothing
    If ProjectCarried Then Feeds.ReadEnds
    Exit Function
Unknown:
    If ProjectCarried Then Feeds.ReadEnds
    b = Feeds.NoField(Name)
End Function

' The type that values of the field have (vbDouble...), by what ADO or DAO says of it; 0: that is not known, or it is a text or something else.
Friend Function KindOf(ByVal Name As String) As Long
    Dim t As Long
    If ProjectCarried Then Feeds.ReadBegins
    On Error GoTo Unknown
    t = mSet.Fields(Name).Type
    If mKey <> 0 Then
        Select Case t
        Case 2 To 5, 14, 16 To 21, 131, 139: KindOf = vbDouble
        Case 6: KindOf = vbCurrency
        Case 7, 133, 135: KindOf = vbDate
        Case 11: KindOf = vbBoolean
        End Select
    Else
        Select Case t
        Case 1: KindOf = vbBoolean
        Case 2 To 4, 6, 7: KindOf = vbDouble
        Case 5: KindOf = vbCurrency
        Case 8: KindOf = vbDate
        End Select
    End If
Unknown:
    If ProjectCarried Then Feeds.ReadEnds
End Function

Friend Property Let Value(ByVal Name As String, ByVal NewValue As Variant)
    mSet.Fields(Name).Value = NewValue
End Property

' ---- what an ADO Recordset tells (Feeds.SinkInvoke). False: the move is not to be; the control whose value the field refused shows the field's again.

Friend Function Leaving() As Boolean
    Dim b As DataBinding
    Leaving = True
    If mBusy Then Exit Function
    If Not AnyChanged Then Exit Function
    On Error GoTo Failed
    If ProjectCarried Then If LeftBefore() Then Forget: Exit Function
    If HasRecord Then WriteAll
    Forget
    Exit Function
Failed:
    Leaving = False
    If mFailed <> 0 Then If Kept(mFailed) Then Set b = BindingAt(mFailed)
    mFailed = 0
    If Not b Is Nothing Then b.ShowMoved True, True, False
End Function

' Another thread has moved the records since they were shown.
Private Function LeavingLate() As Boolean
    Dim was As Long
    If ProjectCarried Then
        ' (ADO takes messages while it writes: who reads a control then would get the value of the record that was left)
        was = CarryAlone()
        MovedAway = True
        LeavingLate = Leaving()
        MovedAway = False
        CarryAgain was
    End If
End Function

' Another thread has moved the records already: what changed goes where they stood.
Private Function LeftBefore() As Boolean
    Dim o As Object, late As Boolean
    late = MovedAway: MovedAway = False
    If Not late Then If Not Feeds.HasLeft(ObjPtr(Me), mSet) Then Exit Function
    LeftBefore = True
    Set o = Feeds.StandIn(ObjPtr(Me), mSet)
    If o Is Nothing Then Exit Function
    WriteAll o
    o.Update
End Function

' Another thread may have moved the records: what a control had changed goes where they stood, then the controls show where they stand.
Friend Sub CatchUp()
    Dim news As Long
    If ProjectCarried Then
        If mBusy Or mSet Is Nothing Then Exit Sub
        news = Feeds.SinkNews(mSink)
        If Feeds.HasLeft(ObjPtr(Me), mSet) Then
            If Not LeavingLate() Then Forget                                    ' (a value that a field refused is lost: the move is done)
            Arrived True
        ElseIf news = 2 Then
            Arrived True
        Else
            ' (another thread may have changed a field where they stand: who looks costs little, and a control that shows it already is left alone)
            ShowAll True
        End If
    End If
End Sub

Friend Sub Arrived(ByVal All As Boolean)
    If mBusy Then Exit Sub
    If ProjectCarried Then
        ShowNow All
    Else
        ShowAll Not All
    End If
End Sub

' Another thread may move the records at any moment: where they stand is noted before they are shown, and they are shown again when they have moved meanwhile.
Private Sub ShowNow(ByVal All As Boolean)
    Dim n As Long
    If ByMessage Then If Feeds.HasLeft(ObjPtr(Me), mSet) Then If Not LeavingLate() Then Forget
    Do
        Feeds.MarkNow ObjPtr(Me), mSet
        ShowAll Not All
        n = n + 1
    Loop While n < 50 And Feeds.HasLeft(ObjPtr(Me), mSet)
End Sub
