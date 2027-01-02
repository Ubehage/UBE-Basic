VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DataBinding"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "CarriedBy", "FormData.FormDoor"
Attribute VB_Ext_KEY = "Carried", "? Class_Terminate"
' A property of a control that shows a field of a record (vb6-lang/23-components.md "DataBindings, DataBinding"; compiler/DESIGN.md "Data binding"):
' what DataSource, DataField and so on are for a control that has them, and one for each bindable property of a UserControl. A control that shows no
' field has no object of this class.
Option Explicit

Private mOwner As LongLong        ' the control,
Private mThing As Object          ' or (Binding.cls) an object of any class
Private mName As String           ' of a UserControl or an ActiveX control: the property; "" for the value that a control of std-lib has for this
Private mField As String
Private mMember As String
Private mSource As String         ' the name of the source in the .frm
Private mGiven As Object          ' the source
Private mFar As FarSource         ' what hears of its changes when it is another program's
Private mFeed As Feed             ' its records
Private mChanged As Boolean
Private mShowing As Boolean       ' the record's value goes into it now
Private mWas As Long              ' the type of the value shown last
Private mKind As Long             ' the type of the field's values, 0: only Null was seen
Private mLast As Variant          ' the field's value that it shows; Empty for a picture
Private mFormat As StdDataFormat

Friend Sub Start(ByVal Owner As LongLong, ByVal PropertyName As String)
    mOwner = Owner
    mName = PropertyName
    BindProc = AddressOf Feeds.BindTell
End Sub

Private Sub Class_Terminate()
    If Not mFeed Is Nothing Then mFeed.Drop ObjPtr(Me)
End Sub

' The control is gone, or begins anew.
Friend Sub Leave()
    mOwner = 0
    Set Feed = Nothing
    TakeSource Nothing
End Sub

Private Sub TakeSource(ByVal NewSource As Object)
    Set mFar = Nothing
    Set mGiven = NewSource
    Set mFar = Feeds.HearOf(NewSource, ObjPtr(Me))
End Sub

' (It told so on another thread, where nothing was done: FarSource.Late.)
Friend Sub GivenLate()
    GivenAgain mMember
End Sub

' What the source, another program's, gives by the name Member is another thing now.
Friend Sub GivenAgain(ByVal Member As String)
    Dim f As Feed
    If mGiven Is Nothing Or StrComp(Member, mMember, vbTextCompare) <> 0 Then Exit Sub
    Set f = Feeds.FeedOf(mGiven, mMember)
    If f Is Nothing Then Exit Sub
    Set Feed = f
    ShowNow
End Sub

#If GtkControls Then
' (GtkBinding has them for the controls of GTK.)
Friend Sub PutValue(ByVal Control As LongLong, ByVal NewValue As Variant)
    VisualAt(Control).BoundValue = NewValue
End Sub

Friend Function ValueNow(ByVal Control As LongLong) As Variant
    ValueNow = VisualAt(Control).BoundValue
End Function

Friend Function ControlNow(ByVal Control As LongLong) As Object
    Set ControlNow = VisualAt(Control)
End Function

Private Function Target() As Object
    If mThing Is Nothing Then Set Target = ControlNow(mOwner) Else Set Target = mThing
End Function
#Else
Private Function Owner() As Visual
    Set Owner = VisualAt(mOwner)
End Function

Private Function Target() As Object
    If mThing Is Nothing Then Set Target = Owner() Else Set Target = mThing
End Function
#End If

' There is a property that can show something.
Private Function IsReady() As Boolean
    If mField = "" Then Exit Function
    IsReady = (mOwner <> 0)
    If Not mThing Is Nothing Then IsReady = (mName <> "")
End Function

' ---- of Binding.cls

Friend Property Get Thing() As Object
    Set Thing = mThing
End Property

Friend Property Set Thing(ByVal NewThing As Object)
    Set mThing = NewThing
End Property

Friend Property Get OwnName() As String
    OwnName = mName
End Property

Friend Sub Rename(ByVal NewName As String)
    mName = NewName
End Sub

Friend Sub TakeFrom(ByVal Source As Object, ByVal Member As String)
    mMember = Member
    Set DataSource = Source
End Sub

Friend Sub ShowAgain()
    ShowNow
End Sub

' The same as Other's (Load of a control array's element, or what a .frm says).
Friend Sub CopyOf(ByVal Other As DataBinding)
    mField = Other.OwnField
    mMember = Other.OwnMember
    mSource = Other.OwnSource
    If Not Other.OwnFormat Is Nothing Then Set mFormat = New StdDataFormat: mFormat.CopyOf Other.OwnFormat
    TakeSource Other.Given
    Set Feed = Other.Feed
    ShowNow
End Sub

Friend Property Get OwnField() As String
    OwnField = mField
End Property

Friend Property Get OwnMember() As String
    OwnMember = mMember
End Property

Friend Property Get OwnSource() As String
    OwnSource = mSource
End Property

Friend Property Get OwnFormat() As StdDataFormat
    Set OwnFormat = mFormat
End Property

Friend Property Get Given() As Object
    Set Given = mGiven
End Property

Friend Property Get Feed() As Feed
    Set Feed = mFeed
End Property

Friend Property Set Feed(ByVal NewFeed As Feed)
    If Not mFeed Is Nothing Then mFeed.Drop ObjPtr(Me)
    Set mFeed = NewFeed
    mChanged = False
    If Not mFeed Is Nothing Then mFeed.Add ObjPtr(Me)
End Property

' The controls of its form are made: the one called mSource is the source.
Friend Sub Join(ByVal On1 As Form)
    Dim c As Control, f As Feed
    If mSource = "" Or Not mGiven Is Nothing Then Exit Sub
    Set c = Feeds.SourceOn(On1, mSource)
    If c Is Nothing Then Exit Sub
    Set f = c.FeedFor(mMember)
    If f Is Nothing Then Exit Sub
    TakeSource c
    Set Feed = f
    ShowNow
End Sub

' ---------------------------------------------------------------- the value

' The control has another value: the user or the program did that.
Friend Sub Altered()
    If mShowing Or mField = "" Then Exit Sub
    If mFeed Is Nothing Then Exit Sub
    mChanged = True
    If Not mFeed.IsDirect Then Exit Sub
    On Error GoTo Refused
    If mFeed.HasRecord Then WriteRecord: mChanged = False
Refused:
End Sub

Private Sub ShowNow()
    If mFeed Is Nothing Then Exit Sub
    If mFeed.IsOpen Then ShowRecord mFeed.HasRecord, , True
End Sub

' The record moved, or (OnlyOther) a field may have changed.
Friend Sub ShowMoved(ByVal Here As Boolean, ByVal Blank As Boolean, ByVal OnlyOther As Boolean)
    If mThing Is Nothing Then ShowRecord Here, Blank, , OnlyOther: Exit Sub
    On Error GoTo Failed
    ShowRecord Here, Blank, , OnlyOther
    Exit Sub
Failed:
    Trouble Err.Number, Err.Description
End Sub

' (Of Binding.cls: its object refused a value.)
Friend Sub Trouble(ByVal Number As Long, ByVal What As String)
End Sub

Private Function IsLast(ByVal V As Variant) As Boolean
    If IsArray(V) Or IsEmpty(V) Or VarType(V) <> VarType(mLast) Then Exit Function
    If IsNull(V) Then IsLast = True Else IsLast = (V = mLast)
End Function

Private Sub Remember(ByVal V As Variant)
    If IsArray(V) Then mLast = Empty Else mLast = V
End Sub

' The value of the current record, or none (Here False). One that cannot have the control's format is not shown; Binding: it is error 545.
' OnlyOther: when the field has the value that is shown, nothing happens.
Friend Sub ShowRecord(ByVal Here As Boolean, Optional ByVal Blank As Boolean, Optional ByVal Binding As Boolean, Optional ByVal OnlyOther As Boolean)
    Dim v As Variant, n As Long, from As String, what As String
    If Not IsReady Then Exit Sub
    On Error GoTo Failed
    If Here Then
        If Not mFeed.Take(mField, v) Then Exit Sub
        If Not (IsNull(v) Or IsEmpty(v)) Then mKind = VarType(v)
        If OnlyOther Then If IsLast(v) Then Exit Sub
    End If
    Remember v
Known:
    mWas = VarType(v)
    If Here And Not mFormat Is Nothing Then
        If Not mFormat.Shown(v, Target()) Then
            If Not Binding Then Exit Sub
            If Feeds.NoField(mField) Then Exit Sub
        End If
    End If
    mShowing = True
    If Not mThing Is Nothing Then
        Feeds.PutInto mThing, mName, v
    ElseIf mName = "" Then
#If GtkControls Then
        PutValue mOwner, v
#Else
        Owner.BoundValue = v
#End If
    Else
        Feeds.PutInside mOwner, mName, v
    End If
    mShowing = False
    mChanged = False
    Exit Sub
Failed:
    n = Err.Number: from = Err.Source: what = Err.Description
    If n = 545 And Blank And Not mShowing Then Resume Known
    mShowing = False
    If n = 545 And Not mThing Is Nothing Then n = 42000: what = "Invalid field name supplied"
    Err.Raise n, from, what
End Sub

' (Of the .frm.)
Friend Sub FromFile(ByVal Field As String, ByVal Source As String, ByVal Member As String)
    mField = Field: mSource = Source: mMember = Member
End Sub

' The control's value into the field.
Friend Sub WriteRecord()
    Dim v As Variant
    If Not IsReady Then Exit Sub
    If Not mThing Is Nothing Then
        v = CallByName(mThing, mName, vbGet)
    ElseIf mName = "" Then
#If GtkControls Then
        v = ValueNow(mOwner)
#Else
        v = Owner.BoundValue
#End If
    Else
        v = Feeds.InsideValue(mOwner, mName)
    End If
    If mWas = vbBoolean And VarType(v) = vbInteger Then v = (v = 1)          ' (a CheckBox)
    If mFormat Is Nothing Then mFeed.Value(mField) = v: Remember v: Exit Sub
    If mKind = 0 Then mKind = mFeed.KindOf(mField)
    v = mFormat.Unshown(v, Target(), mKind)
    mFeed.Value(mField) = v
    Remember v
End Sub

' ---------------------------------------------------------------- the members

Public Property Get PropertyName() As String
Attribute PropertyName.VB_UserMemId = 0
    PropertyName = mName
End Property

Public Property Get DataField() As String
    DataField = mField
End Property

Public Property Let DataField(ByVal NewField As String)
    If StrComp(mField, NewField, vbTextCompare) <> 0 Then mKind = 0
    mField = NewField
    mChanged = False
    ShowNow
End Property

Public Property Get DataMember() As String
    DataMember = mMember
End Property

Public Property Let DataMember(ByVal NewMember As String)
    If NewMember = mMember Then Exit Property
    mMember = NewMember
    If Not mGiven Is Nothing Then If Not TypeOf mGiven Is Data Then Set DataSource = mGiven
End Property

Public Property Get DataSource() As Object
    Set DataSource = mGiven
End Property

' Error 13: that is no source. Nothing: the control keeps what it shows.
Public Property Set DataSource(ByVal NewSource As Object)
    Dim f As Feed
    If Not NewSource Is Nothing Then
        Set f = Feeds.FeedOf(NewSource, mMember)
        If f Is Nothing Then RaiseNumber 13
    End If
    TakeSource NewSource
    Set Feed = f
    ShowNow
End Property

Public Property Get DataSourceName() As String
    DataSourceName = mSource
End Property

Public Property Let DataSourceName(ByVal NewName As String)
    mSource = NewName
End Property

Public Property Get DataChanged() As Boolean
    DataChanged = mChanged
End Property

Public Property Let DataChanged(ByVal NewChanged As Boolean)
    mChanged = NewChanged
End Property

' Every one has a format, a general one unless the program gives another.
Public Property Get DataFormat() As StdDataFormat
    If mFormat Is Nothing Then Set mFormat = New StdDataFormat
    Set DataFormat = mFormat
End Property

Public Property Set DataFormat(ByVal NewFormat As StdDataFormat)
    If NewFormat Is Nothing Then RaiseNumber 5
    Set mFormat = NewFormat
End Property

Public Property Get IsBindable() As Boolean
    IsBindable = True
End Property

Public Property Get IsDataSource() As Boolean
End Property
