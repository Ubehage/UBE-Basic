VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DataBinding"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A property of a control that shows a field of a record (vb6-lang/23-components.md "DataBindings, DataBinding"; compiler/DESIGN.md "Data binding"):
' what DataSource, DataField and so on are for a control that has them, and one for each bindable property of a UserControl. A control that shows no
' field has no object of this class.
Option Explicit

Private mOwner As LongLong        ' the control
Private mName As String           ' of a UserControl or an ActiveX control: the property; "" for the value that a control of std-lib has for this
Private mField As String
Private mMember As String
Private mSource As String         ' the name of the source in the .frm
Private mGiven As Object          ' the source
Private mFeed As Feed             ' its records
Private mChanged As Boolean
Private mShowing As Boolean       ' the record's value goes into it now
Private mWas As Long              ' the type of the value shown last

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
    Set mGiven = Nothing
End Sub

Private Function Owner() As Visual
    Set Owner = VisualAt(mOwner)
End Function

' The same as Other's (Load of a control array's element).
Friend Sub CopyOf(ByVal Other As DataBinding)
    mField = Other.OwnField
    mMember = Other.OwnMember
    mSource = Other.OwnSource
    Set mGiven = Other.Given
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
    Set mGiven = c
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
    If mFeed.IsOpen Then ShowRecord mFeed.HasRecord
End Sub

' The value of the current record, or none (Here False).
Friend Sub ShowRecord(ByVal Here As Boolean, Optional ByVal Blank As Boolean)
    Dim v As Variant, n As Long, from As String, what As String
    If mField = "" Or mOwner = 0 Then Exit Sub
    On Error GoTo Failed
    If Here Then If Not mFeed.Take(mField, v) Then Exit Sub
Known:
    mWas = VarType(v)
    mShowing = True
    If mName = "" Then Owner.BoundValue = v Else Feeds.PutInside mOwner, mName, v
    mShowing = False
    mChanged = False
    Exit Sub
Failed:
    n = Err.Number: from = Err.Source: what = Err.Description
    If n = 545 And Blank And Not mShowing Then Resume Known
    mShowing = False
    Err.Raise n, from, what
End Sub

' The control's value into the field.
Friend Sub WriteRecord()
    Dim v As Variant
    If mField = "" Or mOwner = 0 Then Exit Sub
    If mName = "" Then v = Owner.BoundValue Else v = Feeds.InsideValue(mOwner, mName)
    If mWas = vbBoolean And VarType(v) = vbInteger Then v = (v = 1)          ' (a CheckBox)
    mFeed.Value(mField) = v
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
    Set mGiven = NewSource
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

' (Microsoft's component for formats has no 64-bit version.)
Public Property Get DataFormat() As Object
End Property

Public Property Get IsBindable() As Boolean
    IsBindable = True
End Property

Public Property Get IsDataSource() As Boolean
End Property
