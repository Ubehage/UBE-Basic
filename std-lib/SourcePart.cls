VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SourcePart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' What makes a class or a UserControl a data source (DataSourceBehavior 1): the names of what it gives, and the Feeds that came of its GetDataMember.
Option Explicit

Private mMembers As DataMembers
Private mNames As Collection      ' each DataMember that was asked for,
Private mGave As Collection       ' what came, also Nothing, 0: an object that is no records,
Private mFeeds As Collection      ' and its Feed
Private mHearers As Listeners     ' the DataSourceListeners of others

Private Sub Class_Initialize()
    Set mMembers = New DataMembers
    Set mNames = New Collection
    Set mGave = New Collection
    Set mFeeds = New Collection
End Sub

Friend Property Get Hearers() As Listeners
    If mHearers Is Nothing Then Set mHearers = New Listeners
    Set Hearers = mHearers
End Property

Friend Property Get Members() As DataMembers
    Set Members = mMembers
End Property

Private Function Asked(ByVal Of As Object, ByVal Member As String) As Object
    Dim u As UserControl, b As BoundClass
    If TypeOf Of Is BoundClass Then
        Set b = Of
        Set Asked = b.AskMember(Member)
    Else
        Set u = Of
        Set Asked = u.AskMember(Member)
    End If
End Function

' Where the records called Member are, 0: they were not asked for.
Private Function PlaceOf(ByVal Member As String) As Long
    Dim i As Long
    For i = 1 To mNames.Count
        If StrComp(mNames(i), Member, vbTextCompare) = 0 Then PlaceOf = i: Exit Function
    Next
End Function

' The event comes once for each name, until DataMemberChanged.
Private Function Fetched(ByVal Of As Object, ByVal Member As String) As Long
    Dim o As Object, f As Feed
    Fetched = PlaceOf(Member)
    If Fetched > 0 Then Exit Function
    Set o = Asked(Of, Member)
    Set f = GivenFeed(o)
    mNames.Add Member
    ' (an object that is no records is not kept: it may be the source itself)
    If f Is Nothing And Not o Is Nothing Then mGave.Add 0 Else mGave.Add o
    mFeeds.Add f
    Fetched = mNames.Count
End Function

' The records called Member of the source Of that this is a part of, Nothing: it gives none.
Friend Function FeedFor(ByVal Of As Object, ByVal Member As String) As Feed
    Set FeedFor = mFeeds(Fetched(Of, Member))
End Function

' What the event gave. False: an object that is no records.
Friend Function GivenFor(ByVal Of As Object, ByVal Member As String, ByRef Records As Object) As Boolean
    Dim i As Long
    i = Fetched(Of, Member)
    If Not IsObject(mGave(i)) Then Exit Function
    Set Records = mGave(i)
    GivenFor = True
End Function

' DataMemberChanged: what is asked for from now on comes from the event again. The controls show that at once, and others are told.
Friend Sub Again(ByVal Of As Object, ByVal Member As String)
    Dim i As Long, f As Feed, g As Feed
    i = PlaceOf(Member)
    If i > 0 Then
        Set f = mFeeds(i)
        mNames.Remove i
        mGave.Remove i
        mFeeds.Remove i
        If Not f Is Nothing Then
            If f.IsShown Then Set g = FeedFor(Of, Member)
            If Not g Is Nothing Then f.MoveTo g: g.ShowAll
        End If
    End If
    If Not mHearers Is Nothing Then TellHearers Member
End Sub

Private Sub TellHearers(ByVal Member As String)
    Dim all() As LongLong, n As Long, i As Long, k As Long, b As LongLong
    n = mHearers.All(all)
    If n = 0 Then Exit Sub
    b = NewText(StrPtr(Member))
    For i = 0 To n - 1
        k = ComCall(all(i), 3, b)                 ' dataMemberChanged
        ObjRelease all(i)
    Next
    SysFreeString b
End Sub
