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
Private mFeeds As Collection
Private mNames As Collection      ' and the DataMember of each

Private Sub Class_Initialize()
    Set mMembers = New DataMembers
    Set mFeeds = New Collection
    Set mNames = New Collection
End Sub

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

' The records called Member of the source Of that this is a part of.
Friend Function FeedFor(ByVal Of As Object, ByVal Member As String) As Feed
    Dim i As Long
    For i = 1 To mNames.Count
        If StrComp(mNames(i), Member, vbTextCompare) = 0 Then Set FeedFor = mFeeds(i): Exit Function
    Next
    Set FeedFor = GivenFeed(Asked(Of, Member))
    If FeedFor Is Nothing Then Exit Function
    mFeeds.Add FeedFor
    mNames.Add Member
End Function

' DataMemberChanged: it is asked again, and the controls show what comes.
Friend Sub Again(ByVal Of As Object, ByVal Member As String)
    Dim i As Long, f As Feed, g As Feed
    For i = 1 To mNames.Count
        If StrComp(mNames(i), Member, vbTextCompare) = 0 Then Exit For
    Next
    If i > mNames.Count Then Exit Sub
    Set f = mFeeds(i)
    mFeeds.Remove i
    mNames.Remove i
    Set g = FeedFor(Of, Member)
    If g Is Nothing Then Exit Sub
    f.MoveTo g
    g.ShowAll
End Sub
