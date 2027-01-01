Attribute VB_Name = "MainWindow"
' In the place of the IDE's window: what RunDesk tells it is kept for the test.
Option Explicit

Public Said As String                    ' the status line, the messages of the last compilation,
Public Messages As String
Public Printed As String                 ' and what the program has printed
Public Why As String                     ' why a stopped program could not take a change (AskChange),
Public Answer As Long                    ' and what the user chooses then
Public AtDoc As ModuleDoc                ' the line of the program's file that runs next
Public AtLine As Long
Private mList As New ListPane

Public Property Get CallList() As ListPane
    Set CallList = mList
End Property

Public Property Get LocalList() As ListPane
    Set LocalList = mList
End Property

Public Property Get WatchList() As ListPane
    Set WatchList = mList
End Property

Public Sub Say(ByVal Text As String)
    Said = Text
End Sub

Public Sub StateChanged()
End Sub

Public Sub ClearImmediate()
End Sub

Public Sub PrintImmediate(ByVal Text As String, ByVal IsAnswer As Boolean)
    Printed = Printed & Text
End Sub

Public Sub ComeUp()
End Sub

Public Sub StayUp()
End Sub

Public Sub LeaveBreak()
    Set AtDoc = Nothing
End Sub

Public Sub FirstMistake()
End Sub

Public Property Get MistakeAtLarge() As String
End Property

Public Sub TextsPutBack()
End Sub

Public Sub ShowRunning(ByVal Doc As ModuleDoc, ByVal FileLine As Long, ByVal IsNext As Boolean)
    Set AtDoc = Doc: AtLine = FileLine
End Sub

Public Function AskChange(ByVal Reason As String) As Long
    Why = Reason
    AskChange = Answer
End Function

Public Function AskError(ByVal Number As Long, ByVal Text As String) As Long
    Printed = Printed & "error " & Number & ": " & Text
    AskError = 1
End Function

Public Function TakeMessages(ByVal Text As String, ByVal Show As Boolean, ByVal ForProject As ProjectDoc, Optional ByVal Note As String) As Long
    Messages = Text
    If InStr(Text, ": error: ") > 0 Then TakeMessages = 1
End Function
