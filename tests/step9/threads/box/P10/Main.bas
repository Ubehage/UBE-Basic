Attribute VB_Name = "Main"
Option Explicit
Public Loaded As Long, Gone As Long, MainID As Long
Private mA As New Mutex
Sub Main()
    TkStart "P10", 90
    MainID = App.ThreadID
    FFrame.Show
    CallNew Boss()
End Sub
Sub Work(ByVal No As Long, ByVal Last As Boolean)
    Dim D(1 To 5) As FDoc, i As Long, R As Long, A As Object
    For R = 1 To 6
        For i = 1 To 5
            Set D(i) = New FDoc
            D(i).Caption = "doc " & No & "." & R & "." & i
            D(i).Show
            D(i).txtD.Text = No & "." & i
        Next i
        If R Mod 2 Then FFrame.Arrange vbTileHorizontal Else FFrame.Arrange vbCascade
        For i = 1 To 5
            If D(i).txtD.Text <> No & "." & i Then Check False, "text of a child"
            If D(i).Caption <> "doc " & No & "." & R & "." & i Then Check False, "caption of a child " & D(i).Caption
            If i Mod 2 Then D(i).WindowState = vbMinimized Else D(i).SetFocus
        Next i
        Set A = FFrame.ActiveForm
        Check Not A Is Nothing, "ActiveForm"
        Set A = Nothing
        If Last And R = 6 Then Exit Sub
        For i = 1 To 5: Unload D(i): Next i
    Next R
End Sub
Sub Boss()
    Dim J(1 To 4) As Thread, i As Long
    WaitForm "P10 frame"
    For i = 1 To 4: Set J(i) = CallNew Work(i, i <= 2): Next i
    For i = 1 To 4: J(i).Wait: Next i
    CheckIs Loaded, 120, "children loaded"
    CheckIs Forms.Count, 11, "frame and ten children"
    Pause 500
    Unload FFrame
    CheckIs Gone, 120, "children unloaded"
    CheckIs Forms.Count, 0, "forms left"
    TkDone
End Sub
