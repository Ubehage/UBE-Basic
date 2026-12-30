Attribute VB_Name = "D1"
Option Explicit
' D1 log x y what feed over [busy] : a form to drag from and to; its events go to the file log
Private mLast As String
Private mTimes As Long
Public Function Word(ByVal n As Long) As String
    Dim a() As String
    a = Split(Command$ & "      ", " "): Word = a(n)
End Function
Private Sub Out(ByVal s As String)
    Open Word(0) For Append As #1: Print #1, s: Close #1
End Sub
Public Sub Say(ByVal s As String)
    If s = mLast Then mTimes = mTimes + 1: Exit Sub
    If mTimes > 0 Then Out "   (and " & mTimes & " times more)"
    mTimes = 0: mLast = s
    Out s
End Sub
' Text that is made and thrown away all the time, beside the form.
Private Sub Spin()
    Dim s As String, i As Long
    Do
        i = i + 1: s = String$(i Mod 500, "x") & i
    Loop
End Sub
Sub Main()
    Dim a As Thread, b As Thread
    If Word(6) = "busy" Then Set a = CallNew Spin(): Set b = CallNew Spin()
    DF.Show
    Say "ready"
End Sub
