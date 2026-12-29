Attribute VB_Name = "ThreadFriend"
Option Explicit
' std-lib's Friend members are std-lib's own.

Sub Main()
    Dim t As Thread
    Set t = CallNew Nothing1()
    t.Attach 5
End Sub

Sub Nothing1()
End Sub
