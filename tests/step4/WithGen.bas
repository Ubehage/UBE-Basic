Attribute VB_Name = "WithGen"
Option Explicit
' With errors found when the code is made: one per procedure, where nothing else is said.

Private Type R
    A As Long
    S As String
End Type

Private Arr() As R

Sub Number()
    With 5
    End With
End Sub

Sub NothingAtAll()
    With Nothing
    End With
End Sub

Sub Text()
    With "abc"
    End With
End Sub

Sub WholeArray()
    With Arr
    End With
End Sub

Sub Main()
    Dim x As R
    GoTo Inside
    With x
Inside:
        .A = 1
    End With
End Sub

' No error: Resume may go back into a With that ran before.
Sub ResumeInto()
    Dim x As R
    On Error GoTo Handler
    With x
Back:
        .A = 1
    End With
    Exit Sub
Handler:
    Resume Back
End Sub

Sub NoMember()
    Dim x As R
    With x
        .Missing = 1
    End With
End Sub

Sub NotAType()
    Dim x As R
    With x
        .A.B = 1
    End With
End Sub

Sub OutOfInner()
    Dim x As R, y As R
    With x
        With y
            GoTo Fine
        End With
Fine:
        .A = 2
    End With
    With x
        .S = "ok"
    End With
End Sub
