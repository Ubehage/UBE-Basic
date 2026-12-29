Attribute VB_Name = "FormOther"
Option Explicit

Public Type Shape
    Sides As Long
End Type

Public Enum Label
    lbWarm = 41
    lbCold
End Enum

Private mFile As Integer

Public Function Frame(ByVal N As Long) As String
    Frame = String$(N, "!")
End Function

Public Sub Report(ByVal Text As String)
    If mFile = 0 Then
        mFile = FreeFile
        Open App.Path & "/FormNames.txt" For Output As #mFile
    End If
    Print #mFile, Text
End Sub

Public Sub ReportsDone()
    Close #mFile
End Sub

Sub Main()
    Mainform.Show
End Sub
