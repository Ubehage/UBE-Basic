Attribute VB_Name = "Vars"
' What a bare program cannot declare: each line marked with "error" gives one (Vars.txt).
Option Explicit

Private Declare Function GetTickCount Lib "kernel32" () As Long
Public Name As String                       ' error
Public Anything                             ' error: a Variant
Public Fixed As String * 8                  ' error
Public Things As Object                     ' error
Public Things2 As Collection                ' error
Public Open() As Long                       ' error
Public PerThread Own As Long                ' error
Public Fine(1 To 3) As Long

Public Type Holder
    Text As String
End Type
Public Type Rows
    Row(1 To 3) As Long
End Type
Public Held As Holder                       ' error
Public Good As Rows

Public Sub Main()
    Fine(1) = 1
End Sub

Private Sub TakesText(ByVal S As String)    ' error
End Sub

Private Function GivesText() As String      ' error
End Function

Private Function GivesArray() As Long()     ' error
End Function

Private Sub TakesMany(ParamArray P())       ' error
End Sub
