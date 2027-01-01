VERSION 5.00
Begin VB.UserControl Bar
   ClientWidth = 3000
   ClientHeight = 300
   BorderStyle = 1
   Begin VB.Label lblB
      Left = 0
      Top = 0
      Width = 900
      Height = 300
      TabIndex = 0
      Caption = ""
   End
End
Attribute VB_Name = "Bar"
Option Explicit
Public Event Ask(ByVal Name As String, ByRef Answer As String, ByRef Count As Long, What As Variant)
Public RanOn As Long
Public Function Question(ByVal Name As String) As String
    Dim a As String, n As Long, v As Variant
    RanOn = App.ThreadID
    a = "none": n = 5: v = "in"
    RaiseEvent Ask(Name, a, n, v)
    Question = a & "|" & n & "|" & v
    lblB.Caption = Question
End Function
Public Property Get Here() As Long
    Here = App.ThreadID
End Property
