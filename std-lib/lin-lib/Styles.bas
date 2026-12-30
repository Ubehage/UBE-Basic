Attribute VB_Name = "Styles"
' The look of today's Windows (VisualStyles=1): the drawings of this system's controls have the classic look only.
Option Explicit

Public Function StylesOn(ByVal hWnd As LongLong) As Boolean
End Function

Public Function Between(ByVal A As Long, ByVal B As Long, ByVal Part As Long) As Long
End Function

' The text of a disabled control on Ground.
Public Function DimText(ByVal Ink As Long, ByVal Ground As Long) As Long
    DimText = Win32.GetSysColor(17)
End Function

Public Sub DrawStyled(ByVal hWnd As LongLong, ByVal Dc As LongLong, ByVal Kind As String, ByVal Part As Long, ByVal State As Long, ByVal Place As LongLong)
End Sub

Public Function StyledMark(ByVal hWnd As LongLong, ByVal Dc As LongLong, ByVal Part As Long) As Long
End Function

Public Sub StyledBox(ByVal hWnd As LongLong, ByVal Dc As LongLong, ByVal State As Long, ByVal Place As LongLong, ByVal Skip As LongLong, ByVal Ground As Long)
End Sub

Public Sub StyledFrame(ByVal hWnd As LongLong, ByVal Ground As Long)
End Sub

Public Sub StyledLines(ByVal Dc As LongLong, R() As Long, ByVal Ground As Long, ByVal Both As Boolean)
End Sub
