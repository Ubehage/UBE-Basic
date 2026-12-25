'For tests/windows7: a windowed program with AddressOf (a callback on its main thread) whose error leaves Main:
'with no standard error, the error box opens.
Option Explicit

Private Declare Function EnumWindows Lib "user32" (ByVal F As LongPtr, ByVal P As LongPtr) As Long
Private Windows As Long

Public Function CountWindow(ByVal H As LongPtr, ByVal P As LongPtr) As Long
  Windows = (Windows + 1)
  CountWindow = 1
End Function

Function Main() As Long
  Dim S As String
  Call EnumWindows(AddressOf CountWindow, 0)
  S = Mid$("abc", 0, 1)
  Main = 5
End Function
