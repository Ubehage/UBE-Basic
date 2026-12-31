Attribute VB_Name = "Shared"
Option Explicit
Public Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Public Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Public Declare Function GetGuiResources Lib "user32" (ByVal hProcess As LongPtr, ByVal uiFlags As Long) As Long
Public Type Kind
    S As String
    N As Long
End Type
Public gMains As Long, gMainThread As Long, gLanes As Long, gTicks As Long
Public gText As String, gTexts(1 To 3) As String, gKind As Kind
Public gKept As Lane

Sub Main()
    gMains = gMains + 1
    gMainThread = App.ThreadID
    gText = "main"
    gTexts(2) = "two"
End Sub

Public Function Counted() As Long
    Static n As Long
    n = n + 1
    Counted = n
End Function

' A line in the file beside the program.
Public Sub Note(ByVal S As String)
    Dim f As Long
    f = FreeFile
    Open App.Path & "\Lanes.txt" For Append As #f
    Print #f, S
    Close #f
End Sub
