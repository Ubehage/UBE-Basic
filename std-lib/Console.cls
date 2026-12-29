VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Console"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Text in a console (vb6-lang/25-console.md). Every object must be shown before use; they all share the program's one
' console, which ConsoleData keeps.
Option Explicit

Private mShown As Long              ' 1 from Show to Close

Private Const NOT_GIVEN As Long = &H80000000

Private Sub Check()
    If mShown = 0 Then RaiseNumber 91
End Sub

Public Sub Show()
    If AtomicExchange(mShown, 1) = 0 Then ConsoleOpen
End Sub

Public Sub Close()
    Check
    Leave
End Sub

Private Sub Leave()
    If AtomicExchange(mShown, 0) <> 0 Then ConsoleClose
End Sub

Private Sub Class_Terminate()
    Leave
End Sub

' Writes Text and a line end, in one piece (lines from several threads never mix).
Public Sub WriteLine(Optional ByVal Text As String = "")
    Check
    SysWriteOut Text & SysLineEnd()
End Sub

Public Sub WriteText(ByVal Text As String)
    Check
    SysWriteOut Text
End Sub

' Waits for a line and gives it without its end; error 62 when the input is over.
Public Function ReadLine() As String
    Check
    ReadLine = ConsoleLine()
End Function

' True when no more input can come (waits until that is known).
Public Function AtEnd() As Boolean
    Check
    AtEnd = ConsoleAtEnd()
End Function

' The next key, or "" when none waits.
Public Function InKey() As String
    Check
    InKey = ConsoleKey(False)
End Function

' Waits for a key; error 62 when the input is over.
Public Function ReadKey() As String
    Check
    ReadKey = ConsoleKey(True)
End Function

' QBasic's colors, 0 to 15. One that is left out stays as it is.
Public Sub Color(Optional ByVal Fore As Long = NOT_GIVEN, Optional ByVal Back As Long = NOT_GIVEN)
Attribute Color.UBE_ArgumentNeeded = True
    Check
    ConsoleColor Fore, Back, 15, 0
End Sub

' The same with values as RGB gives them.
Public Sub ColorRGB(Optional ByVal Fore As Long = NOT_GIVEN, Optional ByVal Back As Long = NOT_GIVEN)
Attribute ColorRGB.UBE_ArgumentNeeded = True
    Check
    ConsoleColor Fore, Back, &HFFFFFF, COLOR_RGB
End Sub

' Back to the console's own colors.
Public Sub ResetColor()
    Check
    ConsoleColorReset
End Sub
