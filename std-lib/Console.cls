VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Console"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'The console as an object (owner, 2026-12-12: "Console can be used without initializing and without assigning it
'a variable. Console is always available directly. Dim x As Object / Set x = New Console also works."). Console
'is the object under the class's own name (VB_PredeclaredId); New Console makes more. An object is used only
'after its Show (owner: "Error until Show"; error 91 before it, and after Close). All objects share standard
'output and input (ConsoleStream).
Option Explicit

Private Shown As Boolean

'Makes the console ready for this object; in a windowed program (no Console=Yes) started on its own, the first
'shown object opens a console window.
Public Sub Show()
  If Shown Then Exit Sub
  Shown = True
  Call StreamOpen
End Sub

'Ends this object's use of the console, until the next Show; after the last shown object, a console window
'opened for them closes.
Public Sub Close()
  If Not Shown Then Exit Sub
  Shown = False
  Call StreamClose
End Sub

'An object that ends is closed (owner, 2026-12-12: Set c = Nothing "Will automatically close if the user forgot").
Private Sub Class_Terminate()
  'Resume Next: an error that left Class_Terminate would end the program; closing the console has none to give.
  On Error Resume Next
  Call Close
End Sub

'Writes Text to standard output, without a line end. It leaves Err as it was when it succeeds (no error handler:
'writing is what a program does while it looks at Err).
Public Sub WriteText(ByVal Text As String)
  Dim Fault As Long

  If Not Shown Then Err.Raise 91
  Fault = StreamWrite(Text, False)
  If (Fault <> 0) Then Err.Raise Fault
End Sub

'Writes Text and a line end (CR LF on Windows) to standard output. Without Text it writes an empty line.
'Without memory (for the line end, the first time): error 7, and nothing is written. It leaves Err as it was
'when it succeeds, as WriteText.
Public Sub WriteLine(Optional ByVal Text As String = "")
  Dim Fault As Long

  If Not Shown Then Err.Raise 91
  Fault = StreamWrite(Text, True)
  If (Fault <> 0) Then Err.Raise Fault
End Sub

'Reads a line from standard input, without its line end; past the end of the input it is error 62. Without
'memory: error 7.
Public Function ReadLine() As String
  Dim Ended As Boolean

  If Not Shown Then Err.Raise 91
  On Error GoTo Failed
  ReadLine = StreamReadLine(Ended)
  If Ended Then Err.Raise 62
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns True when standard input has nothing more to read; from a console it waits for a line.
Public Function AtEnd() As Boolean
  If Not Shown Then Err.Raise 91
  AtEnd = StreamAtEnd()
End Function

'Returns the last key pressed, or "" when none is waiting; it never waits. Without memory: error 7. It leaves Err
'as it was when it succeeds, as WriteText.
Public Function InKey() As String
  Dim Key As String
  Dim Fault As Long

  If Not Shown Then Err.Raise 91
  Fault = StreamInKey(Key)
  If (Fault <> 0) Then Err.Raise Fault
  InKey = Key
  If (Len(InKey) <> Len(Key)) Then Err.Raise 7
End Function

'Waits for a key and returns it; past the end of the input it is error 62. Without memory: error 7. It leaves Err
'as it was when it succeeds, as WriteText.
Public Function ReadKey() As String
  Dim Ended As Boolean
  Dim Key As String
  Dim Fault As Long

  If Not Shown Then Err.Raise 91
  Fault = StreamReadKey(Ended, Key)
  If (Fault <> 0) Then Err.Raise Fault
  If Ended Then Err.Raise 62
  ReadKey = Key
  If (Len(ReadKey) <> Len(Key)) Then Err.Raise 7
End Function

'Sets the colors of the text written from now on, with QBasic's 16 numbers (0 to 15; another is error 5): Fore
'for the text, Back for the background. Either may be left out, and that color stays as it is; not both
'(owner, 2026-12-16).
Public Sub Color(Optional ByVal Fore As Variant, Optional ByVal Back As Variant)
Attribute Color.UBE_ArgumentNeeded = True
  If Not Shown Then Err.Raise 91
  On Error GoTo Failed
  Call StreamColor(Fore, Back, False)
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Sets the colors of the text written from now on as RGB values (RGB(255, 128, 0), QBColor(14): 0 to &HFFFFFF;
'another is error 5); either may be left out, as for Color. A console or terminal that shows only 16 colors
'gets the nearest of them (owner, 2026-12-16).
Public Sub ColorRGB(Optional ByVal Fore As Variant, Optional ByVal Back As Variant)
Attribute ColorRGB.UBE_ArgumentNeeded = True
  If Not Shown Then Err.Raise 91
  On Error GoTo Failed
  Call StreamColor(Fore, Back, True)
  Exit Sub
Failed:
  Err.Raise Err.Number
End Sub

'Goes back to the colors the console had before the first Color.
Public Sub ResetColor()
  If Not Shown Then Err.Raise 91
  Call StreamResetColor
End Sub
