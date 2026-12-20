Attribute VB_Name = "Interaction"
'VB6's functions on the program and its surroundings (VBA.Interaction): IIf, Environ and Command, as UBE
'library code, and the colors RGB and QBColor (VB6 has them in VBA.Information). What they read from the system
'comes from Platform.
Option Explicit

'Returns TruePart when Expression is True, else FalsePart (VB6: IIf, measured 2026-12-13): both parts are
'worked out before the call, so an error in either one abandons the statement; the value keeps its part's type
'(IIf(True, 1, 2.5) is an Integer), an object stays the object. Expression is read as a Boolean is stored: any
'number but 0 is True, "True", "False" or a number as text, else error 13; Null and Empty are False (VB6).
Public Function IIf(ByVal Expression As Variant, ByVal TruePart As Variant, ByVal FalsePart As Variant) As Variant
  Dim Chosen As Boolean

  On Error GoTo Failed
  If (VarType(Expression) <> 1) Then Chosen = Expression
  If Chosen Then
    If IsObject(TruePart) Then
      Set IIf = TruePart
    Else
      IIf = TruePart
    End If
  ElseIf IsObject(FalsePart) Then
    Set IIf = FalsePart
  Else
    IIf = FalsePart
  End If
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns an environment variable of the program (VB6: Environ, measured 2026-12-13). Given a String: the value
'of the variable of that name, the spaces around it not counted, nor its case where the system does not count
'it (PlatformNamesFoldCase: Windows; Linux does), "" when there is none; an empty
'name is error 5. Given a number (rounded half to even): that variable as "NAME=value", 1 the first, in the
'order Windows keeps them, its hidden ones (names that start with =) left out; "" past the last; 0 or below
'error 5 (VB6 also gives error 5 above 255, UBE has no such limit). Null: error 94. The text is Unicode (VB6:
'the PC's code page).
Public Function Environ(ByVal Expression As Variant) As String
  Dim Block As String
  Dim Name As String
  Dim Entry As String
  Dim Wanted As LongLong
  Dim Count As LongLong
  Dim Start As LongLong
  Dim Finish As LongLong
  Dim Head As String
  Dim Fold As Boolean

  On Error GoTo Failed
  If (VarType(Expression) = 8) Then
    Name = Trim$(Expression)
    If (Len(Name) = 0) Then Err.Raise 5
    Fold = PlatformNamesFoldCase()
    If Fold Then Name = UCase$(Name)
    Name = (Name & "=")
  Else
    Wanted = Expression
    If (Wanted < 1) Then Err.Raise 5
  End If
  Block = PlatformEnvironment()
  Start = 1
  Do While (Start <= Len(Block))
    Finish = InStr(Start, Block, ChrW$(0))
    If (Finish = 0) Then Finish = (Len(Block) + 1)
    Entry = Mid$(Block, Start, (Finish - Start))
    Start = (Finish + 1)
    If (Left$(Entry, 1) <> "=") Then
      If (Len(Name) > 0) Then
        If Fold Then Head = UCase$(Left$(Entry, Len(Name))) Else Head = Left$(Entry, Len(Name))
        If (Head = Name) Then
          Environ = Mid$(Entry, (Len(Name) + 1))
          Exit Function
        End If
      Else
        Count = (Count + 1)
        If (Count = Wanted) Then
          Environ = Entry
          Exit Function
        End If
      End If
    End If
  Loop
  'None: the empty text, not the null String (VB6, measured 2026-12-20; T45 item 8).
  Environ = ""
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns what the program was started with after its own name (VB6: Command, measured 2026-12-13): the rest of
'the command line, the spaces before it left out and those after it kept; "" when there is none. The name is
'the first word, or everything up to the next " when it starts with one. Without memory: error 7.
Public Function Command() As String
  Dim Text As String
  Dim Position As LongLong
  Dim Code As Long

  On Error GoTo Failed
  Text = PlatformCommandLine()
  Position = 1
  If (Left$(Text, 1) = """") Then
    Position = InStr(2, Text, """")
    If (Position = 0) Then
      'A name whose closing " is missing: nothing after it, the empty text as VB6's Command$ (T45 item 8).
      Command = ""
      Exit Function
    End If
    Position = (Position + 1)
  Else
    Do While (Position <= Len(Text))
      Code = AscW(Mid$(Text, Position, 1))
      If ((Code = 32) Or (Code = 9)) Then Exit Do
      Position = (Position + 1)
    Loop
  End If
  Do While (Position <= Len(Text))
    Code = AscW(Mid$(Text, Position, 1))
    If ((Code <> 32) And (Code <> 9)) Then Exit Do
    Position = (Position + 1)
  Loop
  Command = Mid$(Text, Position)
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

'Returns the RGB value of a color (VB6: RGB, measured 2026-12-16): Red + Green * 256 + Blue * 65536. Each is
'taken as an Integer parameter takes it (rounded half to even; outside Integer error 6, text that is no number
'13, Null 94); above 255 it counts as 255, below 0 is error 5.
Public Function RGB(ByVal Red As Integer, ByVal Green As Integer, ByVal Blue As Integer) As Long
  If ((Red < 0) Or (Green < 0) Or (Blue < 0)) Then Err.Raise 5
  If (Red > 255) Then Red = 255
  If (Green > 255) Then Green = 255
  If (Blue > 255) Then Blue = 255
  RGB = (CLng(Red) + (CLng(Green) * 256) + (CLng(Blue) * 65536))
End Function

'Returns the RGB value of one of QBasic's 16 colors (VB6: QBColor, measured 2026-12-16): 0 black, 1 blue, 2
'green, 3 cyan, 4 red, 5 magenta, 6 brown, 7 white (&HC0C0C0), 8 gray (&H808080), and 9 to 15 the bright forms
'of 1 to 7 (15 &HFFFFFF). Color is taken as an Integer parameter takes it; outside 0 to 15 is error 5.
Public Function QBColor(ByVal Color As Integer) As Long
  Select Case Color
    Case 0
      QBColor = &H0&
    Case 1
      QBColor = &H800000
    Case 2
      QBColor = &H8000&
    Case 3
      QBColor = &H808000
    Case 4
      QBColor = &H80&
    Case 5
      QBColor = &H800080
    Case 6
      QBColor = &H8080&
    Case 7
      QBColor = &HC0C0C0
    Case 8
      QBColor = &H808080
    Case 9
      QBColor = &HFF0000
    Case 10
      QBColor = &HFF00&
    Case 11
      QBColor = &HFFFF00
    Case 12
      QBColor = &HFF&
    Case 13
      QBColor = &HFF00FF
    Case 14
      QBColor = &HFFFF&
    Case 15
      QBColor = &HFFFFFF
    Case Else
      Err.Raise 5
  End Select
End Function
