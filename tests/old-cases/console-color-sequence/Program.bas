Option Explicit

'The library's ANSI color sequence (ConsoleStream's StreamColorSequence, which Platform writes to a terminal) is
'made in an array of codes since 0.0.225, so it cannot fail for want of memory. It must give the same sequence as
'the Strings it was made of before: each color pair of -1 (the terminal's own), QBasic's 0 to 15 and RGB values.
'Since 0.0.293 a -1 color is left out when the other color is known, so a program that sets only one color keeps
'the other one the terminal has; only when both are -1 does the sequence say "the terminal's own" (39;49).

'Returns the sequence as it was made before 0.0.225 (one part for each color), with a -1 color left out when the
'other is known (0.0.293).
Private Function Expected(ByVal Fore As Long, ByVal Back As Long) As String
  If ((Fore >= 0) And (Back < 0)) Then
    Expected = ChrW$(27) & "[" & Part(Fore, 30, 90, 38) & "m"
  ElseIf ((Fore < 0) And (Back >= 0)) Then
    Expected = ChrW$(27) & "[" & Part(Back, 40, 100, 48) & "m"
  Else
    Expected = ChrW$(27) & "[" & Part(Fore, 30, 90, 38) & ";" & Part(Back, 40, 100, 48) & "m"
  End If
End Function

'Returns the part of a sequence for one color, as before 0.0.225.
Private Function Part(ByVal Color As Long, ByVal Dark As Long, ByVal Bright As Long, ByVal Full As Long) As String
  Dim Index As Long

  If (Color < 0) Then
    Part = CStr(Dark + 9)
  ElseIf (Color >= &H1000000) Then
    Part = CStr(Full) & ";2;" & CStr(Color And &HFF&) & ";" & CStr((Color \ &H100&) And &HFF&) & ";" & CStr((Color \ &H10000) And &HFF&)
  Else
    Index = (((Color And 1) * 4) + (Color And 2) + ((Color And 4) \ 4))
    If ((Color And 8) <> 0) Then Part = CStr(Bright + Index) Else Part = CStr(Dark + Index)
  End If
End Function

'Returns the library's sequence as a String.
Private Function Made(ByVal Fore As Long, ByVal Back As Long) As String
  Dim Units(0 To 63) As Integer
  Dim Count As Long
  Dim Index As Long

  Count = StreamColorSequence(Fore, Back, Units)
  For Index = 0 To (Count - 1)
    Made = Made & ChrW$(Units(Index))
  Next Index
End Function

Sub Main()
  Dim Colors(0 To 25) As Long
  Dim Fore As Long
  Dim Back As Long
  Dim Checked As Long
  Dim Wrong As Long

  Console.Show
  For Fore = 0 To 16
    Colors(Fore) = (Fore - 1)
  Next Fore
  Colors(17) = &H1000000
  Colors(18) = (&H1000000 Or &HFFFFFF)
  Colors(19) = (&H1000000 Or RGB(255, 128, 0))
  Colors(20) = (&H1000000 Or RGB(9, 10, 99))
  Colors(21) = (&H1000000 Or RGB(100, 0, 255))
  Colors(22) = (&H1000000 Or RGB(1, 22, 200))
  Colors(23) = (&H1000000 Or RGB(0, 0, 1))
  Colors(24) = (&H1000000 Or RGB(10, 100, 199))
  Colors(25) = (&H1000000 Or RGB(254, 99, 9))
  For Fore = 0 To 25
    For Back = 0 To 25
      If (Made(Colors(Fore), Colors(Back)) <> Expected(Colors(Fore), Colors(Back))) Then
        Wrong = (Wrong + 1)
        If (Wrong < 5) Then Console.WriteLine "wrong: " & Mid$(Expected(Colors(Fore), Colors(Back)), 2) & " / " & Mid$(Made(Colors(Fore), Colors(Back)), 2)
      End If
      Checked = (Checked + 1)
    Next Back
  Next Fore
  Console.WriteLine "checked " & Checked & ", wrong " & Wrong
  Console.WriteLine "sample: " & Mid$(Made(Colors(5), Colors(19)), 2)
End Sub
