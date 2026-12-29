Attribute VB_Name = "Letters"
' Texts and lists in a .frx: in the code page of the PC, and in UTF-8 where that has not the letters. It shows a form's values, so it needs a screen.
Option Explicit

Private mGood As Long, mWrong As Long

Private Sub Same(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    If Found = Expected Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & What & ": " & Found
End Sub

Sub Main()
    Console.Show
    Load FLetters
    Same "code page", FLetters.List1.List(0), "Gr" & ChrW$(248) & "d"
    Same "UTF-8", FLetters.List1.List(1), ChrW$(937) & "mega"
    Same "beyond 65535", FLetters.List1.List(2), ChrW$(&HD83D) & ChrW$(&HDE00) & "!"
    Same "plain", FLetters.List1.List(3), "plain"
    Same "not UTF-8", FLetters.List1.List(4), ChrW$(195) & "("
    Same "lines", FLetters.Text1.Text, ChrW$(321) & ChrW$(243) & "d" & ChrW$(378) & vbCrLf & ChrW$(8364)
    Unload FLetters
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub
