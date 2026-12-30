Option Console
' The Licenses collection in a program that has nothing else of COM.
Option Explicit
Private mGood As Long, mWrong As Long

Private Sub Check(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    If Found = Expected Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & What & ": " & Found & ", not " & Expected
End Sub

Private Function Added(ByVal ProgID As String) As Long
    On Error Resume Next
    Licenses.Add ProgID
    Added = Err.Number
End Function

Sub Main()
    Console.Show
    Check "empty", CStr(Licenses.Count), "0"
    Check "no such class", CStr(Added("No.Such")), "711"
#If Linux Then
    Check "a class of Windows", CStr(Added("Scripting.Dictionary")), "711"
#Else
    Check "a class without a key", CStr(Added("Scripting.Dictionary")), "734"
#End If
    Check "still empty", CStr(Licenses.Count), "0"
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub
