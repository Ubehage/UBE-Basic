Attribute VB_Name = "FormsMain"
' A form in a program that has nothing else of COM: with TAP it gets a control of another library, else its text box shows the records of a class.
Option Explicit
Private mGood As Long, mWrong As Long

Private Sub Check(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    If Found = Expected Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & What & ": " & Found & ", not " & Expected
End Sub

Private Function Added(ByVal ProgID As String) As Long
    On Error Resume Next
    Pair.Controls.Add ProgID, "Other1"
    Added = Err.Number
End Function

Sub Main()
    Console.Show
#If TAP Then
    Dim c As Control
    Check "no such control", CStr(Added("No.Such")), "711"
    Set c = Pair.Controls.Add("UbeGive.Tap", "Tap1")
    c.Move 120, 600, 3000, 240
    c.Visible = True
    Check "its type", TypeName(c), "Tap"
    Check "its width", CStr(c.Width), "3000"
    Check "how many", CStr(Pair.Controls.Count), "3"
    Set c = Nothing
    Pair.Controls.Remove "Tap1"
    Check "without it", CStr(Pair.Controls.Count), "2"
#Else
    Dim m As New Men
    Pair.Free1.DataField = "Name": Pair.Free1.DataMember = "All"
    Set Pair.Free1.DataSource = m
    Check "a text box", Pair.Free1.Text, "Adam"
    m.GoTo1 2
    Check "its second record", Pair.Free1.Text, "Bob"
    Pair.Free1.Text = "Bo"
    Check "written", CStr(m.Row.Fields("Name").Value), "Bo"
    m.GoTo1 1
    Check "the first again", Pair.Free1.Text, "Adam"
#End If
    Unload Pair
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub
