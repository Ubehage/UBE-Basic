Attribute VB_Name = "FormsMain"
' A form in a program that has nothing else of COM: with TAP it gets a control of another library (TAP = 2: whose name is known only when it runs),
' else its text box shows the records of a class.
Option Explicit
Private mGood As Long, mWrong As Long

Private Sub Check(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    If Found = Expected Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & What & ": " & Found & ", not " & Expected
End Sub

#If TAP Then
Private Function NoSuch() As Long
    On Error Resume Next
    Pair.Controls.Add "VB.NoSuch", "Other1"
    NoSuch = Err.Number
End Function

Private Function NewTap() As Control
#If TAP = 2 Then
    Set NewTap = Pair.Controls.Add(Join(Array("UbeGive", "Tap"), "."), "Tap1")
#Else
    Set NewTap = Pair.Controls.Add("UbeGive.Tap", "Tap1")
#End If
End Function
#End If

Sub Main()
    Console.Show
#If TAP Then
    Dim c As Control
    Check "no such control", CStr(NoSuch()), "711"
    Set c = NewTap()
    c.Move 120, 600, 3000, 240
    c.Visible = True
    Check "its type", TypeName(c), "Tap"
    Check "its width", CStr(c.Width), "3000"
    c.Tag = "seen"
    Check "what it sees", CallByName(c, "Around", VbGet), "Tap1 120 seen Data sources of another program 6000 3"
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
