Attribute VB_Name = "PlainMain"
' Data binding in a program that has nothing else of COM: a class shows the records of another; with BOXES a text box does too.
Option Explicit
Private mGood As Long, mWrong As Long

Private Sub Check(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    If Found = Expected Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & What & ": " & Found & ", not " & Expected
End Sub

Sub Main()
    Dim m As New Men, p As New Person, L As New BindingCollection
    Console.Show
    Set L.DataSource = m
    L.DataMember = "All"
    L.Add p, "Name", "Name", , "k"
    Check "the first record", p.Name, "Adam"
    m.GoTo1 2
    Check "the second", p.Name, "Bob"
    p.Name = "Bill"
    Check "a change goes into the record", CStr(m.Row.Fields("Name").Value), "Bill"
    L.UpdateControls
    Check "and stays", p.Name, "Bill"
    m.GoTo1 1
    Check "the first again", p.Name, "Adam"
    m.GoTo1 2
    L.Remove "k"
    Check "none left", CStr(L.Count), "0"
    m.GoTo1 1
    Check "it hears no more", p.Name, "Bill"
#If BOXES Then
    Pair.Free1.DataField = "Name": Pair.Free1.DataMember = "All"
    Set Pair.Free1.DataSource = m
    Check "a text box", Pair.Free1.Text, "Adam"
    m.GoTo1 2
    Check "its second record", Pair.Free1.Text, "Bill"
    Pair.Free1.Text = "Bo"
    Check "written", CStr(m.Row.Fields("Name").Value), "Bo"
    Unload Pair
#End If
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub
