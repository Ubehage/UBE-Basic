VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DocTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

' Documents inside an ActiveX DLL or EXE.
Public Function Run() As String
    Dim w As Object
    If Dir$(App.Path & "/" & App.Title & ".txt") <> "" Then Kill App.Path & "/" & App.Title & ".txt"
    If Dir$(App.Path & "/FirstDoc.vbd") <> "" Then Kill App.Path & "/FirstDoc.vbd"
    ThirdDoc.Mark = "inside " & App.EXEName
    ThirdDoc.EndSoon
    ThirdDoc.Show vbModal
    Order "modal", "Third Initialize, Third Show, the time is up, Third Terminate"
    FirstDoc.Show
    Set w = FirstDoc.Parent
    FirstDoc.Note = "from a component"
    Order "shown", "First Initialize, First InitProperties, First Resize, First Show"
    FirstDoc.Hyperlink.NavigateTo "SecondDoc"
    Settle 2
    Check "there", w.Caption & " " & SecondDoc.Gauge1.Value, "SecondDoc 40"
    SecondDoc.Hyperlink.GoBack
    Settle
    Check "and back", w.Caption & " " & FirstDoc.Note, "FirstDoc from a component"
    Unload w
    Check "saved", Dir$(App.Path & "/FirstDoc.vbd"), "FirstDoc.vbd"
    Finish
    Run = "done"
End Function
