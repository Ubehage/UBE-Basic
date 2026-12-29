Attribute VB_Name = "DocMain"
' UserDocuments: their events in order, the viewport, going from one to another, menus, the file of their properties.
Option Explicit

Private Sub Gone(ByVal File As String)
    If Dir$(App.Path & "/" & File) <> "" Then Kill App.Path & "/" & File
End Sub

Sub Main()
    Dim w As Object, d As SecondDoc, t As ThirdDoc, n As Long
    Gone App.Title & ".txt": Gone "FirstDoc.vbd": Gone "SecondDoc.vbd": Gone "Other.vbd": Gone "ThirdDoc.vbd"
    ' ---- one is shown
    FirstDoc.Show
    Order "shown", "First Initialize, First InitProperties, First Resize, First Show"
    Set w = FirstDoc.Parent
    Check "Parent", TypeName(w) & " " & w.Caption, "DocumentFrame FirstDoc"
    Check "Forms", Forms.Count, 1
    Check "InitProperties", FirstDoc.Note, "new"
    Check "MinWidth", FirstDoc.MinWidth & " " & FirstDoc.MinHeight, "7200 6000"
    Check "document", FirstDoc.ScaleWidth & " " & FirstDoc.ScaleHeight, "7200 6000"
    Check "viewport", FirstDoc.ViewportLeft & " " & FirstDoc.ViewportTop & " " & FirstDoc.ViewportWidth & " " & FirstDoc.ViewportHeight, "0 0 4800 3600"
    Settle 2
    ' ---- scrolling
    FirstDoc.SetViewport 600, 300
    Order "SetViewport", "First Scroll"
    Check "there", FirstDoc.ViewportLeft & " " & FirstDoc.ViewportTop, "600 300"
    FirstDoc.SetViewport 99999, 99999
    Check "the end", FirstDoc.ViewportLeft + FirstDoc.ViewportWidth & " " & FirstDoc.ViewportTop + FirstDoc.ViewportHeight, "7200 6000"
    Order "SetViewport", "First Scroll"
    Settle 2
    FirstDoc.SetViewport 0, 0
    Order "back again", "First Scroll"
    ' ---- its window's size
    FirstDoc.Width = 7500: FirstDoc.Height = 6300
    Order "Width, Height", "First Resize, First Resize"
    Check "all of it", FirstDoc.ScaleWidth & " " & FirstDoc.ScaleHeight & " " & FirstDoc.ViewportWidth & " " & FirstDoc.ViewportHeight, "7500 6300 7500 6300"
    FirstDoc.Width = 4800: FirstDoc.Height = 3600
    Order "small again", "First Resize, First Resize"
    ' ---- to another one
    FirstDoc.Note = "kept": FirstDoc.Count = 5
    FirstDoc.Hyperlink.NavigateTo "SecondDoc"
    Order "NavigateTo", "Second Initialize, Second InitProperties, Second Resize, First WriteProperties, Second Resize, First Hide, Second Show"
    Check "title", w.Caption, "SecondDoc"
    Check "same window", SecondDoc.Parent Is w, True
    Check "file", Dir$(App.Path & "/FirstDoc.vbd"), "FirstDoc.vbd"
    Check "in pixels", SecondDoc.MinWidth & " " & SecondDoc.MinHeight, "160 100"
    Check "UserControl's Parent", SecondDoc.Gauge1.Where, "SecondDoc"
    Check "and property", SecondDoc.Gauge1.Value, 40
    Settle 3
    SecondDoc.Hyperlink.GoBack
    Order "GoBack", "Second Hide, First Show"
    Check "as it was", FirstDoc.Note & " " & FirstDoc.Count & " " & w.Caption, "kept 5 FirstDoc"
    FirstDoc.Hyperlink.GoForward
    Order "GoForward", "First Hide, Second Show"
    On Error Resume Next
    SecondDoc.Hyperlink.GoForward
    Check "no further", Err.Number, &H80004002
    On Error GoTo 0
    ' ---- one that is loaded and not shown comes into this window
    ThirdDoc.Mark = "loaded before"
    Order "loaded", "Third Initialize"
    Check "Forms", Forms.Count, 2
    SecondDoc.Gauge1.GoTo1 App.Path & "/ThirdDoc.vbd"
    Order "from a UserControl", "Second Hide, Third Show"
    Check "it came", ThirdDoc.Mark & " " & Forms.Count & " " & (ThirdDoc.Parent Is w), "loaded before 1 True"
    Settle 2
    ThirdDoc.Hyperlink.GoBack
    SecondDoc.Hyperlink.GoBack
    Order "back twice", "First Show"
    FirstDoc.Hyperlink.NavigateTo "seconddoc.vbd"
    Order "another way", "Third Terminate, First Hide, Second Show"
    Unload w
    Order "Unload Parent", "First Terminate, Second Hide, Second Terminate"
    Check "Forms", Forms.Count, 0
    ' ---- a new one, with what was saved
    Check "variables are new", FirstDoc.Count, 0
    Order "again", "First Initialize, First ReadProperties, First Resize"
    Check "saved", FirstDoc.Note, "kept"
    FirstDoc.Show
    Order "shown", "First Show"
    ' ---- another one of the same kind, about another file
    FileCopy App.Path & "/FirstDoc.vbd", App.Path & "/Other.vbd"
    Set w = FirstDoc.Parent
    FirstDoc.Hyperlink.NavigateTo App.Path & "/Other.vbd"
    Order "Other.vbd", "First Initialize, First ReadProperties, First Resize, First Hide, First Show"
    Check "title", w.Caption, "Other"
    On Error Resume Next
    Unload FirstDoc
    Check "Unload of a document", Err.Number, 361
    On Error GoTo 0
    Unload w
    Order "closed", "First Terminate, First Hide, First Terminate"
    ' ---- two windows with New, and one that is modal
    Set d = New SecondDoc
    d.Show
    Set t = New ThirdDoc
    t.Mark = "New"
    t.Show
    Order "New", "Second Initialize, Second InitProperties, Second Resize, Third Initialize, Second Show, Third Show"
    Check "Forms", Forms.Count, 2
    Check "scroll bars", t.ScrollBars & " " & d.ScrollBars, "0 3"
    Settle 2
    Unload t.Parent
    Order "closed, but held", ""
    On Error Resume Next
    t.Show
    n = Err.Number
    On Error GoTo 0
    Check "Show then", n, 364
    Set t = Nothing
    Order "let go", "Third Terminate"
    Unload d.Parent
    Set d = Nothing
    Order "the other", "Second Hide, Second Terminate"
    Finish
    ' ---- by hand (Docs hand)
    If Trim$(Command$) = "" Then Exit Sub
    Quiet = True
    FirstDoc.Show
End Sub
