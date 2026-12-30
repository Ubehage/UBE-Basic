Attribute VB_Name = "Manifests"
' The dialog Look and Manifest without its window (ide/ManifestPlan.cls): which lines of a project a choice writes, changes and takes away.
Option Explicit

Private mGood As Long, mWrong As Long

Private Sub Same(ByVal What As String, ByVal Found As String, ByVal Expected As String)
    If Found = Expected Then mGood = mGood + 1: Exit Sub
    mWrong = mWrong + 1
    Console.WriteLine "WRONG " & What & ": " & Replace(Found, vbLf, "/") & " | expected " & Replace(Expected, vbLf, "/")
End Sub

Private Sub WriteFile(ByVal Path As String, ByVal Text As String)
    Dim f As Integer
    f = FreeFile
    Open Path For Output As #f
    Print #f, Replace(Text, "/", vbCrLf)
    Close #f
End Sub

' The project with the lines Lines (a "/" between them), as .ube or .vbp.
Private Function ProjectOf(ByVal Lines As String, Optional ByVal Ending As String = "ube") As ProjectDoc
    Dim missing As String, path As String, d As ProjectDoc
    path = CurDir$ & PathSeparator() & "manifest-test." & Ending
    WriteFile path, Lines
    Set d = New ProjectDoc
    Same "load", d.Load(path, missing), ""
    Kill path
    Set ProjectOf = d
End Function

' The project of Lines after the choices Choices ("Key=index,Key=index"): its file with "/" between the lines.
Private Function After(ByVal Lines As String, ByVal Choices As String, Optional ByVal Ending As String = "ube") As String
    Dim d As ProjectDoc, p As ManifestPlan, c As Variant, w() As String
    Set d = ProjectOf(Lines, Ending)
    Set p = New ManifestPlan
    p.Take d
    For Each c In Split(Choices, ",")
        w = Split(c, "=", 2)
        If w(0) = "file" Then p.Value("Manifest") = w(1) Else p.Choice(w(0)) = CLng(w(1))
    Next
    Same "changed " & Lines & " " & Choices, CStr(p.PutInto(d)), CStr(d.Dirty)
    After = Replace(Replace(d.FileText(), vbCrLf, vbLf), vbLf, "/")
    Do While Right$(After, 1) = "/"
        After = Left$(After, Len(After) - 1)
    Loop
End Function

Private Sub Check(ByVal Lines As String, ByVal Choices As String, ByVal Expected As String, Optional ByVal Ending As String = "ube")
    Same Lines & " with " & Choices, After(Lines, Choices, Ending), Expected
End Sub

Private Function NoticeOf(ByVal Lines As String) As String
    Dim p As ManifestPlan
    Set p = New ManifestPlan
    p.Take ProjectOf(Lines)
    NoticeOf = p.Notice()
End Function

Public Sub Main()
    Dim p As ManifestPlan, q As ManifestPlan, c() As String
    Console.Show
    ' nothing chosen, nothing changed
    Check "Type=Exe/VisualStyles=1/ExecutionLevel=asInvoker/DpiAwareness=unaware", "", "Type=Exe/VisualStyles=1/ExecutionLevel=asInvoker/DpiAwareness=unaware"
    ' the look
    Check "Type=Exe", "VisualStyles=1", "Type=Exe/VisualStyles=0"
    Check "Type=Exe/VisualStyles=0", "VisualStyles=0", "Type=Exe"
    Check "Type=Exe/VisualStyles=1", "VisualStyles=1", "Type=Exe/VisualStyles=0"
    Check "Type=Exe/VisualStyles=1", "VisualStyles=1,VisualStyles=0", "Type=Exe/VisualStyles=1"
    Check "Type=OleDll", "VisualStyles=1", "Type=OleDll/VisualStyles=1"
    Check "Type=OleDll/VisualStyles=1", "VisualStyles=0", "Type=OleDll"
    Check "Type=Control", "VisualStyles=2", "Type=Control/VisualStyles=0"
    ' Yes and No as the compiler takes them
    Check "Type=Exe/VisualStyles=Yes", "VisualStyles=0", "Type=Exe/VisualStyles=Yes"
    Check "Type=Exe/VisualStyles=No", "VisualStyles=1", "Type=Exe/VisualStyles=No"
    Check "Type=Exe/VisualStyles=No/LongPathAware=True", "VisualStyles=0,LongPathAware=0", "Type=Exe"
    ' rights and screens; the first choice has no line
    Check "Type=Exe", "ExecutionLevel=2,DpiAwareness=3", "Type=Exe/ExecutionLevel=requireAdministrator/DpiAwareness=perMonitorV2"
    Check "Type=Exe/ExecutionLevel=REQUIREADMINISTRATOR", "ExecutionLevel=1", "Type=Exe/ExecutionLevel=highestAvailable"
    Check "Type=Exe/ExecutionLevel=requireAdministrator/DpiAwareness=unaware", "ExecutionLevel=0,DpiAwareness=0", "Type=Exe"
    Check "Type=Exe/DpiAwareness=system", "DpiAwareness=0", "Type=Exe/DpiAwareness=system"
    Check "Type=Exe", "DpiAwareness=1", "Type=Exe/DpiAwareness=unaware"
    Check "Type=Exe/ExecutionLevel=other", "", "Type=Exe/ExecutionLevel=other"
    Check "Type=Exe/ExecutionLevel=other", "ExecutionLevel=0,ExecutionLevel=3", "Type=Exe/ExecutionLevel=other"
    ' the rare ones
    Check "Type=Exe/GdiScaling=0", "HeapType=1,LongPathAware=1,GdiScaling=1", "Type=Exe/GdiScaling=1/HeapType=SegmentHeap/LongPathAware=1"
    Check "Type=Exe/HeapType=segmentheap/UIAccess=1", "HeapType=0,UIAccess=0", "Type=Exe"
    ' a manifest of one's own
    Check "Type=Exe", "Manifest=1", "Type=Exe/Manifest=""none"""
    Check "Type=Exe", "Manifest=2,file=my\a=b.manifest", "Type=Exe/Manifest=""my\a=b.manifest"""
    Check "Type=Exe/Manifest=""x.xml""", "Manifest=0", "Type=Exe"
    Check "Type=Exe/Manifest=x.xml", "Manifest=1,Manifest=2", "Type=Exe/Manifest=x.xml"
    ' in a .vbp the lines stand in the section [UBE]
    Check "Type=Exe/Name=""A""", "VisualStyles=1,ExecutionLevel=2", "Type=Exe/Name=""A""/[UBE]/VisualStyles=0/ExecutionLevel=requireAdministrator", "vbp"
    ' a copy goes its own way
    Set p = New ManifestPlan
    p.Take ProjectOf("Type=Exe/ExecutionLevel=requireAdministrator")
    Set q = p.Copy()
    q.Choice("ExecutionLevel") = 0
    Same "copy", p.Choice("ExecutionLevel") & " " & q.Choice("ExecutionLevel"), "2 0"
    c = p.Choices("ExecutionLevel")
    Same "choices", CStr(UBound(c)), "2"
    Same "code pages", CStr(p.IsCodePage("da-DK")) & p.IsCodePage("UTF-8") & p.IsCodePage("a b"), "TrueTrueFalse"
    ' what it says
    Same "no file", NoticeOf("Type=Exe/Manifest=nowhere.xml"), "The file nowhere.xml was not found."
    WriteFile "manifest-test.xml", "Microsoft.Windows.Common-Controls"
    Same "modern", Left$(NoticeOf("Type=Exe/Manifest=manifest-test.xml"), 45), "The file is used as it is. It asks for the mo"
    WriteFile "manifest-test.xml", "nothing"
    Same "classic", Left$(NoticeOf("Type=Exe/Manifest=manifest-test.xml"), 45), "The file is used as it is. It does not ask fo"
    Kill "manifest-test.xml"
    Same "DLL", Left$(NoticeOf("Type=OleDll"), 12), "A DLL or OCX"
    Same "bare", Left$(NoticeOf("Type=Exe/Bare=Yes"), 37), "A program without an operating system"
    Same "none", Left$(NoticeOf("Type=Exe/Manifest=none"), 18), "Without a manifest"
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub
