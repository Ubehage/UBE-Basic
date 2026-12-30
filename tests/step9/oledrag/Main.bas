Attribute VB_Name = "Tests"
' OLE drag and drop between two programs: this one drags, a second one (this program or one that another compiler made) is the target, and
' a third copy of this one moves the mouse. See README.md.
Option Explicit
#If Win64 Then
Private Declare Function ClientToScreen Lib "user32" (ByVal hwnd As LongPtr, lpPoint As Any) As Long
Private Declare Function RegisterClipboardFormatA Lib "user32" (ByVal s As String) As Long
#Else
Private Declare Function ClientToScreen Lib "user32" (ByVal hwnd As Long, lpPoint As Any) As Long
Private Declare Function RegisterClipboardFormatA Lib "user32" (ByVal s As String) As Long
#End If
Private Kind As Long, TX As Long, TY As Long

Public Sub Special(ByVal n As Long)
End Sub

Private Function Own() As Integer
    Dim n As Long
    n = RegisterClipboardFormatA("UBE test")
    If n > 32767 Then n = n - 65536
    Own = n
End Function

' ---------------------------------------------------------------- the source

Public Sub Fill(ByVal D As DataObject, E As Long)
    Dim b(0 To 4) As Byte
    b(0) = 1: b(1) = 0: b(2) = 200: b(3) = 3: b(4) = 4
    E = 3
    Select Case Kind
    Case 1: D.SetData "Gr" & ChrW$(252) & "n, " & ChrW$(1046) & ChrW$(8364), vbCFText
    Case 2: D.SetData "{\rtf1 bold}", vbCFRTF: D.SetData "bold", vbCFText
    Case 3: D.SetData LoadPicture("U:\rgb24.bmp"), vbCFDIB
    Case 4: D.SetData LoadPicture("U:\rgb24.bmp"), vbCFBitmap
    Case 5: D.SetData LoadPicture("U:\shape.wmf"), vbCFMetafile
    Case 6: D.SetData LoadPicture("U:\shape.emf"), vbCFEMetafile
    Case 7: D.SetData , vbCFFiles: D.Files.Add "C:\ubetest\rgb24.bmp": D.Files.Add "C:\a b\c" & ChrW$(1046) & ".txt"
    Case 8: D.SetData b, Own()
    Case 9: D.SetData , vbCFText
    Case 10: D.SetData , vbCFFiles
    Case 11: D.SetData LoadPicture("U:\clear.gif")
    Case 12: D.SetData LoadPicture("U:\soft.png")
    Case 13: D.SetData , vbCFDIB
    End Select
End Sub

Private Sub Go1(ByVal Name As String, ByVal FromX As Long, ByVal FromY As Long, ByVal ToX As Long, ByVal ToY As Long)
    Dim n As Integer, s As String
    Prepare FromX & " " & FromY & ",d,w2," & FromX + 8 & " " & FromY + 2 & "," & TX + ToX & " " & TY + ToY & "," & TX + ToX + 2 & " " & TY + ToY + 1 & ",w3,s,u"
    Finish Name
    Pump 300
    If Dir$("C:\ubetest\got.txt") = "" Then Note "   nothing came": Exit Sub
    n = FreeFile
    Open "C:\ubetest\got.txt" For Input As #n
    Do While Not EOF(n)
        Line Input #n, s
        Note "   " & s
    Loop
    Close #n
    Kill "C:\ubetest\got.txt"
End Sub

Private Sub Against(ByVal Program As String)
    Dim n As Integer, p(0 To 1) As Long, t As Single, i As Long
    Note "---- to " & Mid$(Program, InStrRev(Program, "\") + 1)
    Shell Program & " target", vbNormalNoFocus
    t = Timer
    Do While Dir$("C:\ubetest\ready.txt") = "" And Timer - t < 10: Pump 100: Loop
    Pump 300
    n = FreeFile
    Open "C:\ubetest\ready.txt" For Input As #n
    Input #n, TX, TY
    Close #n
    ClientToScreen Source.hwnd, p(0)
    TX = TX - p(0): TY = TY - p(1)
    For i = 1 To 13
        Kind = i
        Go1 Choose(i, "text", "RTF", "DIB", "bitmap", "metafile", "enhanced metafile", "files", "bytes", "promised text", "promised files", "clear GIF", "clear PNG", "promised PNG"), 30, 20, 30, 20
    Next
    Source.Txt.Text = "some text": Source.Txt.SelStart = 0: Source.Txt.SelLength = 5
    Source.Txt.SetFocus
    Taken
    Go1 "text box to text box", 20, 58, 24, 58
    Note "   Source.Txt [" & Source.Txt.Text & "]"
    Set Source.Pic.Picture = LoadPicture("U:\rgb24.bmp")
    Taken
    Go1 "picture box to picture box", 30, 95, 30, 95
    Note "   Source.Pic has " & Source.Pic.Picture.Type
    n = FreeFile
    Open "C:\ubetest\stop.txt" For Output As #n
    Close #n
    t = Timer
    Do While Dir$("C:\ubetest\stop.txt") <> "" And Timer - t < 10: Pump 100: Loop
End Sub

' ---------------------------------------------------------------- the target

Public Sub Told1(ByVal s As String)
    Dim n As Integer
    n = FreeFile
    Open "C:\ubetest\got.txt" For Append As #n
    Print #n, s
    Close #n
End Sub

' A picture: what it is, and some of its pixels.
Public Function Looks(ByVal P As StdPicture) As String
    Dim i As Long
    Looks = "Type " & P.Type & ", " & P.Width & " x " & P.Height
    If P.Type = 0 Then Exit Function
    Target.Pic.BackColor = &HC0C0C0
    Target.Pic.Cls
    Target.Pic.PaintPicture P, 0, 0
    For i = 0 To 7
        Looks = Looks & " " & Hex$(Target.Pic.Point((i * 5 + 2) * 15, (i * 4 + 2) * 15))
    Next
End Function

Public Sub Tell(ByVal D As DataObject)
    Dim f As Variant, v As Variant, b() As Byte, i As Long, s As String
    On Error Resume Next
    For Each f In Array(1, 2, 3, 8, 14, 15, -16639)
        If D.GetFormat(f) Then s = s & " " & f
    Next
    If D.GetFormat(Own()) Then s = s & " own"
    Told1 "has" & s
    If D.GetFormat(1) Then Told1 "text " & Quote(D.GetData(1))
    If D.GetFormat(-16639) Then Told1 "RTF " & Quote(D.GetData(-16639))
    For Each f In Array(2, 8, 3, 14)
        Err.Clear
        If D.GetFormat(f) Then
            s = ""
            s = Looks(D.GetData(f))
            If Err.Number <> 0 Then s = "error " & Err.Number & " " & Err.Description
            Told1 "picture " & f & ": " & s
        End If
    Next
    If D.GetFormat(15) Then
        Told1 D.Files.Count & " files"
        For Each v In D.Files: Told1 Quote(v): Next
    End If
    If D.GetFormat(Own()) Then
        b = D.GetData(Own())
        s = ""
        For i = LBound(b) To LBound(b) + 4: s = s & " " & b(i): Next
        Told1 "bytes" & s
    End If
End Sub

Private Sub BeTarget()
    Dim n As Integer, p(0 To 1) As Long
    Target.Show
    Pump 300
    ClientToScreen Target.hwnd, p(0)
    n = FreeFile
    Open "C:\ubetest\ready.tmp" For Output As #n
    Write #n, p(0), p(1)
    Close #n
    Name "C:\ubetest\ready.tmp" As "C:\ubetest\ready.txt"
    Do While Dir$("C:\ubetest\stop.txt") = "": Pump 50: Loop
    Unload Target
    Kill "C:\ubetest\ready.txt"
    Kill "C:\ubetest\stop.txt"
End Sub

Sub Main()
    Dim v As Variant
    On Error Resume Next
    If Command$ = "drive" Then
        Load FKeep
        Drive
        Unload FKeep
        Exit Sub
    ElseIf Command$ = "target" Then
        BeTarget
        Exit Sub
    End If
    For Each v In Array("steps", "ready", "stop", "got"): Kill "C:\ubetest\" & v & ".txt": Next
    OpenReport
    Load FKeep
    Set Where = Source
    Source.Show
    Pump 300
    Shell App.Path & "\" & App.EXEName & ".exe drive", vbNormalNoFocus
    Against App.Path & "\" & App.EXEName & ".exe"
    For Each v In Array("U:\VOle2.exe", "U:\BOle2.exe")
        If Dir$(v) <> "" And LCase$(Mid$(v, 4)) <> LCase$(App.EXEName & ".exe") Then Against v
    Next
    Prepare "end"
    Unload Source
    CloseReport
    Unload FKeep
End Sub
