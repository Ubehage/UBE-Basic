Attribute VB_Name = "SysPrint"
' The system's printers, for the class Printer (vb6-lang/24-app-and-globals.md "Printer and Printers"): those of the print server CUPS (Ipp.bas). A
' printer's settings are a DEVMODEW, made and corrected from what the server says of it (PrintQueue.cls). A document becomes a PDF file (PdfDc.cls), which
' the server gets when it is finished.
Option Explicit

Private Const KEPT As Long = 8
Private mQueues(0 To KEPT - 1) As PrintQueue      ' the printers that were asked last
Private mNext As Long
Private mLock As LongLong

' ---------------------------------------------------------------- which printers there are

' The names of all of them; how many.
Public Function PrinterNames(List() As String) As Long
    Dim b As ByteList, r As IppReply, i As Long, n As Long
    IppStart b, &H4002                                     ' CUPS-Get-Printers
    IppText b, &H44, "requested-attributes", "printer-name"
    If IppAsk(b, "/", -1, 0, r) Then
        ReDim List(0 To r.Count)
        For i = 0 To r.Count - 1
            If r.Items(i).Name = "printer-name" Then List(n) = IppWord(r, i): n = n + 1
        Next
        If n > 0 Then ReDim Preserve List(0 To n - 1)
    End If
    PrinterNames = n
    IppFree r
    BytesFree b
End Function

' The name of the user's default printer, as other programs find it: the variables LPDEST and PRINTER, lpoptions, the server's. Without any of them the first
' one. "": there is no printer.
Public Function PrinterDefault() As String
    Dim names() As String, n As Long, i As Long, k As Long, s As String
    n = PrinterNames(names)
    If n = 0 Then Exit Function
    For i = 1 To 5
        Select Case i
        Case 1: s = SysEnvironment("LPDEST")
        Case 2: s = SysEnvironment("PRINTER")
        Case 3: s = LineOf(SysEnvironment("HOME") & "/.cups/lpoptions", "Default")
        Case 4: s = LineOf("/etc/cups/lpoptions", "Default")
        Case 5: s = ServerDefault()
        End Select
        ' (after the name: a blank and options, or a slash and the name of a set of them)
        s = Split(Split(s & " ", " ")(0) & "/", "/")(0)
        For k = 0 To n - 1
            If StrComp(names(k), s, vbTextCompare) = 0 Then PrinterDefault = names(k): Exit Function
        Next
    Next
    PrinterDefault = names(0)
End Function

Private Function ServerDefault() As String
    Dim b As ByteList, r As IppReply
    IppStart b, &H4001                                     ' CUPS-Get-Default
    IppText b, &H44, "requested-attributes", "printer-name"
    If IppAsk(b, "/", -1, 0, r) Then ServerDefault = IppWord(r, IppFind(r, "printer-name"))
    IppFree r
    BytesFree b
End Function

' The user's own settings for a printer (lpoptions).
Private Function OwnSettings(ByVal Name As String) As String
    Dim i As Long, file As String
    For i = 1 To 4
        file = IIf(i < 3, SysEnvironment("HOME") & "/.cups/lpoptions", "/etc/cups/lpoptions")
        OwnSettings = LineOf(file, IIf((i And 1) = 1, "Default ", "Dest ") & Name)
        If OwnSettings <> "" Then Exit Function
    Next
End Function

' What there is to know of a printer, not older than Oldest milliseconds. Nothing: it cannot be reached.
Private Function QueueOf(ByVal Name As String, ByVal Oldest As Long) As PrintQueue
    Dim q As PrintQueue, i As Long, at As Long
    at = -1
    SysLockEnter mLock
    For i = 0 To KEPT - 1
        If Not mQueues(i) Is Nothing Then If mQueues(i).Name = Name Then at = i: Set q = mQueues(i)
    Next
    SysLockLeave mLock
    If Not q Is Nothing Then If q.Age <= Oldest Then Set QueueOf = q: Exit Function
    Set q = New PrintQueue
    If Not q.Load(Name, OwnSettings(Name)) Then Exit Function
    SysLockEnter mLock
    If at < 0 Then at = mNext: mNext = (mNext + 1) Mod KEPT
    Set mQueues(at) = q
    SysLockLeave mLock
    Set QueueOf = q
End Function

' The names for its driver and its port: what kind of printer it is, and the address where the server finds it.
Public Sub PrinterWhere(ByVal Name As String, ByRef Driver As String, ByRef Port As String)
    Dim q As PrintQueue
    Set q = QueueOf(Name, 60000)
    If q Is Nothing Then Driver = "": Port = "" Else Driver = q.Model: Port = q.Uri
End Sub

' ---------------------------------------------------------------- settings

' The settings it has for the user (Merge: those in Settings, as the printer can do them). False when it cannot be reached.
Public Function PrinterSettings(ByVal Name As String, Settings() As Byte, ByVal Merge As Boolean) As Boolean
    Dim q As PrintQueue
    Set q = QueueOf(Name, IIf(Merge, 60000, 1000))
    If q Is Nothing Then Exit Function
    q.Settle Settings, Merge
    PrinterSettings = True
End Function

' One of its abilities (DC_...), a number; -1 when it does not say.
Public Function PrinterCan(ByVal Name As String, ByVal Port As String, ByVal What As Long) As Long
    Dim q As PrintQueue
    PrinterCan = -1
    Set q = QueueOf(Name, 60000)
    If Not q Is Nothing Then PrinterCan = q.Can(What)
End Function

' Value is in the list of the numbers it has for papers (DC_PAPERS, 2) or bins (DC_BINS, 6).
Public Function PrinterHas(ByVal Name As String, ByVal Port As String, ByVal What As Long, ByVal Value As Long) As Boolean
    Dim q As PrintQueue
    Set q = QueueOf(Name, 60000)
    If Not q Is Nothing Then PrinterHas = q.Has(What, Value)
End Function

' ---------------------------------------------------------------- the page

' A device context, 0 when that fails.
Public Function PageOpen(ByVal Name As String, Settings() As Byte) As LongLong
    Dim q As PrintQueue, d As PdfDc
    Set q = QueueOf(Name, 60000)
    If q Is Nothing Then Exit Function
    Set d = New PdfDc
    d.Setup q, Settings
    PageOpen = GdiHandle(d)
End Function

Private Function PageAt(ByVal Dc As LongLong) As PdfDc
    Set PageAt = ThingAt(Dc)
End Function

Public Sub PageReset(ByVal Dc As LongLong, Settings() As Byte)
    PageAt(Dc).Setup PageAt(Dc).Queue, Settings
End Sub

Public Sub PageClose(ByVal Dc As LongLong)
    Gdi.DeleteDC Dc
End Sub

' What: 8, 10 the size of what can be printed on, 88, 90 the dots in an inch, 110, 111 the size of the paper; in dots.
Public Function PageFact(ByVal Dc As LongLong, ByVal What As Long) As Long
    PageAt(Dc).Cap What, PageFact
End Function

' A document begins; False when it does not. The server is asked now whether it would take it, so that the program hears of it before it draws.
Public Function DocStart(ByVal Dc As LongLong, ByVal Title As String) As Boolean
    Title = Replace(Replace(Strings.Left$(Title, 80), vbCr, " "), vbLf, " ")
    If Not Ask(4, PageAt(Dc), Title) Then Exit Function    ' Validate-Job
    DocStart = PageAt(Dc).StartDoc(Title)
End Function

' Sends operation 2 (Print-Job, with the finished file) or 4 for the document of a page.
Private Function Ask(ByVal Operation As Long, ByVal D As PdfDc, ByVal Title As String) As Boolean
    Dim b As ByteList, r As IppReply, file As LongLong, size As LongLong
    file = -1
    If Operation = 2 Then file = D.File.Handle: size = D.File.Size
    IppStart b, Operation
    IppText b, &H45, "printer-uri", IppUri(D.Queue.Name)
    IppText b, &H42, "requesting-user-name", IppUser()
    IppText b, &H42, "job-name", Title
    IppText b, &H49, "document-format", "application/pdf"
    D.DescribeJob b
    If IppAsk(b, IppPath(D.Queue.Name), file, size, r) Then Ask = r.Status < 256
    IppFree r
    BytesFree b
End Function

Public Function SheetStart(ByVal Dc As LongLong) As Boolean
    SheetStart = PageAt(Dc).StartPage()
End Function

Public Function SheetEnd(ByVal Dc As LongLong) As Boolean
    SheetEnd = PageAt(Dc).EndPage()
End Function

Public Function DocEnd(ByVal Dc As LongLong) As Boolean
    Dim d As PdfDc
    Set d = PageAt(Dc)
    If d.EndDoc() Then DocEnd = Ask(2, d, d.Title)
    d.DropDoc
End Function

Public Sub DocKill(ByVal Dc As LongLong)
    PageAt(Dc).DropDoc
End Sub
