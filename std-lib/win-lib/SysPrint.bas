Attribute VB_Name = "SysPrint"
' The system's printers, for the class Printer (vb6-lang/24-app-and-globals.md "Printer and Printers"). A printer's settings are a
' DEVMODEW, which its driver makes and corrects.
Option Explicit

Private Declare Function OpenPrinterW Lib "winspool.drv" (ByVal pPrinterName As LongPtr, ByRef phPrinter As LongPtr, ByVal pDefault As LongPtr) As Long
Private Declare Function ClosePrinter Lib "winspool.drv" (ByVal hPrinter As LongPtr) As Long
Private Declare Function DocumentPropertiesW Lib "winspool.drv" (ByVal hWnd As LongPtr, ByVal hPrinter As LongPtr, ByVal pDeviceName As LongPtr, _
    ByVal pDevModeOutput As LongPtr, ByVal pDevModeInput As LongPtr, ByVal fMode As Long) As Long
Private Declare Function DeviceCapabilitiesW Lib "winspool.drv" (ByVal pDevice As LongPtr, ByVal pPort As LongPtr, ByVal fwCapability As Integer, _
    ByVal pOutput As LongPtr, ByVal pDevMode As LongPtr) As Long
Private Declare Function EnumPrintersW Lib "winspool.drv" (ByVal Flags As Long, ByVal pName As LongPtr, ByVal Level As Long, ByVal pPrinterEnum As LongPtr, _
    ByVal cbBuf As Long, ByRef pcbNeeded As Long, ByRef pcReturned As Long) As Long
Private Declare Function GetDefaultPrinterW Lib "winspool.drv" (ByVal pszBuffer As LongPtr, ByRef pcchBuffer As Long) As Long
Private Declare Function GetProfileStringW Lib "kernel32" (ByVal lpAppName As LongPtr, ByVal lpKeyName As LongPtr, ByVal lpDefault As LongPtr, _
    ByVal lpReturnedString As LongPtr, ByVal nSize As Long) As Long
Private Declare Function CreateDCW Lib "gdi32" (ByVal pwszDriver As LongPtr, ByVal pwszDevice As LongPtr, ByVal pszPort As LongPtr, ByVal pdm As LongPtr) As LongPtr
Private Declare Function ResetDCW Lib "gdi32" (ByVal hDC As LongPtr, ByVal lpdm As LongPtr) As LongPtr
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As LongPtr) As Long
Private Declare Function StartDocW Lib "gdi32" (ByVal hDC As LongPtr, ByVal lpdi As LongPtr) As Long
Private Declare Function StartPage Lib "gdi32" (ByVal hDC As LongPtr) As Long
Private Declare Function EndPage Lib "gdi32" (ByVal hDC As LongPtr) As Long
Private Declare Function EndDoc Lib "gdi32" (ByVal hDC As LongPtr) As Long
Private Declare Function AbortDoc Lib "gdi32" (ByVal hDC As LongPtr) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long

' ---------------------------------------------------------------- which printers there are

' The name of the user's printer, "" when there is none.
Public Function PrinterDefault() As String
    Dim s(0 To 511) As Integer, n As Long
    n = 512
    If GetDefaultPrinterW(VarPtr(s(0)), n) <> 0 Then PrinterDefault = TextAt(VarPtr(s(0)))
End Function

' The names of all of them; how many.
Public Function PrinterNames(List() As String) As Long
    Dim b() As Byte, need As Long, n As Long, i As Long
    EnumPrintersW 6, 0, 4, 0, 0, need, n                                     ' PRINTER_ENUM_LOCAL, PRINTER_ENUM_CONNECTIONS; PRINTER_INFO_4W
    Do While need > 0
        ReDim b(0 To need - 1)
        If EnumPrintersW(6, 0, 4, VarPtr(b(0)), need, need, n) <> 0 Then Exit Do
        If UBound(b) + 1 >= need Then Exit Function
    Loop
    If n = 0 Then Exit Function
    ReDim List(0 To n - 1)
    For i = 0 To n - 1: List(i) = TextAt(MemLongLong(VarPtr(b(0)) + i * 24)): Next
    PrinterNames = n
End Function

' The names that programs use for its driver and its port, as Windows has them for programs.
Public Sub PrinterWhere(ByVal Name As String, ByRef Driver As String, ByRef Port As String)
    Dim s(0 To 511) As Integer, t As String, i As Long
    GetProfileStringW StrPtr("devices"), StrPtr(Name), StrPtr(""), VarPtr(s(0)), 512
    t = TextAt(VarPtr(s(0)))
    i = InStr(t, ",")
    If i = 0 Then Driver = "winspool": Port = "": Exit Sub
    Driver = Strings.Left$(t, i - 1)
    Port = Strings.Mid$(t, i + 1)
    i = InStr(Port, ",")
    If i > 0 Then Port = Strings.Left$(Port, i - 1)
End Sub

Private Function TextAt(ByVal P As LongLong) As String
    Dim n As LongLong, s As LongLong
    If P = 0 Then Exit Function
    Do While MemInteger(P + n * 2) <> 0: n = n + 1: Loop
    If n = 0 Then Exit Function
    s = StrAlloc(n * 2)
    MemCopy s, P, n * 2
    TextAt = StrTake(s)
End Function

' ---------------------------------------------------------------- settings

' The settings it has for the user (Merge: those in Settings, as the driver can do them). False when it cannot be reached.
Public Function PrinterSettings(ByVal Name As String, Settings() As Byte, ByVal Merge As Boolean) As Boolean
    Dim h As LongPtr, n As Long, b() As Byte, given As LongLong, how As Long
    If OpenPrinterW(StrPtr(Name), h, 0) = 0 Then Exit Function
    n = DocumentPropertiesW(0, h, StrPtr(Name), 0, 0, 0)
    If n > 0 Then
        ReDim b(0 To n - 1)
        how = 2                                                              ' DM_OUT_BUFFER, DM_IN_BUFFER
        If Merge Then how = 10: given = VarPtr(Settings(0))
        If DocumentPropertiesW(0, h, StrPtr(Name), VarPtr(b(0)), given, how) >= 0 Then
            Settings = b
            PrinterSettings = True
        End If
    End If
    ClosePrinter h
End Function

' One of its abilities (DC_...), a number; -1 when it does not say.
Public Function PrinterCan(ByVal Name As String, ByVal Port As String, ByVal What As Long) As Long
    PrinterCan = DeviceCapabilitiesW(StrPtr(Name), StrPtr(Port), What, 0, 0)
End Function

' Value is in the list of the numbers it has for papers (DC_PAPERS, 2) or bins (DC_BINS, 6).
Public Function PrinterHas(ByVal Name As String, ByVal Port As String, ByVal What As Long, ByVal Value As Long) As Boolean
    Dim v() As Integer, n As Long, i As Long
    n = PrinterCan(Name, Port, What)
    If n <= 0 Then Exit Function
    ReDim v(0 To n - 1)
    n = DeviceCapabilitiesW(StrPtr(Name), StrPtr(Port), What, VarPtr(v(0)), 0)
    For i = 0 To n - 1
        If (v(i) And 65535) = Value Then PrinterHas = True: Exit Function
    Next
End Function

' ---------------------------------------------------------------- the page

' A device context, 0 when that fails.
Public Function PageOpen(ByVal Name As String, Settings() As Byte) As LongLong
    PageOpen = CreateDCW(StrPtr("WINSPOOL"), StrPtr(Name), 0, VarPtr(Settings(0)))
End Function

Public Sub PageReset(ByVal Dc As LongLong, Settings() As Byte)
    ResetDCW Dc, VarPtr(Settings(0))
End Sub

Public Sub PageClose(ByVal Dc As LongLong)
    DeleteDC Dc
End Sub

' What: 8, 10 the size of what can be printed on, 88, 90 the dots in an inch, 110, 111 the size of the paper; in dots.
Public Function PageFact(ByVal Dc As LongLong, ByVal What As Long) As Long
    PageFact = GetDeviceCaps(Dc, What)
End Function

' A document, and a page of it, begins; False when it does not.
Public Function DocStart(ByVal Dc As LongLong, ByVal Title As String) As Boolean
    Dim d(0 To 4) As LongLong                                                ' DOCINFOW
    d(0) = 40: d(1) = StrPtr(Title)
    DocStart = StartDocW(Dc, VarPtr(d(0))) > 0
End Function

Public Function SheetStart(ByVal Dc As LongLong) As Boolean
    SheetStart = StartPage(Dc) > 0
End Function

Public Function SheetEnd(ByVal Dc As LongLong) As Boolean
    SheetEnd = EndPage(Dc) > 0
End Function

Public Function DocEnd(ByVal Dc As LongLong) As Boolean
    DocEnd = EndDoc(Dc) > 0
End Function

Public Sub DocKill(ByVal Dc As LongLong)
    AbortDoc Dc
End Sub
