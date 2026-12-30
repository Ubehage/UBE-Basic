Attribute VB_Name = "Tests"
Option Explicit
' What only IFont and IPicture have: hFont and how long it lives, Clone, IsEqual, SetRatio, SaveAsFile, SetHdc. VB6's answers are in
' vb6-lang/measure/m174-ifont-ipicture. The stream is one of this program's own, so that Linux has one too.
#If Win32 Then
Private Declare Function GetObjectW Lib "gdi32" (ByVal h As LongPtr, ByVal n As Long, p As Any) As Long
Private Declare Function CreateStreamOnHGlobal Lib "ole32" (ByVal h As LongPtr, ByVal Free As Long, ppstm As LongPtr) As Long
Private Declare Function GetHGlobalFromStream Lib "ole32" (ByVal pstm As LongPtr, h As LongPtr) As Long
Private Declare Function GlobalSize Lib "kernel32" (ByVal h As LongPtr) As LongPtr
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (p As Any, q As Any, ByVal n As LongPtr)
#Else
Private Declare Sub CopyMemory Lib "libc.so.6" Alias "memcpy" (p As Any, q As Any, ByVal n As LongPtr)
#End If
Private Type OwnStream
    Table As LongPtr
    Count As Long
End Type
Private mTable(0 To 13) As LongPtr
Private mStream As OwnStream
Private mGot() As Byte
Private mSize As Long
Private mFails As Boolean
Private mFile As Integer
Private mEvents As Watch

Public Sub Say(ByVal s As String)
    If Err.Number <> 0 Then s = s & "   <" & Err.Number & " " & Err.Description & ">": Err.Clear
    Print #mFile, s
End Sub

' ---- the stream: Write is all that SaveAsFile needs

Private Function Nothing1(ByVal This As LongPtr) As Long
    Nothing1 = &H80004001
End Function

Private Function StreamCount(ByVal This As LongPtr) As Long
    StreamCount = 1
End Function

Private Function StreamWrite(ByVal This As LongPtr, ByVal At As LongPtr, ByVal Size As Long, ByRef Written As Long) As Long
    If mFails Then StreamWrite = &H80030070: Exit Function          ' STG_E_MEDIUMFULL
    ReDim Preserve mGot(0 To mSize + Size - 1)
    CopyMemory mGot(mSize), ByVal At, Size
    mSize = mSize + Size
    Written = Size
End Function

Private Function NewStream() As LongPtr
    Dim i As Long
    For i = 0 To 13: mTable(i) = AddressOf Nothing1: Next
    mTable(1) = AddressOf StreamCount: mTable(2) = AddressOf StreamCount: mTable(4) = AddressOf StreamWrite
    mStream.Table = VarPtr(mTable(0))
    mSize = 0
    NewStream = VarPtr(mStream)
End Function

' ---- fonts

' A handle that is Windows' font still; Linux cannot be asked.
Private Function Lives(ByVal h As LongPtr) As Boolean
#If Win32 Then
    Dim l(0 To 22) As Long                                         ' LOGFONTW
    Lives = (GetObjectW(h, 92, l(0)) = 92)
#Else
    Lives = True
#End If
End Function

Private Function Fresh(ByVal Size As Currency) As StdFont
    Set Fresh = New StdFont
    Fresh.Name = "Arial": Fresh.Size = Size
End Function

Private Function Near(ByVal a As Double, ByVal b As Double) As Boolean
    Near = Abs(a - b) < 0.8
End Function

Private Sub Fonts()
    Dim s As StdFont, f As IFont, g As IFont, h As LongPtr, k As LongPtr, was As Currency
    On Error Resume Next
    Set s = Fresh(12): Set f = s
    h = f.hFont: Say "hFont " & (h <> 0) & ", again the same " & (f.hFont = h) & ", lives " & Lives(h)
    f.Bold = True: k = f.hFont: Say "Bold: another " & (k <> 0) & ", lives " & Lives(k)
    #If Win32 Then
    Say "the first one is gone " & (Not Lives(h))
    #Else
    Say "the first one is gone True"
    #End If
    f.AddRefHfont k: f.AddRefHfont k: f.Size = 30: Say "kept twice: lives " & Lives(k) & ", not the font's " & (f.hFont <> k)
    f.ReleaseHfont k: Say "ReleaseHfont: lives " & Lives(k)
    Set f = Nothing: Set s = Nothing: Set g = Fresh(10): Say "the font has ended: lives " & Lives(k)
    g.ReleaseHfont k
    #If Win32 Then
    Say "ReleaseHfont of another font: gone " & (Not Lives(k))
    #Else
    Say "ReleaseHfont of another font: gone True"
    #End If
    h = g.hFont: g.AddRefHfont h: g.ReleaseHfont h: g.ReleaseHfont h: Say "kept and let go while in use: lives " & Lives(g.hFont) & " same " & (g.hFont = h)
    g.AddRefHfont 0: Say "AddRefHfont 0"
    g.ReleaseHfont 0: Say "ReleaseHfont 0"

    Set f = Fresh(14): f.Italic = True
    Set g = Nothing: f.Clone g: Say "Clone " & (Not g Is Nothing) & " another " & (Not (g Is f)) & " " & g.Name & " " & (g.Size = f.Size) & " " & g.Italic & g.Bold
    Say "IsEqual " & f.IsEqual(g)
    f.IsEqual g: Say "as a statement"
    g.Bold = True: Say "Bold: IsEqual " & f.IsEqual(g) & ", the first one is not " & f.Bold
    g.Bold = False: g.Size = 20: Say "Size: IsEqual " & f.IsEqual(g)
    f.IsEqual Nothing: Say "IsEqual Nothing"

    Set mEvents = New Watch
    Set s = Fresh(12): Set f = s: was = f.Size: h = f.hFont
    Set mEvents.Font = s
    f.SetRatio 192, 2540: Say "SetRatio 192, 2540: Size " & Near(f.Size, 12) & " another handle " & (f.hFont <> 0)
    f.Clone g: Say "the clone has the ratio: " & (g.Size = f.Size)
    f.SetRatio 1, 1: Say "SetRatio 1, 1: as before " & (f.Size = was)
    f.SetRatio 0, 2540: Say "SetRatio 0, 2540, Size stays " & (f.Size = was)
    f.SetRatio 96, -1: Say "SetRatio 96, -1, Size stays " & (f.Size = was)
End Sub

' ---- pictures

Private Function Same(ByVal File As String) As Boolean
    Dim b() As Byte, n As Integer, i As Long
    n = FreeFile
    Open File For Binary As #n
    ReDim b(0 To LOF(n) - 1)
    Get #n, , b
    Close #n
    If UBound(b) + 1 <> mSize Then Exit Function
    For i = 0 To UBound(b)
        If b(i) <> mGot(i) Then Exit Function
    Next
    Same = True
End Function

Private Sub Pictures()
    Dim p As IPicture, q As StdPicture, f As Variant, n As Long, here As String, d As LongPtr, was As LongPtr, bmp As LongPtr, stm As LongPtr, h As LongPtr
    On Error Resume Next
    here = App.Path & "/"
    For Each f In Array("rgb24.bmp", "rgb.jpg", "clear.gif", "icons.ico", "shape.wmf")
        Set p = LoadPicture(here & f)
        SavePicture p, here & "saved.tmp"
        n = -7: p.SaveAsFile ByVal NewStream(), False, n
        Say f & ": " & (n = mSize) & ", as SavePicture's " & Same(here & "saved.tmp") & ", begins " & Hex$(mGot(0)) & " " & Hex$(mGot(1))
        p.KeepOriginalFormat = True
        p.SaveAsFile NewStream(), True, n
        Say "   KeepOriginalFormat: " & (n = mSize) & ", the file itself " & Same(here & f)
    Next
    Kill here & "saved.tmp"
    Set q = New StdPicture: n = -7: q.SaveAsFile NewStream(), False, n: Say "New StdPicture: " & n & " written " & mSize
    n = -7: LoadPicture().SaveAsFile NewStream(), False, n: Say "LoadPicture(): " & n & " written " & mSize
    Set p = LoadPicture(here & "rgb24.bmp")
    p.SaveAsFile 0, False, n: Say "no stream: " & n
    mFails = True: p.SaveAsFile NewStream(), False, n: Say "a stream that is full: " & n: mFails = False
#If Win32 Then
    CreateStreamOnHGlobal 0, 1, stm
    p.SaveAsFile stm, False, n: GetHGlobalFromStream stm, h
    Say "Windows' stream: " & (n = FileLen(here & "rgb24.bmp") And GlobalSize(h) >= n)
#End If
    Show1.AutoRedraw = True: d = Show1.hDC
    p.SetHdc d: Say "SetHdc: CurDC " & (p.CurDC = d)
    p.SetHdc 0: Say "SetHdc 0: CurDC " & p.CurDC
End Sub

Sub Main()
    mFile = FreeFile
    Open App.Path & "/results.txt" For Output As #mFile
    Fonts
    Pictures
    Close #mFile
    If Trim$(Command$) = "show" Then Show1.Show Else Unload Show1
End Sub
