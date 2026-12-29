Attribute VB_Name = "FontNames"
' The names of the fonts for the screen or a printer, in GDI's order (vb6-lang/24-app-and-globals.md "Screen.Fonts").
Option Explicit

Private Declare Function EnumFontFamiliesW Lib "gdi32" (ByVal hDC As LongPtr, ByVal lpLogfont As LongPtr, ByVal lpProc As LongPtr, ByVal lParam As LongPtr) As Long

Private Const NAME_SIZE As Long = 64      ' LOGFONTW.lfFaceName: 32 characters, a 0 at the end

Private Type Names
    Count As Long
    Room As Long
    At As LongLong                        ' the names, NAME_SIZE bytes each
End Type

' The font families of a device context; how many.
Public Function FontsOf(ByVal hDC As LongLong, List() As String) As Long
    Dim n As Names, b() As Byte, i As Long, k As Long, s As LongLong, p As LongLong
    n.Room = 256
    Do
        ReDim b(0 To n.Room * NAME_SIZE - 1)
        n.Count = 0: n.At = VarPtr(b(0))
        EnumFontFamiliesW hDC, 0, AddressOf TakeFont, VarPtr(n)
        If n.Count <= n.Room Then Exit Do
        n.Room = n.Count + 64
    Loop
    FontsOf = n.Count
    If n.Count = 0 Then Exit Function
    ReDim List(0 To n.Count - 1)
    For i = 0 To n.Count - 1
        p = n.At + i * CLngLng(NAME_SIZE)
        k = 0
        Do While k < NAME_SIZE
            If MemInteger(p + k) = 0 Then Exit Do
            k = k + 2
        Loop
        If k > 0 Then
            s = StrAlloc(k)
            MemCopy s, p, k
            List(i) = StrTake(s)
        End If
    Next
End Function

Private Function TakeFont(ByVal Font As LongLong, ByVal Metrics As LongLong, ByVal Kind As Long, ByRef Into As Names) As Long
    If Into.Count < Into.Room Then MemCopy Into.At + Into.Count * CLngLng(NAME_SIZE), Font + 28, NAME_SIZE
    Into.Count = Into.Count + 1
    TakeFont = 1
End Function
