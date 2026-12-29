Attribute VB_Name = "Compositions"
' Text that is made with an input method: CompositionBegin, CompositionChange and CompositionEnd (vb6-lang/26-system-events.md). Windows' messages come
' here on both systems; lin-lib makes them of what the X server's input method tells (InputMethods.bas).
Option Explicit

Private PerThread mOver As Visual                   ' a text is in the making for it
Private PerThread mIsShown As Boolean               ' the program shows it itself
Private PerThread mText As String                   ' what was told last
Private PerThread mCursor As Long

' WM_IME_STARTCOMPOSITION 269, WM_IME_ENDCOMPOSITION 270, WM_IME_COMPOSITION 271 came to V. True: nobody else may show the text.
Public Function CompositionCame(ByVal V As Visual, ByVal Msg As Long, ByVal L As LongLong) As Boolean
    Dim s As String, c As Long, p(0 To 1) As Long
    Select Case Msg
    Case 269
        Leave
        Enter V
    Case 270
        Leave
    Case 271
        If (L And &H800) <> 0 Then                       ' GCS_RESULTSTR: a text came of it
            If Not mOver Is Nothing Then
                s = Win32.CompositionPart(&H800)
                CompositionCame = mIsShown Or V.PenPlace(p) <> 0
                Leave s
                ' (typed now: the next text may begin at once, and stands behind this one. A text box of Windows does it itself.)
                If CompositionCame Then TypeText s
            End If
            If (L And 8) = 0 Then Exit Function
        End If
        If (L And 8) <> 0 Then                           ' GCS_COMPSTR
            s = Win32.CompositionPart(8)
            If mOver Is Nothing Then If s = "" Then Exit Function Else Enter V
            c = Win32.CompositionCursor()
            If c > Len(s) Then c = Len(s)
            If s <> mText Or c <> mCursor Then
                mText = s: mCursor = c
                V.RaiseComposition 1, s, c
            End If
            If CompositionCame And Not mIsShown Then Win32.DefWindowProcW Win32.GetFocus(), 271, 0, L And Not &H800^: Exit Function
        End If
    End Select
    If Msg <> 270 Then CompositionCame = mIsShown
End Function

Private Sub TypeText(ByVal Text As String)
    Dim i As Long, h As LongLong
    h = Win32.GetFocus()
    For i = 1 To Len(Text)
        Win32.SendMessageW h, 258, AscW(Mid$(Text, i, 1)) And 65535, 1
    Next
End Sub

Private Sub Enter(ByVal V As Visual)
    PlaceFor V
    Set mOver = V
    mText = "": mCursor = 0
    mIsShown = V.RaiseComposition(0, "", 0)
End Sub

Private Sub Leave(Optional ByVal Text As String)
    Dim v As Visual
    If mOver Is Nothing Then Exit Sub
    Set v = mOver
    Set mOver = Nothing
    mIsShown = False
    v.RaiseComposition 2, Text, 0
End Sub

' On a form and a picture box the text stands where Print would write.
Public Sub PlaceFor(ByVal V As Visual)
    Dim p(0 To 1) As Long, font As LongLong
    font = V.PenPlace(p)
    If font <> 0 Then Win32.CompositionAt p(0), p(1), font
End Sub
