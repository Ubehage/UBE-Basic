Attribute VB_Name = "Module1"
'Err.Source, Err.HelpFile and Err.HelpContext on 8 threads at once (0.0.251): each thread has its own Err, so
'each sees only its own source and help, also while the others change theirs.
Option Explicit

Private Const THREADS As Long = 8
Private Const EACH_THREAD As Long = 20000

Private Wrong(0 To 7) As Long

'Raises 1000 with Own as its source and Own.hlp as its help file (Err.Raise leaves the procedure it is in).
Private Sub RaiseOwn(ByVal Own As String, ByVal Turn As Long)
  Err.Raise 1000, Own, , Own & ".hlp", Turn
End Sub

Public Function Work(ByVal Param As LongPtr) As LongPtr
  Dim Turn As Long
  Dim Own As String
  Dim Zero As Long
  Dim X As Long

  On Error Resume Next
  For Turn = 1 To EACH_THREAD
    Own = "T" & CStr(Param) & "-" & CStr(Turn)
    RaiseOwn Own, Turn
    If (Err.Source <> Own) Or (Err.HelpFile <> (Own & ".hlp")) Or (Err.HelpContext <> Turn) Then Wrong(Param) = Wrong(Param) + 1
    X = 1 / Zero
    If (Err.Source <> "MyProj") Or (Err.HelpFile <> "") Or (Err.HelpContext <> 0) Then Wrong(Param) = Wrong(Param) + 1
    Err.Clear
  Next Turn
End Function

Function Main() As Long
  Dim Index As Long

  If Not RunThreads(AddressOf Work, THREADS) Then
    Main = 1
    Exit Function
  End If
  For Index = 0 To (THREADS - 1)
    If (Wrong(Index) <> 0) Then Main = 2
  Next Index
End Function
