Attribute VB_Name = "MAbroad"
' Objects of another component that a worker uses together with a form (compiler/DESIGN.md "Forms and threads"). See README.md.
Option Explicit

Private mGate As New Collection
Private mGood As Long, mBad As Long, mHome As Long

Private Sub Say(ByVal Text As String)
    Open "Abroad.txt" For Append As #1
    Print #1, Text
    Close #1
End Sub

Private Sub Check(ByVal Title As String, ByVal Got As Variant, ByVal Wanted As Variant)
    If CStr(Got) = CStr(Wanted) Then mGood = mGood + 1 Else mBad = mBad + 1: Say "WRONG " & Title & ": " & Got & " and not " & Wanted
End Sub

' The event of the control, on the windows' thread.
Public Sub TakeLock(ByVal Value As Long)
    SyncLock mGate
        mHome = Value
    End SyncLock
End Sub

Private Function Mine(ByVal Number As Long) As Object
    Dim t As Token
    Set t = New Token
    t.Number = Number
    Set Mine = t
End Function

' A worker holds a lock and uses objects of the windows' thread through its own references to them, which COM made; their events want the lock.
Private Sub Locks()
    Dim t As Token, o As Object
    On Error GoTo Failed
    Set o = FAbroad.Many1.Object
    Say "late"
    Check "the control runs on its own thread", o.ThreadNow <> App.ThreadID, True
    SyncLock mGate
        o.Value = 5
    End SyncLock
    Check "late", mHome, 5
    If InStr(Command$, "registered") = 0 Then Exit Sub                     ' (COM has no way for the class of the token then)
    Set t = FAbroad.Many1.Bell
    Say "early"
    SyncLock mGate
        t.Ring
    End SyncLock
    Check "early", mHome, 60
    Exit Sub
Failed:
    Check "Locks", Err.Number & " " & Err.Description, ""
End Sub

Private Sub Many_()
    Dim a() As Object, v() As Variant, w As Variant, k As Long, me_ As Long, t As Token, s As String
    On Error GoTo Failed
    me_ = App.ThreadID
    With FAbroad.Many1
        Say "eight"
        Check "eight", .Eight(Mine(1), Mine(2), Mine(3), Mine(4), Mine(5), Mine(6), Mine(7), Mine(8)), "1w2w3w4w5w6w7w8w"
        Say "variants"
        Check "in a Variant", .InVariant(Array(Mine(1), "x", Array(2, Mine(3)), Mine(4))), "1wx(23w)4w"
        Say "objects"
        ReDim a(0 To 4)
        For k = 0 To 4: Set a(k) = Mine(k): Next
        Check "in an array", .InObjects(a), "0w1w2w3w4w"
        Set a(2) = Nothing
        .Turn a
        For k = 0 To 4
            If a(k) Is Nothing Then s = s & "-" Else s = s & a(k).Number & IIf(a(k).Where = me_, "w", "h")
        Next
        Check "changed", s, "90h4w-3w1w"
        Say "variants by reference"
        ReDim v(0 To 2)
        For k = 0 To 2: Set v(k) = Mine(k): Next
        .TurnVariants v
        s = ""
        For k = 0 To 2: s = s & v(k).Number & IIf(v(k).Where = me_, "w", "h"): Next
        Check "changed Variants", s, "91h2w1w"
        Say "results"
        w = .Several(3)
        s = ""
        For k = 1 To 3: s = s & w(k).Number & IIf(w(k).Where = me_, "w", "h"): Next
        Check "Variants that come", s, "1h2h3h"
        a = .Objects(3)
        s = ""
        For k = 1 To 3: s = s & a(k).Number & IIf(a(k).Where = me_, "w", "h"): Next
        Check "objects that come", s, "1h2h3h"
        Say "many"
        ReDim a(0 To 999)
        For k = 0 To 999: Set a(k) = Mine(k): Next
        s = .InObjects(a)
        Check "a thousand", Len(s) & Right$(s, 4), "3890999w"
    End With
    Exit Sub
Failed:
    Check "Many", Err.Number & " " & Err.Description, ""
End Sub

' What has a class: the component must be registered, as COM asks its type library how to carry such an object.
Private Sub TypedOnes()
    Dim t As Token, s As String
    On Error GoTo Failed
    Say "typed"
    Set t = Mine(7)
    s = FAbroad.Many1.Typed(t)
    If InStr(Command$, "registered") > 0 Then Check "typed", s, "7w" Else Check "typed, not registered", s, "an error"
    Set t = FAbroad.Many1.Made(8)
    Check "typed result", t.Number & IIf(t.Where = App.ThreadID, "w", "h"), "8h"
    Exit Sub
Failed:
    If InStr(Command$, "registered") > 0 Then Check "Typed", Err.Number & " " & Err.Description, "" Else Check "not registered", Err.Number, 430: Say Err.Description
End Sub

Public Sub Holds()
    FAbroad.Show
End Sub

Public Sub Work()
    Locks
    Many_
    TypedOnes
    Unload FAbroad
End Sub

' Abroad main: the form is the first thread's, which is in DoEvents; else another thread has it and the first one waits. registered: UbeMany.ocx is.
Sub Main()
    Dim t As Thread, w As Single, h As Thread
    Open "Abroad.txt" For Output As #1
    Close #1
    If InStr(Command$, "main") > 0 Then w = 1: FAbroad.Show Else Set h = CallNew Holds
    Do While Forms.Count = 0: Loop
    Set t = CallNew Work
    If w > 0 Then
        Do While t.Running: DoEvents: Loop
    End If
    t.Wait
    Say "good " & mGood & ", wrong " & mBad
End Sub
