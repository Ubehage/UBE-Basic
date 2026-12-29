Attribute VB_Name = "Handler"
Option Explicit
Implements ICallback
Implements UbeServer.IPlain
Public WithEvents Source As Thing
Private mName As String
Private mTag As Variant
Private mFriend As IThing
Public Mode As Long

Private Sub Class_Terminate()
    Say "Handler ends"
End Sub

Private Function ICallback_Count(ByVal n As Long, total As Long) As Long
    total = total + n
    ICallback_Count = n * 100
End Function

Private Function ICallback_Say(ByVal text As String, more As String) As String
    more = more & "+" & text
    ICallback_Say = UCase$(text)
End Function

Private Property Get ICallback_Name() As String
    ICallback_Name = mName
End Property

Private Property Let ICallback_Name(ByVal RHS As String)
    mName = RHS
End Property

Private Sub ICallback_Numbers(ByVal a As Integer, ByVal b As Byte, ByVal c As Single, ByVal d As Double, ByVal e As Boolean, ByVal f As LongLong, ByVal g As Currency, ByVal h As Date)
    Say "Numbers " & a & " " & b & " " & c & " " & d & " " & e & " " & f & " " & g & " " & Format$(h, "yyyy-mm-dd")
End Sub

Private Function ICallback_Echo(ByVal v As Variant, W As Variant) As Variant
    ICallback_Echo = v & "/" & W
    W = W * 1.5
End Function

Private Function ICallback_Twice(a() As Long) As Long()
    Dim r() As Long, i As Long
    ReDim r(0 To UBound(a))
    For i = 0 To UBound(a): r(i) = a(i) * 2: Next
    ReDim a(0 To 0)
    a(0) = 99
    ICallback_Twice = r
End Function

Private Function ICallback_Make(ByVal old As IThing, other As IThing) As IThing
    Set other = old
    Set ICallback_Make = old.Child("made")
End Function

Private Function ICallback_Move(p As Spot, a As Area) As Spot
    ICallback_Move.X = p.X + 10
    ICallback_Move.Y = p.Y + 20
    a.W = a.W * 2
    a.Corner.Y = 77
    a.Last = a.Last + 1
End Function

Private Sub ICallback_Fail(ByVal number As Long)
    Err.Raise number, , IIf(number > 1000, "my own words", Error$(number))
End Sub

Private Property Get ICallback_Tag() As Variant
    ICallback_Tag = mTag
End Property

Private Property Set ICallback_Tag(ByVal RHS As Variant)
    If IsObject(RHS) Then Set mTag = RHS Else mTag = RHS
End Property

Private Property Get ICallback_Friend() As IThing
    Set ICallback_Friend = mFriend
End Property

Private Property Set ICallback_Friend(ByVal RHS As IThing)
    Set mFriend = RHS
End Property

Private Function ICallback_Shade(ByVal c As Color) As Color
    ICallback_Shade = IIf(c = Color_Red, Color_Blue, Color_Green)
End Function

Private Function IPlain_Add(ByVal a As Long, ByVal b As Long) As Long
    IPlain_Add = a + b
End Function

Private Sub IPlain_Text(ByVal wide As String, ByVal narrow As String, both As String)
    both = narrow & "/" & Len(wide) & "/" & AscW(Right$(wide, 1))
End Sub

Private Sub Source_Ticked(ByVal n As Long, answer As Long)
    Say "Ticked " & n & " " & answer
    answer = 42
End Sub

Private Sub Source_Spoke(text As String)
    Say "Spoke " & text
    text = text & " changed"
End Sub

Private Sub Source_Given(ByVal v As Variant, W As Variant)
    Say "Given " & v & " " & W
    W = "now"
End Sub

Private Sub Source_Asked(ByVal b As Boolean, cancel As Boolean)
    Say "Asked " & b & " " & cancel
    cancel = True
End Sub

Private Sub Source_Listed(a() As String)
    Say "Listed " & Join(a, ",")
End Sub

Private Sub Source_Born(ByVal t As IThing)
    Say "Born " & t.Name
End Sub

Private Sub Source_Nothing()
    Say "Nothing"
End Sub

Private Sub Source_Mixed(ByVal a As Integer, ByVal b As Byte, ByVal c As Single, ByVal d As Double, ByVal e As Date, ByVal f As LongLong, ByVal g As Color)
    Say "Mixed " & a & " " & b & " " & c & " " & d & " " & Format$(e, "yyyy-mm-dd") & " " & f & " " & g
End Sub

Private Sub Source_Unhandled(ByVal n As Long)
    If Mode = 1 Then Say "ending": End
    If Mode = 2 Then Err.Raise 5000, , "from a handler"
    On Error Resume Next
    n = 1 / 0
    Say "Unhandled " & Err.Number
End Sub
