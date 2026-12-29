Attribute VB_Name = "VarFlow"
Option Explicit
' Conditions, Select Case and For with Variants. VB6 and UBE compile this same file (with Thing.cls), and their outputs
' are compared (vb6-lang/measure/m107-variant-flow holds VB6's).
Private mLine As String
Private mCalls As Long

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Function E() As String
    If Err.Number <> 0 Then E = " e" & Err.Number
    Err.Clear
End Function

Private Function Show(ByVal V As Variant) As String
    Dim d As Double
    If VarType(V) = 8 Then
        Show = "[" & V & "]"
    ElseIf VarType(V) < 2 Then
        Show = TypeName(V)
    Else
        d = V: Show = TypeName(V) & Str$(d)
    End If
End Function

Private Function Pass(ByVal V As Variant) As Variant
    mCalls = mCalls + 1
    Pass = V
End Function

Private Sub Conditions(ByVal Name As String, ByVal A As Variant, ByVal B As Variant)
    Dim s As String, i As Long
    On Error Resume Next
    s = Name & ":"
    If A = B Then s = s & " eq" Else s = s & " -"
    s = s & E()
    If A <> B Then s = s & " ne" Else s = s & " -"
    s = s & E()
    If Not (A = B) Then s = s & " not" Else s = s & " -"
    s = s & E()
    If A = B Or A < B Then s = s & " or" Else s = s & " -"
    s = s & E()
    If A = B And True Then s = s & " and" Else s = s & " -"
    s = s & E()
    If (A = B) = False Then s = s & " f" Else s = s & " -"
    s = s & E()
    If A Then s = s & " a" Else s = s & " -"
    s = s & E()
    If A And B Then s = s & " ab" Else s = s & " -"
    s = s & E()
    i = 0
    Do While A < B
        i = i + 1
        If i = 3 Then Exit Do
    Loop
    s = s & Str$(i) & E()
    W s
End Sub

Private Function Pick(ByVal V As Variant) As String
    Dim n As Variant, t As String
    n = 7: t = "abc"
    Select Case V
    Case 1: Pick = "1"
    Case 2 To 4: Pick = "2-4"
    Case Is > 100: Pick = ">100"
    Case "5": Pick = "text 5"
    Case n: Pick = "n"
    Case t, "x" To "z": Pick = "abc or x-z"
    Case True: Pick = "True"
    Case Empty: Pick = "Empty"
    Case Null: Pick = "Null"
    Case Else: Pick = "else"
    End Select
End Function

Private Function PickTyped(ByVal L As Long, ByVal A As Variant, ByVal B As Variant) As String
    Select Case L
    Case A: PickTyped = "a"
    Case A To B: PickTyped = "a-b"
    Case Is < B: PickTyped = "<b"
    Case Else: PickTyped = "else"
    End Select
End Function

Private Sub Pk(ByVal V As Variant)
    Dim s As String, n As String
    On Error Resume Next
    n = "object": n = Show(V)
    Err.Clear
    s = Pick(V): W "pick " & n & ": " & s & E()
End Sub

Private Sub Pt(ByVal L As Long, ByVal A As Variant, ByVal B As Variant)
    Dim s As String
    On Error Resume Next
    s = PickTyped(L, A, B): W "pick" & Str$(L) & " by " & Show(A) & ", " & Show(B) & ": " & s & E()
End Sub

Private Sub Loops(ByVal Name As String, ByVal A As Variant, ByVal B As Variant, ByVal S As Variant)
    Dim v As Variant, i As Long
    On Error GoTo Failed
    mLine = Name & ":"
    For v = A To B Step S
        mLine = mLine & " " & Show(v)
        i = i + 1
        If i = 5 Then Exit For
    Next
    W mLine & " after " & Show(v)
    Exit Sub
Failed:
    W mLine & " after " & Show(v) & E()
End Sub

Sub Main(): Console.Show
    Dim t As Thing, v As Variant, i As Long, s As String, o As Variant, n As Integer
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    Set t = New Thing: t.Value = 3
    Conditions "1 1", 1, 1
    Conditions "1 2", 1, 2
    Conditions "Null 1", Null, 1
    Conditions "1 Null", 1, Null
    Conditions "Empty 0", Empty, 0
    Conditions "text", "a", "b"
    Conditions "5 text", 5, "5"
    Conditions "True -1", True, -1
    Conditions "error", CVErr(5), 1
    Conditions "abc 1", "abc", 1
    Set o = t
    Conditions "object 3", o, 3
    Pk 1: Pk 3: Pk 3.5: Pk 101: Pk "5": Pk 5: Pk 7: Pk "abc": Pk "y": Pk True: Pk Empty: Pk Null: Pk "3": Pk o: Pk ""
    Pt 1, 1, 5: Pt 3, 1, 5: Pt 0, 1, 5: Pt 9, 1, 5: Pt 1, Null, 5: Pt 2, 1, Null: Pt 9, 1, Null: Pt 5, "5", "6": Pt 1, Empty, Empty
    On Error Resume Next
    s = Pick(CVErr(5)): W "Pick error " & s & E()
    mCalls = 0
    Select Case Pass(2)
    Case 5, 6, 7: W "wrong"
    Case 2: W "calls" & Str$(mCalls)
    End Select
    If Pass(1) = 2 And Pass(1) = 1 Then W "wrong"
    W "calls" & Str$(mCalls)
    Loops "Integers", 1, 3, 1
    Loops "none", 3, 1, 1
    Loops "down", 3, 1, -1
    Loops "to Double", 1, 2.5, 1
    Loops "step Double", 1, 2, 0.5
    Loops "Integer end", 32766, 32767, 1
    Loops "Long", 1, 2&, 1
    Loops "Byte", CByte(254), CByte(255), CByte(1)
    Loops "Byte Integer", CByte(1), CByte(2), 1
    Loops "Single", 1!, 2, 1
    Loops "Single Long", 1!, 2&, 1
    Loops "Currency", 1@, 2, 0.5
    Loops "text", "1", "2", 1
    Loops "bad text", "a", "2", 1
    Loops "Boolean", True, 1, 1
    Loops "Booleans", True, False, 1
    Loops "Empty", Empty, 2, 1
    Loops "Empties", Empty, Empty, 1
    Loops "Null", Null, 2, 1
    Loops "Null end", 1, Null, 1
    Loops "Error", CVErr(5), 2, 1
    Loops "object", o, 5, 1
    Loops "step 0", 1, 2, 0
    Loops "Single end", 1, 2.5!, 1
    Loops "Currency end", 922337203685476@, 922337203685477@, 1
    ' the counter's type changes inside the loop
    s = "": i = 0
    For v = 1 To 4
        s = s & " " & Show(v)
        If v = 2 Then v = 2.5
        i = i + 1: If i > 8 Then Exit For
    Next
    W "changed:" & s & " after " & Show(v) & E()
    s = "": i = 0
    For v = 1 To 4
        s = s & " " & Show(v)
        If v = 2 Then v = "3"
        i = i + 1: If i > 8 Then Exit For
    Next
    W "changed to text:" & s & " after " & Show(v) & E()
    s = "": o = 3
    For v = 1 To o
        s = s & " " & Show(v): o = 1
    Next
    W "end changed:" & s & " after " & Show(v)
    s = "": o = 2
    For n = "1" To o
        s = s & Str$(n)
    Next
    W "typed counter:" & s & " after" & Str$(n)
    For v = 1 To 2: Next v
    W "empty loop " & Show(v)
    v = 1
    v = v + 1: v = v * 3 - 1: v = v & "x": W Show(v)
    v = 1: Do: v = v * 2: Loop Until v > 1000
    W Show(v)
    v = 5: Do Until v = 0: v = v - 1: Loop: W Show(v)
    n = v + 3: W Str$(n)
    s = "a" & v & "b" & o: W s
    v = Null: If v = 1 Then W "wrong" Else W "Null else"
    v = "10": i = v + 1: W Str$(i)
End Sub
