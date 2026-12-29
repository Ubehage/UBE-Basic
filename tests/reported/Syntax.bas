Option Console
Option Explicit
Private Const OC = &17
Private Const P2 = 3^2
#Const C = &17
Function Size^(ByVal n^)
    Size = n^ + 1
End Function
Function Hh(ByVal a As Double) As Double
    Hh = a
End Function
Sub Main()
    Dim n As Long, x As Double, k^, a^(3), s As String, m As Long
    Console.Show
    n = 3: m = 2: k = 5: a(2) = 7
    If n = 3 Then
        Console.WriteLine "endif"
    EndIf
    If n = 3 Then
        If m = 2 Then Rem nothing
            Console.WriteLine "in"
        End If
    Else: EndIf
    Console.WriteLine (1 >< 2) & (1 => 2) & (1 =< 2) & (1 > < 1) & (2 = > 2) & (2 > = 3) & (1 < = 1) & (1 < > 1) & (2 = < 1)
    x = n^2: Console.WriteLine x
    Console.WriteLine n^2 & " " & n^m & " " & n^(1+1) & " " & n^ 2 & " " & n^.5 & " " & n ^ 2 & " " & Hh(3)^2 & " " & k^2 & " " & P2 & " " & 2^ 3
    Console.WriteLine TypeName(k^) & " " & k^ + 1 & " " & a^(2) & " " & Size^(4) & " " & a(2)^2 & " " & (k^ And 4)
    Console.WriteLine &17
    Console.WriteLine &17 + &10& & " " & OC & " " & Hex(&777)
    s = "a" &17: Console.WriteLine s
    s = s &17: Console.WriteLine s
    s = a(2) &17: Console.WriteLine s
    If n = 3 Then Console.WriteLine &17 Else Console.WriteLine &16
    #If C = 15 And 1 =< 2 And 3^2 = 9 Then
        Console.WriteLine "directive"
    #EndIf
    ' a comment _
    that goes on _  
    x = 77
    Rem also _
    x = 78
    x = 1 ' text_
    Console.WriteLine x
    x = 5: Rem fine
[a b]: Console.WriteLine "label"
    n = n + 1
    If n < 6 Then GoTo [a b]
End Sub
