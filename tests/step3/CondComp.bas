Attribute VB_Name = "CondComp"
Option Explicit
' Conditional compilation: #If, #ElseIf, #Else, #End If, #Const, the predefined constants, the
' project's CondComp (PN = 5 : PX = -3) and -d on the command line.

#Const KF = False & "x"
#Const KZ = 0 & "x"
#Const A = (2 + 3) * 4 - 7 \ 2 Mod 3
#Const PX = 10
#Const S = "abc"

#If Win32 Then
Private Const System As String = "Windows"
#ElseIf Linux Then
Private Const System As String = "Linux"
#Else
Private Const System As String = "something else"
#End If

#If False Then
Private Declare Function NotHere Lib "nowhere" (ByVal x As Long) As Long
this line is not VB at all ] &HZZZZZZZZZZZZZZZZZZZZ 99999999999999999999999
#Const Hidden = 1
#End If

Sub Main(): Console.Show
    Console.WriteLine "system: " & System
#If Win32 = 1 Then
    Console.WriteLine "Win32 is the number 1"
#End If
#If Win32 = True Then
    Console.WriteLine "wrong: Win32 = True"
#End If
#If Not Win32 Then
    Console.WriteLine "Not Win32 is True (Not 1 is -2, or Win32 is not defined)"
#End If
#If Win64 And VBA7 And UBE Then
    Console.WriteLine "Win64, VBA7 and UBE"
#ElseIf Linux And VBA7 And UBE Then
    Console.WriteLine "Linux, VBA7 and UBE"
#End If
#If Win16 Or VBA6 Or Mac Then
    Console.WriteLine "wrong: Win16, VBA6 or Mac"
#End If
#If NotDefinedXyz = 0 And (NotDefinedXyz & "x") = "0x" Then
    Console.WriteLine "an unknown name is the number 0"
#End If
#If KF = "Falsex" And KZ = "0x" Then
    Console.WriteLine "& gives text: Falsex and 0x"
#End If
#If A = 20 Then
    Console.WriteLine "precedence: A = 20"
#Else
    Console.WriteLine "wrong: A"
#End If
#If PN = 5 Then
    Console.WriteLine "project constant PN = 5"
#ElseIf PN = 7 Then
    Console.WriteLine "-d PN=7 goes over the project's PN"
#Else
    Console.WriteLine "wrong: PN"
#End If
#If PX = 10 Then
    Console.WriteLine "#Const PX hides the project's PX"
#End If
#If Hidden Then
    Console.WriteLine "wrong: a #Const in a skipped branch counted"
#End If
#If S < "abd" And S >= "abc" And Not (S = "ABC") Then
    Console.WriteLine "String comparisons"
#End If
#If (5 And 3) = 1 And (True Xor True) = False And (False Imp False) And (-True = 1) Then
    Console.WriteLine "And, Xor, Imp, unary minus"
#End If
#If True Then
    Console.WriteLine "first branch"
#ElseIf 1 \ 0 Then
    Console.WriteLine "wrong: second branch"
#Else
    Console.WriteLine "wrong: else"
#End If
#If False Then
    #If True Then
        Console.WriteLine "wrong: nested in a skipped branch"
    #Else
        Console.WriteLine "wrong: nested Else in a skipped branch"
    #End If
#ElseIf True Then ' a comment after the test
    Console.WriteLine "ElseIf after a skipped nested #If"
#EndIf
    Console.WriteLine "done"
End Sub
