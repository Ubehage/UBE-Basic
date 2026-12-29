Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If ((Null And 5) & "") = "-1" Then
  Console.WriteLine "Null_And_5=-1_"
#End If
#If ((Null And 5) & "") = "5" Then
  Console.WriteLine "Null_And_5=5_"
#End If
#If ((Null And 5) & "") = "0" Then
  Console.WriteLine "Null_And_5=0_"
#End If
#If ((Null And 5) & "") = "True" Then
  Console.WriteLine "Null_And_5=True_"
#End If
#If ((Null And 5) & "") = "False" Then
  Console.WriteLine "Null_And_5=False_"
#End If
#If ((Null And 5) & "") = "" Then
  Console.WriteLine "Null And 5 is Null"
#End If
#If ((5 And Null) & "") = "-1" Then
  Console.WriteLine "5_And_Null=-1_"
#End If
#If ((5 And Null) & "") = "5" Then
  Console.WriteLine "5_And_Null=5_"
#End If
#If ((5 And Null) & "") = "0" Then
  Console.WriteLine "5_And_Null=0_"
#End If
#If ((5 And Null) & "") = "True" Then
  Console.WriteLine "5_And_Null=True_"
#End If
#If ((5 And Null) & "") = "False" Then
  Console.WriteLine "5_And_Null=False_"
#End If
#If ((5 And Null) & "") = "" Then
  Console.WriteLine "5 And Null is Null"
#End If
#If ((0 And Null) & "") = "-1" Then
  Console.WriteLine "0_And_Null=-1_"
#End If
#If ((0 And Null) & "") = "5" Then
  Console.WriteLine "0_And_Null=5_"
#End If
#If ((0 And Null) & "") = "0" Then
  Console.WriteLine "0_And_Null=0_"
#End If
#If ((0 And Null) & "") = "True" Then
  Console.WriteLine "0_And_Null=True_"
#End If
#If ((0 And Null) & "") = "False" Then
  Console.WriteLine "0_And_Null=False_"
#End If
#If ((0 And Null) & "") = "" Then
  Console.WriteLine "0 And Null is Null"
#End If
#If ((Null And 0) & "") = "-1" Then
  Console.WriteLine "Null_And_0=-1_"
#End If
#If ((Null And 0) & "") = "5" Then
  Console.WriteLine "Null_And_0=5_"
#End If
#If ((Null And 0) & "") = "0" Then
  Console.WriteLine "Null_And_0=0_"
#End If
#If ((Null And 0) & "") = "True" Then
  Console.WriteLine "Null_And_0=True_"
#End If
#If ((Null And 0) & "") = "False" Then
  Console.WriteLine "Null_And_0=False_"
#End If
#If ((Null And 0) & "") = "" Then
  Console.WriteLine "Null And 0 is Null"
#End If
#If ((Null Or 5) & "") = "-1" Then
  Console.WriteLine "Null_Or_5=-1_"
#End If
#If ((Null Or 5) & "") = "5" Then
  Console.WriteLine "Null_Or_5=5_"
#End If
#If ((Null Or 5) & "") = "0" Then
  Console.WriteLine "Null_Or_5=0_"
#End If
#If ((Null Or 5) & "") = "True" Then
  Console.WriteLine "Null_Or_5=True_"
#End If
#If ((Null Or 5) & "") = "False" Then
  Console.WriteLine "Null_Or_5=False_"
#End If
#If ((Null Or 5) & "") = "" Then
  Console.WriteLine "Null Or 5 is Null"
#End If
#If ((5 Or Null) & "") = "-1" Then
  Console.WriteLine "5_Or_Null=-1_"
#End If
#If ((5 Or Null) & "") = "5" Then
  Console.WriteLine "5_Or_Null=5_"
#End If
#If ((5 Or Null) & "") = "0" Then
  Console.WriteLine "5_Or_Null=0_"
#End If
#If ((5 Or Null) & "") = "True" Then
  Console.WriteLine "5_Or_Null=True_"
#End If
#If ((5 Or Null) & "") = "False" Then
  Console.WriteLine "5_Or_Null=False_"
#End If
#If ((5 Or Null) & "") = "" Then
  Console.WriteLine "5 Or Null is Null"
#End If
#If ((-1 Or Null) & "") = "-1" Then
  Console.WriteLine "-1_Or_Null=-1_"
#End If
#If ((-1 Or Null) & "") = "5" Then
  Console.WriteLine "-1_Or_Null=5_"
#End If
#If ((-1 Or Null) & "") = "0" Then
  Console.WriteLine "-1_Or_Null=0_"
#End If
#If ((-1 Or Null) & "") = "True" Then
  Console.WriteLine "-1_Or_Null=True_"
#End If
#If ((-1 Or Null) & "") = "False" Then
  Console.WriteLine "-1_Or_Null=False_"
#End If
#If ((-1 Or Null) & "") = "" Then
  Console.WriteLine "-1 Or Null is Null"
#End If
#If ((Null Or -1) & "") = "-1" Then
  Console.WriteLine "Null_Or_-1=-1_"
#End If
#If ((Null Or -1) & "") = "5" Then
  Console.WriteLine "Null_Or_-1=5_"
#End If
#If ((Null Or -1) & "") = "0" Then
  Console.WriteLine "Null_Or_-1=0_"
#End If
#If ((Null Or -1) & "") = "True" Then
  Console.WriteLine "Null_Or_-1=True_"
#End If
#If ((Null Or -1) & "") = "False" Then
  Console.WriteLine "Null_Or_-1=False_"
#End If
#If ((Null Or -1) & "") = "" Then
  Console.WriteLine "Null Or -1 is Null"
#End If
#If ((Null Or 0) & "") = "-1" Then
  Console.WriteLine "Null_Or_0=-1_"
#End If
#If ((Null Or 0) & "") = "5" Then
  Console.WriteLine "Null_Or_0=5_"
#End If
#If ((Null Or 0) & "") = "0" Then
  Console.WriteLine "Null_Or_0=0_"
#End If
#If ((Null Or 0) & "") = "True" Then
  Console.WriteLine "Null_Or_0=True_"
#End If
#If ((Null Or 0) & "") = "False" Then
  Console.WriteLine "Null_Or_0=False_"
#End If
#If ((Null Or 0) & "") = "" Then
  Console.WriteLine "Null Or 0 is Null"
#End If
#If ((False Or Null) & "") = "-1" Then
  Console.WriteLine "False_Or_Null=-1_"
#End If
#If ((False Or Null) & "") = "5" Then
  Console.WriteLine "False_Or_Null=5_"
#End If
#If ((False Or Null) & "") = "0" Then
  Console.WriteLine "False_Or_Null=0_"
#End If
#If ((False Or Null) & "") = "True" Then
  Console.WriteLine "False_Or_Null=True_"
#End If
#If ((False Or Null) & "") = "False" Then
  Console.WriteLine "False_Or_Null=False_"
#End If
#If ((False Or Null) & "") = "" Then
  Console.WriteLine "False Or Null is Null"
#End If
#If ((Null And True) & "") = "-1" Then
  Console.WriteLine "Null_And_True=-1_"
#End If
#If ((Null And True) & "") = "5" Then
  Console.WriteLine "Null_And_True=5_"
#End If
#If ((Null And True) & "") = "0" Then
  Console.WriteLine "Null_And_True=0_"
#End If
#If ((Null And True) & "") = "True" Then
  Console.WriteLine "Null_And_True=True_"
#End If
#If ((Null And True) & "") = "False" Then
  Console.WriteLine "Null_And_True=False_"
#End If
#If ((Null And True) & "") = "" Then
  Console.WriteLine "Null And True is Null"
#End If
#If ((Null Imp True) & "") = "-1" Then
  Console.WriteLine "Null_Imp_True=-1_"
#End If
#If ((Null Imp True) & "") = "5" Then
  Console.WriteLine "Null_Imp_True=5_"
#End If
#If ((Null Imp True) & "") = "0" Then
  Console.WriteLine "Null_Imp_True=0_"
#End If
#If ((Null Imp True) & "") = "True" Then
  Console.WriteLine "Null_Imp_True=True_"
#End If
#If ((Null Imp True) & "") = "False" Then
  Console.WriteLine "Null_Imp_True=False_"
#End If
#If ((Null Imp True) & "") = "" Then
  Console.WriteLine "Null Imp True is Null"
#End If

  Console.WriteLine "end"
End Sub
