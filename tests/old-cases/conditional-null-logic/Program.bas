Attribute VB_Name = "Program"
Option Explicit
Sub Main()
  Console.Show
#If Null Imp True Then
  Console.WriteLine "Null_Imp_True_ T"
#Else
  Console.WriteLine "Null_Imp_True_ F"
#End If
#If False Imp Null Then
  Console.WriteLine "False_Imp_Null_ T"
#Else
  Console.WriteLine "False_Imp_Null_ F"
#End If
#If Null Imp -1 Then
  Console.WriteLine "Null_Imp__1_ T"
#Else
  Console.WriteLine "Null_Imp__1_ F"
#End If
#If 0 Imp Null Then
  Console.WriteLine "0_Imp_Null_ T"
#Else
  Console.WriteLine "0_Imp_Null_ F"
#End If
#If (5 Imp Null) & "" = "" Then
  Console.WriteLine "_5_Imp_Null____________ T"
#Else
  Console.WriteLine "_5_Imp_Null____________ F"
#End If
#If (Null Imp 5) & "" = "" Then
  Console.WriteLine "_Null_Imp_5____________ T"
#Else
  Console.WriteLine "_Null_Imp_5____________ F"
#End If
#If (0 Imp Null) = -1 Then
  Console.WriteLine "_0_Imp_Null_____1_ T"
#Else
  Console.WriteLine "_0_Imp_Null_____1_ F"
#End If
#If (Null Imp 255) & "" = "" Then
  Console.WriteLine "_Null_Imp_255____________ T"
#Else
  Console.WriteLine "_Null_Imp_255____________ F"
#End If
#If (Null Eqv True) & "" = "" Then
  Console.WriteLine "_Null_Eqv_True____________ T"
#Else
  Console.WriteLine "_Null_Eqv_True____________ F"
#End If
#If (Null Xor 0) & "" = "" Then
  Console.WriteLine "_Null_Xor_0____________ T"
#Else
  Console.WriteLine "_Null_Xor_0____________ F"
#End If

  Console.WriteLine "end"
End Sub
