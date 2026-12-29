Attribute VB_Name = "Program"
Option Explicit
#Const Z = 0
#Const ZL = 0&
#Const SZ = "00"
#Const SA = "a"
Sub Main()
  Console.Show
#If Z = "00" Then
  Console.WriteLine "z00 T"
#Else
  Console.WriteLine "z00 F"
#End If
#If Z = "a" Then
  Console.WriteLine "za T"
#Else
  Console.WriteLine "za F"
#End If
#If ZL = "00" Then
  Console.WriteLine "zl00 T"
#Else
  Console.WriteLine "zl00 F"
#End If
#If 0& = "00" Then
  Console.WriteLine "l00 T"
#Else
  Console.WriteLine "l00 F"
#End If
#If 0# = "00" Then
  Console.WriteLine "d00 T"
#Else
  Console.WriteLine "d00 F"
#End If
#If Z = SZ Then
  Console.WriteLine "zsz T"
#Else
  Console.WriteLine "zsz F"
#End If
#If 0 = SZ Then
  Console.WriteLine "lit0sz T"
#Else
  Console.WriteLine "lit0sz F"
#End If
#If 0 = SA Then
  Console.WriteLine "lit0sa T"
#Else
  Console.WriteLine "lit0sa F"
#End If
#If Z = SA Then
  Console.WriteLine "zsa T"
#Else
  Console.WriteLine "zsa F"
#End If
#If Z < "a" Then
  Console.WriteLine "zlt T"
#Else
  Console.WriteLine "zlt F"
#End If
#If Z + "1" = 1 Then
  Console.WriteLine "zp T"
#Else
  Console.WriteLine "zp F"
#End If
#If SZ = Undef Then
  Console.WriteLine "s00u T"
#Else
  Console.WriteLine "s00u F"
#End If
#If Undef = Empty Then
  Console.WriteLine "ue T"
#Else
  Console.WriteLine "ue F"
#End If
End Sub
