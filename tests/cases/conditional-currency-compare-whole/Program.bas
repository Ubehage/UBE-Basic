Attribute VB_Name = "Program"
Option Explicit
#Const BIG = 9223372036854775807
#Const C1 = 1@
Sub Main()
  Console.Show
#If BIG > C1 And C1 < BIG And BIG >= C1 And C1 <= BIG And BIG <> C1 And C1 <> BIG And Not (BIG = C1) Then
  Console.WriteLine "max vs 1: larger"
#End If
#If -9223372036854775807 - 1 < C1 And C1 > -9223372036854775807 - 1 Then
  Console.WriteLine "min vs 1: smaller"
#End If
#If 922337203685478 > 922337203685477.5807@ And 922337203685477 < 922337203685477.5807@ Then
  Console.WriteLine "edges above and below: right"
#End If
#If -922337203685478 < -922337203685477.5807@ - 0.0001@ And -922337203685477 > -922337203685477.5807@ - 0.0001@ Then
  Console.WriteLine "negative edges: right"
#End If
#If 922337203685477 < 922337203685477.0001@ And 922337203685477.0001@ > 922337203685477 Then
  Console.WriteLine "a ten-thousandth: right"
#End If
#If 922337203685477 = 922337203685477@ And 2 > 1.9999@ And 0 > -0.0001@ And True < 0@ And CByte(5) = 5@ Then
  Console.WriteLine "equal, fraction, zero, Boolean, Byte: right"
#End If
End Sub
