Attribute VB_Name = "Other"
Option Explicit
Public Sub Show()
#If C = 3 And A = 7 Then
  Console.WriteLine "Other: C 3 (project), A 7 (command line)"
#Else
  Console.WriteLine "Other: other"
#End If
End Sub
