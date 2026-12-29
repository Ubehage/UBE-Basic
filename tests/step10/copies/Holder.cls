VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Holder"
Option Explicit

' (a member with the name of one that has a copy: calls by name find it all the same)
Public Sub Add(ByVal What As String)
    Console.WriteLine "Holder.Add " & Left(What, 3)
End Sub
