Attribute VB_Name = "Lines"
' The same program twice: here every property of the project is a #Set line, in project/Lines.ube a line of the project file.
' Both must give the same file (check.sh), and it shows what App knows of them (run in a VM: expected.txt).
Option Explicit

Sub Main()
    Console.Show
    Console.WriteLine "Title       " & App.Title
    Console.WriteLine "Version     " & App.Major & "." & App.Minor & "." & App.Revision
    Console.WriteLine "Company     " & App.CompanyName
    Console.WriteLine "Product     " & App.ProductName
    Console.WriteLine "File        " & App.FileDescription
    Console.WriteLine "Copyright   " & App.LegalCopyright
    Console.WriteLine "Trademarks  " & App.LegalTrademarks
    Console.WriteLine "Comments    " & App.Comments
    Console.WriteLine "Help        " & App.HelpFile
    Console.WriteLine "Unattended  " & App.UnattendedApp
#If DEMO = 1 And LEVEL = 3 Then
    Console.WriteLine "CondComp    seen"
#End If
    On Error Resume Next
    Err.Raise 5
    Console.WriteLine "Source      " & Err.Source
End Sub
