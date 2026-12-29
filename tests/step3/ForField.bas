Attribute VB_Name = "ForField"
Option Explicit
' The variable of a loop is one of the class, in a procedure with an error handler that can lead into the loop. Prints 41, 26, 3.
Sub Main(): Console.Show
    Dim c As ForCounter
    Set c = New ForCounter
    Console.WriteLine c.Sum(1)
    Console.WriteLine c.Skip()
    Console.WriteLine c.Kinds()
End Sub
