Attribute VB_Name = "LibUse"
Option Explicit
' Space is changed in the copy of the library that make-copies.sh makes: it gives dots there. Partition, the library's own code, uses it too.
Sub Main()
    Console.Show
    Console.WriteLine "Space: [" & Space(3) & "]"
    Console.WriteLine "Partition: [" & Partition(5, 0, 1000, 10) & "]"
    Debug.Print "a debug build"
End Sub
