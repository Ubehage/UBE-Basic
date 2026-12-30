Attribute VB_Name = "HelpMain"
Option Explicit

' HelpPages file [slow]: the help of a property page, HelpContextID 200000 in DialPage.pag.
Public Sub Main()
    LogName = "HelpPages.txt"
    App.HelpFile = Split(Command$ & " ", " ")(0)
    HelpForm.Show
End Sub
