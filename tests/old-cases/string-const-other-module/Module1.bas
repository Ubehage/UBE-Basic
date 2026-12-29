Attribute VB_Name = "Module1"
Option Explicit
Const Mine = Module2.Greeting & ", Ann"
Function Main() As Long
  If Module2.Greeting = "Hello" Then Main = Main + 1
  If Greeting & "!" = "Hello!" Then Main = Main + 2
  If Mine = "Hello, Ann" Then Main = Main + 4
End Function
