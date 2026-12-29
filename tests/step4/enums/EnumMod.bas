Attribute VB_Name = "EnumMod"
Option Explicit
' Enums of another module: Public ones are names of the program, a Private one is this module's.

Public Const ModConst As Long = 21

Public Enum Shade
    Red
    Green
    Blue
End Enum

Enum Size              ' Public without a word, as VB6
    Small = -2
    Medium
    Large = 10
    Huge
End Enum

Private Enum Secret
    Hidden = 7
End Enum

' a program's Enum hides the std-lib module of its name: Interaction.Answer is this member
Public Enum Interaction
    Answer = 42
    AfterAnswer
End Enum

Public Function SecretValue() As Long
    SecretValue = Hidden + Secret.Hidden
End Function
