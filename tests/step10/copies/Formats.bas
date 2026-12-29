Attribute VB_Name = "Formats"
' This project's copy of procedures of the library (Formats.bas). What is unchanged here stays the library's own.
Option Explicit

Private Const LC_DAY As Long = &H2A                 ' Monday; the others follow
Attribute LC_DAY.UBE_CopyOf = "626532b114ad51dd"
Private Const LC_SHORTDAY As Long = &H31
Attribute LC_SHORTDAY.UBE_CopyOf = "06d916215f417510"

' What LocaleText is asked for the name of a day, 0 = Sunday.
Private Function LocalDay(ByVal Weekday0 As Long, ByVal Short As Boolean) As Long
Attribute LocalDay.UBE_CopyOf = "6e1914e207762cb6"
    If Short Then LocalDay = LC_SHORTDAY + (Weekday0 + 7) Mod 7 Else LocalDay = LC_DAY + (Weekday0 + 7) Mod 7
End Function
