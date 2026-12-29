' Linux's version: System V has a rule for giving back 128 bits (rax and rdx, as C's __int128), so a Declare that
' gives a Long128 is taken there (LANGUAGE.md "Linux"): libgcc_s.so.1's __negti2 negates a value whose two halves
' both count. Exit 7 when the result is right.
Private Declare Function Wide Lib "libgcc_s.so.1" Alias "__negti2" (ByVal Value As Long128) As Long128

Function Main() As Long
  If (Wide(-(18446744073709551616 * 3) - 5) = ((18446744073709551616 * 3) + 5)) Then Main = 7
End Function
