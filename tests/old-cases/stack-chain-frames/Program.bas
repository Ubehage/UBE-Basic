'A recursion (64 KB a level) whose every level calls a chain of 100 procedures without a cycle, each with a 16 KB frame.
Private Deepest As Long

Private Sub Down(ByVal Level As Long)
  On Error Resume Next
  Dim Room(0 To 16000) As Long
  Deepest = Level
  Room(Level Mod 16000) = Level
  Call A1(Level + Room(0))
  Call Down(Level + 1)
End Sub

Private Sub A1(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A2(X + Pad(0))
End Sub

Private Sub A2(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A3(X + Pad(0))
End Sub

Private Sub A3(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A4(X + Pad(0))
End Sub

Private Sub A4(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A5(X + Pad(0))
End Sub

Private Sub A5(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A6(X + Pad(0))
End Sub

Private Sub A6(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A7(X + Pad(0))
End Sub

Private Sub A7(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A8(X + Pad(0))
End Sub

Private Sub A8(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A9(X + Pad(0))
End Sub

Private Sub A9(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A10(X + Pad(0))
End Sub

Private Sub A10(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A11(X + Pad(0))
End Sub

Private Sub A11(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A12(X + Pad(0))
End Sub

Private Sub A12(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A13(X + Pad(0))
End Sub

Private Sub A13(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A14(X + Pad(0))
End Sub

Private Sub A14(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A15(X + Pad(0))
End Sub

Private Sub A15(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A16(X + Pad(0))
End Sub

Private Sub A16(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A17(X + Pad(0))
End Sub

Private Sub A17(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A18(X + Pad(0))
End Sub

Private Sub A18(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A19(X + Pad(0))
End Sub

Private Sub A19(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A20(X + Pad(0))
End Sub

Private Sub A20(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A21(X + Pad(0))
End Sub

Private Sub A21(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A22(X + Pad(0))
End Sub

Private Sub A22(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A23(X + Pad(0))
End Sub

Private Sub A23(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A24(X + Pad(0))
End Sub

Private Sub A24(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A25(X + Pad(0))
End Sub

Private Sub A25(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A26(X + Pad(0))
End Sub

Private Sub A26(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A27(X + Pad(0))
End Sub

Private Sub A27(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A28(X + Pad(0))
End Sub

Private Sub A28(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A29(X + Pad(0))
End Sub

Private Sub A29(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A30(X + Pad(0))
End Sub

Private Sub A30(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A31(X + Pad(0))
End Sub

Private Sub A31(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A32(X + Pad(0))
End Sub

Private Sub A32(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A33(X + Pad(0))
End Sub

Private Sub A33(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A34(X + Pad(0))
End Sub

Private Sub A34(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A35(X + Pad(0))
End Sub

Private Sub A35(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A36(X + Pad(0))
End Sub

Private Sub A36(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A37(X + Pad(0))
End Sub

Private Sub A37(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A38(X + Pad(0))
End Sub

Private Sub A38(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A39(X + Pad(0))
End Sub

Private Sub A39(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A40(X + Pad(0))
End Sub

Private Sub A40(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A41(X + Pad(0))
End Sub

Private Sub A41(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A42(X + Pad(0))
End Sub

Private Sub A42(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A43(X + Pad(0))
End Sub

Private Sub A43(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A44(X + Pad(0))
End Sub

Private Sub A44(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A45(X + Pad(0))
End Sub

Private Sub A45(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A46(X + Pad(0))
End Sub

Private Sub A46(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A47(X + Pad(0))
End Sub

Private Sub A47(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A48(X + Pad(0))
End Sub

Private Sub A48(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A49(X + Pad(0))
End Sub

Private Sub A49(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A50(X + Pad(0))
End Sub

Private Sub A50(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A51(X + Pad(0))
End Sub

Private Sub A51(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A52(X + Pad(0))
End Sub

Private Sub A52(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A53(X + Pad(0))
End Sub

Private Sub A53(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A54(X + Pad(0))
End Sub

Private Sub A54(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A55(X + Pad(0))
End Sub

Private Sub A55(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A56(X + Pad(0))
End Sub

Private Sub A56(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A57(X + Pad(0))
End Sub

Private Sub A57(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A58(X + Pad(0))
End Sub

Private Sub A58(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A59(X + Pad(0))
End Sub

Private Sub A59(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A60(X + Pad(0))
End Sub

Private Sub A60(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A61(X + Pad(0))
End Sub

Private Sub A61(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A62(X + Pad(0))
End Sub

Private Sub A62(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A63(X + Pad(0))
End Sub

Private Sub A63(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A64(X + Pad(0))
End Sub

Private Sub A64(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A65(X + Pad(0))
End Sub

Private Sub A65(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A66(X + Pad(0))
End Sub

Private Sub A66(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A67(X + Pad(0))
End Sub

Private Sub A67(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A68(X + Pad(0))
End Sub

Private Sub A68(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A69(X + Pad(0))
End Sub

Private Sub A69(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A70(X + Pad(0))
End Sub

Private Sub A70(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A71(X + Pad(0))
End Sub

Private Sub A71(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A72(X + Pad(0))
End Sub

Private Sub A72(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A73(X + Pad(0))
End Sub

Private Sub A73(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A74(X + Pad(0))
End Sub

Private Sub A74(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A75(X + Pad(0))
End Sub

Private Sub A75(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A76(X + Pad(0))
End Sub

Private Sub A76(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A77(X + Pad(0))
End Sub

Private Sub A77(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A78(X + Pad(0))
End Sub

Private Sub A78(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A79(X + Pad(0))
End Sub

Private Sub A79(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A80(X + Pad(0))
End Sub

Private Sub A80(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A81(X + Pad(0))
End Sub

Private Sub A81(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A82(X + Pad(0))
End Sub

Private Sub A82(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A83(X + Pad(0))
End Sub

Private Sub A83(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A84(X + Pad(0))
End Sub

Private Sub A84(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A85(X + Pad(0))
End Sub

Private Sub A85(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A86(X + Pad(0))
End Sub

Private Sub A86(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A87(X + Pad(0))
End Sub

Private Sub A87(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A88(X + Pad(0))
End Sub

Private Sub A88(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A89(X + Pad(0))
End Sub

Private Sub A89(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A90(X + Pad(0))
End Sub

Private Sub A90(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A91(X + Pad(0))
End Sub

Private Sub A91(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A92(X + Pad(0))
End Sub

Private Sub A92(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A93(X + Pad(0))
End Sub

Private Sub A93(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A94(X + Pad(0))
End Sub

Private Sub A94(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A95(X + Pad(0))
End Sub

Private Sub A95(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A96(X + Pad(0))
End Sub

Private Sub A96(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A97(X + Pad(0))
End Sub

Private Sub A97(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A98(X + Pad(0))
End Sub

Private Sub A98(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A99(X + Pad(0))
End Sub

Private Sub A99(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
  Call A100(X + Pad(0))
End Sub

Private Sub A100(ByVal X As Long)
  On Error Resume Next
  Dim Pad(0 To 4000) As Long
  Pad(X Mod 4000) = X
End Sub

Function Main() As Long
  Call Down(1)
  If (Deepest > 10) Then Main = Err.Number Else Main = -1
End Function
