Attribute VB_Name = "AsmNames"
' The names of the x86-64 registers in an Asm block (DESIGN.md "Asm").
Option Explicit

' A warning when no program knows the attribute Name (01-language.md "Attribute").
Public Sub WarnAttribute(ByVal Diag As Diagnostics, ByVal Module As SourceModule, ByVal LineNo As Long, ByVal Name As String)
    If Module.IsLibrary Then Exit Sub
    If InStr(Name, ".") > 0 Then Name = Mid$(Name, InStr(Name, ".") + 1)
    If InStr(" vb_name vb_globalnamespace vb_creatable vb_predeclaredid vb_exposed vb_customizable vb_templatederived vb_control vb_ext_key " & _
        "vb_description vb_vardescription vb_helpid vb_varhelpid vb_helpfile vb_memberflags vb_varmemberflags vb_procdata vb_varprocdata " & _
        "vb_usermemid vb_varusermemid vb_mscallback vb_base vb_docprop vb_pagesetup ", " " & LCase$(Name) & " ") > 0 Then Exit Sub
    If InStr(LCase$(Name), "vb_procdata.") = 1 Or InStr(LCase$(Name), "vb_varprocdata.") = 1 Then Exit Sub
    Diag.Warn Module.FileName, LineNo, "the attribute " & Name & " is not known; it has no effect"
End Sub

' The register that Name (in small letters) names or is a part of: rax for al, ah, ax, eax and rax, xmm3 for ymm3; "" when it is none.
Public Function AsmRegister(ByVal Name As String) As String
    Dim n As String, k As Long
    Select Case Name
    Case "al", "ah", "ax", "eax", "rax": AsmRegister = "rax"
    Case "bl", "bh", "bx", "ebx", "rbx": AsmRegister = "rbx"
    Case "cl", "ch", "cx", "ecx", "rcx": AsmRegister = "rcx"
    Case "dl", "dh", "dx", "edx", "rdx": AsmRegister = "rdx"
    Case "sil", "si", "esi", "rsi": AsmRegister = "rsi"
    Case "dil", "di", "edi", "rdi": AsmRegister = "rdi"
    Case "bpl", "bp", "ebp", "rbp": AsmRegister = "rbp"
    Case "spl", "sp", "esp", "rsp": AsmRegister = "rsp"
    Case Else
        If Name Like "r#*" Then
            n = Mid$(Name, 2)
            Select Case Right$(n, 1)
            Case "d", "w", "b": n = Left$(n, Len(n) - 1)
            End Select
            If Not (n Like "#" Or n Like "##") Then Exit Function
            k = CLng(n)
            If k >= 8 And k <= 15 And CStr(k) = n Then AsmRegister = "r" & n
        ElseIf Name Like "[xyz]mm#" Or Name Like "[xyz]mm##" Then
            k = CLng(Mid$(Name, 4))
            If k <= 31 And CStr(k) = Mid$(Name, 4) Then AsmRegister = "xmm" & k
        End If
    End Select
End Function
