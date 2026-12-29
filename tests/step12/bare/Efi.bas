Attribute VB_Name = "Efi"
' A UEFI program (README.md): it writes with the firmware's text output.
Option Explicit

Public Type TableHeader
    Signature As LongLong
    Revision As Long
    HeaderSize As Long
    Crc As Long
    Reserved As Long
End Type

' EFI_SYSTEM_TABLE, as far as it is used here
Public Type SystemTable
    Header As TableHeader
    FirmwareVendor As LongPtr
    FirmwareRevision As Long
    ConsoleInHandle As LongPtr
    ConIn As LongPtr
    ConsoleOutHandle As LongPtr
    ConOut As LongPtr
    StandardErrorHandle As LongPtr
    StdErr As LongPtr
    RuntimeServices As LongPtr
    BootServices As LongPtr
End Type

Private mOut As LongPtr
Private mFailed As Long
Private mShown As Long
#If FAIL Then
Private mExit As LongPtr
Private mExitAt As LongPtr
Private mIn As LongPtr
#End If

Public Function Main(ByVal Image As LongPtr, ByRef Table As SystemTable) As LongLong
    Dim key As Long
    mOut = Table.ConOut
    Call CallFirmware(MemLongLong(mOut + 48), mOut, 0)              ' ClearScreen
    WriteText StrPtr("Main of a UEFI program made by UBE. The firmware is of ")
    WriteText Table.FirmwareVendor
    NewLine
    NewLine
#If FAIL Then
    mExitAt = Table.BootServices + 216                              ' Exit: called by way of ShowExit
    mExit = MemLongLong(mExitAt)
    mIn = Table.ConIn
    MemLongLong(mExitAt) = AddressOf ShowExit
  #If FAIL = 2 Then
    WriteText StrPtr("Now End ...")
    NewLine
    End
  #End If
    WriteText StrPtr("Now a division by zero ...")
    NewLine
    key = 10 \ mFailed
    WriteText StrPtr("this must not be seen")
#End If
    RunChecks
    NewLine
    NewLine
    WriteText StrPtr("Failed: ")
    WriteNumber mFailed
    NewLine
    WriteText StrPtr("Type a key: ")
    Do While CallFirmware(MemLongLong(Table.ConIn + 8), Table.ConIn, VarPtr(key)) <> 0      ' ReadKeyStroke
    Loop
    WriteNumber (key And &HFFFF0000) \ 65536
    WriteText StrPtr(" ")
    WriteNumber key And &HFFFF&
    NewLine
    Main = mFailed
End Function

Public Sub Report(ByVal Number As Long, ByVal Good As Boolean)
    WriteNumber Number
    If Good Then WriteText StrPtr(" ok  ") Else WriteText StrPtr(" WRONG  "): mFailed = mFailed + 1
    mShown = mShown + 1
    If mShown Mod 9 = 0 Then NewLine
End Sub

#If FAIL Then
' The firmware's Exit for this test: shows the status with which the program ends, and waits for a key.
Private Function ShowExit(ByVal Image As LongPtr, ByVal Status As LongLong) As LongLong
    Dim i As Long, digit As Long
    MemLongLong(mExitAt) = mExit
    WriteText StrPtr("Exit with the status ")
    For i = 1 To 16
        digit = MemByte(VarPtr(Status) + (16 - i) \ 2)
        If i Mod 2 = 1 Then digit = digit \ 16 Else digit = digit And 15
        digit = digit + Asc("0")
        If digit > Asc("9") Then digit = digit + 7
        WriteText VarPtr(digit)
    Next
    NewLine
    WriteText StrPtr("Type a key: ")
    Do While CallFirmware(MemLongLong(mIn + 8), mIn, VarPtr(digit)) <> 0
    Loop
    ShowExit = CallFirmware(mExit, Image, Status)
End Function
#End If

Private Sub WriteText(ByVal Text As LongPtr)
    Call CallFirmware(MemLongLong(mOut + 8), mOut, Text)            ' OutputString
End Sub

Private Sub NewLine()
    WriteText StrPtr(vbCrLf)
End Sub

Private Sub WriteNumber(ByVal N As Long)
    Dim one As Long
    If N < 0 Then WriteText StrPtr("-"): N = -N
    If N > 9 Then WriteNumber N \ 10
    one = Asc("0") + N Mod 10           ' the character, and the 0 that ends the text
    WriteText VarPtr(one)
End Sub

' Calls the function at Fn as the firmware wants it: the arguments in rcx, rdx, r8 and r9 (the last two 0), and 32 bytes of the stack for its own use.
Private Function CallFirmware(ByVal Fn As LongPtr, ByVal A As LongPtr, ByVal B As LongPtr) As LongPtr
    Dim r As LongPtr
    Asm
        mov rcx, A
        mov rdx, B
        mov rax, Fn
        xor r8d, r8d
        xor r9d, r9d
        sub rsp, 32
        call rax
        add rsp, 32
        mov r, rax
    End Asm
    CallFirmware = r
End Function
