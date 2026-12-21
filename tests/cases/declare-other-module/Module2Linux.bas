Attribute VB_Name = "Module2"
' Linux's version of Module2 (Linux has no kernel32's GetTickCount): the Public Declare named GetTickCount is
' libc's getpid, which is never 0; Module1 is the same as on Windows.
Option Explicit
Public Declare Function GetTickCount Lib "libc.so.6" Alias "getpid" () As Long
