' A compiler that is stopped (by the user, or a time limit) cannot remove its work folder in the system's
' temporary folder; the next compiler removes it, once the process that made it has ended (2026-12-15: 1710 such
' folders had piled up). The test script plants the folders; this program only has to compile and run.
Function Main() As Long
  Main = 7
End Function
