Declare Function GdiplusStartup Lib "gdiplus" (ByRef Token As LongPtr, ByVal InputAddress As LongPtr, ByVal OutputAddress As LongPtr) As Long
Declare Sub GdiplusShutdown Lib "gdiplus" (ByVal Token As LongPtr)
Declare Function GdipCreateMatrix2 Lib "gdiplus" (ByVal M11 As Single, ByVal M12 As Single, ByVal M21 As Single, ByVal M22 As Single, ByVal DX As Single, ByVal DY As Single, ByRef Matrix As LongPtr) As Long
Declare Function GdipGetMatrixElements Lib "gdiplus" (ByVal Matrix As LongPtr, ByVal Elements As LongPtr) As Long
Declare Function GdipDeleteMatrix Lib "gdiplus" (ByVal Matrix As LongPtr) As Long
Sub Main()
  Console.Show
  Dim Token As LongPtr, Matrix As LongPtr, Start(0 To 3) As LongLong, F(0 To 5) As Single, I As Long, S As String
  Start(0) = 1
  Console.WriteLine "startup " & GdiplusStartup(Token, VarPtr(Start(0)), 0)
  Console.WriteLine "create " & GdipCreateMatrix2(1.5, 2.5, 3.5, 4.5, 5.5, 6.5, Matrix) & " " & (Matrix <> 0)
  Console.WriteLine "get " & GdipGetMatrixElements(Matrix, VarPtr(F(0)))
  For I = 0 To 5
    S = S & " " & F(I)
  Next I
  Console.WriteLine "elements" & S
  Console.WriteLine "delete " & GdipDeleteMatrix(Matrix)
  GdiplusShutdown Token
End Sub
