Attribute VB_Name = "modTetrisCore"
Option Explicit

'SND WINDOWS API DECLARATION
Public Declare Function sndPlaySound Lib "winmm.dll" _
   Alias "sndPlaySoundA" (ByVal lpszSoundName As String, ByVal uFlags As Long) As Long

Public Const SND_SYNC As Long = &H0 'sync for end game sound
Public Const SND_ASYNC As Long = &H1 ' async for filter row sound

' --- Game Board Size ---
Public Const intCols As Integer = 10
Public Const intRows As Integer = 20
Public intCellSize As Integer
 
 ' --- Board Array (row, col) ---
Public intBoard(0 To intRows - 1, 0 To intCols - 1) As Integer
Public vntPieceColors As Variant

' Initialize available colors
Public Sub InitColors()
    vntPieceColors = Array(vbRed, vbBlue, vbGreen, vbCyan, RGB(182, 145, 35), vbMagenta, _
                           RGB(255, 128, 0), RGB(128, 0, 255), RGB(0, 128, 128))
End Sub

' Assign random color to shape
Public Function AssignColorToShape(vntBaseShape As Variant) As Variant
Dim intColorIndex As Integer
Dim intRow As Integer
Dim intCol As Integer
Dim vntNewShape(0 To 3) As Variant

    Call Randomize
    intColorIndex = Int(Rnd * (UBound(vntPieceColors) + 1))
    For intRow = 0 To 3
        Dim vntRow(0 To 3) As Integer
        For intCol = 0 To 3
            If vntBaseShape(intRow)(intCol) = 1 Then
                vntRow(intCol) = intColorIndex + 1
            Else
                vntRow(intCol) = 0
            End If
        Next
        vntNewShape(intRow) = vntRow
    Next
    AssignColorToShape = vntNewShape
End Function

' --- Tetromino Definitions ---
Public Function GetTPiece() As Variant
    GetTPiece = Array(Array(0, 0, 0, 0) _
                , Array(0, 1, 1, 1) _
                , Array(0, 0, 1, 0) _
                , Array(0, 0, 0, 0))
End Function

Public Function GetIPiece() As Variant
    GetIPiece = Array(Array(0, 0, 0, 0) _
          , Array(1, 1, 1, 1) _
          , Array(0, 0, 0, 0) _
          , Array(0, 0, 0, 0))
End Function

Public Function GetOPiece() As Variant
    GetOPiece = Array(Array(0, 0, 0, 0) _
          , Array(0, 1, 1, 0) _
          , Array(0, 1, 1, 0) _
          , Array(0, 0, 0, 0))
End Function

Public Function GetSPiece() As Variant
    GetSPiece = Array(Array(0, 0, 0, 0) _
          , Array(0, 0, 1, 1) _
          , Array(0, 1, 1, 0) _
          , Array(0, 0, 0, 0))
End Function

Public Function GetZPiece() As Variant
    GetZPiece = Array(Array(0, 0, 0, 0) _
          , Array(0, 1, 1, 0) _
          , Array(0, 0, 1, 1) _
          , Array(0, 0, 0, 0))
End Function

Public Function GetLPiece() As Variant
    GetLPiece = Array(Array(0, 0, 0, 0) _
          , Array(0, 1, 0, 0) _
          , Array(0, 1, 0, 0) _
          , Array(0, 1, 1, 0))
End Function

Public Function GetJPiece() As Variant
    GetJPiece = Array(Array(0, 0, 0, 0) _
          , Array(0, 0, 1, 0) _
          , Array(0, 0, 1, 0) _
          , Array(0, 1, 1, 0))
End Function

' --- Rotate Shape (90° clockwise) ---
Public Function RotateShape(vntShape As Variant) As Variant
Dim intIterationRow As Integer
Dim intIterationCol As Integer
Dim vntRotated(0 To 3) As Variant

    For intIterationRow = 0 To 3
        Dim intRow(0 To 3) As Integer
        For intIterationCol = 0 To 3
            intRow(intIterationCol) = vntShape(3 - intIterationCol)(intIterationRow)
        Next
        vntRotated(intIterationRow) = intRow
    Next
    RotateShape = vntRotated
End Function

' --- Check Placement ---
Public Function CanPlace(vntShape As Variant, X As Integer, y As Integer) As Boolean
Dim intRow As Integer
Dim intCol As Integer
Dim intBorderRaw As Integer
Dim intBorderCol As Integer

    CanPlace = True
    For intRow = 0 To 3
        For intCol = 0 To 3
            If vntShape(intRow)(intCol) > 0 Then
                intBorderRaw = y + intRow
                intBorderCol = X + intCol
                If intBorderCol < 0 Or intBorderCol > intCols - 1 Or intBorderRaw > intRows - 1 Then
                    CanPlace = False
                    Exit Function
                End If
                If intBorderRaw >= 0 Then
                    If intBoard(intBorderRaw, intBorderCol) > 0 Then
                        CanPlace = False
                        Exit Function
                    End If
                End If
            End If
        Next
    Next
End Function

' --- Lock Piece Into Board ---
Public Function LockPiece(vntShape As Variant, posX As Integer, posY As Integer) As Boolean
Dim intRow As Integer
Dim intCol As Integer
Dim intBorderRaw As Integer
Dim intBorderCol As Integer
Dim blnReachedTop As Boolean

    blnReachedTop = False
    For intRow = 0 To 3
        For intCol = 0 To 3
            If vntShape(intRow)(intCol) > 0 Then
                intBorderRaw = posY + intRow
                intBorderCol = posX + intCol
                If intBorderRaw >= 0 And intBorderRaw <= intRows - 1 And intBorderCol >= 0 And intBorderCol <= intCols - 1 Then
                    intBoard(intBorderRaw, intBorderCol) = vntShape(intRow)(intCol)
                    If intBorderRaw = 0 Then blnReachedTop = True
                End If
            End If
        Next
    Next
    
      Call PlaySound(App.Path & "\Block Impact.wav", False)
    LockPiece = blnReachedTop
End Function

' --- Clear Full Rows ---
Public Sub ClearFullRows()
Dim intRow As Integer
Dim intCol As Integer
Dim intRemoveRow As Integer
Dim blnFullRow As Boolean

    For intRow = intRows - 1 To 0 Step -1
        blnFullRow = True
        For intCol = 0 To intCols - 1
            If intBoard(intRow, intCol) = 0 Then blnFullRow = False: Exit For
        Next
        If blnFullRow Then
            For intRemoveRow = intRow To 1 Step -1
                For intCol = 0 To intCols - 1
                    intBoard(intRemoveRow, intCol) = intBoard(intRemoveRow - 1, intCol)
                Next
            Next
            For intCol = 0 To intCols - 1
                intBoard(0, intCol) = 0
            Next
            intRow = intRow + 1
          Call PlaySound(App.Path & "\Pause.wav")
        End If
    Next
End Sub

' --- Draw Grid ---
Public Sub DrawGrid(PicBoard As Object)
Dim intGridCol As Integer
Dim intGridRaw As Integer

    For intGridCol = 0 To intCols
        PicBoard.Line (intGridCol * intCellSize, 0)-(intGridCol * intCellSize, intRows * intCellSize), RGB(200, 200, 200)
    Next
    For intGridRaw = 0 To intRows
        PicBoard.Line (0, intGridRaw * intCellSize)-(intCols * intCellSize, intGridRaw * intCellSize), RGB(200, 200, 200)
    Next
End Sub

' --- Draw Single Cell ---
Public Sub DrawCell(PicBoard As Object, intCol As Integer, intRow As Integer, intColorCode As Integer)
Dim intColCellSize As Integer
Dim intRowCellSize As Integer
Dim clr As Long

    If intColorCode <= 0 Then Exit Sub
    clr = IIf(intColorCode - 1 <= UBound(vntPieceColors), vntPieceColors(intColorCode - 1), vbBlack)
    intColCellSize = intCol * intCellSize
    intRowCellSize = intRow * intCellSize
    PicBoard.FillStyle = 0
    PicBoard.FillColor = clr
    PicBoard.Line (intColCellSize, intRowCellSize)-(intColCellSize + intCellSize - 1, intRowCellSize + intCellSize - 1), clr, BF
End Sub

' --- Draw Shape (4x4) ---
Public Sub DrawShape(PicBoard As Object, vntShape As Variant, posX As Integer, posY As Integer)
Dim intRow As Integer
Dim intCol As Integer
Dim intPosCol As Integer
Dim intPosRow As Integer
Dim clr As Long

    For intRow = 0 To 3
        For intCol = 0 To 3
            If vntShape(intRow)(intCol) > 0 Then
                clr = vntPieceColors(vntShape(intRow)(intCol) - 1)
                intPosCol = (posX + intCol) * intCellSize
                intPosRow = (posY + intRow) * intCellSize
                PicBoard.FillStyle = 0
                PicBoard.FillColor = clr
                PicBoard.Line (intPosCol, intPosRow)-(intPosCol + intCellSize - 1, intPosRow + intCellSize - 1), clr, BF
            End If
        Next
    Next
End Sub

Public Sub PlaySound(strFileName As String, Optional blnSync As Boolean = True)
    Call sndPlaySound(strFileName, IIf(blnSync, SND_SYNC, SND_ASYNC))
End Sub
