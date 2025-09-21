VERSION 5.00
Begin VB.Form frmBoard 
   AutoRedraw      =   -1  'True
   BackColor       =   &H80000017&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "CliniSoft Tetris"
   ClientHeight    =   8040
   ClientLeft      =   4815
   ClientTop       =   1635
   ClientWidth     =   13425
   FillColor       =   &H00FFFFFF&
   ForeColor       =   &H80000014&
   Icon            =   "picBoard.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   536
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   895
   Begin VB.Timer tmrGravity 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   360
      Top             =   1440
   End
   Begin VB.PictureBox pctGameBoard 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      FillColor       =   &H00FFFFFF&
      Height          =   9735
      Left            =   -360
      ScaleHeight     =   649
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   961
      TabIndex        =   0
      Top             =   0
      Width           =   14415
   End
End
Attribute VB_Name = "frmBoard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'-----------------------------
' API DECLARATIONS & CONSTANTS
'-----------------------------
Private Declare Function sndPlaySound Lib "winmm.dll" Alias "sndPlaySoundA" (ByVal lpszSoundName As String, ByVal uFlags As Long) As Long
Private Const SND_SYNC As Long = &H0     ' sync for end game sound
Private Const SND_ASYNC As Long = &H1 ' async for filter intRow sound
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Enum border
     mintCols = 10
     mintintRows = 22
     mintVisibleintRows = mintintRows - 2
    
End Enum

' --- Game Board Size ---

' --- Board Array (intRow, col) ---
Private maintBoard(0 To border.mintintRows - 1, 0 To border.mintCols - 1) As Integer
Private vntPieceColors          As Variant
Private intCellSize             As Integer
' --- Current Piece ---
Private vntCurrentintShape         As Variant
Private intBaseX                As Integer
Private intBaseY As Integer
'-----------------------------
' Returns a 4x4 Tetris piece intShape
'-----------------------------
Public Function GetPiece(ByVal pieceName As String) As Variant

Dim intShape(0 To 3) As Variant
Dim intRow(0 To 3) As Integer
Dim intCounter As Integer
    
    ' Initialize all intRows to 0
    For intCounter = 0 To 3
        intRow(0) = 0: intRow(1) = 0: intRow(2) = 0: intRow(3) = 0
        intShape(intCounter) = intRow
    Next intCounter

    Select Case UCase(pieceName)
        Case "T"
            intShape(1) = Array(0, 1, 1, 1)
            intShape(2) = Array(0, 0, 1, 0)
        Case "I"
            intShape(1) = Array(1, 1, 1, 1)
        Case "O"
            intShape(1) = Array(0, 1, 1, 0)
            intShape(2) = Array(0, 1, 1, 0)
        Case "S"
            intShape(1) = Array(0, 0, 1, 1)
            intShape(2) = Array(0, 1, 1, 0)
        Case "Z"
            intShape(1) = Array(0, 1, 1, 0)
            intShape(2) = Array(0, 0, 1, 1)
        Case "L"
            intShape(1) = Array(0, 1, 0, 0)
            intShape(2) = Array(0, 1, 0, 0)
            intShape(3) = Array(0, 1, 1, 0)
        Case "J"
            intShape(1) = Array(0, 0, 1, 0)
            intShape(2) = Array(0, 0, 1, 0)
            intShape(3) = Array(0, 1, 1, 0)
        Case Else
            MsgBox "Invalid piece name: " & pieceName
    End Select

    GetPiece = intShape
End Function





'-----------------------------
' FORM EVENTS
'-----------------------------
Private Sub Form_Load()
Dim intintRow As Integer
Dim intCol As Integer

    Call ResetBaseLocation
    Call InitColors

    ' Calculate board size
    intCellSize = IIf(Me.ScaleWidth \ border.mintCols < Me.ScaleHeight \ border.mintVisibleintRows, _
                      Me.ScaleWidth \ border.mintCols, Me.ScaleHeight \ border.mintVisibleintRows)

    pctGameBoard.Width = border.mintCols * intCellSize
    pctGameBoard.Height = border.mintVisibleintRows * intCellSize

    ' --- Clear entire board ---
    For intintRow = 0 To border.mintintRows - 1
        For intCol = 0 To border.mintCols - 1
            maintBoard(intintRow, intCol) = 0
        Next
    Next

    ' Seed random once at startup and spawn the first random piece
    Randomize
    Call SpawnNewPiece

    ' Draw initial board and start gravity
    Call Redraw
    tmrGravity.Interval = 1000    ' you can change speed here (ms)
    tmrGravity.Enabled = True
End Sub


Private Sub Form_Resize()
    ' Keep the board centered if window changes size
    Call pctGameBoard.Move((Me.ScaleWidth - pctGameBoard.Width) \ 2, (Me.ScaleHeight - pctGameBoard.Height) \ 2)
    Call Redraw
        tmrGravity.Enabled = (Me.WindowState <> vbMinimized)
    
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
Dim vntRotated As Variant

    Select Case KeyCode
        Case vbKeyLeft
            If CanPlace(vntCurrentintShape, intBaseX - 1, intBaseY) Then intBaseX = intBaseX - 1
        Case vbKeyRight
            If CanPlace(vntCurrentintShape, intBaseX + 1, intBaseY) Then intBaseX = intBaseX + 1
        Case vbKeyDown
            If CanPlace(vntCurrentintShape, intBaseX, intBaseY + 1) Then intBaseY = intBaseY + 1
        Case vbKeyUp
            vntRotated = RotateintShape(vntCurrentintShape)
            If CanPlace(vntRotated, intBaseX, intBaseY) Then vntCurrentintShape = vntRotated
    End Select
    Call Redraw
End Sub

Private Sub tmrGravity_Timer()
Dim intintRowCounter         As Integer
Dim vntEmptyintShape(0 To 3) As Variant
Dim aintintRowintShape(0 To 3)  As Integer

    If CanPlace(vntCurrentintShape, intBaseX, intBaseY + 1) Then
        intBaseY = intBaseY + 1
    Else
        ' --- Lock Piece into maintBoard ---
        If LockPiece(vntCurrentintShape, intBaseX, intBaseY) Then
            Call Redraw
            tmrGravity.Enabled = False
            Call PlaySound(App.Path & "\Tetris intRow win.wav", True)
            MsgBox "Game Over", vbInformation
            End '-- End program
        End If

        ' --- replace current intShape with an empty 4x4 so it won't be drawn during clears ---
        For intintRowCounter = 0 To 3
            vntEmptyintShape(intintRowCounter) = aintintRowintShape
        Next intintRowCounter
        vntCurrentintShape = vntEmptyintShape

        ' Now run clear animation (uses maintBoard only) and spawn next piece
        Call ClearFullRows
        Call SpawnNewPiece
    End If

    Call Redraw
End Sub



'-----------------------------
' GAME LOGIC
'-----------------------------
Private Sub SpawnNewPiece()
    Dim intintShapeIndex As Integer
    Dim pieceNames As Variant  ' must be Variant for Array() to work

    ' Initialize piece names array
    pieceNames = Array("T", "I", "O", "S", "Z", "L", "J")
    
    ' Pick random piece
    intintShapeIndex = Int(Rnd * 7) ' 0..6
    
    ' Get the piece intShape using the GetPiece function
    vntCurrentintShape = GetPiece(pieceNames(intintShapeIndex))

    ' assign a random color and reset spawn location
    vntCurrentintShape = AssignColorTointShape(vntCurrentintShape)
    Call ResetBaseLocation

    ' check spawn collision -> game over
    If Not CanPlace(vntCurrentintShape, intBaseX, intBaseY) Then
        tmrGravity.Enabled = False
        Call PlaySound(App.Path & "\Tetris intRow win.wav", True)
        MsgBox "Game Over", vbInformation
        End
    End If
End Sub




Private Sub ResetBaseLocation()
    intBaseX = (border.mintCols - 4) \ 2
    intBaseY = 0
End Sub

Private Sub Redraw()
Dim intintRow As Integer
Dim intCol As Integer
Dim aintintRow As Integer
Dim intHiddenintRows As Integer

    intHiddenintRows = border.mintintRows - border.mintVisibleintRows

    intCellSize = IIf(pctGameBoard.ScaleWidth \ border.mintCols < pctGameBoard.ScaleHeight \ border.mintVisibleintRows, _
                      pctGameBoard.ScaleWidth \ border.mintCols, pctGameBoard.ScaleHeight \ border.mintVisibleintRows)
    pctGameBoard.Cls

    ' Draw falling piece (DrawintShape maps array->screen)
    Call DrawintShape(vntCurrentintShape, intBaseX, intBaseY)

    ' Draw locked cells: map array intRows -> screen intRows
    For intintRow = 0 To border.mintVisibleintRows - 1
        aintintRow = intintRow + intHiddenintRows
        For intCol = 0 To border.mintCols - 1
            If maintBoard(aintintRow, intCol) <> 0 Then
                Call DrawCell(intCol, intintRow, Abs(maintBoard(aintintRow, intCol)))
            End If
        Next
    Next

    ' Draw grid lines
    Call DrawGrid
End Sub


'-----------------------------
' COLORS & PIECES
'-----------------------------
Private Sub InitColors()
    vntPieceColors = Array(vbRed, vbBlue, vbGreen, vbCyan, RGB(182, 145, 35), vbMagenta, _
                           RGB(255, 128, 0), RGB(128, 0, 255), RGB(0, 128, 128))
End Sub

Private Function AssignColorTointShape(vntBaseintShape As Variant) As Variant
Dim intColorIndex       As Integer
Dim intintRow              As Integer
Dim intCol              As Integer
Dim vntNewintShape(0 To 3) As Variant

    ' NOTE: don't call Randomize here (seeded once at startup in Form_Load)
    intColorIndex = Int(Rnd * (UBound(vntPieceColors) + 1))
    For intintRow = 0 To 3
        Dim vntintRow(0 To 3) As Integer
        For intCol = 0 To 3
            If vntBaseintShape(intintRow)(intCol) = 1 Then
                vntintRow(intCol) = intColorIndex + 1
            Else
                vntintRow(intCol) = 0
            End If
        Next
        vntNewintShape(intintRow) = vntintRow
    Next
    AssignColorTointShape = vntNewintShape
End Function



'-----------------------------
' intShape & BOARD OPERATIONS
'-----------------------------
Private Function RotateintShape(vntintShape As Variant) As Variant
Dim intIterationintRow     As Integer
Dim intIterationCol     As Integer
Dim intintRow(0 To 3)      As Integer
Dim vntRotated(0 To 3)  As Variant

    For intIterationintRow = 0 To 3
        For intIterationCol = 0 To 3
            intintRow(intIterationCol) = vntintShape(3 - intIterationCol)(intIterationintRow)
        Next
        vntRotated(intIterationintRow) = intintRow
    Next
    RotateintShape = vntRotated
End Function

Private Function CanPlace(vntintShape As Variant, X As Integer, y As Integer) As Boolean
Dim intintRow As Integer
Dim intCol As Integer
Dim intBorderRaw As Integer
Dim intBorderCol As Integer

    CanPlace = True
    For intintRow = 0 To 3
        For intCol = 0 To 3
            If vntintShape(intintRow)(intCol) <> 0 Then
                intBorderRaw = y + intintRow   ' array intRow
                intBorderCol = X + intCol
                ' column out-of-bounds
                If intBorderCol < 0 Or intBorderCol > border.mintCols - 1 Then
                    CanPlace = False
                    Exit Function
                End If
                ' intRow below array
                If intBorderRaw > border.mintintRows - 1 Then
                    CanPlace = False
                    Exit Function
                End If
                ' if inside array, check collision
                If intBorderRaw >= 0 Then
                    If maintBoard(intBorderRaw, intBorderCol) <> 0 Then
                        CanPlace = False
                        Exit Function
                    End If
                End If
            End If
        Next
    Next
End Function

Private Function LockPiece(vntintShape As Variant, posX As Integer, posY As Integer) As Boolean
Dim intintRow        As Integer
Dim intCol        As Integer
Dim intBorderRaw  As Integer
Dim intBorderCol  As Integer
Dim blnReachedTop As Boolean
Dim intHiddenintRows As Integer

    blnReachedTop = False
    intHiddenintRows = border.mintintRows - border.mintVisibleintRows

    For intintRow = 0 To 3
        For intCol = 0 To 3
            If vntintShape(intintRow)(intCol) <> 0 Then
                intBorderRaw = posY + intintRow
                intBorderCol = posX + intCol

                ' lock into array if within array bounds
                If intBorderRaw >= 0 And intBorderRaw <= border.mintintRows - 1 _
                   And intBorderCol >= 0 And intBorderCol <= border.mintCols - 1 Then
                    maintBoard(intBorderRaw, intBorderCol) = vntintShape(intintRow)(intCol)
                End If

                ' if the block is in the top hidden buffer -> game over
                If intBorderRaw >= 0 And intBorderRaw < intHiddenintRows Then
                    blnReachedTop = True
                End If
            End If
        Next
    Next

    ' play block impact sound
    Call PlaySound(App.Path & "\Block Impact.wav", False)

    LockPiece = blnReachedTop
End Function

Private Sub ClearFullRows()
Dim intintRow          As Integer
Dim intCol             As Integer
Dim intHiddenintRows   As Integer
Dim aintintRow         As Integer
Dim blnIsFull          As Boolean
Dim intRemove          As Integer

    intHiddenintRows = border.mintintRows - border.mintVisibleintRows

    ' scan visible intRows from bottom to top (screen intRows 0..mintVisibleintRows-1)
    For intintRow = border.mintVisibleintRows - 1 To 0 Step -1
        aintintRow = intintRow + intHiddenintRows

        ' check if this visible intRow (array intRow = aintintRow) is full
        blnIsFull = True
        For intCol = 0 To border.mintCols - 1
            If maintBoard(aintintRow, intCol) <= 0 Then
                blnIsFull = False
                Exit For
            End If
        Next

        If blnIsFull Then
            ' --- visual flash (invert) ---
            For intCol = 0 To border.mintCols - 1
                maintBoard(aintintRow, intCol) = -maintBoard(aintintRow, intCol)
            Next
            Call Redraw

            ' --- play single sound for this intRow (async) ---
            Call PlaySound(App.Path & "\Pause", False)

            DoEvents
            Sleep 200   ' let player see the flash and hear the sound

            ' --- revert flash to normal ---
            For intCol = 0 To border.mintCols - 1
                maintBoard(aintintRow, intCol) = Abs(maintBoard(aintintRow, intCol))
            Next
            Call Redraw
            DoEvents
            Sleep 100

            ' --- shift intRows above (array indices) down one step immediately ---
            For intRemove = aintintRow To 1 Step -1
                For intCol = 0 To border.mintCols - 1
                    maintBoard(intRemove, intCol) = maintBoard(intRemove - 1, intCol)
                Next
            Next

            ' --- clear topmost array intRow ---
            For intCol = 0 To border.mintCols - 1
                maintBoard(0, intCol) = 0
            Next

            ' redraw after the shift so it visually occurs right after the sound
            Call Redraw
            DoEvents
            Sleep 60

            ' because we've pulled intRows down, re-check the same screen intRow index
            intintRow = intintRow + 1
        End If
    Next
End Sub


'-----------------------------
' DRAWING
'-----------------------------
Private Sub DrawGrid()
Dim intGridCol As Integer
Dim intGridRaw As Integer

    For intGridCol = 0 To border.mintCols
        pctGameBoard.Line (intGridCol * intCellSize, 0)-(intGridCol * intCellSize, border.mintVisibleintRows * intCellSize), RGB(200, 200, 200)
    Next
    For intGridRaw = 0 To border.mintVisibleintRows
        pctGameBoard.Line (0, intGridRaw * intCellSize)-(border.mintCols * intCellSize, intGridRaw * intCellSize), RGB(200, 200, 200)
    Next
End Sub

Private Sub DrawCell(intCol As Integer, intintRow As Integer, intColorCode As Integer)
Dim intColCellSize As Integer
Dim intintRowCellSize As Integer
Dim clr            As Long

    If intColorCode <= 0 Then Exit Sub
    clr = IIf(intColorCode - 1 <= UBound(vntPieceColors), vntPieceColors(intColorCode - 1), vbBlack)
    intColCellSize = intCol * intCellSize
    intintRowCellSize = intintRow * intCellSize
    pctGameBoard.FillStyle = 0
    pctGameBoard.FillColor = clr
    pctGameBoard.Line (intColCellSize, intintRowCellSize)-(intColCellSize + intCellSize - 1, intintRowCellSize + intCellSize - 1), clr, BF
End Sub

Private Sub DrawintShape(vntintShape As Variant, posX As Integer, posY As Integer)
Dim intintRow As Integer
Dim intCol As Integer
Dim intColorCode As Integer
Dim intHiddenintRows As Integer
Dim aintintRow As Integer
Dim intVisibleScreen As Integer

    intHiddenintRows = border.mintintRows - border.mintVisibleintRows

    For intintRow = 0 To 3
        For intCol = 0 To 3
            intColorCode = vntintShape(intintRow)(intCol)
            If intColorCode > 0 Then
                aintintRow = posY + intintRow          ' position in maintBoard[] array coordinates
                intVisibleScreen = aintintRow - intHiddenintRows ' convert to screen intRow (0..mintVisibleintRows-1)
                If aintintRow >= 0 And aintintRow <= border.mintintRows - 1 _
                   And intVisibleScreen >= 0 And intVisibleScreen <= border.mintVisibleintRows - 1 Then
                    DrawCell posX + intCol, intVisibleScreen, intColorCode
                End If
            End If
        Next
    Next
End Sub

'-----------------------------
' SOUND
'-----------------------------
Private Sub PlaySound(strFileName As String, Optional blnSync As Boolean = True)
    Call sndPlaySound(strFileName, IIf(blnSync, SND_SYNC, SND_ASYNC))
End Sub






