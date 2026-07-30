Option Explicit

Private Const GRID_RANGE As String = "B2:E5"
Private Const FLASH_DELAY As Double = 0.06
Private Const FLASH_COUNT As Integer = 1

Private Sub CommandButton_Start_Click()
    Dim cell As Range, grid As Range
    Dim r As Integer, c As Integer, i As Integer
    
    Set grid = Range(GRID_RANGE)
    For Each cell In grid
        cell.Value = 0
    Next cell
    
    Randomize
    For i = 1 To 2
        Do
            r = Int(Rnd() * 4) + 1
            c = Int(Rnd() * 4) + 1
            If grid.Cells(r, c).Value = 0 Then
                grid.Cells(r, c).Value = 2
                Exit Do
            End If
        Loop
    Next i
    
    StyleGrid
End Sub

Private Sub CommandButton_Stop_Click()
    Dim cell As Range
    For Each cell In Range(GRID_RANGE)
        cell.Value = 0
    Next cell
    StyleGrid
End Sub

Private Sub CommandButton_Left_Click(): MoveAndCombine "Left": End Sub
Private Sub CommandButton_Right_Click(): MoveAndCombine "Right": End Sub
Private Sub CommandButton_Up_Click(): MoveAndCombine "Up": End Sub
Private Sub CommandButton_Down_Click(): MoveAndCombine "Down": End Sub

Private Sub FlashCell(ByVal c As Range)
    Dim i As Integer
    If c Is Nothing Then Exit Sub
    
    For i = 1 To FLASH_COUNT
        c.Interior.Color = RGB(255, 255, 120)
        DoEvents
        Application.Wait Now + TimeSerial(0, 0, FLASH_DELAY)
        StyleGrid
    Next i
End Sub

Private Sub MoveAndCombine(ByVal dir As String)
    Dim grid As Range: Set grid = Range(GRID_RANGE)
    Dim r As Integer, c As Integer, target As Integer
    Dim merged(1 To 4, 1 To 4) As Boolean
    Dim oldState As String, newState As String
    
    oldState = GetGridState()
    Dim i As Integer, j As Integer
    For i = 1 To 4: For j = 1 To 4: merged(i, j) = False: Next j: Next i
    
    Select Case dir
        Case "Left"
            For r = 1 To 4
                For c = 2 To 4
                    If grid.Cells(r, c).Value <> 0 Then
                        target = c
                        Do While target > 1 And grid.Cells(r, target - 1).Value = 0
                            grid.Cells(r, target - 1).Value = grid.Cells(r, target).Value
                            grid.Cells(r, target).Value = 0
                            target = target - 1
                        Loop
                        If target > 1 Then
                            If grid.Cells(r, target - 1).Value = grid.Cells(r, target).Value And Not merged(r, target - 1) Then
                                grid.Cells(r, target - 1).Value = grid.Cells(r, target - 1).Value * 2
                                grid.Cells(r, target).Value = 0
                                merged(r, target - 1) = True
                                FlashCell grid.Cells(r, target - 1)
                            End If
                        End If
                    End If
                Next c
            Next r
            
        Case "Right"
            For r = 1 To 4
                For c = 3 To 1 Step -1
                    If grid.Cells(r, c).Value <> 0 Then
                        target = c
                        Do While target < 4 And grid.Cells(r, target + 1).Value = 0
                            grid.Cells(r, target + 1).Value = grid.Cells(r, target).Value
                            grid.Cells(r, target).Value = 0
                            target = target + 1
                        Loop
                        If target < 4 Then
                            If grid.Cells(r, target + 1).Value = grid.Cells(r, target).Value And Not merged(r, target + 1) Then
                                grid.Cells(r, target + 1).Value = grid.Cells(r, target + 1).Value * 2
                                grid.Cells(r, target).Value = 0
                                merged(r, target + 1) = True
                                FlashCell grid.Cells(r, target + 1)
                            End If
                        End If
                    End If
                Next c
            Next r
            
        Case "Up"
            For c = 1 To 4
                For r = 2 To 4
                    If grid.Cells(r, c).Value <> 0 Then
                        target = r
                        Do While target > 1 And grid.Cells(target - 1, c).Value = 0
                            grid.Cells(target - 1, c).Value = grid.Cells(target, c).Value
                            grid.Cells(target, c).Value = 0
                            target = target - 1
                        Loop
                        If target > 1 Then
                            If grid.Cells(target - 1, c).Value = grid.Cells(target, c).Value And Not merged(target - 1, c) Then
                                grid.Cells(target - 1, c).Value = grid.Cells(target - 1, c).Value * 2
                                grid.Cells(target, c).Value = 0
                                merged(target - 1, c) = True
                                FlashCell grid.Cells(target - 1, c)
                            End If
                        End If
                    End If
                Next r
            Next c
            
        Case "Down"
            For c = 1 To 4
                For r = 3 To 1 Step -1
                    If grid.Cells(r, c).Value <> 0 Then
                        target = r
                        Do While target < 4 And grid.Cells(target + 1, c).Value = 0
                            grid.Cells(target + 1, c).Value = grid.Cells(target, c).Value
                            grid.Cells(target, c).Value = 0
                            target = target + 1
                        Loop
                        If target < 4 Then
                            If grid.Cells(target + 1, c).Value = grid.Cells(target, c).Value And Not merged(target + 1, c) Then
                                grid.Cells(target + 1, c).Value = grid.Cells(target + 1, c).Value * 2
                                grid.Cells(target, c).Value = 0
                                merged(target + 1, c) = True
                                FlashCell grid.Cells(target + 1, c)
                            End If
                        End If
                    End If
                Next r
            Next c
    End Select
    
    newState = GetGridState()
    
    If oldState <> newState Then
        AddRandomTile
    End If
    
    StyleGrid
End Sub

Private Function GetGridState() As String
    Dim cell As Range
    Dim s As String: s = ""
    For Each cell In Range(GRID_RANGE)
        s = s & cell.Value & "|"
    Next cell
    GetGridState = s
    
End Function

Private Sub AddRandomTile()
    Dim grid As Range: Set grid = Range(GRID_RANGE)
    Dim emptyCells() As Range
    Dim r As Integer, c As Integer, n As Integer, pick As Integer
    
    ReDim emptyCells(1 To 16)
    n = 0
    
    For r = 1 To 4
        For c = 1 To 4
            If grid.Cells(r, c).Value = 0 Then
                n = n + 1
                Set emptyCells(n) = grid.Cells(r, c)
            End If
        Next c
    Next r
    
    If n > 0 Then
        Randomize
        pick = Int(Rnd() * n) + 1
        emptyCells(pick).Value = 2
    End If
End Sub

Private Sub StyleGrid()
    Dim cell As Range, v As Variant, bg As Long
    
    For Each cell In Range(GRID_RANGE)
        v = cell.Value
        
        With cell
            .Font.Bold = True
            .Font.Size = 18
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
        
        bg = RGB(205, 193, 180)
        
        If IsNumeric(v) Then
            Select Case v
                Case 0: bg = RGB(205, 193, 180)
                Case 2: bg = RGB(238, 228, 218)
                Case 4: bg = RGB(237, 224, 200)
                Case 8: bg = RGB(242, 177, 121)
                Case 16: bg = RGB(245, 149, 99)
                Case 32: bg = RGB(246, 124, 95)
                Case 64: bg = RGB(246, 94, 59)
                Case 128: bg = RGB(237, 207, 114)
                Case 256: bg = RGB(237, 204, 97)
                Case 512: bg = RGB(237, 200, 80)
                Case 1024: bg = RGB(237, 197, 63)
                Case 2048: bg = RGB(237, 194, 46)
                Case Else: bg = RGB(60, 58, 50)
            End Select
        End If
        
        cell.Interior.Color = bg
        
        If IsNumeric(v) And v >= 8 Then
            cell.Font.Color = RGB(255, 255, 255)
        Else
            cell.Font.Color = RGB(119, 110, 101)
        End If
    Next cell
End Sub

Private Sub CheckGameOver()
    Dim grid As Range: Set grid = Range(GRID_RANGE)
    Dim r As Integer, c As Integer
    
    For r = 1 To 4
        For c = 1 To 4
            If grid.Cells(r, c).Value = 0 Then Exit Sub
        Next c
    Next r
    
    For r = 1 To 4
        For c = 1 To 4
            If r < 4 Then
                If grid.Cells(r, c).Value = grid.Cells(r + 1, c).Value Then Exit Sub
            End If
            If c < 4 Then
                If grid.Cells(r, c).Value = grid.Cells(r, c + 1).Value Then Exit Sub
            End If
        Next c
    Next r
    
    MsgBox "Game Over! No more moves available.", vbExclamation, "2048"

End Sub

Private Sub CheckWin()
    Dim cell As Range
    For Each cell In Range(GRID_RANGE)
        If cell.Value = 2048 Then
            MsgBox "You Win!", vbInformation, "2048"
            Exit Sub
        End If
    Next cell
End Sub
