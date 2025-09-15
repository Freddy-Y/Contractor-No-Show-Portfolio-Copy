
Sub GetTotalFlaggers()
    Dim Week As Worksheet
    Dim RightIndex As Integer
    Dim BottomIndex As Integer
    Dim TotalRequested As Long
    Dim TotalAssigned As Long

    TotalRequested = 0
    TotalAssigned = 0
    
    For Each Week In ThisWorkbook.Worksheets
        Dim ColumnIndex As Integer
        Dim AccountTotalsColumn As Integer
        Dim WeeklyRequestedCell As Range
        Dim WeeklySuppliedCell As Range
        
        AccountTotalsColumn = -1
        
        If Not Right(Week.Name, 5) = "Chart" Then
            RightIndex = Cells(2, Columns.Count).End(xlToLeft).Column
            For ColumnIndex = 1 To RightIndex
                If Cells(2, ColumnIndex).Value2 = "Account Totals" Then
                    AccountTotalsColumn = ColumnIndex
                    Exit For
                End If
            Next
            
            If AccountTotalsColumn = -1 Then
                MsgBox "Error: Cannot find the column that reads 'Account Totals' for sheet " & Week.Name
            
            Else
                BottomIndex = Cells(Rows.Count, AccountTotalsColumn).End(xlUp).Row
                
                Set WeeklyRequestedCell = Cells(BottomIndex, AccountTotalsColumn)
                Set WeeklySuppliedCell = Cells(BottomIndex, AccountTotalsColumn + 1)
                
                If IsEmpty(WeeklyRequestedCell) Then
                    MsgBox "Error: The sheet " & Week.Name & " had an unexpected empty cell at Row " & CStr(BottomIndex) & ", Column " & CStr(AccountTotalsColumn)
                Else
                    TotalRequested = TotalRequested + CInt(WeeklyRequestedCell.Value2)
                End If
                
                If IsEmpty(WeeklySuppliedCell) Then
                    MsgBox "Error: The sheet " & Week.Name & " had an unexpected empty cell at Row " & CStr(BottomIndex) & ", Column " & CStr(AccountTotalsColumn + 1)
                Else
                    TotalSupplied = TotalSupplied + CInt(WeeklySuppliedCell.Value2)
                End If
            End If
        End If
    Next Week
    
    MsgBox "Total # of Construction Flaggers Requested: " & CStr(TotalRequested) & vbCrLf & "Total # of Construction Flaggers Supplied: " & CStr(TotalSupplied)
End Sub
