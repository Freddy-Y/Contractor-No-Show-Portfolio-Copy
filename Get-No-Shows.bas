Sub ExtractComments()
    Dim newWB As Workbook
    Set newWB = Workbooks.Add
    newWB.Activate
    
    Dim activeCell As Range
    Set activeCell = newWB.Sheets(1).Range("A1")
    
    Dim offset As Integer
    offset = 0
    Dim commentMadeOnRequested As Boolean
    
    For Each ws In ThisWorkbook.Sheets
        For Each cell In ws.UsedRange
            If Not cell.Comment Is Nothing Then
                commentMadeOnRequested = (cell.Column Mod 2 = 1)             ' Odd Column # indicates comment was made in the "Requested" column

                activeCell.offset(offset, 0).Value = cell.Comment.Text
                activeCell.offset(offset, 1).Value = ws.Cells(cell.Row, 1).Value                        ' Account #
                activeCell.offset(offset, 2).Value = ws.Cells(cell.Row, 9).Value                        ' Request #
                activeCell.offset(offset, 4).Value = ws.Cells(cell.Row, 10)                             ' Quarters
                
                If commentMadeOnRequested Then
                    activeCell.offset(offset, 3).Value = CDate(ws.Cells(2, cell.Column).Value)          ' Date
                    activeCell.offset(offset, 5).Value = cell.Value                                     ' Requested #
                    activeCell.offset(offset, 6).Value = ws.Cells(cell.Row, cell.Column + 1).Value      ' Supplied #
                Else
                    activeCell.offset(offset, 3).Value = CDate(ws.Cells(2, cell.Column - 1).Value2)     ' Date
                    activeCell.offset(offset, 5).Value = ws.Cells(cell.Row, cell.Column - 1).Value      ' Requested #
                    activeCell.offset(offset, 6).Value = cell.Value                                     ' Supplied #
                End If
                
                offset = offset + 1
            End If
            Next
        Next
End Sub
