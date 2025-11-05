Sub critical_path()
    Cells(3, 3).Select
    Dim i
    Dim j
    Dim e_from
    Dim e_to
    Dim e_cost
    
    e_from = 0
    e_to = 0
    e_cost = 0
    
    j = 0
    Do
    i = 0
        Do
            If Selection <> "" Then
            
            Range("q3").Offset(e_from, 0).Value = Cells(Selection.Row, 2).Value
            e_to = e_to + 1
            Range("q3").Offset(e_from, e_to).Value = Cells(2, Selection.Column).Value
            e_from = e_from + 1
            e_to = 0
            Range("s3").Offset(e_cost, 0).Value = Selection.Value
            e_cost = e_cost + 1
            
            End If
        Selection.Offset(0, 1).Select
        i = i + 1
        Loop While i < 11
    Selection.Offset(1, -11).Select
    j = j + 1
    Loop While j < 11
    Cells(1, 1).Select
End Sub
