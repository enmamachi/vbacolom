# vbacolom
kolom dan baris 
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    ' Membersihkan warna sebelumnya agar tidak permanen
    Cells.FormatConditions.Delete
    
    ' Membuat aturan baru untuk baris dan kolom yang aktif
    With Target.EntireRow.FormatConditions.Add(Type:=xlExpression, Formula1:="=TRUE")
        .Interior.Color = RGB(230, 240, 255) ' Warna biru muda untuk baris
    End With
    
    With Target.EntireColumn.FormatConditions.Add(Type:=xlExpression, Formula1:="=TRUE")
        .Interior.Color = RGB(230, 240, 255) ' Warna biru muda untuk kolom
    End With
End Sub
