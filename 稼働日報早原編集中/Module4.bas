Attribute VB_Name = "Module4"
Sub 最終行ジャンプfor稼働集計()

    Dim 最終行 As Long

    最終行 = Cells(Rows.Count, "G").End(xlUp).Row

    Cells(最終行, "A").Select

End Sub
