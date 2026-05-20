Attribute VB_Name = "Module2"
Sub チョコ停分析()

    Dim i As Long
    Dim j As Long
    Dim lastRow As Long
    Dim ws As Worksheet
    Dim 最終発生日 As Date
    Dim 工程 As String
    Dim 設備名 As String
    Dim 設備の種類 As String
    Dim 車種 As String
    Dim 異常内容 As String
    Dim 要因 As String
    Dim 対策 As String
    Dim ステータス As String
    Dim 発生回数 As Long
    Dim 行 As String
    Dim 処理済み行 As Object

    lastRow = Cells(Rows.Count, "A").End(xlUp).Row + 1 'ヘッダーを除いた最終行を取得

    Range(Cells(4, "A"), Cells(lastRow, "K")).ClearContents

    Set ws = Sheets("停止内容")
    Set 処理済み行 = CreateObject("Scripting.Dictionary")

    i = 5

    Do While ws.Cells(i, "V") <> ""

        If Not 処理済み行.Exists(i) Then  '同じ項目は無視する

            If ws.Cells(i, "V") <> "Close" Then
    
                最終発生日 = DateSerial(ws.Cells(i, "B"), ws.Cells(i, "C"), ws.Cells(i, "D"))
                工程 = ws.Cells(i, "G")
                設備名 = ws.Cells(i, "H")
                設備の種類 = ws.Cells(i, "I")
                車種 = ws.Cells(i, "J")
                異常内容 = ws.Cells(i, "O")
                要因 = ws.Cells(i, "Q")
                対策 = ws.Cells(i, "S")
                ステータス = ws.Cells(i, "V")
                発生回数 = 1
                行 = CStr(i)
    
                j = i + 1 '重複確認用のループ変数
    
                Do While ws.Cells(j, "V") <> ""
                '工程～ステータス　で全てが一致していた場合の処理(同一停止内容の場合)
                    If ws.Cells(j, "G") = 工程 And ws.Cells(j, "H") = 設備名 And ws.Cells(j, "I") = 設備の種類 And ws.Cells(j, "J") = 車種 And ws.Cells(j, "O") = 異常内容 And ws.Cells(j, "V") = ステータス Then
        
                        最終発生日 = DateSerial(ws.Cells(j, "B"), ws.Cells(j, "C"), ws.Cells(j, "D"))
                        発生回数 = 発生回数 + 1
                        行 = 行 & "." & CStr(j)
                        処理済み行.Add j, True
        
                    End If
      
                    j = j + 1
      
                Loop
     
                lastRow = Cells(Rows.Count, "A").End(xlUp).Row + 1 'ヘッダーを除いた最終行を取得
     
                Cells(lastRow, "A") = 最終発生日
                Cells(lastRow, "B") = 工程
                Cells(lastRow, "C") = 設備名
                Cells(lastRow, "D") = 設備の種類
                Cells(lastRow, "E") = 車種
                Cells(lastRow, "F") = 異常内容
                Cells(lastRow, "G") = 要因
                Cells(lastRow, "H") = 対策
                Cells(lastRow, "I") = 発生回数
                Cells(lastRow, "J") = ステータス
                Cells(lastRow, "K") = 行
     
            End If

        End If

        i = i + 1

    Loop

    With Range("A4:K" & Cells(Rows.Count, "A").End(xlUp).Row).Borders

        .LineStyle = xlContinuous
        .Weight = xlThin
        .ColorIndex = xlAutomatic
    
    End With

End Sub
