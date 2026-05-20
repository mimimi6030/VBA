Attribute VB_Name = "Module3"
Sub 稼働情報取得()

    Dim i As Integer
    Dim ws As Worksheet

    '稼働日報を紙で出すなら、これいらないかも

    If Range("M1") = "" Or Range("P1") = "" Or Range("V1") = "" Or Range("Y1") = "" Or Range("AA1") = "" Then

        MsgBox "取得したい直/勤務帯/日付を埋めてください。"
        Exit Sub

    End If

    Set ws = Sheets("稼働集計")

    i = 5

    年 = Range("V1")
    月 = Range("Y1")
    日 = Range("AA1")

    '年月日が一致する所を探す
    Do While ws.Cells(i, 2) <> 年

        i = i + 1

        If i = 5000 Then

            MsgBox "5000行までに" & 年 & "年が見つかりません。"
            Exit Sub

        End If

    Loop

    Do While ws.Cells(i, 3) <> 月

        i = i + 1

        If i = 5000 Then

            MsgBox "5000行までに" & 年 & "年" & 月 & "月が見つかりません。"
            Exit Sub

        End If

    Loop

    Do While ws.Cells(i, 4) <> 日

        i = i + 1

        If i = 5000 Then

            MsgBox "5000行までに" & 年 & "年" & 月 & "月" & 日 & "日が見つかりません。"
            Exit Sub

        End If

    Loop

    Range("E3") = ws.Cells(i, "G") '労働時間
    Range("E4") = ws.Cells(i, "J") '自工程停止
    Range("E5") = ws.Cells(i, "L") '実働時間
    Range("E6") = ws.Cells(i, "M") '稼働時間
    Range("E7") = ws.Cells(i, "N") '設定ラインタクト
    Range("E8") = ws.Cells(i, "O") '実績ラインタクト

    If Range("G4") = ws.Range("Q4") Then

        Range("J4") = ws.Cells(i, "Q") '台数1

    End If

    If Range("G5") = ws.Range("Q5") Then

        Range("J5") = ws.Cells(i, "R") '台数2

    End If

    Range("H15") = ws.Cells(i, "V") '計画停止
    Range("H16") = ws.Cells(i, "W")
    Range("H17") = ws.Cells(i, "X")
    Range("H18") = ws.Cells(i, "Y")
    Range("H19") = ws.Cells(i, "Z") 'ここまで計画停止

    If ws.Cells(i, "AA") <> "" Then '他工程停止

        Range("B26") = ws.Cells(i, "AA")
        Range("F26") = ws.Cells(i, "AB")
        Range("I26") = ws.Cells(i, "AC")

    End If

    If ws.Cells(i, "AD") <> "" Then

        Range("B27") = ws.Cells(i, "AD")
        Range("F27") = ws.Cells(i, "AE")
        Range("I27") = ws.Cells(i, "AF")

    End If

    If ws.Cells(i, "AG") <> "" Then

        Range("B28") = ws.Cells(i, "AG")
        Range("F28") = ws.Cells(i, "AH")
        Range("I28") = ws.Cells(i, "AI")

    End If

    If ws.Cells(i, "AJ") <> "" Then

        Range("B29") = ws.Cells(i, "AJ")
        Range("F29") = ws.Cells(i, "AK")
        Range("I29") = ws.Cells(i, "AL")

    End If

    If ws.Cells(i, "AM") <> "" Then

        Range("B30") = ws.Cells(i, "AM")
        Range("F30") = ws.Cells(i, "AN")
        Range("I30") = ws.Cells(i, "AO")

    End If

    If ws.Cells(i, "AP") <> "" Then

        Range("B31") = ws.Cells(i, "AP")
        Range("F31") = ws.Cells(i, "AQ")
        Range("I31") = ws.Cells(i, "AR")

    End If

    If ws.Cells(i, "AS") <> "" Then

        Range("B32") = ws.Cells(i, "AS")
        Range("F32") = ws.Cells(i, "AT")
        Range("I32") = ws.Cells(i, "AU")

    End If

    If ws.Cells(i, "AV") <> "" Then

        Range("B33") = ws.Cells(i, "AV")
        Range("F33") = ws.Cells(i, "AW")
        Range("I33") = ws.Cells(i, "AX")

    End If

    If ws.Cells(i, "AY") <> "" Then

        Range("B34") = ws.Cells(i, "AY")
        Range("F34") = ws.Cells(i, "AZ")
        Range("I34") = ws.Cells(i, "BA")

    End If

    If ws.Cells(i, "BB") <> "" Then

        Range("B35") = ws.Cells(i, "BB")
        Range("F35") = ws.Cells(i, "BC")
        Range("I35") = ws.Cells(i, "BD")

    End If

End Sub
