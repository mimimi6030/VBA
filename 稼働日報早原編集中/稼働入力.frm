VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} 稼働入力 
   Caption         =   "稼働情報を入力してください"
   ClientHeight    =   10656
   ClientLeft      =   36
   ClientTop       =   156
   ClientWidth     =   8376
   OleObjectBlob   =   "稼働入力.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "稼働入力"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private 復元中 As Boolean

Private Sub CommandButton1_Click() '入力を押した際の処理

    Dim i As Integer
    Dim j As Integer
    Dim k As Integer
    Dim ws As Worksheet
    Dim 最終行 As Long
    Dim ans As VbMsgBoxResult
    Dim 同日同直上書き As Boolean
    
    Dim wsSrc As Worksheet
    Dim wsDst As Worksheet
    Dim srcRow As Long
    Dim dstRow As Long
    Dim delRow As Long
    Dim lastStopRow As Long


    Set ws = Sheets("稼働集計")
    Set wsSrc = ThisWorkbook.Worksheets("入力")
    Set wsDst = ThisWorkbook.Worksheets("停止内容")

    '空白が無いか確認
    For i = 1 To 8
        If Controls("TextBox" & i) = "" Then
            MsgBox "未入力の箇所があります"
            Exit Sub
        End If
    Next i

    If OptionButton1 = False And OptionButton2 = False Then
        MsgBox "直が選択されていません。"
        Exit Sub
    End If

    If OptionButton3 = False And OptionButton4 = False Then
        MsgBox "勤務帯が選択されていません。"
        Exit Sub
    End If

    If Not IsTimeFormat(Me.TextBox10.Value) Then
        MsgBox "時間は「○○：○○」形式で入力してください。", vbCritical
        Exit Sub
    End If

    If Not IsTimeFormat(Me.TextBox11.Value) Then
        MsgBox "時間は「○○：○○」形式で入力してください。", vbCritical
        Exit Sub
    End If

    i = 5

    年 = TextBox1.Value
    月 = TextBox2.Value
    日 = TextBox3.Value

    '年月日が一致する所を探す
    Do While ws.Cells(i, 2) <> 年
        i = i + 1

        If i = 5000 Then
            MsgBox "稼働集計シートの5000行までに" & 年 & "年が見つかりません。"
        Exit Sub
    End If

    Loop

    Do While ws.Cells(i, 3) <> 月
        i = i + 1

    If i = 5000 Then
        MsgBox "稼働集計シートの5000行までに" & 年 & "年" & 月 & "月が見つかりません。"
        Exit Sub
    End If

    Loop

    Do While ws.Cells(i, 4) <> 日
        i = i + 1

    If i = 5000 Then
        MsgBox "稼働集計シートの5000行までに" & 年 & "年" & 月 & "月" & 日 & "日が見つかりません。"
        Exit Sub
    End If

    Loop

    '夜勤だった場合、入力行を1つ下に設定
    If OptionButton4 = True Then
        i = i + 1
        勤務帯 = "N"
    Else
        勤務帯 = "D"
    End If

    '直を判定
    If OptionButton1 = True Then
        直 = "A"
    Else
        直 = "B"
    End If

    '同日同直の稼働情報がすでに入力されている場合は上書き確認
    If Trim(CStr(ws.Cells(i, "F").Value)) = 直 Then

        同日同直上書き = True

        ans = MsgBox( _
            年 & "年" & 月 & "月" & 日 & "日の" & 勤務帯 & "勤には、" & vbCrLf & _
            "すでに " & 直 & "直 の稼働情報が入力されています。" & vbCrLf & vbCrLf & _
            "このまま入力すると、既存の稼働情報が上書きされます。" & vbCrLf & _
            "また、停止内容シートにある同じ日付・同じ直の停止内容もすべて削除されます。" & vbCrLf & vbCrLf & _
            "上書きしてもよろしいですか？", _
            vbExclamation + vbYesNo, _
            "稼働情報の上書き確認")

        If ans = vbNo Then Exit Sub

    End If

    'パスワード"TH"で保護解除
    ws.Unprotect Password:="TH"
    wsSrc.Unprotect Password:="TH"
    wsDst.Unprotect Password:="TH"

    '車種①の入力行を探す
    If TextBox6.Value <> 0 Then
        j = 56 'BD列からループ

        Do While ws.Cells(4, j) <> Replace(Label12.Caption, "生産台数", "")
            j = j + 1

            If j = 100 Then
                MsgBox Replace(Label12.Caption, "生産台数", "") & "の入力先が4行目に見つかりません。"
                Exit Sub
            End If
        Loop

        '車種①を表へ入力
        ws.Cells(i, j) = TextBox6.Value
    End If

    '車種②の入力行を探す
    If TextBox7.Value <> 0 Then
        k = 56

        Do While ws.Cells(4, k) <> Replace(Label13.Caption, "生産台数", "")
            k = k + 1

            If k = 100 Then
                MsgBox Replace(Label13.Caption, "生産台数", "") & "の入力先が4行目に見つかりません。"
                Exit Sub
            End If
        Loop

        '車種②を表へ入力
        ws.Cells(i, k) = TextBox7.Value
    End If

    ws.Cells(i, "F") = 直 '直
    ws.Cells(i, "G") = TextBox4.Value '労働時間
    ws.Cells(i, "BD") = TextBox10.Value '生産開始時刻
    ws.Cells(i, "BE") = TextBox11.Value '生産終了時刻
    ws.Cells(i, "BF") = TextBox12.Value '生産時間
    ws.Cells(i, "H") = Range("H22") '計画停止
    ws.Cells(i, "I") = Range("H24") '他部門突発停止
    ws.Cells(i, "J") = TextBox5.Value '自工程停止
    ws.Cells(i, "K") = Range("H38") '他工程停止
    ws.Cells(i, "L") = ws.Cells(i, "BF") - ws.Cells(i, "H") - ws.Cells(i, "I") '実働時間
    ws.Cells(i, "M") = ws.Cells(i, "L") - ws.Cells(i, "J") - ws.Cells(i, "K") '稼働時間
    ws.Cells(i, "N") = TextBox8.Value '設定ラインタクト
    ws.Cells(1, "N") = TextBox8.Value 'N1セルに設定ラインタクト記憶させる
    ws.Cells(i, "O") = Round(ws.Cells(i, "L") / (CDbl(TextBox6.Value) + CDbl(TextBox7.Value)), 2) '実績ラインタクト
    ws.Cells(i, "P") = Fix(ws.Cells(i, "L") - ((CDbl(TextBox6.Value) + CDbl(TextBox7.Value)) * ws.Cells(i, "N") + ws.Cells(i, "J") + ws.Cells(i, "K"))) '不明時間
    ws.Cells(i, "Q") = Round((ws.Cells(i, "L") - ws.Cells(i, "J")) / ws.Cells(i, "L"), 4) '稼働率
    ws.Cells(i, "R") = Range("BC4") '記入者
    ws.Cells(i, "S") = Range("H15") '計画停止(ミーティング)
    ws.Cells(i, "T") = Range("H16") '計画停止(品質確認)
    ws.Cells(i, "U") = Range("H17") '計画停止(生産調整)
    ws.Cells(i, "V") = Range("H18") '計画停止(始終業点検)
    ws.Cells(i, "W") = Range("H19") '計画停止(ライン形態)
    ws.Cells(i, "X") = Range("H20") '計画停止(給水タイム)
    ws.Cells(i, "Y") = Range("H21") '計画停止(棚卸)

    If Range("B27") <> "" Then '他工程停止①の内訳
        ws.Cells(i, "Z") = Range("B27")
        ws.Cells(i, "AA") = Format(Range("F27"), "hh:mm")
        ws.Cells(i, "AB") = Range("I27")
    End If

    If Range("B28") <> "" Then '他工程停止②の内訳
        ws.Cells(i, "AC") = Range("B28")
        ws.Cells(i, "AD") = Format(Range("F28"), "hh:mm")
        ws.Cells(i, "AE") = Range("I28")
    End If

    If Range("B29") <> "" Then '他工程停止③の内訳
        ws.Cells(i, "AF") = Range("B29")
        ws.Cells(i, "AG") = Format(Range("F29"), "hh:mm")
        ws.Cells(i, "AH") = Range("I29")
    End If

    If Range("B30") <> "" Then '他工程停止④の内訳
        ws.Cells(i, "AI") = Range("B30")
        ws.Cells(i, "AJ") = Format(Range("F30"), "hh:mm")
        ws.Cells(i, "AK") = Range("I30")
    End If

    If Range("B31") <> "" Then '他工程停止⑤の内訳
        ws.Cells(i, "AL") = Range("B31")
        ws.Cells(i, "AM") = Format(Range("F31"), "hh:mm")
        ws.Cells(i, "AN") = Range("I31")
    End If

    If Range("B32") <> "" Then '他工程停止⑥の内訳
        ws.Cells(i, "AO") = Range("B32")
        ws.Cells(i, "AP") = Format(Range("F32"), "hh:mm")
        ws.Cells(i, "AQ") = Range("I32")
    End If

    If Range("B33") <> "" Then '他工程停止⑦の内訳
        ws.Cells(i, "AR") = Range("B33")
        ws.Cells(i, "AS") = Format(Range("F33"), "hh:mm")
        ws.Cells(i, "AT") = Range("I33")
    End If

    If Range("B34") <> "" Then '他工程停止⑧の内訳
        ws.Cells(i, "AU") = Range("B34")
        ws.Cells(i, "AV") = Format(Range("F34"), "hh:mm")
        ws.Cells(i, "AW") = Range("I34")
    End If

    If Range("B35") <> "" Then '他工程停止⑨の内訳
        ws.Cells(i, "AX") = Range("B35")
        ws.Cells(i, "AY") = Format(Range("F35"), "hh:mm")
        ws.Cells(i, "AZ") = Range("I35")
    End If

    If Range("B36") <> "" Then '他工程停止⑩の内訳
        ws.Cells(i, "BA") = Range("B36")
        ws.Cells(i, "BB") = Format(Range("F36"), "hh:mm")
        ws.Cells(i, "BC") = Range("I36")
    End If

    ws.Activate

    '最新の行をクリック
    最終行 = ws.Cells(ws.Rows.Count, "G").End(xlUp).Row

    ws.Cells(最終行, "A").Select

    '稼働集計への入力完了後、次に日々の日報として、シート"入力"へ反映↓
    Sheets("入力").Activate

    Range("M1") = 直

    If OptionButton3 = True Then
        Range("P1") = "D"
    Else
        Range("P1") = "N"
    End If

    Range("V1") = 年
    Range("Y1") = 月
    Range("AA1") = 日
    Range("Y2") = TextBox10.Value   '生産開始時刻
    Range("Y3") = TextBox11.Value   '生産終了時刻
    Range("AC3") = TextBox12.Value  '生産時間
    Range("E3") = TextBox4.Value    '労働時間
    Range("E4") = TextBox5.Value    '自工程停止
    Range("E7") = TextBox8.Value    '設定ラインタクト
    Range("J4") = TextBox6.Value    '生産台数①
    Range("J5") = TextBox7.Value    '生産台数②

    '一時保存シート内のデータをクリア
    With Sheets("一時保存")
        .Range("B1:B20").ClearContents
        .Range("D1:D20").ClearContents
    End With

    復元中 = False

    '停止内容シートのフィルターを解除
    If wsDst.FilterMode Then
        wsDst.ShowAllData
    End If

    '同日同直の停止情報が入力される場合、停止内容シートの既存データを削除
    If 同日同直上書き = True Then

        lastStopRow = wsDst.Cells(wsDst.Rows.Count, "A").End(xlUp).Row
        For delRow = lastStopRow To 4 Step -1

            If CLng(val(wsDst.Cells(delRow, "B").Value)) = CLng(年) _
                And CLng(val(wsDst.Cells(delRow, "C").Value)) = CLng(月) _
                And CLng(val(wsDst.Cells(delRow, "D").Value)) = CLng(日) _
                And Trim(CStr(wsDst.Cells(delRow, "F").Value)) = 直 Then

                wsDst.Rows(delRow).Delete

            End If

        Next delRow

    End If

    '停止内容シートのA列最終行を取得
    dstRow = wsDst.Cells(wsDst.Rows.Count, "A").End(xlUp).Row

    '4行目より上は使用しない
    If dstRow < 4 Then
        dstRow = 4
    Else
        dstRow = dstRow + 1
    End If

    '入力シートの停止情報を上から順番に停止内容シートへ転記
    srcRow = 15
    Do While wsSrc.Cells(srcRow, "M").Value <> ""

        wsDst.Cells(dstRow, "A").Value = 期を計算(CLng(年), CLng(月))            '期
        wsDst.Cells(dstRow, "B").Value = 年                                     '年
        wsDst.Cells(dstRow, "C").Value = 月                                     '月
        wsDst.Cells(dstRow, "D").Value = 日                                     '日
        wsDst.Cells(dstRow, "E").Value = wsSrc.Cells(1, "P").Value              'D/N
        wsDst.Cells(dstRow, "F").Value = wsSrc.Cells(1, "M").Value              '直
        wsDst.Cells(dstRow, "G").Value = wsSrc.Cells(srcRow, "R").Value         '工程
        wsDst.Cells(dstRow, "H").Value = wsSrc.Cells(srcRow, "X").Value         '設備名
        wsDst.Cells(dstRow, "I").Value = wsSrc.Cells(srcRow, "BI").Value        '設備の種類
        wsDst.Cells(dstRow, "J").Value = wsSrc.Cells(srcRow, "AD").Value        '車種
        wsDst.Cells(dstRow, "K").Value = Hour(wsSrc.Cells(srcRow, "M").Value)   '時
        wsDst.Cells(dstRow, "L").Value = Minute(wsSrc.Cells(srcRow, "M").Value) '分
        wsDst.Cells(dstRow, "M").Value = wsSrc.Cells(srcRow, "P").Value         '時間
        wsDst.Cells(dstRow, "N").Value = wsSrc.Cells(srcRow, "AZ").Value        '区分
        wsDst.Cells(dstRow, "O").Value = wsSrc.Cells(srcRow + 1, "R").Value     '異常内容
        wsDst.Cells(dstRow, "P").Value = wsSrc.Cells(srcRow, "AF").Value        '現象
        wsDst.Cells(dstRow, "Q").Value = wsSrc.Cells(srcRow, "AK").Value        '考えられる要因
        wsDst.Cells(dstRow, "R").Value = wsSrc.Cells(srcRow, "AP").Value        '暫定処置
        wsDst.Cells(dstRow, "S").Value = wsSrc.Cells(srcRow, "AU").Value        '恒久対策
        wsDst.Cells(dstRow, "T").Value = wsSrc.Cells(srcRow, "BG").Value        '系統
        wsDst.Cells(dstRow, "U").Value = wsSrc.Cells(srcRow, "BH").Value        '内容
        wsDst.Cells(dstRow, "V").Value = wsSrc.Cells(srcRow, "BB").Value        'ステータス
        wsDst.Cells(dstRow, "W").Value = wsSrc.Cells(srcRow, "BD").Value        '納期

        srcRow = srcRow + 2
        dstRow = dstRow + 1

    Loop

    Unload Me

    'パスワード"TH"で再保護
    ws.Protect Password:="TH", AllowFormattingColumns:=True, AllowFiltering:=True
    wsSrc.Protect Password:="TH", AllowFormattingColumns:=True, AllowFiltering:=True
    wsDst.Protect Password:="TH", AllowFormattingColumns:=True, AllowFiltering:=True

    Sheets("印刷用").Activate

End Sub

Private Sub CommandButton2_Click() 'クリアを押した際の処理

    Dim i As Integer

    For i = 4 To 8
        Controls("TextBox" & i).Value = "" 'テキストボックスをクリア
    Next

    OptionButton1 = False
    OptionButton2 = False
    OptionButton3 = False
    OptionButton4 = False

    With Sheets("一時保存")
        .Range("B1:B20").ClearContents
        .Range("D1:D20").ClearContents
    End With

    復元中 = False

    TextBox1.SetFocus

End Sub

Private Sub CommandButton3_Click() '一時保存を押した際の処理

    Dim ws As Worksheet
    Set ws = Sheets("一時保存")
    
    '値を保存
    Dim j As Integer
    Dim k As Integer
    Dim ctrl As Object

    'TextBox状態
    For j = 1 To 20
        On Error Resume Next
        Set ctrl = Me.Controls("TextBox" & j)
        On Error GoTo 0

        If Not ctrl Is Nothing Then
            Sheets("一時保存").Range("B" & j).Value = CStr(ctrl.Value)
        End If

        Set ctrl = Nothing
    Next j

    'OptionButton状態
    For k = 1 To 4
        On Error Resume Next
        Set ctrl = Me.Controls("OptionButton" & k)
        On Error GoTo 0
        
        If Not ctrl Is Nothing Then
            Sheets("一時保存").Range("D" & k).Value = CStr(ctrl.Value)
        End If
    
        Set ctrl = Nothing
    Next k

    MsgBox "入力内容を保存しました。"

    Unload Me

End Sub

Private Sub UserForm_Initialize() 'ユーザーフォームが開いた際の処理

    Dim wsSrc As Worksheet
    Dim 今日 As Date
    Dim i As Integer

    Set wsSrc = ThisWorkbook.Worksheets("入力")

    '日付をあらかじめ自動入力。夜勤の場合は始業時の日付になるようにしてる
    If Hour(Time) >= 20 Or Hour(Time) < 7 Then
        今日 = DateAdd("d", -1, Date)
    Else
        今日 = Date
    End If

    TextBox1.Value = Year(今日)
    TextBox2.Value = Month(今日)
    TextBox3.Value = Day(今日)
    TextBox5.Value = WorksheetFunction.Sum(Range("P15:P70"))

    '車種情報をLabel12.13に入れる
    If Range("G4") <> "" Then
        Label12.Caption = Range("G4") & "生産台数"
    Else
        Label12.Caption = "車種情報なし"
        TextBox6.Value = 0
    End If

    If Range("G5") <> "" Then
        Label13.Caption = Range("G5") & "生産台数"
    Else
        Label13.Caption = "車種情報なし"
        TextBox7.Value = 0
    End If

    '設定ラインタクトを前日と同じ値で入力
    If Sheets("稼働集計").Cells(1, "O") <> "" Then
        TextBox8.Value = Sheets("稼働集計").Cells(1, "N")
    End If

    Me.TextBox12.Enabled = False

    With Sheets("一時保存")
        If Application.WorksheetFunction.CountA(.Range("B1:B20")) > 0 Then '←データがある時だけ復元

            復元中 = True

            Dim j As Integer
            Dim k As Integer
            Dim v As Variant
            Dim ctrl As Object

            For j = 1 To 20
                On Error Resume Next
                Set ctrl = Me.Controls("TextBox" & j)
                On Error GoTo 0

                If Not ctrl Is Nothing Then
                    ctrl.Value = CStr(Sheets("一時保存").Range("B" & j).Value)
                End If

                Set ctrl = Nothing
            Next j

            For k = 1 To 4
                On Error Resume Next
                Set ctrl = Me.Controls("OptionButton" & k)
                On Error GoTo 0

                If Not ctrl Is Nothing Then
                    ctrl.Value = CStr(Sheets("一時保存").Range("D" & k).Value)
                End If

                Set ctrl = Nothing
            Next k

        End If
    End With

End Sub

Private Sub OptionButton3_Change() 'D勤選択時の生産時間、労働時間の初期値

    If 復元中 Then Exit Sub

    If OptionButton3 = True Then
        TextBox10.Value = "8:15"
        TextBox11.Value = "17:00"
        TextBox12.Value = 460
    End If

End Sub

Private Sub OptionButton4_Change() 'N勤選択時の生産時間、労働時間の初期値

    If 復元中 Then Exit Sub

    If OptionButton4 = True Then
        TextBox10.Value = "20:15"
        TextBox11.Value = "5:39"
        TextBox12.Value = 460
    End If

End Sub

Sub TextBox10_AfterUpdate() '生産開始時刻を変更した際の処理
    Dim s As Date, e As Date
    Dim workMin As Long, breakMin As Long

    If Not IsTimeFormat(Me.TextBox10.Value) Then
    MsgBox "時間は「○○：○○」形式で入力してください。", vbCritical
    Exit Sub
    End If

    s = TextBox10.Value
    e = TextBox11.Value

    '翌日またぎ対応
    If e < s Then e = e + 1

    '総労働時間（分）
    workMin = (e - s) * 24 * 60

    'ここで Function を呼び出して休憩分を計算する
    'D勤選択時の計算式
    If OptionButton3 = True Then
        breakMin = breakMin + _
        GetOverlapMinutes(s, e, TimeValue("10:00"), TimeValue("10:10")) + _
        GetOverlapMinutes(s, e, TimeValue("12:00"), TimeValue("12:45")) + _
        GetOverlapMinutes(s, e, TimeValue("14:50"), TimeValue("15:00")) + _
        GetOverlapMinutes(s, e, TimeValue("17:00"), TimeValue("17:15")) + _
        GetOverlapMinutes(s, e, TimeValue("18:30"), TimeValue("18:35"))

    'N勤選択時の計算式
    ElseIf OptionButton4 = True Then
        breakMin = breakMin + _
        GetOverlapMinutes(s, e, TimeValue("22:15"), TimeValue("22:25")) + _
        GetOverlapMinutes(s, e, TimeValue("00:15"), TimeValue("01:15")) + _
        GetOverlapMinutes(s, e, TimeValue("02:35"), TimeValue("02:45")) + _
        GetOverlapMinutes(s, e, TimeValue("04:00"), TimeValue("04:24"))
    End If

    '結果出力
    TextBox12.Value = workMin - breakMin
End Sub

Sub TextBox11_AfterUpdate() '生産終了時刻を変更した際の処理
    Dim s As Date, e As Date
    Dim workMin As Long, breakMin As Long

    If Not IsTimeFormat(Me.TextBox11.Value) Then
    MsgBox "時間は「○○：○○」形式で入力してください。", vbCritical
    Exit Sub
    End If

    s = TextBox10.Value
    e = TextBox11.Value

    '翌日またぎ対応
    If e < s Then e = e + 1

    '総労働時間（分）
    workMin = (e - s) * 24 * 60

    'ここで Function を呼び出して休憩分を計算する
    'D勤選択時の計算式
    If OptionButton3 = True Then
        breakMin = breakMin + _
        GetOverlapMinutes(s, e, TimeValue("10:00"), TimeValue("10:10")) + _
        GetOverlapMinutes(s, e, TimeValue("12:00"), TimeValue("12:45")) + _
        GetOverlapMinutes(s, e, TimeValue("14:50"), TimeValue("15:00")) + _
        GetOverlapMinutes(s, e, TimeValue("17:00"), TimeValue("17:15")) + _
        GetOverlapMinutes(s, e, TimeValue("18:30"), TimeValue("18:35"))

    'N勤選択時の計算式
    ElseIf OptionButton4 = True Then
        breakMin = breakMin + _
        GetOverlapMinutes(s, e, TimeValue("22:15"), TimeValue("22:25")) + _
        GetOverlapMinutes(s, e, TimeValue("00:15"), TimeValue("01:15")) + _
        GetOverlapMinutes(s, e, TimeValue("02:35"), TimeValue("02:45")) + _
        GetOverlapMinutes(s, e, TimeValue("04:00"), TimeValue("04:24"))
    End If

    '結果出力
    TextBox12.Value = workMin - breakMin
End Sub

'休憩時間処理
Function GetOverlapMinutes(WorkStart As Date, WorkEnd As Date, _
                           BreakStart As Date, BreakEnd As Date) As Long

    Dim overlap As Double
    
    ' 休憩が翌日時間（例：00:15）なら +1 する
    If BreakStart < WorkStart Then BreakStart = BreakStart + 1
    If BreakEnd < WorkStart Then BreakEnd = BreakEnd + 1
    
    overlap = WorksheetFunction.Max(0, _
              WorksheetFunction.Min(WorkEnd, BreakEnd) - _
              WorksheetFunction.Max(WorkStart, BreakStart))

    GetOverlapMinutes = overlap * 24 * 60
End Function

'時刻として入力されているかチェック
Function IsTimeFormat(val As String) As Boolean
    IsTimeFormat = False

    ' コロンが1つでない場合はNG
    If InStr(val, ":") = 0 Then Exit Function

    ' 時刻として解釈できるか
    If IsDate(val) Then
        IsTimeFormat = True
    End If
End Function

Function 期を計算(ByVal yearVal As Long, ByVal monthVal As Long) As Long

    '2026年4月～2027年3月 = 161期
    If monthVal >= 4 Then
        期を計算 = yearVal - 1865
    Else
        期を計算 = yearVal - 1866
    End If

End Function
