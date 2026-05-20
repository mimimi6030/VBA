VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} 停止情報入力 
   Caption         =   "自工程停止情報を入力してください"
   ClientHeight    =   11436
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   12288
   OleObjectBlob   =   "停止情報入力.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "停止情報入力"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub CommandButton1_Click() 'リストに追加

    Dim ans As VbMsgBoxResult
    Dim ws As Worksheet
    Dim i As Integer
    Dim j As Integer

    If TextBox1.Value = "" Then
        MsgBox "異常内容を入力してください。"
        Exit Sub
    End If

    ans = MsgBox("新規異常をリストへ追加します。", vbYesNo)

    '追加しますか？にNoなら修了
    If ans = vbNo Then
        Exit Sub
    End If

    '手打ちの値をComboBox3に移す
    ComboBox3.Value = TextBox1.Value
    TextBox1.Value = ""

    Set ws = Sheets("設備リスト")

    i = 1

    'シート(設備リスト)の6行目から、種類の一致を探す
    Do While Label5.Caption <> ws.Cells(6, i)
        i = i + 1
        If i = 5000 Then
            MsgBox "【設備の種類】がリストから見つかりませんでした。"
            Exit Sub
        End If
    Loop

    j = 6

    '一致が見つかった場合、1列右の異常リストの最後尾を探す
    Do While ws.Cells(j, i + 1) <> ""
        If ws.Cells(j, i + 1) = ComboBox3.Value Then
            MsgBox "その異常は既にリストにあります。"
            Exit Sub
        End If
        j = j + 1
    Loop

    ws.Cells(j, i + 1) = ComboBox3.Value
    ComboBox3.AddItem ComboBox3.Value

End Sub

Private Sub CommandButton2_Click() '入力を押した際の処理

    Dim i As Integer
    Dim j As Integer
    Dim k As Integer
    Dim wsN As Worksheet
    Dim wsI As Worksheet

    Set wsN = Sheets("入力")
    Set wsI = Sheets("印刷用")

    'パスワード"TH"で保護解除
    wsN.Unprotect Password:="TH"
    wsI.Unprotect Password:="TH"

    '日報の空白確認
    For j = 15 To 43 Step 2
        If wsN.Cells(j, "M") = "" Then
            Exit For
        End If
    Next j

    'まず、区分が電極交換だった時の処理　　End Ifは入力完了の箇所にある
    If OptionButton6 = True Then
        For i = 6 To 8
            If Me.Controls("TextBox" & i).Value = "" Then
                MsgBox "停止時間を入力してください。"
                Exit Sub
            End If
        Next i

        wsN.Cells(j, "M") = TextBox6.Value & ":" & TextBox7.Value '停止時間
        wsN.Cells(j, "O") = "～"
        wsN.Cells(j, "P") = TextBox8.Value '停止分
        wsN.Cells(j, "R") = ComboBox1.Value
        wsN.Cells(j, "X") = ComboBox2.Value '設備名
        wsN.Cells(j + 1, "R") = ComboBox3.Value '異常内容
        wsN.Cells(j, "AZ") = "電極交換"
        wsN.Cells(j, "BB") = "Close"

    End If    '電極交換の場合の処理終了

    '次に区分が電極交換以外だった時の処理　　End Ifは入力完了まで
    If OptionButton4 = True Or OptionButton5 = True Or OptionButton7 = True Then

        'TextBox1～10の空白チェック(5の恒久対策は無視)
        For i = 2 To 10
            If i <> 5 Then
                'ステータスがCloseなら期限いらない
                If Not (Me.ComboBox7.Value = "Close" And (i = 9 Or i = 10)) Then
                    If Me.Controls("TextBox" & i).Value = "" Then
                        MsgBox """恒久対策""を除く空白の箇所があります。"
                        Exit Sub
                    End If
                End If
            End If
        Next i

        If ComboBox5.Value = "系統" Or ComboBox5.Value = "" Or ComboBox6.Value = "内容" Or ComboBox6.Value = "" Then
            MsgBox "故障モードを選択してください。"
            Exit Sub
        End If

        'ComboBox1～7の空白チェック
        For i = 1 To 7
            If Me.Controls("ComboBox" & i).Value = "" Then
                MsgBox "空白の箇所があります。"
                Exit Sub
            End If
        Next i

        'ここから電極交換と同じように 停止内容を転記
        wsN.Cells(j, "M") = TextBox6.Value & ":" & TextBox7.Value '停止時刻
        wsN.Cells(j, "O") = "～"
        wsN.Cells(j, "P") = TextBox8.Value      '停止時間
        wsN.Cells(j, "R") = ComboBox1.Value     '工程
        wsN.Cells(j, "X") = ComboBox2.Value     '設備名
        wsN.Cells(j + 1, "R") = ComboBox3.Value '異常内容
        wsN.Cells(j, "AD") = ComboBox4.Value    '車種
        wsN.Cells(j, "AF") = TextBox2.Value     '現象
        wsN.Cells(j, "AK") = TextBox3.Value     '考えられる要因
        wsN.Cells(j, "AP") = TextBox4.Value     '暫定処置
        wsN.Cells(j, "AU") = TextBox5.Value     '恒久対策

        wsN.Cells(j, "BG") = ComboBox5.Value    '系統
        wsN.Cells(j, "BH") = ComboBox6.Value    '内容
        wsN.Cells(j, "BI") = Label5.Caption     '設備の種類

        If OptionButton4 = True Then
            wsN.Cells(j, "AZ") = "チョコ停"
        End If

        If OptionButton5 = True Then
            wsN.Cells(j, "AZ") = "故障"
        End If

        If OptionButton7 = True Then
            wsN.Cells(j, "AZ") = "その他"
        End If

        wsN.Cells(j, "BB") = ComboBox7.Value

        If ComboBox7.Value <> "Close" Then
            If TextBox9.Value >= Month(Date) Then
                wsN.Cells(j, "BD") = DateSerial(年, TextBox9.Value, TextBox10.Value)
            Else
                wsN.Cells(j, "BD") = DateSerial(年 + 1, TextBox9.Value, TextBox10.Value)
            End If
        End If

    End If '電極交換以外の場合の処理終了

    Unload Me

    '停止情報入力欄追加
    If val(wsN.Cells(j, "L").Value) >= 12 Then

        '入力シートの停止情報入力欄を追加
        wsN.Range("L" & j & ":BE" & j + 1).Copy
        wsN.Range("L" & j + 2).PasteSpecial Paste:=xlPasteFormats
        Application.CutCopyMode = False

        '入力シートの追加した2行の高さを24にする
        wsN.Rows(j + 2 & ":" & j + 3).RowHeight = 24

        '追加した行の行番号を入力
        wsN.Cells(j + 2, "L").Value = val(wsN.Cells(j, "L").Value) + 1

        '印刷用シートの停止情報入力欄を追加
        wsI.Range("M" & j & ":BE" & j + 1).Copy
        wsI.Range("M" & j + 2).PasteSpecial Paste:=xlPasteAll

        '印刷用シートの追加した2行の高さを24にする
        wsI.Rows(j + 2 & ":" & j + 3).RowHeight = 24

        '印刷用シートの印刷範囲変更
        wsI.PageSetup.printArea = wsI.Range("A1:BF" & j + 1).Address

    End If

    'パスワード"TH"で再保護
    wsN.Protect Password:="TH", AllowFormattingColumns:=True, AllowFiltering:=True
    wsI.Protect Password:="TH", AllowFormattingColumns:=True, AllowFiltering:=True

End Sub

Private Sub ComboBox7_Change() 'ステータスがCloseの時、期限未記入

    If ComboBox7.Value = "Close" Then
        TextBox9 = "-"
        TextBox10 = "-"
    Else
        TextBox9 = ""
        TextBox10 = ""
    End If

End Sub

Private Sub OptionButton4_Change() 'チョコ停選択時の処理

    If OptionButton4 = True Then
        TextBox2.Value = ""
        TextBox3.Value = ""
        TextBox4.Value = ""
        TextBox5.Value = ""
        ComboBox4.Value = ""
        ComboBox5.Value = "系統"
        ComboBox6.Value = "内容"
        ComboBox7.Value = ""
    End If

End Sub

Private Sub OptionButton5_Change() '故障選択時の処理

    If OptionButton5 = True Then
        TextBox2.Value = "停止報告書参照"
        TextBox3.Value = "停止報告書参照"
        TextBox4.Value = "停止報告書参照"
        TextBox5.Value = "停止報告書参照"
        ComboBox4.Value = ""
        ComboBox5.Value = "系統"
        ComboBox6.Value = "内容"
        ComboBox7.Value = ""
    End If

End Sub

Private Sub OptionButton6_Change() '電極交換選択時の処理

    If OptionButton6 = True Then
        TextBox2.Value = "入力不要"
        TextBox3.Value = "入力不要"
        TextBox4.Value = "入力不要"
        TextBox5.Value = "入力不要"
        ComboBox4.Value = "入力不要"
        ComboBox5.Value = "入力不要"
        ComboBox6.Value = "入力不要"
        ComboBox7.Value = "Close"
    End If

End Sub

Private Sub OptionButton7_Change() 'その他選択時の処理

    If OptionButton7 = True Then
        TextBox2.Value = ""
        TextBox3.Value = ""
        TextBox4.Value = ""
        TextBox5.Value = ""
        ComboBox4.Value = ""
        ComboBox5.Value = "系統"
        ComboBox6.Value = "内容"
        ComboBox7.Value = ""
    End If

End Sub

Private Sub ComboBox1_Change() '設備名を取得

    Dim i As Integer
    Dim j As Integer
    Dim st As String
    Dim ws As Worksheet

    ComboBox2.Clear

    'stの値を取得
    st = ComboBox1.Value
    Set ws = Sheets("設備リスト")
    i = 54

    'stが一致するまでループ
    Do While ws.Cells(i, "A") <> st
        i = i + 1
        If i = 10000 Then
            Exit Sub
        End If
    Loop

    'stが一致しなくなるまでループ
    Do While ws.Cells(i, "A") = st
        j = i
        ComboBox2.AddItem ws.Cells(j, "B")
        i = i + 1
    Loop

End Sub

Private Sub ComboBox2_Change() '異常内容を取得

    Dim 設備名 As String
    Dim ws As Worksheet
    Dim i As Integer
    Dim j As Integer
    Dim k As Integer
    Dim lastRow As Long

    ComboBox3.Clear
    設備名 = ComboBox2.Value

    Set ws = Sheets("設備リスト")

    i = 4

    Do While ws.Cells(i, "B") <> 設備名
        i = i + 1
    Loop

    '設備種類　のとこにデータ反映
    Label5.Caption = ws.Cells(i, "C")

    j = 1

    '今回停止した設備(D列)を、F列から探す
    Do While ws.Cells(6, j) <> ws.Cells(i, "C")
        j = j + 1
        If j = 10000 Then
            Exit Sub
        End If
    Loop

    k = 6
  
    Do While ws.Cells(k, j + 1) <> ""
        Me.ComboBox3.AddItem ws.Cells(k, j + 1)
        k = k + 1
    Loop

End Sub

Private Sub ComboBox5_Change() '故障モード、系統選択時内容のリストを変更

    ComboBox6.Clear
    ComboBox6 = "内容"

    If ComboBox5 = "溶接系" Then
        ComboBox6.AddItem "溶接異常"
        ComboBox6.AddItem "冷却水異常"
        ComboBox6.AddItem "スタッド溶接異常"
        ComboBox6.AddItem "スタッド送給異常"
    End If

    If ComboBox5 = "デパレ系" Then
        ComboBox6.AddItem "デパレ"
        ComboBox6.AddItem "ワーク投入不良"
        ComboBox6.AddItem "荷姿不良"
        ComboBox6.AddItem "ワーク不良"
    End If

    If ComboBox5 = "検出系" Then
        ComboBox6.AddItem "検出"
        ComboBox6.AddItem "チリ付着"
        ComboBox6.AddItem "ゴミ・汚れ付着"
    End If

    If ComboBox5 = "制御系" Then
        ComboBox6.AddItem "制御系異常"
        ComboBox6.AddItem "回路不良"
        ComboBox6.AddItem "電機部品故障"
    End If

    If ComboBox5 = "メカ系" Then
        ComboBox6.AddItem "装置破損"
        ComboBox6.AddItem "ボルト緩み"
        ComboBox6.AddItem "ケーブル処理"
        ComboBox6.AddItem "ホース処理"
        ComboBox6.AddItem "動作不良"
        ComboBox6.AddItem "摩耗"
    End If

    If ComboBox5 = "ボルト締結系" Then
        ComboBox6.AddItem "ボルト・ナット締付"
        ComboBox6.AddItem "ボルト・ナット取出し"
        ComboBox6.AddItem "パーツフィーダ詰まり"
    End If

    If ComboBox5 = "加工系" Then
        ComboBox6.AddItem "シラー塗布不良"
        ComboBox6.AddItem "打刻"
        ComboBox6.AddItem "レーザー穴あけ"
        ComboBox6.AddItem "ドレス異常"
    End If

    If ComboBox5 = "その他" Then
        ComboBox6.AddItem "ティーチング不良による停止"
        ComboBox6.AddItem "作業ミス"
        ComboBox6.AddItem "品質確認"
        ComboBox6.AddItem "その他・不明"
    End If

End Sub

Private Sub UserForm_Initialize() 'ユーザーフォームを開いた際の処理

    Dim i As Integer
    Dim ws As Worksheet
    Dim rng As Range
    Dim cell As Range
    Dim col As Collection

    Label1.Caption = "自工程停止" & 自工程停止 & "分"

    Set ws = ThisWorkbook.Sheets("設備リスト")

    'A5セルから最終行までを範囲指定
    Set rng = ws.Range("A55", ws.Cells(ws.Rows.Count, "A").End(xlUp))
    Set col = New Collection

    '重複チェックの際のエラー回避
    On Error Resume Next

    For Each cell In rng
        If cell.Value <> "" Then
            col.Add cell.Value, CStr(cell.Value)
        End If
    Next cell

    On Error GoTo 0

    For i = 1 To col.Count
        Me.ComboBox1.AddItem col(i)
    Next i

    '車種をComboBox4に入れる
    i = 15

    Do While Sheets("稼働集計").Cells(4, i) <> ""
        i = i + 1
    Loop

    If Sheets("稼働集計").Cells(4, i - 2) = "稼働率" Then
        ComboBox4.AddItem Sheets("稼働集計").Cells(4, i - 1)
    Else
        ComboBox4.AddItem Sheets("稼働集計").Cells(4, i - 2)
        ComboBox4.AddItem Sheets("稼働集計").Cells(4, i - 1)
    End If

    '故障モードの系統をComboBox6に入れる
    ComboBox5.AddItem "溶接系"
    ComboBox5.AddItem "デパレ系"
    ComboBox5.AddItem "検出系"
    ComboBox5.AddItem "制御系"
    ComboBox5.AddItem "メカ系"
    ComboBox5.AddItem "ボルト締結系"
    ComboBox5.AddItem "加工系"
    ComboBox5.AddItem "その他"

    'ステータスをComboBox7に入れる
    ComboBox7.AddItem "原因調査中"
    ComboBox7.AddItem "対策検討中"
    ComboBox7.AddItem "対策待ち"
    ComboBox7.AddItem "Close"

End Sub
