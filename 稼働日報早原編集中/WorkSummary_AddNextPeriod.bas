Attribute VB_Name = "WorkSummary_AddNextPeriod"
'--------------------------------------------
' 概要
' ・稼働集計シートに期の入力欄を1期分追加
' ・保存期間を超えたデータを任意のフォルダに保存
' ・保存した過去データを削除
'--------------------------------------------
Option Explicit

Sub 稼働集計次期追加()

    '処理高速化のため以下の機能を停止しています
    On Error GoTo ExitHandler
    Application.ScreenUpdating = False              '画面更新停止
    Application.EnableEvents = False                'イベント停止
    Application.Calculation = xlCalculationManual   '自動計算停止

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("稼働集計")
    
    Dim lastCol As Long
    Dim lastRowBorder As Long
    Dim maxVal As Double
    Dim minVal As Double
    Dim maxRow As Long
    Dim pasteRow As Long
    Dim lastRowAfterPaste As Long
    Dim r As Long, c As Long
    Dim nextVal As Long
    Dim result As VbMsgBoxResult
    Dim newWb As Workbook
    Dim savePath As Variant
    Dim archiveYears As Long
    Dim baseName As String
    Dim ROWS_PER_TERM As Long


    ROWS_PER_TERM = 744 '1期あたりの使用行数
    archiveYears = 3 '過去データの保存期間
    '2026/3/13現在、稼働情報入力側が5000行までしか入力しません
    '保存期間を7年以上に設定する場合は稼働情報入力フォームのVBAを変更して下さい


    'パスワード"TH"で保護解除
    ws.Unprotect Password:="TH"

    'A列の最大値を取得
    maxVal = Application.Max(ws.Range(ws.Cells(4, 1), ws.Cells(ws.Rows.Count, 1).End(xlUp)))

    '確認メッセージ表示
    nextVal = maxVal + 1
    result = MsgBox(nextVal & "期の入力欄を追加します", vbOKCancel + vbQuestion, "確認")

    If result = vbCancel Then
        GoTo ExitHandler
    End If

    '過去分削除
    Do While ws.Cells(ROWS_PER_TERM * archiveYears + 4, 1).Borders(xlEdgeBottom).LineStyle <> xlLineStyleNone

        'A列の最小値を取得
        minVal = Application.Min(ws.Range(ws.Cells(4, 1), ws.Cells(ws.Rows.Count, 1).End(xlUp)))

        '削除前確認メッセージ
        result = MsgBox(archiveYears & "年分のデータがすでに入力されています" & vbCrLf & _
                        minVal & "期のデータを別フォルダに保存してください", _
                        vbOKCancel + vbQuestion, _
                        "アーカイブ実施")

        If result = vbCancel Then
            GoTo ExitHandler
        End If

        '保存先選択ダイアログ
        baseName = Left(ThisWorkbook.Name, InStrRev(ThisWorkbook.Name, ".") - 1)
        savePath = Application.GetSaveAsFilename( _
            InitialFileName:=minVal & "期_" & baseName & "_" & Format(Now, "yyyymmdd") & ".xlsx", _
            FileFilter:="Excelファイル (*.xlsx), *.xlsx")

        'キャンセルした場合終了
        If savePath = False Then GoTo ExitHandler

        '新しいブック作成
        Set newWb = Workbooks.Add

        'データコピー
        ws.Range("A3:CC748").Copy

        '新ブックへ貼り付け
        newWb.Sheets(1).Range("A1").PasteSpecial xlPasteAll

        '保存
        newWb.SaveAs savePath
        newWb.Close

        Application.CutCopyMode = False

        '元データ削除
        ws.Rows("5:748").Delete

        MsgBox "過去データの保存と削除が完了しました", vbInformation, "アーカイブ完了"

    Loop

    '4行目の右罫線が最後の列取得（CC列から左向きに検索）
    For c = ws.Columns("CC").Column To 1 Step -1
        If ws.Cells(4, c).Borders(xlEdgeRight).LineStyle <> xlLineStyleNone Then
            lastCol = c
            Exit For
        End If
    Next c

    'A列を上から検索し最大値が最初に入力されている行を取得
    For r = 4 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If ws.Cells(r, 1).Value = maxVal Then
            maxRow = r
            Exit For
        End If
    Next r

    '取得した最大値から下罫線の最後行を取得
    lastRowBorder = maxRow + ROWS_PER_TERM - 1
    
    '期,年,月,日,D/Nの列をコピペ
    pasteRow = lastRowBorder + 1
    ws.Range(ws.Cells(maxRow, 1), ws.Cells(lastRowBorder, 5)).Copy
    ws.Cells(pasteRow, 1).PasteSpecial xlPasteAll
    
    '期と年を合わせるためA,B列の数字に+1
    lastRowAfterPaste = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = pasteRow To lastRowAfterPaste

        If ws.Cells(r, 1).Value <> "" And IsNumeric(ws.Cells(r, 1).Value) Then
        ws.Cells(r, 1).Value = ws.Cells(r, 1).Value + 1
        End If
    
        If ws.Cells(r, 2).Value <> "" And IsNumeric(ws.Cells(r, 2).Value) Then
        ws.Cells(r, 2).Value = ws.Cells(r, 2).Value + 1
        End If

    Next r

    '停止情報などの入力欄作成のためF列以降の罫線をコピペ
    ws.Range(ws.Cells(maxRow, 6), ws.Cells(lastRowBorder, lastCol)).Copy
    ws.Cells(pasteRow, 6).PasteSpecial xlPasteFormats
    Application.CutCopyMode = False

    'パスワード"TH"で再保護
    ws.Protect Password:="TH", _
        AllowFormattingColumns:=True, _
        AllowFiltering:=True

    '終了メッセージ
    MsgBox nextVal & "期の入力欄の追加が完了しました。", vbInformation, "追加完了"

    '高速化のため停止していた機能の解除
ExitHandler:
    Application.ScreenUpdating = True                   '画面更新停止解除
    Application.EnableEvents = True                     'イベント停止解除
    Application.Calculation = xlCalculationAutomatic    '自動計算停止解除

End Sub
