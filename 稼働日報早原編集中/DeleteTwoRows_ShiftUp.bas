Attribute VB_Name = "DeleteTwoRows_ShiftUp"
'--------------------------------------------
' 概要
' ・停止情報を一行選択し削除
' ・削除後、入力されているデータを上詰め
' ・最終行の停止情報入力欄を削除
'--------------------------------------------
Option Explicit

Sub 選択行削除_上詰め()

    Const START_ROW As Long = 15        '停止情報の開始行
    Const RECORD_ROWS As Long = 2       '1件の停止情報で使用する行数
    Const NO_COL As String = "L"        '停止情報番号が入力されている列
    Const FIRST_COL As String = "M"     '停止情報のデータ範囲の開始列
    Const LAST_COL As String = "BI"     '停止情報のデータ範囲の終了列

    Dim ws As Worksheet
    Dim wsI As Worksheet
    Dim inputNo As Variant
    Dim findCell As Range
    Dim targetRow As Long
    Dim recordTopRow As Long
    Dim lastRow As Long
    Dim r As Long

    Set ws = Sheets("入力")
    Set wsI = Sheets("印刷用")

    On Error GoTo ErrHandler

    'パスワード"TH"で保護解除
    ws.Unprotect Password:="TH"
    wsI.Unprotect Password:="TH"

    inputNo = Application.InputBox( _
        Prompt:="削除したい行の番号を入力してください。", _
        Title:="番号入力", _
        Type:=1)

    If inputNo = False Then GoTo ExitHandler

    Set findCell = ws.Range(NO_COL & START_ROW & ":" & NO_COL & ws.Rows.Count).Find( _
        What:=CLng(inputNo), _
        LookIn:=xlValues, _
        LookAt:=xlWhole)

    If findCell Is Nothing Then
        MsgBox "番号 " & inputNo & " が見つかりません。", vbExclamation
        GoTo ExitHandler
    End If

    If findCell.MergeCells Then
        targetRow = findCell.MergeArea.Row
    Else
        targetRow = findCell.Row
    End If

    recordTopRow = START_ROW + _
        ((targetRow - START_ROW) \ RECORD_ROWS) * RECORD_ROWS

    If MsgBox("番号 " & inputNo & " の停止内容を削除しますか？", _
              vbYesNo + vbQuestion) = vbNo Then GoTo ExitHandler

    lastRow = ws.Cells(ws.Rows.Count, NO_COL).End(xlUp).Row

    If ws.Cells(lastRow, NO_COL).MergeCells Then
        lastRow = ws.Cells(lastRow, NO_COL).MergeArea.Row + _
                  ws.Cells(lastRow, NO_COL).MergeArea.Rows.Count - 1
    End If

    For r = recordTopRow To lastRow - RECORD_ROWS Step RECORD_ROWS

        Call 結合セル対応_値コピー( _
            ws, _
            r + RECORD_ROWS, _
            r, _
            FIRST_COL, _
            LAST_COL, _
            RECORD_ROWS)

    Next r

    Call 結合セル対応_値クリア( _
        ws, _
        lastRow - RECORD_ROWS + 1, _
        FIRST_COL, _
        LAST_COL, _
        RECORD_ROWS)

    '一番下にある停止情報入力欄の2行を削除
    ws.Rows((lastRow - RECORD_ROWS + 1) & ":" & lastRow).Delete
    wsI.Rows((lastRow - RECORD_ROWS + 1) & ":" & lastRow).Delete

    '印刷用シートの印刷範囲を2行分狭くする
    Call 印刷範囲_下端を狭める(wsI, RECORD_ROWS)

    MsgBox "削除完了", vbInformation

ExitHandler:
    'パスワード"TH"で再保護
    ws.Protect Password:="TH", AllowFormattingColumns:=True, AllowFiltering:=True
    wsI.Protect Password:="TH", AllowFormattingColumns:=True, AllowFiltering:=True
    Exit Sub

ErrHandler:
    MsgBox "エラー発生" & vbCrLf & _
           Err.Number & vbCrLf & Err.Description, vbExclamation

    Resume ExitHandler

End Sub

Private Sub 結合セル対応_値コピー( _
    ByVal ws As Worksheet, _
    ByVal srcTopRow As Long, _
    ByVal dstTopRow As Long, _
    ByVal firstCol As String, _
    ByVal lastCol As String, _
    ByVal recordRows As Long)

    Dim r As Long
    Dim c As Long
    Dim srcCell As Range
    Dim dstCell As Range
    Dim rowOffset As Long

    For rowOffset = 0 To recordRows - 1

        For c = ws.Columns(firstCol).Column To ws.Columns(lastCol).Column

            Set srcCell = ws.Cells(srcTopRow + rowOffset, c)
            Set dstCell = ws.Cells(dstTopRow + rowOffset, c)

            If srcCell.MergeCells Then
                If srcCell.Address = srcCell.MergeArea.Cells(1, 1).Address Then
                    If dstCell.MergeCells Then
                        dstCell.MergeArea.Cells(1, 1).Value = srcCell.MergeArea.Cells(1, 1).Value
                    Else
                        dstCell.Value = srcCell.MergeArea.Cells(1, 1).Value
                    End If
                End If
            Else
                If dstCell.MergeCells Then
                    If dstCell.Address = dstCell.MergeArea.Cells(1, 1).Address Then
                        dstCell.MergeArea.Cells(1, 1).Value = srcCell.Value
                    End If
                Else
                    dstCell.Value = srcCell.Value
                End If
            End If

        Next c

    Next rowOffset

End Sub

Private Sub 結合セル対応_値クリア( _
    ByVal ws As Worksheet, _
    ByVal topRow As Long, _
    ByVal firstCol As String, _
    ByVal lastCol As String, _
    ByVal recordRows As Long)

    Dim c As Long
    Dim rowOffset As Long
    Dim targetCell As Range

    For rowOffset = 0 To recordRows - 1

        For c = ws.Columns(firstCol).Column To ws.Columns(lastCol).Column

            Set targetCell = ws.Cells(topRow + rowOffset, c)

            If targetCell.MergeCells Then
                If targetCell.Address = targetCell.MergeArea.Cells(1, 1).Address Then
                    targetCell.MergeArea.ClearContents
                End If
            Else
                targetCell.ClearContents
            End If

        Next c

    Next rowOffset

End Sub

Private Sub 印刷範囲_下端を狭める( _
    ByVal ws As Worksheet, _
    ByVal reduceRows As Long)

    Dim printArea As Range
    Dim firstRow As Long
    Dim lastRow As Long
    Dim firstCol As Long
    Dim lastCol As Long

    '印刷範囲が未設定の場合は処理しない
    If ws.PageSetup.printArea = "" Then Exit Sub

    Set printArea = ws.Range(ws.PageSetup.printArea)

    firstRow = printArea.Row
    lastRow = printArea.Row + printArea.Rows.Count - 1
    firstCol = printArea.Column
    lastCol = printArea.Column + printArea.Columns.Count - 1

    '印刷範囲が狭める行数以下の場合は処理しない
    If lastRow - reduceRows < firstRow Then Exit Sub

    '印刷範囲の下端を指定行数分上げる
    ws.PageSetup.printArea = ws.Range( _
        ws.Cells(firstRow, firstCol), _
        ws.Cells(lastRow - reduceRows, lastCol) _
    ).Address

End Sub
