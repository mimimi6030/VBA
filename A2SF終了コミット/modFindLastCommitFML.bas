Attribute VB_Name = "modFindLastCommitFML"
Option Explicit
'--概要---------------------------------------------------------
' 作成日：2026/06/10
' ・FML S/Fの最終コミットとB3のパレット順序照会から最終コミットを算出
' ・
'---------------------------------------------------------------


'========================
' 設定
'========================
Private Const START_ROW As Long = 6          '項目開始行
Private Const HEADER_ROW As Long = 4         '工程名を検索する行

Private Const COL_ITEM As Long = 2           'B列：項目
Private Const COL_OUTPUT As Long = 3         'C列：出力先
Private Const COL_POOL As Long = 4           'D列：プール数
Private Const COL_LAST_COMMIT As Long = 5    'E列：FML最終コミット
Private Const COL_FILTER As Long = 6         'F列：生産比率の多い方


Public Sub FindLastCommitFML()

    Dim ws As Worksheet
    Dim lastItemRow As Long
    Dim r As Long

    Dim itemName As String
    Dim searchName As String
    Dim lastCommit As String
    Dim filterValue As String
    Dim poolCount As Long

    Dim headerCell As Range
    Dim commitCol As Long
    Dim commitStartRow As Long
    Dim finalCommitRow As Long
    Dim outputValue As Variant
    Dim resultMsg As String

    Set ws = ActiveSheet

    lastItemRow = ws.Cells(ws.Rows.Count, COL_ITEM).End(xlUp).Row

    If lastItemRow < START_ROW Then
        MsgBox "B6以降に項目がありません。", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False

    For r = START_ROW To lastItemRow

        itemName = Trim(CStr(ws.Cells(r, COL_ITEM).Value))

        If itemName <> "" Then

            searchName = Replace(itemName, "工程", "")
            lastCommit = Trim(CStr(ws.Cells(r, COL_LAST_COMMIT).Value))
            filterValue = Trim(CStr(ws.Cells(r, COL_FILTER).Value))

            ws.Cells(r, COL_OUTPUT).ClearContents

            If lastCommit = "" Then
                ws.Cells(r, COL_OUTPUT).Value = "最終コミット未入力"
                GoTo ContinueNext
            End If

            If Not IsNumeric(ws.Cells(r, COL_POOL).Value) Then
                ws.Cells(r, COL_OUTPUT).Value = "プール数不正"
                GoTo ContinueNext
            End If

            poolCount = CLng(ws.Cells(r, COL_POOL).Value)

            If poolCount < 0 Then
                ws.Cells(r, COL_OUTPUT).Value = "プール数不正"
                GoTo ContinueNext
            End If

            '4行目から、項目名の「工程」を除いた値を検索
            Set headerCell = FindHeaderCell(ws, searchName)

            If headerCell Is Nothing Then
                ws.Cells(r, COL_OUTPUT).Value = "工程名なし"
                GoTo ContinueNext
            End If

            '検索対象のコミット列
            '見つけた工程セルから「下に2つ、右に1つ」のセルから下方向
            commitStartRow = headerCell.Row + 2
            commitCol = headerCell.Column + 1

            '最終コミットの行を検索
            finalCommitRow = FindCommitRow(ws, commitCol, commitStartRow, lastCommit, filterValue)

            If finalCommitRow = 0 Then
                ws.Cells(r, COL_OUTPUT).Value = "最終コミットなし"
                GoTo ContinueNext
            End If

            'プール数分下のコミットを取得
            resultMsg = GetPooledCommit(ws, commitCol, finalCommitRow, poolCount, filterValue, outputValue)

            If resultMsg = "" Then
                ws.Cells(r, COL_OUTPUT).Value = outputValue
            Else
                ws.Cells(r, COL_OUTPUT).Value = resultMsg
            End If

        End If

ContinueNext:
    Next r

    Application.ScreenUpdating = True

    MsgBox "処理が完了しました。", vbInformation

End Sub


'========================
' 4行目から工程名を検索
'========================
Private Function FindHeaderCell(ByVal ws As Worksheet, ByVal searchName As String) As Range

    Set FindHeaderCell = ws.Rows(HEADER_ROW).Find( _
        What:=searchName, _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        SearchOrder:=xlByColumns, _
        SearchDirection:=xlNext, _
        MatchCase:=False)

End Function


'========================
' コミット列から最終コミット行を検索
' F列に値がある場合は、左列一致行のみ対象
'========================
Private Function FindCommitRow( _
    ByVal ws As Worksheet, _
    ByVal commitCol As Long, _
    ByVal startRow As Long, _
    ByVal targetCommit As String, _
    ByVal filterValue As String) As Long

    Dim lastRow As Long
    Dim r As Long

    lastRow = ws.Cells(ws.Rows.Count, commitCol).End(xlUp).Row

    For r = startRow To lastRow

        If Trim(CStr(ws.Cells(r, commitCol).Value)) = targetCommit Then

            If filterValue = "" Then
                FindCommitRow = r
                Exit Function
            End If

            If Trim(CStr(ws.Cells(r, commitCol - 1).Value)) = filterValue Then
                FindCommitRow = r
                Exit Function
            End If

        End If

    Next r

    FindCommitRow = 0

End Function


'========================
' プール数分下のコミットを取得
' F列に値がある場合は、左列一致行だけを数える
'========================
Private Function GetPooledCommit( _
    ByVal ws As Worksheet, _
    ByVal commitCol As Long, _
    ByVal finalCommitRow As Long, _
    ByVal poolCount As Long, _
    ByVal filterValue As String, _
    ByRef outputValue As Variant) As String

    Dim lastRow As Long
    Dim r As Long
    Dim countPool As Long
    Dim targetRow As Long

    lastRow = ws.Cells(ws.Rows.Count, commitCol).End(xlUp).Row

    'プール数0なら最終コミットそのものを出力
    If poolCount = 0 Then
        outputValue = ws.Cells(finalCommitRow, commitCol).Value
        GetPooledCommit = ""
        Exit Function
    End If

    'F列が空白の場合：単純に下へプール数分移動
    If filterValue = "" Then

        targetRow = finalCommitRow + poolCount

        If targetRow > lastRow Then
            GetPooledCommit = "対象なし"
        Else
            outputValue = ws.Cells(targetRow, commitCol).Value
            GetPooledCommit = ""
        End If

        Exit Function

    End If

    'F列に値がある場合：左列がF列値と一致する行のみ数える
    countPool = 0

    For r = finalCommitRow + 1 To lastRow

        If Trim(CStr(ws.Cells(r, commitCol - 1).Value)) = filterValue Then

            countPool = countPool + 1

            If countPool = poolCount Then
                outputValue = ws.Cells(r, commitCol).Value
                GetPooledCommit = ""
                Exit Function
            End If

        End If

    Next r

    GetPooledCommit = "対象なし"

End Function



