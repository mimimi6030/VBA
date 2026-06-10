Attribute VB_Name = "modCopyPalletOrderFML"
Option Explicit
'--概要--------------------------------------
' 作成日：2026/06/10
' ・B3のパレット順序照会からコミットと車種を転記
' ・
'--------------------------------------------


'====================================
' 設定
'====================================
Private Const SRC_FOLDER As String = "\\Dsfile902\div902$\BPD\15_Body_2\01 １車体係\SF\FMLパレット順序照会\"

Private Const SRC_START_ROW As Long = 15    'コピー開始行
Private Const SRC_COL_G As String = "G"     '車種コピー列
Private Const SRC_COL_L As String = "L"     'コミットコピー列

Private Const HEADER_ROW As Long = 4        '貼り付け先の見出し行（この行を左から検索して貼り付け列を決定）
Private Const PASTE_OFFSET_ROW As Long = 2  '見出しセルからの貼り付け開始行のオフセット（通常は見出しの2行下から）

'貼り付け前に既存データを消す場合は True
Private Const CLEAR_BEFORE_PASTE As Boolean = True


'====================================
' メイン処理
'====================================
Public Sub CopyPalletOrderFML()

    Dim fileNames As Variant
    Dim i As Long
    Dim wsDest As Worksheet
    Dim msg As String

    On Error GoTo ErrHandler

    'コピー元ファイル名
    fileNames = Array("150.xlsx", "11X.xlsx", "030.xlsx", "44X.xlsx")

    Set wsDest = ActiveWorkbook.ActiveSheet

    '高速化のため停止
    Application.ScreenUpdating = False              '画面更新停止
    Application.DisplayAlerts = False               '確認メッセージ停止
    Application.EnableEvents = False                'イベント処理停止
    Application.Calculation = xlCalculationManual   '自動計算停止

    For i = LBound(fileNames) To UBound(fileNames)
        Call CopyFromSourceFile(wsDest, CStr(fileNames(i)))
    Next i

    msg = "取込が完了しました。"

ExitHandler:
    '高速化解除
    Application.ScreenUpdating = True                   '画面更新解除
    Application.DisplayAlerts = True                    '確認メッセージ解除
    Application.EnableEvents = True                     'イベント処理解除
    Application.Calculation = xlCalculationAutomatic    '自動計算解除

    If Err.Number = 0 Then
        MsgBox msg, vbInformation
    End If

    Exit Sub

ErrHandler:
    MsgBox "エラーが発生しました。" & vbCrLf & _
           "内容: " & Err.Description, vbExclamation
    Resume ExitHandler

End Sub


'====================================
' 1ファイル分のコピー処理
'====================================
Private Sub CopyFromSourceFile(ByVal wsDest As Worksheet, ByVal fileName As String)

    Dim srcPath As String
    Dim srcWb As Workbook
    Dim srcWs As Worksheet

    Dim baseName As String
    Dim headerCell As Range

    Dim lastRow As Long
    Dim copyRows As Long
    Dim pasteRow As Long
    Dim pasteCol As Long

    srcPath = SRC_FOLDER & fileName
    baseName = Replace(fileName, ".xlsx", "")

    If Dir(srcPath) = "" Then
        Err.Raise vbObjectError + 1001, , "コピー元ファイルが見つかりません: " & srcPath
    End If

    Set headerCell = FindHeaderCell(wsDest, baseName)

    If headerCell Is Nothing Then
        Err.Raise vbObjectError + 1002, , _
                  "貼り付け先の4行目に見出しが見つかりません: " & baseName
    End If

    Set srcWb = Workbooks.Open(fileName:=srcPath, ReadOnly:=True, UpdateLinks:=False)
    Set srcWs = srcWb.Worksheets(1)

    lastRow = GetContinuousLastRow(srcWs, SRC_COL_L, SRC_START_ROW)

    If lastRow < SRC_START_ROW Then
        srcWb.Close SaveChanges:=False
        Err.Raise vbObjectError + 1003, , _
                  fileName & " のL15以降にコピー対象データがありません。"
    End If

    copyRows = lastRow - SRC_START_ROW + 1

    pasteRow = headerCell.Row + PASTE_OFFSET_ROW
    pasteCol = headerCell.Column

    If CLEAR_BEFORE_PASTE Then
        Call ClearPasteArea(wsDest, pasteRow, pasteCol)
    End If

    'G列を貼り付け
    wsDest.Cells(pasteRow, pasteCol).Resize(copyRows, 1).Value = _
        srcWs.Range(SRC_COL_G & SRC_START_ROW & ":" & SRC_COL_G & lastRow).Value

    'L列を隣の列へ貼り付け
    wsDest.Cells(pasteRow, pasteCol + 1).Resize(copyRows, 1).Value = _
        srcWs.Range(SRC_COL_L & SRC_START_ROW & ":" & SRC_COL_L & lastRow).Value

    srcWb.Close SaveChanges:=False

End Sub


'====================================
' 4行目を左から検索して見出しセルを返す
'====================================
Private Function FindHeaderCell(ByVal ws As Worksheet, ByVal headerText As String) As Range

    Dim lastCol As Long
    Dim col As Long

    lastCol = ws.Cells(HEADER_ROW, ws.Columns.Count).End(xlToLeft).Column

    For col = 1 To lastCol
        If Trim(CStr(ws.Cells(HEADER_ROW, col).Value)) = headerText Then
            Set FindHeaderCell = ws.Cells(HEADER_ROW, col)
            Exit Function
        End If
    Next col

End Function


'====================================
' 指定列を開始行から下へ見て、最初の空白の1つ上を返す
'====================================
Private Function GetContinuousLastRow(ByVal ws As Worksheet, _
                                      ByVal targetCol As String, _
                                      ByVal startRow As Long) As Long

    Dim r As Long

    r = startRow

    Do While Len(Trim(CStr(ws.Cells(r, targetCol).Value))) > 0
        r = r + 1
    Loop

    GetContinuousLastRow = r - 1

End Function


'====================================
' 貼り付け先の既存データ削除
'====================================
Private Sub ClearPasteArea(ByVal ws As Worksheet, _
                           ByVal startRow As Long, _
                           ByVal startCol As Long)

    Dim lastRow1 As Long
    Dim lastRow2 As Long
    Dim clearLastRow As Long

    lastRow1 = ws.Cells(ws.Rows.Count, startCol).End(xlUp).Row
    lastRow2 = ws.Cells(ws.Rows.Count, startCol + 1).End(xlUp).Row

    clearLastRow = Application.WorksheetFunction.Max(lastRow1, lastRow2, startRow)

    ws.Range(ws.Cells(startRow, startCol), _
             ws.Cells(clearLastRow, startCol + 1)).ClearContents

End Sub





