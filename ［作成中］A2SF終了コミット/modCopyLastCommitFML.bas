Attribute VB_Name = "modCopyLastCommitFML"
Option Explicit
'--概要--------------------------------------
' 作成日：2026/06/09
' ・FML S/Fの最終コミットを取得
' ・
'--------------------------------------------
Sub CopyLastCommitFML()

    Const SRC_PATH As String = "\\Dsfile902\div902$\BPD\15_Body_2\01 １車体係\FML_SF\FMLSFライン形態Ver.3.02.xlsm"
    Const SRC_SHEET As String = "ホワイトボードを模したやつ"
    
    Dim srcWb As Workbook
    Dim srcWs As Worksheet
    Dim dstWs As Worksheet
    Dim wasOpened As Boolean
    
    On Error GoTo ErrHandler

    '高速化のため停止
    Application.ScreenUpdating = False              '画面更新停止
    Application.DisplayAlerts = False               '確認メッセージ停止
    Application.EnableEvents = False                'イベント処理停止
    Application.Calculation = xlCalculationManual   '自動計算停止
    
    '貼り付け先：このマクロを実行しているブックのアクティブシート
    Set dstWs = ThisWorkbook.ActiveSheet
    
    'コピー元ブックを開く
    Set srcWb = Workbooks.Open(fileName:=SRC_PATH, ReadOnly:=True, UpdateLinks:=3)
    wasOpened = True
    
    Set srcWs = srcWb.Worksheets(SRC_SHEET)
    
    '値を転記
    dstWs.Range("G6").Value = srcWs.Range("E7").Value   '150
    dstWs.Range("G7").Value = srcWs.Range("E9").Value   '11X
    dstWs.Range("G8").Value = srcWs.Range("E9").Value   '030
    dstWs.Range("G9").Value = srcWs.Range("E11").Value  '44X
    
    'コピー元ブックを閉じる
    srcWb.Close SaveChanges:=False
    wasOpened = False
    
    MsgBox "転記が完了しました。", vbInformation
    
ExitHandler:
    '高速化解除
    Application.ScreenUpdating = True                   '画面更新解除
    Application.DisplayAlerts = True                    '確認メッセージ解除
    Application.EnableEvents = True                     'イベント処理解除
    Application.Calculation = xlCalculationAutomatic    '自動計算解除

    Exit Sub

ErrHandler:
    On Error Resume Next
    
    If wasOpened Then
        srcWb.Close SaveChanges:=False
    End If
    
    MsgBox "転記中にエラーが発生しました。" & vbCrLf & _
           "内容：" & Err.Description, vbExclamation
    Resume ExitHandler

End Sub
