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
    
    '貼り付け先：このマクロを実行しているブックのアクティブシート
    Set dstWs = ThisWorkbook.ActiveSheet
    
    'コピー元ブックを開く
    Set srcWb = Workbooks.Open(fileName:=SRC_PATH, ReadOnly:=True)
    wasOpened = True
    
    Set srcWs = srcWb.Worksheets(SRC_SHEET)
    
    '値を転記
    dstWs.Range("E6").Value = srcWs.Range("E7").Value
    dstWs.Range("E7").Value = srcWs.Range("E9").Value
    dstWs.Range("E8").Value = srcWs.Range("E9").Value
    dstWs.Range("E9").Value = srcWs.Range("E11").Value
    
    'コピー元ブックを閉じる
    srcWb.Close SaveChanges:=False
    
    MsgBox "転記が完了しました。", vbInformation
    
    Exit Sub

ErrHandler:
    On Error Resume Next
    
    If wasOpened Then
        srcWb.Close SaveChanges:=False
    End If
    
    MsgBox "転記中にエラーが発生しました。" & vbCrLf & _
           "内容：" & Err.Description, vbExclamation

End Sub



