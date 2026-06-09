Attribute VB_Name = "template"
Option Explicit

'============================================
' ■ 設定セクション
'============================================
Private Const CFG_USE_TIMER As Boolean = False          '処理時間計測（全体）
Private Const CFG_USE_STEP_LOG As Boolean = True        'ステップログ
Private Const CFG_SHOW_COMPLETE_MSG As Boolean = True   '完了メッセージ表示
Private Const CFG_USE_ACTIVE_SHEET As Boolean = True    'True:アクティブ / False:指定シート
Private Const CFG_SHEET_NAME As String = "Sheet1"       '指定シート名
Private Const CFG_SHOW_ERROR_MSG As Boolean = True      'エラーメッセージ表示


'============================================
' ■ エラーコード定義
'============================================
Private Const ERR_001 As Long = vbObjectError + 1001
Private Const ERR_002 As Long = vbObjectError + 1002
Private Const ERR_003 As Long = vbObjectError + 1003
Private Const ERR_004 As Long = vbObjectError + 1004


'============================================
' ■ メイン処理
'============================================
Sub テンプレート()
'--概要--------------------------------------
' 作成日：2026/03/23
' ・VBA用テンプレート
' ・高速化処理、時間計測、ステップログ、エラー処理、完了メッセージ
' ・Application設定の保存／復元対応
'--------------------------------------------

    On Error GoTo ExitHandler

'----- 変数 -----
    Dim ws As Worksheet
    Dim startTime As Double     '全体処理時間
    Dim stepTime As Double      'ステップ処理時間
    Dim blnErrorOccurred As Boolean

'----- Application設定退避用 -----
    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldCalculation As XlCalculation
    Dim blnAppStateSaved As Boolean

'----- エラー退避用 -----
    Dim errNumber As Long
    Dim errDescription As String

'----- 現在のApplication設定を保存 -----
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldCalculation = Application.Calculation
    blnAppStateSaved = True

'----- 高速化のため停止 -----
    Application.ScreenUpdating = False              '画面更新停止
    Application.EnableEvents = False                'イベント停止
    Application.Calculation = xlCalculationManual   '自動計算停止

'----- タイマー開始 -----
    If CFG_USE_TIMER Then startTime = Timer

'----- シート取得 -----
    If CFG_USE_ACTIVE_SHEET Then

        If TypeName(ActiveSheet) <> "Worksheet" Then
            RaiseError ERR_004
        End If

        Set ws = ActiveSheet

    Else
        On Error Resume Next
        Set ws = ThisWorkbook.Sheets(CFG_SHEET_NAME)
        On Error GoTo ExitHandler

        If ws Is Nothing Then
            RaiseError ERR_001
        End If
    End If

'----- 処理例1 -----
    If CFG_USE_STEP_LOG Then
        stepTime = Timer
        LogMsg "処理例1 開始"
    End If

    Call 処理例1(ws)

    If CFG_USE_STEP_LOG Then
        LogMsg "処理例1 完了", stepTime
    End If

'----- 処理例2 -----
    If CFG_USE_STEP_LOG Then
        stepTime = Timer
        LogMsg "処理例2 開始"
    End If

    Call 処理例2(ws)

    If CFG_USE_STEP_LOG Then
        LogMsg "処理例2 完了", stepTime
    End If

'----- 処理例3 -----
    If CFG_USE_STEP_LOG Then
        stepTime = Timer
        LogMsg "処理例3 開始"
    End If

    Call 処理例3(ws)

    If CFG_USE_STEP_LOG Then
        LogMsg "処理例3 完了", stepTime
    End If

ExitHandler:
'----- エラー情報を退避 -----
    errNumber = Err.Number
    errDescription = Err.Description

'----- Application設定を復元 -----
    On Error Resume Next

    If blnAppStateSaved Then
        Application.ScreenUpdating = oldScreenUpdating
        Application.EnableEvents = oldEnableEvents
        Application.Calculation = oldCalculation
    Else
        '通常ここには来ないが、退避前エラー時の保険
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Application.Calculation = xlCalculationAutomatic
    End If

    On Error GoTo 0

'----- エラー処理 -----
    If errNumber <> 0 Then
        If CFG_SHOW_ERROR_MSG Then
            MsgBox BuildErrorMessage(errNumber, errDescription), _
                   vbCritical, "エラー発生"
        End If

        blnErrorOccurred = True
    End If

'----- 完了メッセージ -----
    If CFG_SHOW_COMPLETE_MSG And Not blnErrorOccurred Then
        MsgBox "処理が完了しました。", vbInformation, "完了"
    End If

'----- 全体処理時間 -----
    If CFG_USE_TIMER Then
        LogMsg "全体処理完了", startTime
    End If

End Sub


'============================================
' ■ 統合ログ
'============================================
Private Sub LogMsg(msg As String, Optional startTime As Double = 0)

    Dim elapsed As Double

    If startTime > 0 Then
        elapsed = Timer - startTime

        Debug.Print Format(Now, "yyyy/mm/dd hh:nn:ss") & _
                    " | " & msg & _
                    " | 経過時間: " & Format(elapsed, "0.00") & " 秒"
    Else
        Debug.Print Format(Now, "yyyy/mm/dd hh:nn:ss") & " | " & msg
    End If

End Sub


'============================================
' ■ エラー発生用
'============================================
Private Sub RaiseError(errCode As Long)

    Err.Raise errCode, , GetErrorMessage(errCode)

End Sub


'============================================
' ■ エラーメッセージ作成
'============================================
Private Function BuildErrorMessage(ByVal errCode As Long, _
                                   ByVal errDescription As String) As String

    Dim customMessage As String

    customMessage = GetErrorMessage(errCode)

    BuildErrorMessage = "エラー番号：" & errCode & vbCrLf

    If customMessage <> "不明なエラー" Then
        BuildErrorMessage = BuildErrorMessage & _
                            "内容：" & customMessage

        If Len(errDescription) > 0 And errDescription <> customMessage Then
            BuildErrorMessage = BuildErrorMessage & vbCrLf & _
                                "詳細：" & errDescription
        End If
    Else
        BuildErrorMessage = BuildErrorMessage & _
                            "内容：" & errDescription & vbCrLf & _
                            "補足：" & customMessage
    End If

End Function


'============================================
' ■ エラーメッセージ管理
'============================================
Private Function GetErrorMessage(errCode As Long) As String

    Select Case errCode
        Case ERR_001
            GetErrorMessage = "シートが見つかりません"

        Case ERR_002
            GetErrorMessage = "A1セルに値がありません"

        Case ERR_003
            GetErrorMessage = "エラーメッセージ３"

        Case ERR_004
            GetErrorMessage = "アクティブシートがワークシートではありません"

        Case Else
            GetErrorMessage = "不明なエラー"
    End Select

End Function


'============================================
' ■ 処理例1
'============================================
Private Sub 処理例1(ByVal ws As Worksheet)

    '例：A1の値を確認する
    If ws.Range("A1").Value = "" Then
        RaiseError ERR_002
    End If

End Sub


'============================================
' ■ 処理例2
'============================================
Private Sub 処理例2(ByVal ws As Worksheet)

    '例：A1をB1へコピー
    ws.Range("B1").Value = ws.Range("A1").Value

End Sub


'============================================
' ■ 処理例3
'============================================
Private Sub 処理例3(ByVal ws As Worksheet)

    '処理が増える際はモジュール化する

End Sub