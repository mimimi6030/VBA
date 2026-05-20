Attribute VB_Name = "Module1"
Public 年 As Integer
Public 月 As Integer
Public 日 As Integer
Public 直 As String
Public 勤務帯 As String
Public 自工程停止 As Integer


Sub 稼働情報入力用のユーザフォーム() '稼働情報を入力or Excel起動時の条件で起動

    'モードレスで開く
    UserForm1.Show vbModeless
    UserForm1.Height = 420
    UserForm1.Width = 290
    
End Sub

Sub 稼働入力フォーム起動()

    '入力シートが初期化されていない場合は処理中止
    If 入力シート未初期化() = True Then Exit Sub

    '計画停止がないと弾く
    If Range("H22") = 0 Then

        MsgBox "計画停止を入力してください。"
        Exit Sub

    End If

    '記入者がないと弾く
    If Range("BC4") = "" Then

        MsgBox "記入者を入力してください。"
        Exit Sub

    End If

    '停止情報が何も入力されていない場合確認メッセージ表示
    If Range("M15") = "" Then

        If MsgBox("停止情報が入力されていません" & vbCrLf & _
                  "続行しますか？", vbYesNo + vbQuestion, "確認") = vbNo Then
            Exit Sub
        End If

    End If

    稼働入力.Show vbModeless
    稼働入力.Height = 600
    稼働入力.Width = 500
    稼働入力.Top = 150
    稼働入力.Left = 800

End Sub

Sub 計画停止入力()

    計画停止.Show vbModeless
    計画停止.Height = 600
    計画停止.Width = 600
    計画停止.Top = 150
    計画停止.Left = 800

End Sub

Sub 他工程入力()

    他工程停止.Show vbModeless
    他工程停止.Height = 600
    他工程停止.Width = 600
    他工程停止.Top = 150
    他工程停止.Left = 800

End Sub

Sub 停止入力()

    '入力シートが初期化されていない場合は処理中止
    If 入力シート未初期化() = True Then Exit Sub

    停止情報入力.Show vbModeless
    停止情報入力.Height = 600
    停止情報入力.Width = 625
    停止情報入力.Top = 120
    停止情報入力.Left = 800

End Sub

Sub ステ更新()

    ステータス更新.Show vbModeless
    ステータス更新.Height = 420
    ステータス更新.Width = 625
    ステータス更新.Top = 120
    ステータス更新.Left = 800

End Sub

Function 入力シート未初期化() As Boolean

    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("入力")

    '稼働入力後に値が残るセルを確認
    If ws.Range("M1").Value <> "" _
        Or ws.Range("P1").Value <> "" _
        Or ws.Range("V1").Value <> "" _
        Or ws.Range("Y1").Value <> "" _
        Or ws.Range("AA1").Value <> "" Then

        MsgBox "入力シートが初期化されていません。" & vbCrLf & vbCrLf & _
               "入力シートを初期化してから再度実行してください。", _
               vbExclamation, "入力シート未初期化"

        入力シート未初期化 = True

    Else

        入力シート未初期化 = False

    End If

End Function
