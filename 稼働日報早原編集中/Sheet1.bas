Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)

    Dim Locat As Object
    Dim Service As Object
    Dim nPro As Object
    Dim nLog As Object
    Dim UserName As String
    Dim FullName As String
    Dim sign As String

    'BC4セルをダブルクリックで苗字入れるやつ

    ' BC4セルが対象
    If Not Intersect(Target, Me.Range("BC4")) Is Nothing Then

        ' WMI接続
        Set Locat = CreateObject("WbemScripting.SWbemLocator")
        Set Service = Locat.ConnectServer
        Set nPro = Service.ExecQuery("Select * From Win32_NetworkLoginProfile")

        ' ログインユーザー名取得
        UserName = CreateObject("WScript.Network").UserName

        ' フルネーム取得
        For Each nLog In nPro

            If InStr(nLog.Name, UserName) > 0 Then

                FullName = nLog.FullName
                Exit For
    
            End If

        Next

        ' 苗字抽出（FullNameに (苗字 名前) が入っている前提）
        If FullName <> "" Then

            sign = Mid(FullName, InStr(FullName, "(") + 1)
            sign = Left(sign, InStr(sign, " ") - 1)

            ' BC4セルに入力
            Target.Value = sign

        End If

        Cancel = True ' ダブルクリックによる編集をキャンセル

    End If

End Sub

Private Sub Worksheet_Change(ByVal Target As Range)

    Dim v As Variant
    Dim h As Integer
    Dim m As Integer
    Dim s As String

    On Error Resume Next
    ' 対象範囲：F27:F36　他工程停止の停止時刻に3～4桁の数字を入れたら時刻形式にする
    If Not Intersect(Target, Me.Range("F27:F36")) Is Nothing Then

        If IsNumeric(Target.Value) And Target.Value <> "" Then
            '2～4桁の数字のみ処理
            If Len(Target.Value) >= 2 And Len(Target.Value) <= 4 Then

                s = Format(Target.Value, "0000")   ' 常に4桁に変換
                h = Left(s, Len(s) - 2)           ' 上2桁または1桁が時間
                m = Right(s, 2)                   ' 下2桁が分

                Application.EnableEvents = False   ' 無限ループ防止
                Target.Value = TimeSerial(h, m, 0)
                Target.NumberFormatLocal = "hh:mm;;;"
                Application.EnableEvents = True

            End If

        End If

    End If
    
    On Error GoTo 0

End Sub


