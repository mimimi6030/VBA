Attribute VB_Name = "Reset"
'--------------------------------------------
' 概要
' ・入力シートの変更箇所を削除
' ・印刷用シートに追加された欄を削除
' ・印刷シートの印刷範囲を調整
'--------------------------------------------
Sub 初期化()

    Dim ws As Worksheet
    Dim wsI As Worksheet
    Dim ans As VbMsgBoxResult
    Dim arr As Variant
    Dim i As Long
    Dim c As Range
    Dim lastRowL As Long
    Dim r As Long
    
    Set ws = Sheets("入力")
    Set wsI = Sheets("印刷用")

    ans = MsgBox("入力内容を初期化しますか？", vbYesNo + vbQuestion, "初期化確認")
    If ans = vbNo Then Exit Sub

    'パスワード"TH"で保護解除
    ws.Unprotect Password:="TH"
    wsI.Unprotect Password:="TH"

    'Delete範囲
    arr = Array( _
        "M1", "P1", "V1", "Y1", "Y2", "Y3", "AA1", "AC3", _
        "E3", "E4", "E7", "J4", "J5", "BC4", _
        "H15:H21", "H24", "B27:B36", "F27:F36", "I27:I36", "M15:BI38" _
    )

    For i = LBound(arr) To UBound(arr)
        ws.Range(arr(i)).Value = ""
    Next i

    '時間部分だけ表示形式を再設定
    For Each c In ws.Range("F27:F36")
        c.MergeArea.NumberFormatLocal = "hh:mm;;;"
    Next c

    '停止情報入力欄追加分削除
    lastRowL = 0

    ' L列の15行目から下方向に、最初の空白を探す
    For r = 15 To 200 Step 2
        If ws.Cells(r, "L").Value = "" Then
            lastRowL = r - 1
            Exit For
        End If
    Next r

    ' 39行目以降にデータがある場合だけ削除
    If lastRowL >= 39 Then
        ws.Rows("39:" & lastRowL).Delete
        wsI.Rows("39:" & lastRowL).Delete
    End If

    'パスワード"TH"で再保護
    ws.Protect Password:="TH", AllowFormattingColumns:=True, AllowFiltering:=True
    wsI.Protect Password:="TH", AllowFormattingColumns:=True, AllowFiltering:=True
    
End Sub
