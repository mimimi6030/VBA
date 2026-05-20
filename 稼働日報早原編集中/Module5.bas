Attribute VB_Name = "Module5"
Sub GetValueWithoutOpen()
    Dim conn As Object
    Dim rs As Object
    Dim strConn As String
    Dim c As Variant
    Dim fPath As String
    Dim fDate As Date
    
    ' ファイルパスを変数にまとめておく
    fPath = "\\Dsfile902\div902$\BPD\01_Production_report\000_車体製造部生産日報\02_1車体課\01_新昼夜連絡日誌\B-C棟間生産台数連絡用\【FML_SF】最終生産コミットVer1.0.xlsm"
    
    ' 接続文字列
    strConn = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
              "Data Source=" & fPath & ";" & _
              "Extended Properties=""Excel 12.0 Macro;HDR=NO"";"
    
    Set conn = CreateObject("ADODB.Connection")
    conn.Open strConn
    
    ' K24セルを取得
    Set rs = conn.Execute("SELECT * FROM [入力用$K24:K24]")
    
    If Not rs.EOF Then
        c = rs.Fields(0).Value
    End If
    
    rs.Close
    conn.Close
    
    ' ファイル更新日時を取得
    fDate = FileDateTime(fPath)
    
    ' メッセージボックスに両方表示
    MsgBox "本日のラインタクトは　【" & Format(c, "0.00") & "】です。" & vbCrLf & _
           "ファイル更新日時: " & Format(fDate, "yyyy/mm/dd hh:nn:ss")
End Sub
