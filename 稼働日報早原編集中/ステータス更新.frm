VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ステータス更新 
   Caption         =   "ステータスを更新する異常を選択してください"
   ClientHeight    =   7836
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   12384
   OleObjectBlob   =   "ステータス更新.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "ステータス更新"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CommandButton1_Click()

    Dim 年 As Long
    Dim 月 As Long
    Dim 日 As Long
    Dim i As Long
    Dim lastRow As Long
    Dim 工程 As String
    Dim 設備名 As String
    Dim 車種 As String
    Dim 異常 As String
    Dim 要因 As String
    Dim 対策 As String
    Dim ステータス As String
    Dim 更新日 As Date
    Dim 期日 As Date
    Dim 行() As String

    For i = 1 To 7

        If Me.Controls("TextBox" & i).Value = "" Then
        
            MsgBox "入力されていない項目があります。"
            Exit Sub
        
        End If

    Next i

    For i = 1 To 5

        If Me.Controls("ComboBox" & i).Value = "" Then

            MsgBox "入力されていない項目があります。"
            Exit Sub
        
        End If

    Next i

    工程 = ComboBox1.Value
    設備名 = ComboBox2.Value
    車種 = ComboBox3.Value
    異常 = ComboBox4.Value
    要因 = TextBox4.Value
    対策 = TextBox5.Value
    ステータス = ComboBox5.Value
    更新日 = DateSerial(TextBox1.Value, TextBox2.Value, TextBox3.Value)

    If ステータス <> "Close" Then

        月 = TextBox6.Value
        日 = TextBox7.Value
        期日 = DateSerial(Year(Date), 月, 日)

        If 期日 < Date Then
        
            期日 = DateSerial(Year(Date) + 1, 月, 日)
        
        End If

    End If

    lastRow = Cells(Rows.Count, "B").End(xlUp).Row

    For i = 4 To lastRow

        If Cells(i, "B") = 工程 And Cells(i, "C") = 設備名 And Cells(i, "E") = 車種 And Cells(i, "F") = 異常 Then

            行 = Split(Cells(i, "K"), ".")
            Exit For
        
        End If

    Next i

    With Worksheets("停止内容")
        'シートの保護解除
        .Unprotect Password:="TH"

        For i = LBound(行) To UBound(行)

            .Cells(CInt(行(i)), "Q") = 要因
            .Cells(CInt(行(i)), "S") = 対策
            .Cells(CInt(行(i)), "V") = ステータス
        
            If ステータス <> "Close" Then
                .Cells(CInt(行(i)), "W") = 期日
            End If

            .Cells(CInt(行(i)), "X") = 更新日
            .Cells(CInt(行(i)), "X").NumberFormat = "mm/dd"

        Next i

        'パスワード"TH"で再保護
        .Protect Password:="TH", AllowFormattingColumns:=True, AllowFiltering:=True

    End With

    Sheets("対策フォローリスト").Activate

    Unload Me

End Sub

Private Sub ComboBox1_Change()

    Dim i As Long
    Dim lastRow As Long
    Dim dic As Object

    '工程がリストから選択された時、設備名を重複ないように取得
    Set dic = CreateObject("Scripting.Dictionary")

    ComboBox2.Clear
    ComboBox3.Clear
    ComboBox4.Clear
    TextBox4 = ""
    TextBox5 = ""
    TextBox6 = ""
    TextBox7 = ""

    lastRow = Cells(Rows.Count, "B").End(xlUp).Row

    For i = 4 To lastRow
        If Cells(i, "B").Value = ComboBox1.Value Then
            If Cells(i, "C").Value <> "" Then
                If Not dic.Exists(Cells(i, "C").Value) Then

                    dic.Add Cells(i, "C").Value, 1

                End If
            End If
        End If
    Next i

    ComboBox2.List = dic.Keys

End Sub

Private Sub ComboBox2_Change()

    Dim i As Long
    Dim lastRow As Long
    Dim valB As String
    Dim valC As String
    Dim dicE As Object

    Set dicE = CreateObject("Scripting.Dictionary")

    valB = ComboBox1.Value
    valC = ComboBox2.Value

    Label8.Caption = ""
    ComboBox3.Clear
    ComboBox4.Clear
    TextBox4 = ""
    TextBox5 = ""
    TextBox6 = ""
    TextBox7 = ""

    ' B列の最終行を取得
    lastRow = Cells(Rows.Count, "B").End(xlUp).Row

    ' ループ
    For i = 4 To lastRow

        If Cells(i, "B").Value = valB And Cells(i, "C").Value = valC Then

            If Label8.Caption = "" Then
                '初回だけLabel8に文字入れ
                Label8.Caption = Cells(i, "D").Value
            
            End If

            '車種を重複ないよう取得
            If Cells(i, "E").Value <> "" Then
            
                If Not dicE.Exists(Cells(i, "E").Value) Then

                    dicE.Add Cells(i, "E").Value, 1

                End If
            
            End If

        End If

    Next i

    ComboBox3.List = dicE.Keys

End Sub

Private Sub ComboBox3_Change()

    Dim i As Long
    Dim lastRow As Long
    Dim valB As String
    Dim valC As String
    Dim valE As String
    Dim dic As Object

    Set dic = CreateObject("Scripting.Dictionary")

    valB = ComboBox1.Value
    valC = ComboBox2.Value
    valE = ComboBox3.Value

    ComboBox4.Clear
    TextBox4 = ""
    TextBox5 = ""
    TextBox6 = ""
    TextBox7 = ""

    lastRow = Cells(Rows.Count, "B").End(xlUp).Row

    For i = 4 To lastRow

        If Cells(i, "B").Value = valB And Cells(i, "C").Value = valC And Cells(i, "E").Value = valE Then

            If Cells(i, "F").Value <> "" Then
            
                If Not dic.Exists(Cells(i, "F").Value) Then

                    dic.Add Cells(i, "F").Value, 1

                End If
            
            End If

        End If

    Next i

    ComboBox4.List = dic.Keys

End Sub

Private Sub ComboBox4_Change()

    Dim i As Long
    Dim lastRow As Long
    Dim valB As String
    Dim valC As String
    Dim valE As String
    Dim valF As String

    valB = ComboBox1.Value
    valC = ComboBox2.Value
    valE = ComboBox3.Value
    valF = ComboBox4.Value

    TextBox4.Value = ""
    TextBox5.Value = ""
    TextBox6 = ""
    TextBox7 = ""

    lastRow = Cells(Rows.Count, "B").End(xlUp).Row

    For i = 4 To lastRow

        If Cells(i, "B").Value = valB And Cells(i, "C").Value = valC And Cells(i, "E").Value = valE And Cells(i, "F").Value = valF Then

            TextBox4.Value = Cells(i, "G").Value
            TextBox5.Value = Cells(i, "H").Value
            ComboBox5.Value = Cells(i, "J").Value
            
            Exit For

        End If

    Next i

End Sub

Private Sub ComboBox5_Change()

    If ComboBox5.Value = "Close" Then

        TextBox6.Value = "-"
        TextBox7.Value = "-"

    Else
    
        TextBox6.Value = ""
        TextBox7.Value = ""

    End If

End Sub

Private Sub UserForm_Initialize()

    Dim 今日 As Date
    Dim i As Long
    Dim lastRow As Long
    Dim dicB As Object

    '日付をあらかじめ自動入力。夜勤の場合は始業時の日付になるようにしてる
    If Hour(Time) >= 20 Or Hour(Time) < 7 Then

        今日 = DateAdd("d", -1, Date)

    Else

        今日 = Date

    End If

    TextBox1.Value = Year(今日)
    TextBox2.Value = Month(今日)
    TextBox3.Value = Day(今日)

    '工程のボックスにB列から重複ないよう値を取得
    Set dicB = CreateObject("Scripting.Dictionary")

    lastRow = Cells(Rows.Count, "A").End(xlUp).Row

    For i = 4 To lastRow

        If Cells(i, "B") <> "" Then
        
            If Not dicB.Exists(Cells(i, "B").Value) Then
            
                dicB.Add Cells(i, "B").Value, 1
            
            End If

        End If

    Next i

    ComboBox1.List = dicB.Keys
    ComboBox5.AddItem "原因調査中"
    ComboBox5.AddItem "対策検討中"
    ComboBox5.AddItem "対策待ち"
    ComboBox5.AddItem "Close"

End Sub
