VERSION 5.00
Begin VB.Form SETTEL 
   Caption         =   "電話番号設定"
   ClientHeight    =   8805
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   11415
   Icon            =   "SETTEL.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8805
   ScaleWidth      =   11415
   StartUpPosition =   1  'ｵｰﾅｰ ﾌｫｰﾑの中央
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   255
      Index           =   4
      Left            =   6000
      TabIndex        =   9
      Top             =   480
      Width           =   255
   End
   Begin VB.TextBox txtTel 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   0
      Left            =   8280
      MaxLength       =   16
      TabIndex        =   28
      Top             =   7320
      Width           =   2295
   End
   Begin VB.TextBox txtTel 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   1
      Left            =   8280
      MaxLength       =   16
      TabIndex        =   29
      Top             =   7800
      Width           =   2295
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   255
      Index           =   3
      Left            =   6000
      TabIndex        =   27
      Top             =   6720
      Width           =   255
   End
   Begin VB.TextBox TextFamilyTel 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   5
      Left            =   8400
      MaxLength       =   16
      TabIndex        =   26
      Top             =   5640
      Width           =   2295
   End
   Begin VB.TextBox TextFamilyTel 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   4
      Left            =   8400
      MaxLength       =   16
      TabIndex        =   24
      Top             =   5160
      Width           =   2295
   End
   Begin VB.TextBox TextFamilyTel 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   3
      Left            =   8400
      MaxLength       =   16
      TabIndex        =   22
      Top             =   4680
      Width           =   2295
   End
   Begin VB.TextBox TextFamilyTel 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   2
      Left            =   8400
      MaxLength       =   16
      TabIndex        =   20
      Top             =   4200
      Width           =   2295
   End
   Begin VB.TextBox TextFamilyTel 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   1
      Left            =   8400
      MaxLength       =   16
      TabIndex        =   18
      Top             =   3720
      Width           =   2295
   End
   Begin VB.TextBox TextFamilyName 
      Height          =   375
      IMEMode         =   6  '半角ｶﾀｶﾅ
      Index           =   5
      Left            =   6720
      MaxLength       =   6
      TabIndex        =   25
      Top             =   5640
      Width           =   1335
   End
   Begin VB.TextBox TextFamilyName 
      Height          =   375
      IMEMode         =   6  '半角ｶﾀｶﾅ
      Index           =   4
      Left            =   6720
      MaxLength       =   6
      TabIndex        =   23
      Top             =   5160
      Width           =   1335
   End
   Begin VB.TextBox TextFamilyName 
      Height          =   375
      IMEMode         =   6  '半角ｶﾀｶﾅ
      Index           =   3
      Left            =   6720
      MaxLength       =   6
      TabIndex        =   21
      Top             =   4680
      Width           =   1335
   End
   Begin VB.TextBox TextFamilyName 
      Height          =   375
      IMEMode         =   6  '半角ｶﾀｶﾅ
      Index           =   2
      Left            =   6720
      MaxLength       =   6
      TabIndex        =   19
      Top             =   4200
      Width           =   1335
   End
   Begin VB.TextBox TextFamilyName 
      Height          =   375
      IMEMode         =   6  '半角ｶﾀｶﾅ
      Index           =   1
      Left            =   6720
      MaxLength       =   6
      TabIndex        =   17
      Top             =   3720
      Width           =   1335
   End
   Begin VB.TextBox TextFamilyTel 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   0
      Left            =   8400
      MaxLength       =   16
      TabIndex        =   16
      Top             =   3240
      Width           =   2295
   End
   Begin VB.TextBox TextFamilyName 
      Height          =   375
      IMEMode         =   6  '半角ｶﾀｶﾅ
      Index           =   0
      Left            =   6720
      MaxLength       =   6
      TabIndex        =   15
      Top             =   3240
      Width           =   1335
   End
   Begin VB.TextBox TextFuzai 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   1
      Left            =   7200
      MaxLength       =   5
      TabIndex        =   13
      Top             =   1920
      Width           =   975
   End
   Begin VB.TextBox TextFuzai 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   0
      Left            =   7200
      MaxLength       =   16
      TabIndex        =   11
      Top             =   960
      Width           =   2055
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   255
      Index           =   2
      Left            =   6000
      TabIndex        =   14
      Top             =   2640
      Width           =   255
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   255
      Index           =   1
      Left            =   6000
      TabIndex        =   12
      Top             =   2040
      Width           =   255
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   255
      Index           =   0
      Left            =   6000
      TabIndex        =   10
      Top             =   1080
      Width           =   255
   End
   Begin VB.CommandButton CMD_FAMILY 
      Height          =   495
      Left            =   5160
      Picture         =   "SETTEL.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   41
      Top             =   9120
      Width           =   615
   End
   Begin VB.CommandButton Cmd_TELNEXT 
      Height          =   375
      Left            =   4800
      Picture         =   "SETTEL.frx":074C
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   3
      Top             =   480
      Width           =   375
   End
   Begin VB.CommandButton Cmd_TELBEFORE 
      Height          =   375
      Left            =   4800
      Picture         =   "SETTEL.frx":0B8E
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   2
      Top             =   120
      Width           =   375
   End
   Begin VB.TextBox Text1 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   6
      Left            =   1560
      MaxLength       =   4
      TabIndex        =   8
      Text            =   "Text1"
      ToolTipText     =   "1から9999の呼出番号を設定してください"
      Top             =   3600
      Width           =   3015
   End
   Begin VB.CommandButton cmdSETTEL 
      Caption         =   "設定＆戻る"
      Height          =   735
      Left            =   360
      Picture         =   "SETTEL.frx":0FD0
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   30
      Top             =   7920
      Width           =   1095
   End
   Begin VB.CommandButton cmdCANCEL 
      Caption         =   "キャンセル"
      Height          =   735
      Left            =   3000
      Picture         =   "SETTEL.frx":1412
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   32
      Top             =   7920
      Width           =   1095
   End
   Begin VB.CommandButton cmdDEL 
      Caption         =   "削除"
      Height          =   735
      Left            =   1680
      Picture         =   "SETTEL.frx":1854
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   31
      Top             =   7920
      Width           =   1095
   End
   Begin VB.CommandButton cmdADD 
      Caption         =   "設定＆次へ"
      Height          =   735
      Left            =   4320
      Picture         =   "SETTEL.frx":1C96
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   33
      Top             =   7920
      Width           =   1095
   End
   Begin VB.TextBox Text1 
      Height          =   375
      IMEMode         =   4  '全角ひらがな
      Index           =   5
      Left            =   1560
      MaxLength       =   50
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   3120
      Width           =   3015
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Index           =   4
      Left            =   360
      TabIndex        =   39
      Text            =   "Text1"
      Top             =   9240
      Width           =   4695
   End
   Begin VB.TextBox Text1 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   3
      Left            =   1560
      MaxLength       =   16
      TabIndex        =   6
      Text            =   "Text1"
      Top             =   1680
      Width           =   3015
   End
   Begin VB.TextBox Text1 
      Height          =   375
      IMEMode         =   4  '全角ひらがな
      Index           =   2
      Left            =   1560
      MaxLength       =   50
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   1200
      Width           =   3015
   End
   Begin VB.TextBox Text1 
      Height          =   375
      IMEMode         =   3  'ｵﾌ固定
      Index           =   1
      Left            =   1560
      MaxLength       =   4
      TabIndex        =   4
      Text            =   "Text1"
      ToolTipText     =   "1から9999の部屋番号を設定します"
      Top             =   720
      Width           =   3015
   End
   Begin VB.TextBox Text1 
      Enabled         =   0   'False
      Height          =   375
      IMEMode         =   8  '半角英数
      Index           =   0
      Left            =   1560
      MaxLength       =   3
      TabIndex        =   1
      Text            =   "Text1"
      ToolTipText     =   "1から500までの数字を入力"
      Top             =   240
      Width           =   3015
   End
   Begin VB.Label Label3 
      Caption         =   "*名前に設定できる文字数は最大6文字"
      Height          =   255
      Index           =   9
      Left            =   6720
      TabIndex        =   68
      Top             =   6120
      Width           =   3135
   End
   Begin VB.Label Label1 
      Caption         =   "0 ：  『お願い』をご覧ください"
      Height          =   255
      Index           =   9
      Left            =   7200
      TabIndex        =   67
      Top             =   1440
      Width           =   2295
   End
   Begin VB.Label Label1 
      Caption         =   "(時間×2秒)"
      Height          =   255
      Index           =   8
      Left            =   3360
      TabIndex        =   66
      Top             =   2760
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "0099+時間+電話番号 ： ダイヤルまでの遅延時間"
      Height          =   255
      Index           =   7
      Left            =   1560
      TabIndex        =   65
      Top             =   2520
      Width           =   3735
   End
   Begin VB.Label Label1 
      Caption         =   "0098+電話番号　　　　 ： 英語表記"
      Height          =   255
      Index           =   6
      Left            =   1560
      TabIndex        =   64
      Top             =   2160
      Width           =   3015
   End
   Begin VB.Label Label3 
      Caption         =   "*室番号は半角数字のみ"
      Height          =   255
      Index           =   18
      Left            =   1560
      TabIndex        =   63
      Top             =   4320
      Width           =   2535
   End
   Begin VB.Label Label3 
      Caption         =   "*電話番号は半角数字、－のみ"
      Height          =   255
      Index           =   17
      Left            =   1560
      TabIndex        =   62
      Top             =   4680
      Width           =   2535
   End
   Begin VB.Label Label3 
      Caption         =   "*ユニットのVER803以降で対応"
      Height          =   255
      Index           =   16
      Left            =   8280
      TabIndex        =   61
      Top             =   8280
      Width           =   2535
   End
   Begin VB.Line Line3 
      Index           =   4
      X1              =   5760
      X2              =   11160
      Y1              =   2400
      Y2              =   2400
   End
   Begin VB.Label Label3 
      Caption         =   "なし"
      Height          =   255
      Index           =   14
      Left            =   6360
      TabIndex        =   60
      Top             =   480
      Width           =   2055
   End
   Begin VB.Label Label4 
      Caption         =   "２ ：　携帯"
      Height          =   255
      Index           =   7
      Left            =   6360
      TabIndex        =   59
      Top             =   7800
      Width           =   1095
   End
   Begin VB.Label Label4 
      Caption         =   "１ ：　自宅"
      Height          =   255
      Index           =   6
      Left            =   6360
      TabIndex        =   58
      Top             =   7440
      Width           =   1095
   End
   Begin VB.Label Label3 
      Caption         =   "電話番号　（メッセージには非表示）"
      Height          =   255
      Index           =   13
      Left            =   8280
      TabIndex        =   57
      Top             =   7080
      Width           =   2775
   End
   Begin VB.Label Label3 
      Caption         =   "番号選択　（名前なし）　　　　※英語表記対応"
      Height          =   255
      Index           =   12
      Left            =   6360
      TabIndex        =   56
      Top             =   6720
      Width           =   4455
   End
   Begin VB.Line Line3 
      Index           =   3
      X1              =   5760
      X2              =   11160
      Y1              =   8640
      Y2              =   8640
   End
   Begin VB.Line Line3 
      Index           =   2
      X1              =   5760
      X2              =   11160
      Y1              =   1800
      Y2              =   1800
   End
   Begin VB.Line Line3 
      Index           =   1
      X1              =   5760
      X2              =   11160
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Line Line5 
      X1              =   9480
      X2              =   11160
      Y1              =   240
      Y2              =   240
   End
   Begin VB.Line Line4 
      X1              =   11160
      X2              =   11160
      Y1              =   240
      Y2              =   8640
   End
   Begin VB.Line Line3 
      Index           =   0
      X1              =   5760
      X2              =   11160
      Y1              =   6480
      Y2              =   6480
   End
   Begin VB.Label Label4 
      Caption         =   "６ ："
      Height          =   255
      Index           =   5
      Left            =   6360
      TabIndex        =   55
      Top             =   5760
      Width           =   345
   End
   Begin VB.Label Label4 
      Caption         =   "５ ："
      Height          =   255
      Index           =   4
      Left            =   6360
      TabIndex        =   54
      Top             =   5280
      Width           =   345
   End
   Begin VB.Label Label4 
      Caption         =   "４ ："
      Height          =   255
      Index           =   3
      Left            =   6360
      TabIndex        =   53
      Top             =   4800
      Width           =   345
   End
   Begin VB.Label Label4 
      Caption         =   "３ ："
      Height          =   255
      Index           =   2
      Left            =   6360
      TabIndex        =   52
      Top             =   4320
      Width           =   345
   End
   Begin VB.Label Label4 
      Caption         =   "２ ："
      Height          =   255
      Index           =   1
      Left            =   6360
      TabIndex        =   51
      Top             =   3840
      Width           =   345
   End
   Begin VB.Label Label3 
      Caption         =   "電話番号 (メッセージには非表示)"
      Height          =   255
      Index           =   7
      Left            =   8280
      TabIndex        =   50
      Top             =   3000
      Width           =   2775
   End
   Begin VB.Label Label3 
      Caption         =   "名前 (半角英数ｶﾅ)"
      Height          =   255
      Index           =   6
      Left            =   6600
      TabIndex        =   49
      Top             =   3000
      Width           =   1695
   End
   Begin VB.Label Label4 
      Caption         =   "１ ："
      Height          =   255
      Index           =   0
      Left            =   6360
      TabIndex        =   48
      Top             =   3360
      Width           =   375
   End
   Begin VB.Label Label3 
      Caption         =   "番号選択　(名前あり)"
      Height          =   255
      Index           =   5
      Left            =   6360
      TabIndex        =   47
      Top             =   2640
      Width           =   2055
   End
   Begin VB.Label Label3 
      Caption         =   "号室を呼び出して下さい"
      Height          =   255
      Index           =   4
      Left            =   8280
      TabIndex        =   46
      Top             =   2040
      Width           =   2055
   End
   Begin VB.Label Label3 
      Caption         =   "不在時は"
      Height          =   255
      Index           =   3
      Left            =   6360
      TabIndex        =   45
      Top             =   2040
      Width           =   855
   End
   Begin VB.Label Label3 
      Caption         =   "へ電話して下さい"
      Height          =   255
      Index           =   2
      Left            =   9360
      TabIndex        =   44
      Top             =   1080
      Width           =   1575
   End
   Begin VB.Label Label3 
      Caption         =   "不在時は"
      Height          =   255
      Index           =   1
      Left            =   6360
      TabIndex        =   43
      Top             =   1080
      Width           =   855
   End
   Begin VB.Line Line2 
      X1              =   5760
      X2              =   5760
      Y1              =   240
      Y2              =   8640
   End
   Begin VB.Line Line1 
      X1              =   6000
      X2              =   5760
      Y1              =   240
      Y2              =   240
   End
   Begin VB.Label Label3 
      Caption         =   "ファミリー表示（呼び出し時メッセージ）"
      Height          =   255
      Index           =   0
      Left            =   6240
      TabIndex        =   42
      Top             =   120
      Width           =   3135
   End
   Begin VB.Label Label1 
      Alignment       =   1  '右揃え
      Caption         =   "呼出番号"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   40
      Top             =   3720
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   1  '右揃え
      Caption         =   "備考"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   38
      Top             =   3240
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   255
      Index           =   3
      Left            =   360
      TabIndex        =   37
      Top             =   9000
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   1  '右揃え
      Caption         =   "電話番号"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   36
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   1  '右揃え
      Caption         =   "氏名"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   35
      Top             =   1320
      Width           =   1215
   End
   Begin VB.Label Label1 
      Alignment       =   1  '右揃え
      Caption         =   "室番号"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   34
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label Label2 
      Alignment       =   1  '右揃え
      Caption         =   "No."
      Height          =   255
      Left            =   960
      TabIndex        =   0
      Top             =   360
      Width           =   375
   End
End
Attribute VB_Name = "SETTEL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'AZUMA 追加 START (VER606)
'*************************************************************
'*  VER606で画面をすべて変更
'*          ファミリー表示に自宅・携帯を追加
'*
'*   OUT:none    IN:none
'*   AZUMA  作成：2015.5.21
'*************************************************************


'*************************************************************
'*  ファミリー表示のデータをText1(4)へ設定する
'*   戻り値：False :エラー
'*   OUT:none    IN:none
'*   AZUMA  作成：2015.5.21
'*************************************************************
Private Function SetFamilyText() As Boolean
    'AZUMA 追加 START (VER624)
    Dim iCnt As Integer
    'AZUMA 追加 START (VER625)
    Dim strText As String
    'AZUMA 追加 END (VER625)
    iCnt = 0
    'AZUMA 追加 END (VER624)

    'AZUMA 修正 START (VER625)
    'STRTELNUM = ""
    'AZUMA 修正 END (VER625)
    SetFamilyText = False
    
    '------------ なし-------------
    If Option1(4).Value = True Then
        Text1(4).Text = ""
        SetFamilyText = True
        Exit Function
    End If
    
    '------------ 不在時は□へ電話してくださいの場合-------------
    If Option1(0).Value = True Then
        If Trim(TextFuzai(0)) = "" Then
            Call MsgBox("不在時の電話番号を入力してください", vbCritical)
            TextFuzai(0).SetFocus
            Exit Function
        End If
        '-----------------文字の中に半角数字、－以外があった場合はエラー
        If CheckTelNo(TextFuzai(0)) = False Then
            Call MsgBox("設定しようとした不在時の電話番号に誤りがあります", vbCritical)
            TextFuzai(0).SetFocus
            Exit Function
        End If
        Text1(4).Text = C_FUZAIJIWA$ + TextFuzai(0).Text + C_HEDENWA$ '電話番号を転写する
        SetFamilyText = True
        Exit Function
    End If

    '------------ 不在時部屋番号□を呼出してくださいの場合-------------
    If Option1(1).Value = True Then
        If Trim(TextFuzai(1)) = "" Then
            Call MsgBox("不在時の室番号を入力してください", vbCritical)
            TextFuzai(1).SetFocus
            Exit Function
        End If
        '-----------------文字の中に半角数字、－以外があった場合はエラー
        If CheckTelNo(TextFuzai(1)) = False Then
            Call MsgBox("設定しようとした不在時の室番号に誤りがあります", vbCritical)
            TextFuzai(1).SetFocus
            Exit Function
        End If
        Text1(4).Text = C_FUZAIJIWA$ + TextFuzai(1).Text + C_GOUSITU$  '部屋番号を転写する
        SetFamilyText = True
        Exit Function
    End If

    '------------ 番号選択の場合-------------
    If Option1(2).Value = True Then
        'AZUMA 修正 START (VER609)
        'If Trim(TextFamilyName(0).Text) = "" Then
        'AZUMA 削除 START (VER624)
        'If TextFamilyName(0).Text = "" Then
        ''AZUMA 修正 END (VER609)
        '    Call MsgBox("1番の名前は必ず入力してください", vbCritical)
        '    TextFamilyName(0).SetFocus
        '    Exit Function
        'End If
        'AZUMA 削除 END (VER624)
        If Trim(TextFamilyTel(0).Text) = "" Then
            Call MsgBox("1番の電話番号は必ず入力してください", vbCritical)
            TextFamilyTel(0).SetFocus
            Exit Function
        End If
        
        FAMILYTEXT = ""
        FAMILYTELNUM = ""
        
        '-----------------名前の文字の中に全角文字があった場合はエラー
        For Y = 0 To 5
            'AZUMA 修正 START (VER624)
            ''-----------------名前チェック
            'If TextFamilyName(Y).Text = "" Then Exit For
            'For i = 1 To Len(TextFamilyName(Y).Text)
            '    tempchr = Mid(TextFamilyName(Y).Text, i, 1)
            '    If ((Asc(tempchr) >= Asc(" ")) And (Asc(tempchr) <= &H7F)) Or ((Asc(tempchr) >= &HA0) And (Asc(tempchr) <= &HDF)) Then
            '        STRTELNUM = STRTELNUM + tempchr
            '    Else
            '        TextFamilyName(Y).SetFocus
            '        Call MsgBox(Str(Y + 1) + "番の名前に誤りがあります", vbCritical)
            '        Exit Function
            '    End If
            '
            'Next i
            'FAMILYTEXT = FAMILYTEXT + Format(Y + 1, "#") + ":" + TextFamilyName(Y).Text + " " '名前を転写する
            '
            ''-----------------電話番号の空欄チェック
            'If Trim(TextFamilyTel(Y)) = "" Then
            '    TextFamilyTel(Y).SetFocus
            '    Call MsgBox(Str(Y + 1) + "番の電話番号を入力してください", vbCritical)
            '    Exit Function
            'End If
            ''-----------------電話番号の文字の中に数字、－以外があった場合はエラー
            'If CheckTelNo(TextFamilyTel(Y)) = False Then
            '    TextFamilyTel(Y).SetFocus
            '    Call MsgBox(Str(Y + 1) + "番の電話番号に誤りがあります", vbCritical)
            '    Exit Function
            'End If
            
            '電話番号が未入力の時は出る
            If TextFamilyTel(Y).Text = "" Then Exit For
            
            '-----------------名前チェック
            If TextFamilyName(Y).Text <> "" Then
                strText = ""                        'AZUMA 追加 (VER625)
                TextFamilyName(Y).Text = Trim(TextFamilyName(Y).Text)  'AZUMA 追加 (VER625)
                For i = 1 To Len(TextFamilyName(Y).Text)
                    tempchr = Mid(TextFamilyName(Y).Text, i, 1)
                    If ((Asc(tempchr) >= Asc(" ")) And (Asc(tempchr) <= &H7F)) Or ((Asc(tempchr) >= &HA0) And (Asc(tempchr) <= &HDF)) Then
                    'AZUMA 修正 START (VER625)
                    '    STRTELNUM = STRTELNUM + tempchr
                        strText = strText & tempchr
                    ElseIf (Asc(tempchr) = 13) Or (Asc(tempchr) = 10) Then
                        'CR、LFはエラーにせず外す
                    'AZUMA 修正 START (VER625)
                    Else
                        TextFamilyName(Y).SetFocus
                        Call MsgBox(Str(Y + 1) + "番の名前に誤りがあります", vbCritical)
                        Exit Function
                    End If
                Next i
                TextFamilyName(Y).Text = strText         'AZUMA 追加 (VER625)
            End If
            FAMILYTEXT = FAMILYTEXT + Format(Y + 1, "#") + ":" + TextFamilyName(Y).Text + " " '名前を転写する
        
            '-----------------電話番号の文字の中に数字、－以外があった場合はエラー
            If CheckTelNo(TextFamilyTel(Y)) = False Then
                TextFamilyTel(Y).SetFocus
                Call MsgBox(Str(Y + 1) + "番の電話番号に誤りがあります", vbCritical)
                Exit Function
            End If
            'AZUMA 修正 END (VER624)
            'AZUMA 追加 START (VER624)
            '合計文字数を設定
            iCnt = iCnt + Len(TextFamilyName(Y).Text)
            'AZUMA 追加 END (VER624)
            FAMILYTELNUM = FAMILYTELNUM + ";" + TextFamilyTel(Y).Text '電話番号を転写する
        Next Y
        'AZUMA 追加 START (VER624)
        '文字数チェック
        If iCnt > 40 Then
            Call MsgBox("名前に登録できる文字数は１～６に設定した名前の合計が40文字までです", vbCritical)
            TextFamilyName(0).SetFocus
            Exit Function
        End If
        'AZUMA 追加 END (VER624)
        Text1(4).Text = C_BANGOUSENTAKU$ + FAMILYTEXT + FAMILYTELNUM ' 左のテキストボックスに移動
         
        '1番目の電話番号を代表電話番号に無条件で設定する
        Text1(3).Text = TextFamilyTel(0).Text
        SetFamilyText = True
        Exit Function
    End If

    '------------ 自宅携帯の場合-------------
    If Option1(3).Value = True Then
        FAMILYTELNUM = ""
        For Y = 0 To 1
            FAMILYTELNUM = FAMILYTELNUM + ";"   ';を転写する
            If txtTel(Y).Text = "" Then
                txtTel(Y).SetFocus
                Call MsgBox("電話番号を入力してください", vbCritical)
                Exit Function
            Else
                '-----------------電話番号の文字の中に数字、－以外があった場合はエラー
                If CheckTelNo(txtTel(Y)) = False Then

                    Call MsgBox(Str(Y + 1) + "番の電話番号に誤りがあります", vbCritical)
                    Exit Function
                End If
            End If
            FAMILYTELNUM = FAMILYTELNUM + txtTel(Y).Text    '電話番号を転写する
            For i = Len(txtTel(Y).Text) To 15
                FAMILYTELNUM = FAMILYTELNUM & " "           '電話番号の後ろに" "を転写する（電話番号を16桁に固定する為）
                                                            'XDP800で書き換えに対応する為、電話番号を16桁に固定していおく！
            Next
        Next Y
        FAMILYTELNUM = FAMILYTELNUM + ";"   ';を転写する
        Text1(4).Text = C_JITAKUKEITAI$ + FAMILYTELNUM  ' 左のテキストボックスに移動
        
        '1番目の電話番号を代表電話番号に無条件で設定する
        Text1(3).Text = txtTel(0).Text
        
        SetFamilyText = True
    End If

End Function

Private Sub CMD_FAMILY_Click()
    
    'ファミリー表示のデータをText1(4)へ設定
    Call SetFamilyText

End Sub

'△ボタン
Private Sub Cmd_TELBEFORE_Click()
    Dim Y As Integer
    
    Y = Val(Text1(0).Text)
    
    '1件目は何もしない
    If Y = 1 Then
        Exit Sub
    End If

    'テキストのエラーチェック
    If CheckText = False Then
        If MsgBox("前のデータに移動しますか？", vbQuestion & vbYesNo) = vbNo Then
            Exit Sub
        End If
    Else
        '表へ設定
        Call SetHyou(Y)
    End If
    
    '前のデータの表→テキストボックス設定
    Y = Y - 1
    TELNUM.grdTEL.RowSel = Y
    Call SetText(Y)
    
End Sub

'▽ボタン
Private Sub Cmd_TELNEXT_Click()

    '設定＆次へボタンクリック
    CmdAdd_Click

End Sub

'設定＆次へボタン
Private Sub CmdAdd_Click()
    Dim Y As Integer
    
    'テキストのエラーチェック
    If CheckText = False Then
        Exit Sub
    End If
    
    '表へ設定
    Y = Val(Text1(0).Text)
    Call SetHyou(Y)
    
    '電話番号データ最大値設定
    If pubTELMaxY < Y Then
       pubTELMaxY = Y
    End If
    
    'AZUMA 修正 START (VER638)
    'If Y <> 500 Then
    If Y <> K_TELMAXNUM Then
    'AZUMA 修正 END (VER638)
        '次のデータの表→テキストボックス設定
        Y = Y + 1
        TELNUM.grdTEL.RowSel = Y
        Call SetText(Y)
    End If
End Sub

'キャンセルボタン
Private Sub cmdCANCEL_Click()

    SETTEL.Visible = False

End Sub

'削除ボタン
Private Sub cmdDEL_Click()
    Dim Y As Integer
    
    '------- 有効期限機能が設定されており、現在有効の場合は無効設定する---------
    Y = Text1(0).Text
    
    'AZUMA 修正 START (VER624)
    'TEMP = MsgBox("この変更を行った場合、装置にカード登録情報を再設定し、" + Chr$(13) + _
    '              "通行記憶を全て削除する必要があります。よろしいですか？", vbExclamation + vbYesNo)
    
    '削除しても履歴には影響ないのでメッセージ変更
    TEMP = MsgBox("削除してよろしいですか？", vbExclamation + vbYesNo)
    'AZUMA 修正 END (VER624)
    If TEMP = vbNo Then
        Exit Sub
    End If
    
    If pubVALID_TERM = 0 Then 'タグ有効期限機能がOFFの時
        'AZUMA 修正 START (VER624)
        'TEMP = MsgBox("カード登録ファイルのこの行を削除して、以下の行を詰めますか？", vbExclamation + vbYesNo)
        TEMP = MsgBox("この室番号を削除して以下のデータを詰めますか？", vbExclamation + vbYesNo)
        'AZUMA 修正 END (VER624)
        If TEMP = vbNo Then
            '表のクリア
            'Y = Text1(0).Text      '※最初に削除行を保持しているので不要   'AZUMA 削除 (VER625)
            
            '表をクリア
            Call ClearHyou(Y)
            
            'テキストボックスクリア
            Call ClearText
        Else
            '-------------- 削除した行以下を詰める　-------------
            'Y = Val(Text1(0).Text)     '※最初に削除行を保持しているので不要   'AZUMA 削除 (VER625)
        
            '-----
            If Y <= pubTELMaxY Then
        
                For DY = Y To pubTELMaxY
                    For X = 1 To 7
                        If X <> 7 Then
                            Text1(X).Text = ""
                        End If
                        If DY <> pubTELMaxY Then
                            DTgrdTEL(X, DY) = DTgrdTEL(X, DY + 1)
                            TELNUM.grdTEL.TextMatrix(DY, X) = TELNUM.grdTEL.TextMatrix(DY + 1, X)
                        Else
                            DTgrdTEL(X, DY) = ""
                            TELNUM.grdTEL.TextMatrix(DY, X) = ""
                        End If
                    Next
        
                Next DY
                pubTELMaxY = pubTELMaxY - 1
                
                'テキストボックスの設定
                Call SetText(Y)
            End If
            '----
        End If
    
    Else 'タグ有効期限機能がOFFの時
        '-------- 有効期限機能がONになっている場合は装置に再設定を行う---------
        'Y = Text1(0).Text      '※最初に削除行を保持しているので不要   'AZUMA 削除 (VER625)
        
        '表をクリア
        Call ClearHyou(Y)
            
        'テキストボックスクリア
        Call ClearText
    End If
    
    TELNUM.grdTEL.RowSel = Y
    '表の再表示

End Sub

'設定＆戻るボタン
Public Sub cmdSETTEL_Click()
    Dim Y As Integer
    
    'テキストのエラーチェック
    If CheckText = False Then
        Exit Sub
    End If
    
    '表へ設定
    Y = Val(Text1(0).Text)
    Call SetHyou(Y)
    
    '電話番号データ最大値設定
    If pubTELMaxY < Y Then
       pubTELMaxY = Y
    End If
    
    SETTEL.Visible = False
    
End Sub

'*************************************************************
'*
'*  ACTION:テキストのエラーチェック
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Function CheckText() As Boolean
    Dim Y As Integer
    'AZUMA 追加 START (VER624)
    Dim i, j As Integer
    Dim strTemp As String
    'AZUMA 追加 END (VER624)
    
    CheckText = False
    
    'ファミリー表示のデータをText1(4)へ設定
    If SetFamilyText = False Then
        Exit Function
    End If
    
    '----- 部屋番号をチェックする ----
    If Trim(Text1(1).Text) = "" Then
        Call MsgBox("室番号を入力してください", vbCritical)
        Text1(1).SetFocus
        Exit Function
    End If
    If IsDigit(Text1(1).Text) = False Then
        Call MsgBox("設定しようとした室番号に誤りがあります", vbCritical)
        Text1(1).SetFocus
        Exit Function
    End If
    
    '----- 呼出番号をチェックする ----
    If Trim(Text1(6).Text) <> "" Then
        If IsDigit(Text1(6).Text) = False Then
            Call MsgBox("設定しようとした呼出番号に誤りがあります", vbCritical)
            Text1(6).SetFocus
            Exit Function
        End If
    End If
    
    '------ 電話番号のチェック ------
    If Trim(Text1(3).Text) = "" Then
        Call MsgBox("電話番号を入力してください", vbCritical)
        Text1(3).SetFocus
        Exit Function
    End If
    If CheckTelNo(Text1(3)) = False Then
        Call MsgBox("電話番号に誤りがあります", vbCritical)
        Text1(3).SetFocus
        Text1(3).SelStart = 0
        Text1(3).SelLength = Len(Text1(3).Text)
        Exit Function
    End If
    
    CheckText = True

End Function

Private Sub Form_Activate()

    For X = 1 To 6     '項目名を表示
        Label1(X - 1).Caption = DTgrdTEL(X, 0)
    Next
    
    'テキストボックスクリア
    Call SetText(TELNUM.grdTEL.RowSel)
    
End Sub

Private Sub Option1_Click(Index As Integer)
    Dim intA As Integer
    
    '一旦すべてのテキストを操作不可とする
    Text1(3).Enabled = False
    Text1(3).BackColor = Me.BackColor
    For intA = 0 To 1
        TextFuzai(intA).Enabled = False
        TextFuzai(intA).BackColor = Me.BackColor
        txtTel(intA).Enabled = False
        txtTel(intA).BackColor = Me.BackColor
    Next
    For intA = 0 To 5
        TextFamilyName(intA).Enabled = False
        TextFamilyName(intA).BackColor = Me.BackColor
        TextFamilyTel(intA).Enabled = False
        TextFamilyTel(intA).BackColor = Me.BackColor
    Next
    
    Select Case Index
    Case 4  'なし
        Text1(3).Enabled = True
        Text1(3).BackColor = vbWhite
    
    Case 0  '電話してください
        Text1(3).Enabled = True
        Text1(3).BackColor = vbWhite
        TextFuzai(0).Enabled = True
        TextFuzai(0).BackColor = vbWhite
        
    Case 1  '号室を呼び出してください
        Text1(3).Enabled = True
        Text1(3).BackColor = vbWhite
        TextFuzai(1).Enabled = True
        TextFuzai(1).BackColor = vbWhite
        
    Case 2  '番号選択（名前あり）
        For intA = 0 To 5
            TextFamilyName(intA).Enabled = True
            TextFamilyName(intA).BackColor = vbWhite
            TextFamilyTel(intA).Enabled = True
            TextFamilyTel(intA).BackColor = vbWhite
        Next
    
    Case 3  '番号選択（名前なし）
        For intA = 0 To 1
            txtTel(intA).Enabled = True
            txtTel(intA).BackColor = vbWhite
        Next
    
    End Select
    
End Sub

'*************************************************************
'テキストボックスの電話番号チェック　0～9,-のみOK
'                ※CRLFは文字列から外す 'AZUMA 追加 (VER625)
'戻り値  False：ｴﾗｰ
'*************************************************************
Private Function CheckTelNo(ByRef txtObj As Object) As Boolean
    Dim tempchr As String
    'AZUMA 修正 START (VER625)
    Dim strText As String
    strText = ""
    'AZUMA 修正 END (VER625)
    
    txtObj.Text = Trim(txtObj.Text)
    
    For i = 1 To Len(txtObj.Text)
        tempchr = Mid(txtObj.Text, i, 1)
        If ((Asc(tempchr) >= Asc("0")) And (Asc(tempchr) <= Asc("9"))) Or (tempchr = "-") Then
        'AZUMA 追加 START (VER625)
            '0-9と-は設定する
            strText = strText & tempchr
        ElseIf (Asc(tempchr) = 13) Or (Asc(tempchr) = 10) Then
            'CR、LFはエラーにせず外す
        'AZUMA 追加 END (VER625)
        Else
            txtObj.SetFocus
            CheckTelNo = False
            Exit Function
        End If
    Next i
    'AZUMA 追加 START (VER625)
    txtObj.Text = strText
    'AZUMA 追加 END (VER625)
    
    CheckTelNo = True
End Function

'AZUMA 削除 START (VER607)
'*************************************************************
'数値チェック　　0～9のみOK
'戻り値  False：ｴﾗｰ
'*************************************************************
'Private Function IsDigit(ByVal Value As String) As Boolean
'    Dim K As Long
'
'    If Len(Value) = 0 Then
'        IsDigit = False
'        Exit Function
'    End If
'
'        For K = 1 To Len(Value)
'        If Not Mid(Value, K, 1) Like "[0-9]" Then Exit Function
'    Next K
'
'    IsDigit = True
'
'End Function
'AZUMA 削除 START (VER607)

'*************************************************************
'*  各テキストボックスをクリアする
'*
'*   OUT:none    IN:none
'*   AZUMA  作成：2015.5.21
'*************************************************************
Private Sub ClearText()
    
    'AZUMA 修正 START (VER625)
    'For X = 0 To 6
    For X = 1 To 6
    'AZUMA 修正 END (VER625)
        Text1(X).Text = ""
    Next
    Option1(4).Value = True
    For X = 0 To 1
        TextFuzai(X).Text = ""
        txtTel(X).Text = ""
    Next
    For X = 0 To 5
        TextFamilyName(X).Text = ""
        TextFamilyTel(X).Text = ""
    Next
End Sub


'*************************************************************
'*  表をクリアする
'*
'*   OUT:none    IN:none
'*   AZUMA  作成：2015.5.21
'*************************************************************
Private Sub ClearHyou(ByVal vRow As Integer)
    
    For X = 1 To 7
        DTgrdTEL(X, vRow) = ""
        TELNUM.grdTEL.TextMatrix(vRow, X) = ""
    Next
    
End Sub

'*************************************************************
'*  表の内容を各テキストに設定
'*
'*   OUT:none    IN:none
'*   AZUMA  作成：2015.5.21
'*************************************************************
Private Sub SetText(ByVal vRow As Integer)

    'テキストボックスクリア
    Call ClearText
    
    '---- 項目内容を転写する ---
    For X = 0 To 6 '項目内容の書き込み
        Text1(X).Text = DTgrdTEL(X, vRow)
    Next
    
    '-------------------ファミリー用メッセージを右のテキストボックスに埋め込む-----------------------------------
    Option1(4).Value = True '一旦無しを設定
        
    If InStr(Text1(4).Text, C_FUZAIJIWA$) <> 0 Then
        '不在時は
            
        POINT_HEDENWA = InStr(Text1(4).Text, C_HEDENWA$)
        If POINT_HEDENWA <> 0 Then
            '不在時は□へ電話してくださいの場合
            POINT_SPACE = InStr(Text1(4).Text, "は") + 1
            TextFuzai(0).Text = Mid(Text1(4).Text, POINT_SPACE, POINT_HEDENWA - POINT_SPACE)
            Option1(0).Value = True
            Exit Sub
        End If
        '-----------------------------------------------------
        POINT_GOUSITU = InStr(Text1(4).Text, C_GOUSITU$)
        If POINT_GOUSITU <> 0 Then
            '不在時は□号室を呼出してくださいの場合
            POINT_SPACE = InStr(Text1(4).Text, "は") + 1
            TextFuzai(1).Text = Mid(Text1(4).Text, POINT_SPACE, POINT_GOUSITU - POINT_SPACE)
            Option1(1).Value = True
            Exit Sub
        End If
    End If
    
    If InStr(Text1(4).Text, C_BANGOUSENTAKU$) <> 0 Then
        '番号選択
        POINT_TELSTART = 1
    
        For i = 1 To 6
            POINT_NAMESTART = InStr(Text1(4).Text, Chr$(&H30 + i) + ":") + 2
            If POINT_NAMESTART = 2 Then Exit For
            POINT_NAMEEND = InStr(Text1(4).Text, Chr$(&H30 + i + 1) + ":") - 1
            If POINT_NAMEEND <= 0 Then
                POINT_NAMEEND = InStr(POINT_NAMESTART, Text1(4).Text, ";") - 1
            End If
            If POINT_NAMESTART = 0 Or POINT_NAMEEND = 0 Or (POINT_NAMESTART > POINT_NAMEEND) Then Exit For 'ポインタがおかしい時は離脱する
       
            TextFamilyName(i - 1).Text = Mid(Text1(4).Text, POINT_NAMESTART, POINT_NAMEEND - POINT_NAMESTART)
            '---------------------------------- 電話番号をセットする-----------------
            POINT_TELSTART = InStr(POINT_TELSTART, Text1(4).Text, ";") + 1
            POINT_TELEND = InStr(POINT_TELSTART, Text1(4).Text, ";")
            If POINT_TELEND = 0 Then POINT_TELEND = Len(Text1(4).Text) + 1
       
            If POINT_TELSTART = 0 Or POINT_TELEND = 0 Or (POINT_TELSTART > POINT_TELEND) Then Exit For 'ポインタがおかしい時は離脱する
            
            TextFamilyTel(i - 1).Text = Mid(Text1(4).Text, POINT_TELSTART, POINT_TELEND - POINT_TELSTART)
        Next i
        Option1(2).Value = True
        Exit Sub
    End If
  
    If InStr(Text1(4).Text, C_JITAKUKEITAI$) <> 0 Then
        '自宅携帯;TEL①;TEL②
        strTemp = Mid(Text1(4).Text, 6, 16)
        txtTel(0).Text = Trim(strTemp)      '電話番号を16桁に固定する為に後ろに" "を追加しているのでﾃｷｽﾄ設定時は削除する
        strTemp = Mid(Text1(4).Text, 23, 16)
        txtTel(1).Text = Trim(strTemp)      '電話番号を16桁に固定する為に後ろに" "を追加しているのでﾃｷｽﾄ設定時は削除する
        Option1(3).Value = True
        Exit Sub
    End If
End Sub


'*************************************************************
'*  テキストの内容を表に設定
'*
'*   OUT:none    IN:none
'*   AZUMA  作成：2015.5.21
'*************************************************************
Private Sub SetHyou(ByVal vRow As Integer)
    
    F_EDITCARDFILE = 1 'カードファイルをEDITした場合設定

    For X = 1 To 6
        TELNUM.grdTEL.TextMatrix(vRow, X) = Text1(X).Text
        DTgrdTEL(X, vRow) = Text1(X).Text
    Next
    
    If pubTELMaxY < vRow Then
       pubTELMaxY = vRow
    End If
    
    pubFILEBACKUP   ' ｶｰﾄﾞ登録ﾌｧｲﾙをセーブする

End Sub
'AZUMA 追加 END (VER606)

