VERSION 5.00
Begin VB.Form SETUNIT 
   BorderStyle     =   3  '固定ﾀﾞｲｱﾛｸﾞ
   Caption         =   "ユニットの設定"
   ClientHeight    =   6645
   ClientLeft      =   1785
   ClientTop       =   2520
   ClientWidth     =   8025
   Icon            =   "SETUNIT.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'Z ｵｰﾀﾞｰ
   ScaleHeight     =   6645
   ScaleWidth      =   8025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '画面の中央
   Visible         =   0   'False
   Begin VB.CommandButton CMD_READTEL 
      Caption         =   "ユニットから電話番号読み込み"
      Height          =   375
      Left            =   480
      TabIndex        =   9
      Top             =   4440
      Width           =   3135
   End
   Begin VB.CommandButton CMD_READTAG 
      Caption         =   "ユニットからカード情報読み込み"
      Height          =   375
      Left            =   480
      TabIndex        =   8
      Top             =   3840
      Width           =   3135
   End
   Begin VB.ComboBox Combo2 
      Height          =   300
      ItemData        =   "SETUNIT.frx":030A
      Left            =   5640
      List            =   "SETUNIT.frx":030C
      TabIndex        =   12
      Text            =   "連続"
      Top             =   3360
      Width           =   1095
   End
   Begin VB.TextBox Text4 
      Height          =   270
      Left            =   5640
      TabIndex        =   11
      Top             =   2880
      Width           =   975
   End
   Begin VB.CheckBox Check1 
      Caption         =   "通行履歴バッファがフルの時もっとも古い記憶から消す"
      Height          =   255
      Left            =   600
      TabIndex        =   10
      Top             =   5160
      Width           =   4815
   End
   Begin VB.CommandButton CMD_SEND 
      Caption         =   "設定"
      Height          =   732
      Left            =   3360
      Picture         =   "SETUNIT.frx":030E
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   13
      Top             =   5760
      Width           =   1095
   End
   Begin VB.CommandButton CMD_CAN 
      Caption         =   "キャンセル"
      Height          =   732
      Left            =   240
      Picture         =   "SETUNIT.frx":0750
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   14
      Top             =   5760
      Width           =   1095
   End
   Begin VB.ComboBox CMB_SELUNIT 
      Height          =   300
      Left            =   3360
      Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
      TabIndex        =   0
      Top             =   240
      Width           =   1815
   End
   Begin VB.TextBox Text3 
      Alignment       =   1  '右揃え
      Height          =   270
      Index           =   3
      Left            =   2280
      TabIndex        =   4
      Top             =   2640
      Width           =   735
   End
   Begin VB.TextBox Text3 
      Alignment       =   1  '右揃え
      Height          =   270
      Index           =   2
      Left            =   2280
      TabIndex        =   3
      Top             =   2160
      Width           =   735
   End
   Begin VB.TextBox Text3 
      Alignment       =   1  '右揃え
      Height          =   270
      Index           =   1
      Left            =   2280
      TabIndex        =   2
      Top             =   1680
      Width           =   735
   End
   Begin VB.TextBox Text3 
      Alignment       =   1  '右揃え
      Height          =   270
      Index           =   0
      Left            =   2280
      TabIndex        =   1
      Top             =   1200
      Width           =   735
   End
   Begin VB.CommandButton CMD_RET 
      Caption         =   "戻る"
      Height          =   732
      Left            =   6600
      Picture         =   "SETUNIT.frx":0B92
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   15
      Top             =   5760
      Width           =   1215
   End
   Begin VB.CommandButton CMD_SETTIME 
      Caption         =   "パソコンの時刻に合わせる"
      Height          =   375
      Left            =   4440
      TabIndex        =   7
      Top             =   2040
      Width           =   2415
   End
   Begin VB.TextBox Text2 
      Height          =   270
      Left            =   5640
      TabIndex        =   6
      Text            =   "受信できていません"
      Top             =   1560
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Left            =   5640
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   1080
      Width           =   1695
   End
   Begin VB.Timer tmrSETUNIT 
      Interval        =   500
      Left            =   2640
      Top             =   5760
   End
   Begin VB.Label Label3 
      Caption         =   "*ファミリー表示はユニットのVER803以降で対応"
      Height          =   255
      Index           =   6
      Left            =   3720
      TabIndex        =   33
      Top             =   4560
      Width           =   3855
   End
   Begin VB.Label Label3 
      Caption         =   "ユニット"
      Height          =   255
      Index           =   5
      Left            =   2520
      TabIndex        =   32
      Top             =   240
      Width           =   735
   End
   Begin VB.Label Label3 
      Caption         =   "*カードの室番号はユニットのVER807以降で対応"
      Height          =   255
      Index           =   16
      Left            =   3720
      TabIndex        =   31
      Top             =   3960
      Width           =   3855
   End
   Begin VB.Label Label5 
      Caption         =   "4桁"
      Height          =   255
      Index           =   1
      Left            =   6720
      TabIndex        =   30
      Top             =   2880
      Width           =   735
   End
   Begin VB.Label Label6 
      Caption         =   "ラッチタイプ"
      Height          =   255
      Left            =   4560
      TabIndex        =   29
      Top             =   3360
      Width           =   975
   End
   Begin VB.Label Label5 
      Caption         =   "ユニットパスワード"
      Height          =   255
      Index           =   0
      Left            =   4080
      TabIndex        =   28
      Top             =   2880
      Width           =   1575
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000003&
      Index           =   5
      X1              =   7800
      X2              =   7800
      Y1              =   360
      Y2              =   5520
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000003&
      Index           =   4
      X1              =   240
      X2              =   240
      Y1              =   360
      Y2              =   5520
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   8
      X1              =   7800
      X2              =   240
      Y1              =   5520
      Y2              =   5520
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   7
      X1              =   7800
      X2              =   5280
      Y1              =   360
      Y2              =   360
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   6
      X1              =   2400
      X2              =   240
      Y1              =   360
      Y2              =   360
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000003&
      Index           =   3
      X1              =   3600
      X2              =   3600
      Y1              =   840
      Y2              =   3120
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000003&
      Index           =   2
      X1              =   480
      X2              =   480
      Y1              =   840
      Y2              =   3120
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   5
      X1              =   3600
      X2              =   480
      Y1              =   3120
      Y2              =   3120
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   4
      X1              =   3600
      X2              =   2040
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   3
      X1              =   1080
      X2              =   480
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label4 
      Caption         =   "秒"
      Height          =   255
      Index           =   3
      Left            =   3120
      TabIndex        =   27
      Top             =   2760
      Width           =   375
   End
   Begin VB.Label Label4 
      Caption         =   "秒"
      Height          =   255
      Index           =   2
      Left            =   3120
      TabIndex        =   26
      Top             =   2280
      Width           =   375
   End
   Begin VB.Label Label4 
      Caption         =   "秒"
      Height          =   255
      Index           =   1
      Left            =   3120
      TabIndex        =   25
      Top             =   1800
      Width           =   375
   End
   Begin VB.Label Label4 
      Caption         =   "秒"
      Height          =   255
      Index           =   0
      Left            =   3120
      TabIndex        =   24
      Top             =   1320
      Width           =   375
   End
   Begin VB.Label Label3 
      Caption         =   "入館センサ有効"
      Height          =   255
      Index           =   4
      Left            =   840
      TabIndex        =   23
      Top             =   2640
      Width           =   1335
   End
   Begin VB.Label Label3 
      Caption         =   "ドアオープンタイム"
      Height          =   255
      Index           =   3
      Left            =   720
      TabIndex        =   22
      Top             =   2160
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "アラームタイム"
      Height          =   255
      Index           =   2
      Left            =   960
      TabIndex        =   21
      Top             =   1680
      Width           =   1215
   End
   Begin VB.Label Label3 
      Caption         =   "ラッチタイム"
      Height          =   255
      Index           =   1
      Left            =   1200
      TabIndex        =   20
      Top             =   1200
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "時間設定"
      Height          =   255
      Index           =   0
      Left            =   1200
      TabIndex        =   19
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "時計"
      Height          =   255
      Left            =   4560
      TabIndex        =   18
      Top             =   720
      Width           =   495
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   2
      X1              =   7560
      X2              =   3960
      Y1              =   2640
      Y2              =   2640
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   1
      X1              =   7560
      X2              =   5040
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000003&
      Index           =   1
      X1              =   7560
      X2              =   7560
      Y1              =   840
      Y2              =   2640
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000003&
      Index           =   0
      X1              =   3960
      X2              =   3960
      Y1              =   840
      Y2              =   2640
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000003&
      Index           =   0
      X1              =   4440
      X2              =   3960
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label1 
      Caption         =   "ユニットの時刻"
      Height          =   255
      Index           =   1
      Left            =   4200
      TabIndex        =   17
      Top             =   1560
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "パソコンの時刻"
      Height          =   255
      Index           =   0
      Left            =   4200
      TabIndex        =   16
      Top             =   1080
      Width           =   1215
   End
End
Attribute VB_Name = "SETUNIT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'*************************************************************
'*
'*      設定ユニットコンボを選択したとき
'*  ACTION:データーを表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CMB_SELUNIT_Click()

    '--- 現在時刻読み取りを中止---
    If pubDEBUG = vbYes Then
        On Error GoTo 0
    Else
        On Error GoTo L_CMB_SELUNIT_ERR
    End If
    
    tmrSETUNIT.Enabled = False
    
    pubTimer10msSTART = Timer
    pubTimer10ms = 0
    
    'AZUMA 削除 START (VER652)
'    Do Until pubTimer10ms > 20 ' 200mS 待ち
'        dummy = DoEvents() '割り込みルーチンを処理
'        usrSETTIMER10MS
'    Loop
'
'    usrRECDATA
    'AZUMA 削除 END (VER652)

    '-------- 端末の設定を読み込む -------------

    'C_GETSYSTEMINFORMATION$ = Chr$(73)     'AZUMA 削除 (VER645)
    If CMB_SELUNIT.ListIndex >= 0 Then
        MAIN.MSComm.Output = "@" + Chr$(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)) + C_GETSYSTEMINFORMATION$
        usrRECDATA

        If pubRCVCMD <> 91 Then
            response = MsgBox("ユニットが反応しません", vbCritical)
            
            GoTo L_CMB_SELUNIT_END
        End If

        'AZUMA 追加 START (VER625)
        If UBound(pubRCVDATA) <= 17 Then
            response = MsgBox("ユニットからデータを取得できません", vbCritical)
            GoTo L_CMB_SELUNIT_END
        End If
        'AZUMA 追加 END (VER625)


        '---- 値を読み取る ------------
        'LATCH TIME
        Text3(0).Text = Str(0.1 * (CDbl(pubRCVDATA(0)) + CDbl(pubRCVDATA(1)) * 256 + _
                                CDbl(pubRCVDATA(2)) * 256 ^ 2 + CDbl(pubRCVDATA(3)) * 256 ^ 3))

        'ALARM TIME
        Text3(1).Text = Str(0.1 * (CVar(pubRCVDATA(4)) + CVar(pubRCVDATA(5)) * 256))

        'DOOR OPEN TIME
        Text3(2).Text = Str(0.1 * (CVar(pubRCVDATA(6)) + CVar(pubRCVDATA(7)) * 256))

        'DOOR CLOSE TIME
        Text3(3).Text = Str(0.1 * (CVar(pubRCVDATA(8)) + CVar(pubRCVDATA(9)) * 256))

        'UNIT PASSWORD
        Text4.Text = Str(CVar(pubRCVDATA(10)) + CVar(pubRCVDATA(11)) * 256)


        'CYCLE TRANSACTION
        If pubRCVDATA(16) = 0 Then
            Check1.Value = 0
            Else
            Check1.Value = 1
        End If
    
    
        'LATCH TYPE
        If pubRCVDATA(17) <= 2 Then
            Combo2.ListIndex = pubRCVDATA(17) ' 0:連続 1:パルス ２：トグル
        End If

    End If
    GoTo L_CMB_SELUNIT_END
    
L_CMB_SELUNIT_ERR:
    dummy = MsgBox("通信に異常が発生したかユニットからの応答がありません", vbOKOnly + vbExclamation)
L_CMB_SELUNIT_END:
    tmrSETUNIT.Enabled = True

End Sub



'*************************************************************
'*
'*      ユニットから電話番号読み込みボタンを押したとき
'*  ACTION:ユニットから電話番号を読み込みカード登録ファイルに設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub CMD_READTEL_Click()
    'AZUMA 追加 START　(VER606)
    Dim i As Integer
    Dim idx As Integer
    Dim sTemp(1) As String
    Dim lTemp(1) As Long
    Dim lLength As Long
    Dim lGetLength As Long
    Dim lAddress As Long
    Dim lGetAddress() As Long   'ファミリー表示アドレス取得用
    Dim sGetData() As String    'ファミリー表示データ取得用
    Dim sMessage As String
    
    On Error GoTo L_CMD_TAGREADTELERR
    
    'AZUMA 追加 END　(VER606)
    'AZUMA 追加 START (VER625)
    If pubCOMSELECT = "" Then
        '未選択
        Call MsgBox("ユニットと接続されていません", vbCritical)
        Exit Sub
    End If
    'AZUMA 追加 START (VER625)
    
    'AZUMA 削除 START (VER647)
'    'AZUMA 追加 START (VER633)
'    If pubUNITREVISION$(1) = "" Then
'        'ユニット1と接続されていない
'        Call MsgBox("電話番号受信対象のユニット「1」と接続されていません", vbCritical)
'        Exit Sub
'    End If
'    'AZUMA 追加 START (VER633)
    'AZUMA 削除 END (VER647)

    If CMB_SELUNIT.ListIndex >= 0 Then
        'AZUMA 修正 END　(VER606)
        'tmrSETUNIT.Enabled = False
        'SETUNIT.Visible = False

        'pubResponse = MsgBox("このコマンドを実行すると、電話番号登録ファイルを書き換えてしまいます。 それでもよろしいですか？" + vbcr + "通常40秒程度かかります。", vbYesNo + vbExclamation)

        'pubTimer10msSTART = Timer
        'pubTimer10ms = 0

        'If pubResponse = vbYes Then
        pubResponse = MsgBox("電話番号データを書き換えます。 よろしいですか？", vbYesNo + vbExclamation)
        If pubResponse = vbNo Then
            Exit Sub
        End If
        tmrSETUNIT.Enabled = False
        SETUNIT.Visible = False

        pubTimer10msSTART = Timer
        pubTimer10ms = 0
        'AZUMA 修正 END　(VER606)
        Screen.MousePointer = vbHourglass 'マウスに砂時計を表示
        'AZUMA 削除 START (VER652)
'        Do Until pubTimer10ms > 20 ' 200mS 待ち
'            dummy = DoEvents() '割り込みルーチンを処理
'            usrSETTIMER10MS
'        Loop
'
'        '---- ユニットからのコマンドの受信ルーチン -------
'        usrRECDATA
        'AZUMA 削除 END (VER652)
        
        '---- 電話データベース読み込み -------
        'AZUMA 修正 START (VER633)
        'MAIN.MSComm.Output = "@" + Chr$(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)) + C_GETTELDATABASE$
        'AZUMA 修正 START (VER647)
        'MAIN.MSComm.Output = "@" + Chr$(1) + C_GETTELDATABASE$
        MAIN.MSComm.Output = "@" + Chr$(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)) + C_GETTELDATABASE$
        'AZUMA 修正 END (VER647)
        'AZUMA 修正 END (VER633)
            
        '---- ユニットからのコマンドの受信ルーチン -------
        usrRECDATA
        
        If pubRCVCMD = 96 Then
            DIALMAX = CSng(pubRCVDATA(0)) + 256 * CSng(pubRCVDATA(1))
            'AZUMA 追加 START　(VER606)
            ReDim lGetAddress(DIALMAX)     'ファミリー表示アドレス取得用
            'AZUMA 追加 END　(VER606)
            checksum = 0
                
            '---- チェックサムを先にチェックする ----
            For i = 0 To (DIALMAX - 1) * 18 Step 18
                For j = 0 To 16 Step 2
                    checksuml = ((CSng(pubRCVDATA(2 + i + j)) + 256 * CSng(pubRCVDATA(3 + i + j))))
                    checksum = checksum Xor checksuml
                Next j
            Next i
            If checksum <> ((CSng(pubRCVDATA(2 + (DIALMAX * 18))) + 256 * CSng(pubRCVDATA(3 + (DIALMAX * 18))))) Then
                pubResponse = MsgBox("チェックサムが異常です", vbExclamation + vbOKOnly)
                GoTo L_READTEL
            End If
                
            '---- 各電話を読み込む ----
            TELNUM.Visible = True  '電話番号設定ﾌｫｰﾑを表示する
            
            For i = 0 To (DIALMAX - 1) * 18 Step 18
                Position = CSng(pubRCVDATA(2 + i)) + 256 * CSng(pubRCVDATA(3 + i))
                checksum = checksum ^ (CSng(pubRCVDATA(2 + i)) + 256 * CSng(pubRCVDATA(3 + i)))
                
                'AZUMA 修正 START　(VER606)
                'If Position > pubTELMaxY Then    '2004.11.4
                If Position >= pubTELMaxY Then
                'AZUMA 修正 END　(VER606)
                    pubTELMaxY = Position + 1  ' +1 は2012.1.22追加　VER5.07
                End If
                
                HEYABANGOU = Str(1000 * (CSng(pubRCVDATA(4 + i)) \ 16) + (100 * (CSng(pubRCVDATA(4 + i)) Mod 16)) + _
                            (10 * (CSng(pubRCVDATA(5 + i)) \ 16)) + (CSng(pubRCVDATA(5 + i)) Mod 16))
                HEYABANGOU = Right(HEYABANGOU, Len(HEYABANGOU) - 1)
                'AZUMA 修正 START (VER634)
                'YOBIDASHIBANGOU = Str(1000 * (CSng(pubRCVDATA(6 + i)) \ 16) + (100 * (CSng(pubRCVDATA(6 + i)) Mod 16)) + _
                '            (10 * (CSng(pubRCVDATA(7 + i)) \ 16)) + (CSng(pubRCVDATA(7 + i)) Mod 16))
                'YOBIDASHIBANGOU = Right(YOBIDASHIBANGOU, Len(YOBIDASHIBANGOU) - 1)
                '
                'TELBANGOU = ""
                '
                'For j = 0 To 7
                '    If ((CSng(pubRCVDATA(8 + i + j)) And &HF0) = &HF0) Then
                '        Exit For
                '    End If
                '    If ((CSng(pubRCVDATA(8 + i + j)) And &HF) = &HF) Then
                '        TELBANGOU = TELBANGOU + Right(Str(CSng(pubRCVDATA(8 + i + j)) \ 16), 1)
                '
                '        Exit For
                '    End If
                '    TELBANGOU = TELBANGOU + Right(Str(CSng(pubRCVDATA(8 + i + j)) \ 16), 1) + Right(Str(CSng(pubRCVDATA(8 + i + j)) Mod 16), 1)
                'Next j
                '
                ''AZUMA 追加 START　(VER606)
                ''-------------ファミリー表示のｱﾄﾞﾚｽを保持しておく-------------
                'lGetAddress(Position) = Val(pubRCVDATA(16 + i)) * 256 + Val(pubRCVDATA(17 + i))
                ''AZUMA 追加 END　(VER606)
                '
                ''-------------部屋番号を書き換える-------------
                'TELNUM.grdTEL.Row = Position + 1 'i + 1
                'TELNUM.grdTEL.Col = 1
                '
                'If Val(TELNUM.grdTEL.TextMatrix(Position + 1, 1)) <> Val(HEYABANGOU) Then '背景色を変える
                '    TELNUM.grdTEL.CellBackColor = &HFF
                'Else
                '    TELNUM.grdTEL.CellBackColor = vbGreen
                'End If
                '
                'TELNUM.grdTEL.TextMatrix(Position + 1, 1) = HEYABANGOU
                'DTgrdTEL(1, Position + 1) = HEYABANGOU
                '
                ''-------------電話番号を書き換える-------------
                'TELORG = ""
                'For K = 1 To Len(TELNUM.grdTEL.TextMatrix(Position + 1, 3))
                '    If Mid(TELNUM.grdTEL.TextMatrix(Position + 1, 3), K, 1) <> "-" Then
                '       TELORG = TELORG + Mid(TELNUM.grdTEL.TextMatrix(Position + 1, 3), K, 1)
                '    End If
                'Next K
                '
                'TELNUM.grdTEL.Col = 3
                '
                'If TELORG <> TELBANGOU Then '背景色を変える
                '    TELNUM.grdTEL.CellBackColor = &HFF
                '    TELNUM.grdTEL.TextMatrix(Position + 1, 3) = TELBANGOU
                '    DTgrdTEL(3, Position + 1) = TELBANGOU
                'Else
                '    TELNUM.grdTEL.CellBackColor = vbGreen
                'End If
                '
                'If (Val(HEYABANGOU) <> Val(YOBIDASHIBANGOU)) Then
                '    TELNUM.grdTEL.Col = 6
                '    If Val(TELNUM.grdTEL.TextMatrix(Position + 1, 6)) <> Val(YOBIDASHIBANGOU) Then '背景色を変える
                '        TELNUM.grdTEL.CellBackColor = &HFF
                '    Else
                '        TELNUM.grdTEL.CellBackColor = vbGreen
                '    End If
                '
                '    TELNUM.grdTEL.TextMatrix(Position + 1, 6) = YOBIDASHIBANGOU
                '    DTgrdTEL(6, Position + 1) = YOBIDASHIBANGOU
                '
                'End If
                '
                ''-------------呼出番号を書き換える-------------
                'TELNUM.grdTEL.Col = 6
                'If Val(TELNUM.grdTEL.TextMatrix(Position + 1, 6)) <> Val(YOBIDASHIBANGOU) And _
                '    TELNUM.grdTEL.TextMatrix(Position + 1, 6) <> "" Then '背景色を変える
                '    TELNUM.grdTEL.CellBackColor = &HFF
                '    TELNUM.grdTEL.TextMatrix(Position + 1, 6) = YOBIDASHIBANGOU
                '    DTgrdTEL(6, Position + 1) = YOBIDASHIBANGOU
                'Else
                '    TELNUM.grdTEL.CellBackColor = vbGreen
                'End If
                If (HEYABANGOU > "0") And (HEYABANGOU <= "9999") Then
                    YOBIDASHIBANGOU = Str(1000 * (CSng(pubRCVDATA(6 + i)) \ 16) + (100 * (CSng(pubRCVDATA(6 + i)) Mod 16)) + _
                                (10 * (CSng(pubRCVDATA(7 + i)) \ 16)) + (CSng(pubRCVDATA(7 + i)) Mod 16))
                    YOBIDASHIBANGOU = Right(YOBIDASHIBANGOU, Len(YOBIDASHIBANGOU) - 1)
            
                    TELBANGOU = ""
                    
                    For j = 0 To 7
                        If ((CSng(pubRCVDATA(8 + i + j)) And &HF0) = &HF0) Then
                            Exit For
                        End If
                        If ((CSng(pubRCVDATA(8 + i + j)) And &HF) = &HF) Then
                            TELBANGOU = TELBANGOU + Right(Str(CSng(pubRCVDATA(8 + i + j)) \ 16), 1)
            
                            Exit For
                        End If
                        TELBANGOU = TELBANGOU + Right(Str(CSng(pubRCVDATA(8 + i + j)) \ 16), 1) + Right(Str(CSng(pubRCVDATA(8 + i + j)) Mod 16), 1)
                    Next j
                    
                    'AZUMA 追加 START　(VER606)
                    '-------------ファミリー表示のｱﾄﾞﾚｽを保持しておく-------------
                    lGetAddress(Position) = Val(pubRCVDATA(16 + i)) * 256 + Val(pubRCVDATA(17 + i))
                    'AZUMA 追加 END　(VER606)
                    
                    '-------------部屋番号を書き換える-------------
                    TELNUM.grdTEL.Row = Position + 1 'i + 1
                    TELNUM.grdTEL.Col = 1
                    
                    If Val(TELNUM.grdTEL.TextMatrix(Position + 1, 1)) <> Val(HEYABANGOU) Then '背景色を変える
                        TELNUM.grdTEL.CellBackColor = &HFF
                    Else
                        TELNUM.grdTEL.CellBackColor = vbGreen
                    End If
                    
                    TELNUM.grdTEL.TextMatrix(Position + 1, 1) = HEYABANGOU
                    DTgrdTEL(1, Position + 1) = HEYABANGOU
                    
                    '-------------電話番号を書き換える-------------
                    TELORG = ""
                    For K = 1 To Len(TELNUM.grdTEL.TextMatrix(Position + 1, 3))
                        If Mid(TELNUM.grdTEL.TextMatrix(Position + 1, 3), K, 1) <> "-" Then
                           TELORG = TELORG + Mid(TELNUM.grdTEL.TextMatrix(Position + 1, 3), K, 1)
                        End If
                    Next K
                    
                    TELNUM.grdTEL.Col = 3
                    
                    If TELORG <> TELBANGOU Then '背景色を変える
                        TELNUM.grdTEL.CellBackColor = &HFF
                        TELNUM.grdTEL.TextMatrix(Position + 1, 3) = TELBANGOU
                        DTgrdTEL(3, Position + 1) = TELBANGOU
                    Else
                        TELNUM.grdTEL.CellBackColor = vbGreen
                    End If
                    
                    'AZUMA 追加 START (VER641)
                    '旧文字列を保持
                    TELNUM.grdTEL.Col = 6
                    BYOBIDASHIBANGOU = TELNUM.grdTEL.TextMatrix(Position + 1, 6)
                    'AZUMA 追加 END (VER641)
                    
                    If (Val(HEYABANGOU) <> Val(YOBIDASHIBANGOU)) Then
                        TELNUM.grdTEL.Col = 6
                        If Val(TELNUM.grdTEL.TextMatrix(Position + 1, 6)) <> Val(YOBIDASHIBANGOU) Then '背景色を変える
                            TELNUM.grdTEL.CellBackColor = &HFF
                        Else
                            TELNUM.grdTEL.CellBackColor = vbGreen
                        End If
                        
                        TELNUM.grdTEL.TextMatrix(Position + 1, 6) = YOBIDASHIBANGOU
                        DTgrdTEL(6, Position + 1) = YOBIDASHIBANGOU
                        
                    End If
                    
                    '-------------呼出番号を書き換える-------------
                    TELNUM.grdTEL.Col = 6
                    'AZUMA 修正 START (VER641)
                    'If Val(TELNUM.grdTEL.TextMatrix(Position + 1, 6)) <> Val(YOBIDASHIBANGOU) And _
                    '    TELNUM.grdTEL.TextMatrix(Position + 1, 6) <> "" Then '背景色を変える
                    If Val(BYOBIDASHIBANGOU) <> Val(YOBIDASHIBANGOU) And _
                        TELNUM.grdTEL.TextMatrix(Position + 1, 6) <> "" Then '背景色を変える
                    'AZUMA 修正 START (VER641)
                        TELNUM.grdTEL.CellBackColor = &HFF
                        TELNUM.grdTEL.TextMatrix(Position + 1, 6) = YOBIDASHIBANGOU
                        DTgrdTEL(6, Position + 1) = YOBIDASHIBANGOU
                    Else
                        TELNUM.grdTEL.CellBackColor = vbGreen
                    End If
                End If
                'AZUMA 修正 END (VER634)
            Next i
            
            'AZUMA 追加 START　(VER606)
            '---- ﾌｧﾐﾘｰ表示データの開始アドレス＆全データの長さを取得「@ + ﾕﾆｯﾄID + 0x7C」-------
            'AZUMA 修正 START (VER633)
            'MAIN.MSComm.Output = "@" + Chr$(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)) + C_GETFAMILYADDRESS$
            'AZUMA 修正 START (VER647)
            'MAIN.MSComm.Output = "@" + Chr$(1) + C_GETFAMILYADDRESS$
            MAIN.MSComm.Output = "@" + Chr$(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)) + C_GETFAMILYADDRESS$
            'AZUMA 修正 END (VER647)
            'AZUMA 修正 END (VER633)
                
            '---- ユニットからのコマンドの受信ルーチン -------
            usrRECDATA
            
            Erase sTemp
            If pubRCVCMD = 97 Then
                'AZUMA 修正 START (VER611)
                'If UBound(pubRCVDATA) = 19 Then
                If UBound(pubRCVDATA) >= 19 Then
                'AZUMA 修正 END (VER611)
                    'アドレスを10桁（pubRCVDATA[0]～[4]）、長さを10桁で受信（pubRCVDATA[5]～[9]）
                    For i = 0 To 9
                        sTemp(0) = sTemp(0) & Chr(pubRCVDATA(i))        'アドレス
                        sTemp(1) = sTemp(1) & Chr(pubRCVDATA(i + 10))   '長さ
                    Next
                End If
            'AZUMA 追加 START (VER621)
            Else
                Call MsgBox("ファミリー表示データを受信できませんでした", vbExclamation)
                GoTo L_READTEL
            'AZUMA 追加 END (VER621)
            End If
            lAddress = Val(sTemp(0))    'アドレス
            lLength = Val(sTemp(1))     '長さ
            
            If lLength > 0 Then
            
                ReDim sGetData(0 To lLength - 1)   'ファミリー表示データ取得用
                idx = 0
                '256バイトより長い場合は、256バイト単位に分割して受信(C_GETADDRESSDATA$は256単位でしか受信しない）
                Do
                    If lLength > 256 Then
                        lGetLength = 256
                    Else
                        lGetLength = lLength
                    End If
                    
                    '---- ﾌｧﾐﾘｰ表示データを取得(アドレス＆長さを指定) 「@ + ﾕﾆｯﾄID + 0x7D + ｱﾄﾞﾚｽ(00000) + 長さ(00000)」-------
                    'AZUMA 修正 START (VER633)
                    'MAIN.MSComm.Output = "@" + Chr$(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)) + C_GETADDRESSDATA$ + Format(lAddress, "00000") + Format(lGetLength, "00000")
                    'AZUMA 修正 START (VER647)
                    'MAIN.MSComm.Output = "@" + Chr$(1) + C_GETADDRESSDATA$ + Format(lAddress, "00000") + Format(lGetLength, "00000")
                    MAIN.MSComm.Output = "@" + Chr$(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)) + C_GETADDRESSDATA$ + Format(lAddress, "00000") + Format(lGetLength, "00000")
                    'AZUMA 修正 END (VER647)
                    'AZUMA 修正 END (VER633)
                    
                    '---- ユニットからのコマンドの受信ルーチン -------
                    usrRECDATA
                    
                    If pubRCVCMD = 98 Then
                        'データ＆チェックサム2バイトを受信
                        checksum = 0
                        'AZUMA 修正 START (VER611)
                        'If UBound(pubRCVDATA) = lGetLength + 1 Then
                        If UBound(pubRCVDATA) >= lGetLength + 1 Then
                        'AZUMA 修正 END (VER611)
                            For i = 0 To lGetLength - 1
                                'sGetDataにファミリー表示データを取得
                                sGetData(idx) = pubRCVDATA(i)
                                idx = idx + 1
                                
                                'チェックサム(2バイト単位で排他的論理輪で計算)
                                If (i Mod 2) = 1 Then
                                    checksuml = Val(pubRCVDATA(i - 1)) * 256 + Val(pubRCVDATA(i))
                                    checksum = checksum Xor checksuml
                                End If
                            Next
                            If checksum <> Val(pubRCVDATA(lGetLength)) * 256 + Val(pubRCVDATA(lGetLength + 1)) Then
                                pubResponse = MsgBox("ファミリー表示のチェックサムが異常です", vbExclamation + vbOKOnly)
                                GoTo L_READTEL
                            End If
                        Else
                            pubResponse = MsgBox("ファミリー表示の通信エラー", vbExclamation + vbOKOnly)
                            GoTo L_READTEL
                        End If
                    Else
                        pubResponse = MsgBox("ファミリー表示の通信エラー", vbExclamation + vbOKOnly)
                        GoTo L_READTEL
                    End If
                    
                    '取得する長さを減らす
                    lLength = lLength - lGetLength
                    
                    If lLength = 0 Then
                        'すべてのデータを取得したので出る
                        Exit Do
                    End If
                    
                    '次に取得するデータの開始アドレスを設定
                    lAddress = lAddress + lGetLength
                Loop
            
                '-------------ファミリー表示を書き換える-------------
                For i = 0 To DIALMAX - 1
                    TELNUM.grdTEL.Row = i + 1
                    TELNUM.grdTEL.Col = 4
                    'AZUMA 修正 END (VER634)
                    'If lGetAddress(i) = 0 Then
                    '    sMessage = ""
                    'Else
                    '    'sGetData[0][1]長さ（部屋番号+メッセージ）　[2][3]部屋番号　[4]～メッセージ※最後はFF
                    '    'メッセージの長さ取得(部屋番号含まない)
                    '    lLength = Val(sGetData(lGetAddress(i))) * 256 + Val(sGetData(lGetAddress(i) + 1)) - 2
                    '    'メッセージ開始アドレス
                    '    lTemp(0) = lGetAddress(i) + 4
                    '    'メッセージ終了アドレス
                    '    lTemp(1) = lTemp(0) + lLength - 1
                    '    'メッセージ取得（lGetAddressに開始アドレス）
                    '    sMessage = ""
                    '    For idx = lTemp(0) To lTemp(1)
                    '        If Chr(sGetData(idx)) <> Chr(&HFF) Then
                    '            sMessage = sMessage & Chr(sGetData(idx))
                    '        End If
                    '    Next
                    '    '文字列置き換え
                    '    sMessage = Replace(sMessage, "%F", C_FUZAIJIWA$)        '不在時は
                    '    sMessage = Replace(sMessage, "%T", C_HEDENWA$)          'へ電話して下さい
                    '    sMessage = Replace(sMessage, "%R", C_GOUSITU$)          '号室を呼出して下さい
                    '    sMessage = Replace(sMessage, "%N", C_BANGOUSENTAKU$)    '番号で選択
                    '    sMessage = Replace(sMessage, "%J", C_JITAKUKEITAI$)     '自宅携帯
                    '    sMessage = Trim(sMessage)
                    'End If
                    'If Trim(TELNUM.grdTEL.TextMatrix(i + 1, 4)) <> Trim(sMessage) Then '背景色を変える
                    '    TELNUM.grdTEL.CellBackColor = &HFF
                    'Else
                    '    TELNUM.grdTEL.CellBackColor = vbGreen
                    'End If
                    lLength = 0
                    sMessage = ""
                    lTemp(0) = 0
                    lTemp(1) = 0
                    If lGetAddress(i) > 0 Then
                    
                        'データが壊れている場合に対応
                        On Error Resume Next
                        
                        'sGetData[0][1]長さ（部屋番号+メッセージ）　[2][3]部屋番号　[4]～メッセージ※最後はFF
                        'メッセージの長さ取得(部屋番号含まない)
                        lLength = Val(sGetData(lGetAddress(i))) * 256 + Val(sGetData(lGetAddress(i) + 1)) - 2
                        If lLength > 0 Then
                            'メッセージ開始アドレス
                            lTemp(0) = lGetAddress(i) + 4
                            'メッセージ終了アドレス
                            lTemp(1) = lTemp(0) + lLength - 1
                            'メッセージ取得（lGetAddressに開始アドレス）
                            For idx = lTemp(0) To lTemp(1)
                                If Chr(sGetData(idx)) <> Chr(&HFF) Then
                                    sMessage = sMessage & Chr(sGetData(idx))
                                End If
                            Next
                            '文字列置き換え
                            sMessage = Replace(sMessage, "%F", C_FUZAIJIWA$)        '不在時は
                            sMessage = Replace(sMessage, "%T", C_HEDENWA$)          'へ電話して下さい
                            sMessage = Replace(sMessage, "%R", C_GOUSITU$)          '号室を呼出して下さい
                            sMessage = Replace(sMessage, "%N", C_BANGOUSENTAKU$)    '番号で選択
                            sMessage = Replace(sMessage, "%J", C_JITAKUKEITAI$)     '自宅携帯
                            sMessage = Trim(sMessage)
                        End If
                        If Trim(TELNUM.grdTEL.TextMatrix(i + 1, 4)) <> Trim(sMessage) Then '背景色を変える
                            TELNUM.grdTEL.CellBackColor = &HFF
                        Else
                            TELNUM.grdTEL.CellBackColor = vbGreen
                        End If
                    End If
                    'AZUMA 修正 END (VER634)
                    
                    TELNUM.grdTEL.TextMatrix(i + 1, 4) = sMessage
                    DTgrdTEL(4, i + 1) = sMessage
                Next
            End If
            'AZUMA 追加 END　(VER606)
        'AZUMA 追加 START (VER621)
        Else
            Call MsgBox("電話番号データを受信できませんでした", vbExclamation)
            GoTo L_READTEL
        'AZUMA 追加 END (VER621)
        End If 'pubRCVCMD
        'End If 'pubResponse     ''AZUMA 削除 END　(VER606)
        F_EDITCARDFILE = 1 'カードファイルをEDITした場合設定    'AZUMA 追加 END　(VER606)
    Else
        'AZUMA 修正 START　(VER606)
        'MsgBox ("ユニットが選択されていません")
        Call MsgBox("ユニットが選択されていません", vbCritical)
        CMB_SELUNIT.SetFocus
        Exit Sub
        'AZUMA 修正 END　(VER606)
    End If
    
    Call MsgBox("電話番号データの読み込みが終了しました", vbInformation)     'AZUMA 追加 (VER621)
    
    GoTo L_READTEL
    
L_CMD_TAGREADTELERR:

    Screen.MousePointer = vbDefault     'AZUMA 追加 (VER627)
    'AZUMA 修正 START (VER648)
    'dummy = MsgBox("通信エラーを検出しました", vbExclamation)
    dummy = MsgBox("通信エラーを検出しました。" & vbCrLf & "オプション画面の「応答時間」を追加して再度実行して下さい｡", vbCritical)
    'AZUMA 修正 START(VER606)
    'GoTo L_READTEL
    Exit Sub
    'AZUMA 修正 END(VER606)

L_READTEL:
    tmrSETUNIT.Enabled = True
    Screen.MousePointer = vbDefault
    SETUNIT.Visible = False

End Sub

'*************************************************************
'*
'*      パソコンの時刻に合わせるボタンを押したとき
'*  ACTION:ユニットにパソコンの時刻を送出
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Public Sub CMD_SETTIME_Click()
    'AZUMA 追加 START (VER615)
    Dim bYear(1) As Byte
    'AZUMA 追加 START (VER615)
    'AZUMA 追加 START (VER625)
    If pubCOMSELECT = "" Then
        '未選択
        Call MsgBox("ユニットと接続されていません", vbCritical)
        Exit Sub
    End If
    'AZUMA 追加 START (VER625)

    response = MsgBox("時刻を変更するとユニットの履歴は信頼できなくなります。" + Chr$(13) + "よろしいですか？", vbYesNo + vbExclamation)
    If response = vbNo Then GoTo LCMD_SETTIMEEND
    
    
    'C_SETDATEANDTIME$ = Chr$(82)    'AZUMA 削除 (VER645)
    dum$ = Now
    
    'AZUMA 修正 START (VER615)
    'SENDDATA$ = Chr$(Day(dum$)) + Chr$(Month(dum$)) + Chr$(Year(dum$) Mod 256) + Chr$(Year(dum$) \ 256) + Chr$(Hour(dum$)) + Chr$(Minute(dum$)) + Chr$(Second(dum$))
    ReDim SENDDATA(6) As Byte
    SENDDATA(0) = Day(dum$)
    SENDDATA(1) = Month(dum$)
    SENDDATA(2) = Year(dum$) Mod 256
    SENDDATA(3) = Year(dum$) \ 256
    SENDDATA(4) = Hour(dum$)
    SENDDATA(5) = Minute(dum$)
    SENDDATA(6) = Second(dum$)
    'AZUMA 修正 END (VER615)
    
    For i = 1 To 16
        If pubUNITREVISION$(i) <> "" Then
            'AZUMA 修正 START (VER615)
            'MAIN.MSComm.Output = "@" + Chr$(i) + C_SETDATEANDTIME$ + SENDDATA$
            MAIN.MSComm.Output = "@" + Chr$(i) + C_SETDATEANDTIME$
            MAIN.MSComm.Output = SENDDATA
             'AZUMA 修正 END (VER615)
            usrRECDATA         '端末からの情報を読み取る       'AZUMA 追加 (VER638)
       End If

       ' usrRECDATA         '端末からの情報を読み取る       'AZUMA 削除 (VER638)
    
    Next
        
    pubTimer10msSTART = Timer
    pubTimer10ms = 0
    
    Do Until pubTimer10ms > 90 ' 900mS 待ち
        dummy = DoEvents() '割り込みルーチンを処理
        usrSETTIMER10MS
    Loop

LCMD_SETTIMEEND:

End Sub


'*************************************************************
'*
'*      戻るボタンを押したとき
'*  ACTION:ウインドウを不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CMD_RET_Click()
    usrSAVEINIFILE
    
    SETUNIT.Visible = False
    
    'usrREALTIMESTART  'リアルタイム調査を再開する。   'AZUMA 削除 (VER638)

End Sub

'*************************************************************
'*
'*     キャンセルボタンを押したとき
'*  ACTION:ウインドウを不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************


Private Sub CMD_CAN_Click()
'----- キャンセル --------------

    SETUNIT.Visible = False

End Sub


'*************************************************************
'*
'*      設定ボタンを押したとき
'*  ACTION:データーをユニットに設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub CMD_SEND_Click()

    If CMB_SELUNIT.ListIndex < 0 Then GoTo L_CMD_SEND_END  '選択されていない場合は終了

    tmrSETUNIT.Enabled = False

    '---- SET TIME -----
    Screen.MousePointer = vbHourglass 'マウスに砂時計を表示

    '   CMD_SETTIME_Click

    '   usrRECDATA
    
    '--- SET SYSTEM INFORMATION ----------

    ReDim SENDDATA(17) As Byte

    '---LATCH TIME SET ---
    AMOD = Val(Text3(0).Text) * 10
    For i = 0 To 3
        SYO = AMOD \ (256 ^ (3 - i))
        AMOD = AMOD Mod (256 ^ (3 - i))
        SENDDATA(3 - i) = SYO
    Next i
    '--- ALARM TIME SET ---
    SENDDATA(4) = (10 * Val(Text3(1).Text)) Mod 256
    SENDDATA(5) = (10 * Val(Text3(1).Text)) \ 256
    
    '--- DOOR OPEN TIME SET ---
    SENDDATA(6) = (10 * Val(Text3(2).Text)) Mod 256
    SENDDATA(7) = (10 * Val(Text3(2).Text)) \ 256

    '--- 入館センサ有効時間 TIME SET ---
    If Left$(pubUNITREVISION$(pubCardSetUNIT), 1) = "T" Then 'TELLOCKSのとき
        SENDDATA(8) = (10 * Val(Text3(3).Text)) Mod 256
        SENDDATA(9) = (10 * Val(Text3(3).Text)) \ 256
    Else
        SENDDATA(8) = 0 'TELLOCKSの時はドアCLOSEDTIMEだが０を送る（あまり使われていないので）
        SENDDATA(9) = 0
    End If

    '--- UNIT PASSWORD SET ---
    If (Left(Text4.Text, 3) = "TEL") Or (Left(Text4.Text, 3) = "tel") Then      'TELXXX を　60000+XXXに変換
        Text4.Text = Str(Val(Right(Text4.Text, Len(Text4.Text) - 3)) + 60000)
    End If
    
    If Val(Text4.Text) > 60000 And M_VERSION(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)) < 400 Then
        '電話登録最大数　60000+○　で端末のVERSIONが４．００以下の場合
        response = MsgBox("この端末のバージョン" + Str(M_VERSION(pubCmbUNITReverse(CMB_SELUNIT.ListIndex))) + _
                    "ではこの設定はできません", vbExclamation)
        
        GoTo L_CMD_SEND_END
    Else
        SENDDATA(10) = (Val(Text4.Text)) Mod 256
        SENDDATA(11) = (Val(Text4.Text)) \ 256
    End If
    
    '--- UNIT ID  SET ---
    SENDDATA(12) = pubCmbUNITReverse(CMB_SELUNIT.ListIndex)
    SENDDATA(13) = 0
    SENDDATA(14) = 0
    SENDDATA(15) = 0

    '--- CYCLE TRANSACTION SET ----

    SENDDATA(16) = Check1.Value
    
    '--- LATCH TYPE SET -----

    If Combo2.Enabled = True Then
        SENDDATA(17) = Combo2.ListIndex
    End If

    '--- 設定データーを送信----

    MAIN.MSComm.Output = "@" + Chr$(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)) + C_SETSYSTEMINFORMATION$

    MAIN.MSComm.Output = SENDDATA
    
    usrRECDATA
    
    If pubRCVCMD = 100 Then
        CMB_SELUNIT_Click   ' ユニットから値をもう一度読み取って表示する
    Else
        response = MsgBox("ユニットが反応しません", vbCritical)
    End If

    tmrSETUNIT.Enabled = True
    
L_CMD_SEND_END:
    Screen.MousePointer = vbDefault

End Sub

'*************************************************************
'*
'*      ユニットからカード情報を読み込みボタンを押したとき
'*  ACTION:ユニットからカード情報を読み込みカード登録ファイルに設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CMD_READTAG_Click()

    If pubDEBUG <> vbYes Then ' デバッグ中ではないとき
        On Error GoTo L_CMD_TAGREADUNITERR
    End If
    'AZUMA 追加 START (VER625)
    If pubCOMSELECT = "" Then
        '未選択
        Call MsgBox("ユニットと接続されていません", vbCritical)
        Exit Sub
    End If
    'AZUMA 追加 START (VER625)

    If CMB_SELUNIT.ListIndex >= 0 Then
        '--- 現在時刻読み取りを中止---
        
        'AZUMA 修正 START(VER606)
        'tmrSETUNIT.Enabled = False
        'SETUNIT.Visible = False
        
        'pubResponse = MsgBox("このコマンドを実行すると、カード登録ファイルを書き換えてしまいます。 それでもよろしいですか？" + vbcr + "通常40秒程度かかります。", vbYesNo + vbExclamation)
       
        'pubTimer10msSTART = Timer
        'pubTimer10ms = 0
        
        'If pubResponse = vbYes Then
        pubResponse = MsgBox("カードデータを書き換えます。 よろしいですか？", vbYesNo + vbExclamation)
        If pubResponse = vbNo Then
            Exit Sub
        End If
        
        tmrSETUNIT.Enabled = False
        SETUNIT.Visible = False
       
        'AZUMA 削除 START (VER652)
        'pubTimer10msSTART = Timer
        'pubTimer10ms = 0
        'AZUMA 削除 END (VER652)
        
        'AZUMA 修正 END(VER606)
        Screen.MousePointer = vbHourglass 'マウスに砂時計を表示
        'AZUMA 削除 START (VER652)
        'Do Until pubTimer10ms > 20 ' 200mS 待ち
        '    dummy = DoEvents() '割り込みルーチンを処理
        '    usrSETTIMER10MS
        'Loop
        '
        'usrRECDATA
        'AZUMA 削除 END (VER652)

        '---- ｶｰﾄﾞデータベース読み込み -------
        
        Dim strChk As String    '受信データの検証結果（""=正常）    'AZUMA 追加 (VER665)
        MAIN.MSComm.Output = "@" + Chr$(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)) + C_GETTAGDATABASE$
        
        usrRECDATA
        
        If pubRCVCMD = 96 Then
            NUMBEROFTAGS = CSng(pubRCVDATA(0)) + 256 * CSng(pubRCVDATA(1))
            'AZUMA 追加 START (VER665)
            '受信データを検証する（件数・バイト数・メモリ番号・チェックサム）
            '※通信経路で1バイトでも欠けると以降のデータがずれて表が壊れる為、表に書き込む前に確認する
            strChk = ChkCardListData(11)
            If strChk <> "" Then
                Screen.MousePointer = vbDefault
                Call MsgBox("カードデータを正しく受信できませんでした。表は変更していません。" & vbCrLf & strChk & vbCrLf & vbCrLf & _
                            "TCP/IP通信の時は、中継機とJACKINのボーレートが115200になっているか確認して下さい｡", vbCritical)
                GoTo L_CMD_TAGREADUNITEND
            End If
            'AZUMA 追加 END (VER665)
            '---- 各ｶｰﾄﾞを読み込む ----
            For i = 0 To (NUMBEROFTAGS - 1) * 11 Step 11
                'AZUMA 追加 START (VER648)
                If i + 12 > UBound(pubRCVDATA) Then
                    Screen.MousePointer = vbDefault
                    Call MsgBox("データが取得できませんでした。", vbCritical)
                    GoTo L_CMD_TAGREADUNITERR
                End If
                'AZUMA 追加 END (VER648)
                Position = CSng(pubRCVDATA(2 + i)) + 256 * CSng(pubRCVDATA(3 + i))
                
                If Position > pubCARDMaxY Then    '2004.11.4
                    pubCARDMaxY = Position
                End If
                
                TAGVALUE = 0
                For j = 0 To 3
                    TAGVALUE = TAGVALUE + CSng(pubRCVDATA(4 + j + i)) * (256 ^ j)
                Next
            
                PIN = CSng(pubRCVDATA(8 + i)) + 256 * CSng(pubRCVDATA(9 + i))
                EVENTCOUNT = CSng(pubRCVDATA(10 + i)) + 256 * CSng(pubRCVDATA(11 + i))
                TAGSTATUS = CSng(pubRCVDATA(12 + i))
        
                '---- 表にデーターを書き込む -----
            
                '---- TAG VALUE 書き換え -----
                BTAGVALUE = DTgrdCARD(8, Position)
                'AZUMA 修正 START (VER641)
                'DTgrdCARD(8, Position) = TAGVALUE
                'MAIN.grdCard.TextMatrix(Position, 8) = TAGVALUE
                Dim strTemp As String
                If TAGVALUE = 0 Then
                    strTemp = ""
                Else
                    strTemp = TAGVALUE
                End If
                DTgrdCARD(8, Position) = strTemp
                MAIN.grdCard.TextMatrix(Position, 8) = strTemp
                'AZUMA 修正 END (VER641)
                
                MAIN.grdCard.Col = 8
                MAIN.grdCard.Row = Position
                
                If Val(BTAGVALUE) <> TAGVALUE Then 'TAG VALUE の背景色を変える
                    MAIN.grdCard.CellBackColor = &HFF
                Else
                    MAIN.grdCard.CellBackColor = vbGreen 'VER603 &H80000009
                End If
                
                '---- PIN CODE 書き換え -----
                BPIN = DTgrdCARD(9, Position)
                
                'AZUMA 修正 START (VER641)
                'DTgrdCARD(9, Position) = PIN
                'MAIN.grdCard.TextMatrix(Position, 9) = PIN
                If PIN = 0 Then
                    strTemp = ""
                Else
                    strTemp = PIN
                End If
                DTgrdCARD(9, Position) = strTemp
                MAIN.grdCard.TextMatrix(Position, 9) = strTemp
                'AZUMA 修正 END (VER641)
                
                MAIN.grdCard.Col = 9
                MAIN.grdCard.Row = Position
                
                If Val(BPIN) <> PIN Then 'PIN の背景色を変える
                    MAIN.grdCard.CellBackColor = &HFF
                Else
                    MAIN.grdCard.CellBackColor = vbGreen 'VER603 &H80000009
                End If
                
                '---- TAG STATUS 書き換え -----
                BTAGSTATUS = DTgrdCARD(11, Position)
        
                Select Case TAGSTATUS 'Combo boxによるセレクト
            
                Case 0      '未使用の場合
                    'AZUMA 修正 START (VER641)
                    'DTgrdCARD(11, Position) = "未使用"
                    If TAGVALUE <> 0 Then
                        strTemp = "未使用"
                    Else
                        strTemp = ""
                    End If
                    DTgrdCARD(11, Position) = strTemp
                    'AZUMA 修正 END (VER641)
                Case 2      '通常の場合
                    DTgrdCARD(11, Position) = "通常"
                'AZUMA 修正 START (VER607)
                'Case 3      'ﾏｽﾀｰーの場合
                '    DTgrdCARD(11, Position) = "ﾏｽﾀｰ"
                'Case 1      '中断の場合
                '    DTgrdCARD(11, Position) = "中断"
                Case 1      'ｾﾙﾌの場合
                    DTgrdCARD(11, Position) = "ｾﾙﾌ"
                Case 3      '中断の場合
                    DTgrdCARD(11, Position) = "中断"
                'AZUMA 修正 END (VER607)
                End Select
        
                MAIN.grdCard.TextMatrix(Position, 11) = DTgrdCARD(11, Position)
                
                MAIN.grdCard.Col = 11
                MAIN.grdCard.Row = Position
                'AZUMA 修正 START (VER645)
                'If BTAGSTATUS <> DTgrdCARD(11, Position) Then 'PIN の背景色を変える
                If (BTAGSTATUS = "未使用") And (DTgrdCARD(11, Position) = "") Then
                    MAIN.grdCard.CellBackColor = vbGreen
                ElseIf BTAGSTATUS <> DTgrdCARD(11, Position) Then 'PIN の背景色を変える
                'AZUMA 修正 END (VER645)
                    MAIN.grdCard.CellBackColor = &HFF
                Else
                    MAIN.grdCard.CellBackColor = vbGreen 'VER603 &H80000009
                End If
    
            Next i
        'End If 'pubResponse     'AZUMA 削除 END　(VER606)
            F_EDITCARDFILE = 1 'カードファイルをEDITした場合設定    'AZUMA 追加 END　(VER606)
       
        'AZUMA 追加 START (VER665)
        Else
            'カード情報の応答がない時は、室番号の読み込みへ進まない
            '※遅れて届いたカード情報の応答を室番号の応答と取り違える為（どちらも応答コードは96）
            Screen.MousePointer = vbDefault
            Call MsgBox("カード情報の読み込みができません" & vbCrLf & "オプション画面の「応答時間」を追加して再度実行して下さい｡", vbCritical)
            GoTo L_CMD_TAGREADUNITEND
        'AZUMA 追加 END (VER665)
        End If 'pubRCVCMD
        
        'AZUMA 追加 START (VER608)
        Dim strVer      As String
        Dim lRoom       As Long
        Dim lRoomOld    As Long
        'バージョン取得
        strVer = Mid(pubUNITREVISION$(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)), 2, 4)
        
        If Val(strVer) >= 807 Then
            
            'AZUMA 追加 START (VER657)
            '待ちを入れる
            usrWAIT10MS (pubRESPONSETIME)
            usrWAIT10MS (Val(SOPTION.txtResponsetime.Text))
            'AZUMA 追加 END (VER657)
            
            '---- ｶｰﾄﾞの室番号読み込み -------
            MAIN.MSComm.Output = "@" + Chr$(pubCmbUNITReverse(CMB_SELUNIT.ListIndex)) + C_GETCARDROOM$
            usrRECDATA
            
            If pubRCVCMD = 96 Then
                
                NUMBEROFTAGS = CSng(pubRCVDATA(0)) + 256 * CSng(pubRCVDATA(1))
                'AZUMA 追加 START (VER665)
                '受信データを検証する（件数・バイト数・メモリ番号・チェックサム）
                strChk = ChkCardListData(4)
                If strChk <> "" Then
                    Screen.MousePointer = vbDefault
                    Call MsgBox("室番号を正しく受信できませんでした。室番号は変更していません。" & vbCrLf & strChk & vbCrLf & vbCrLf & _
                                "TCP/IP通信の時は、中継機とJACKINのボーレートが115200になっているか確認して下さい｡", vbCritical)
                    GoTo L_CMD_TAGREADUNITEND
                End If
                'AZUMA 追加 END (VER665)
                '---- 各ｶｰﾄﾞを読み込む ----
                For i = 0 To (NUMBEROFTAGS - 1) * 4 Step 4
                    Position = CSng(pubRCVDATA(2 + i)) + 256 * CSng(pubRCVDATA(3 + i))
                    lRoom = Val(pubRCVDATA(4 + i)) + 256 * Val(pubRCVDATA(5 + i))
                    
                    If Position > pubCARDMaxY Then
                        pubCARDMaxY = Position
                    End If
                
                    '---- 室番号 書き換え -----
                    lRoomOld = Val(DTgrdCARD(1, Position))
                    'AZUMA 修正 START (VER641)
                    'DTgrdCARD(1, Position) = lRoom
                    'MAIN.grdCard.TextMatrix(Position, 1) = lRoom
                    If lRoom = 0 Then
                        strTemp = ""
                    Else
                        strTemp = lRoom
                    End If
                    DTgrdCARD(1, Position) = strTemp
                    MAIN.grdCard.TextMatrix(Position, 1) = strTemp
                    'AZUMA 修正 END (VER641)
                    
                    MAIN.grdCard.Col = 1
                    MAIN.grdCard.Row = Position
                    
                    If lRoom <> lRoomOld Then      '室番号 の背景色を変える
                        MAIN.grdCard.CellBackColor = &HFF
                    Else
                        MAIN.grdCard.CellBackColor = vbGreen
                    End If
                    
                Next i
                F_EDITCARDFILE = 1 'カードファイルをEDITした場合設定
            'AZUMA 追加 START (VER645)
            Else
                Call MsgBox("室番号の読み込みができません", vbCritical)
            'AZUMA 追加 END (VER645)
            End If
        'AZUMA 追加 START (VER645)
        Else
            Call MsgBox("室番号が設定されていないバージョンです", vbCritical)
        'AZUMA 追加 END (VER645)
        End If
        'AZUMA 追加 END (VER608)
    
    Else
        'AZUMA 修正 START(VER606)
        'MsgBox ("ユニットが選択されていません")
        Call MsgBox("ユニットが選択されていません", vbCritical)
        CMB_SELUNIT.SetFocus
        Exit Sub
        'AZUMA 修正 END(VER606)
    End If
    
    'AZUMA 修正 START (VER624)
    'Call MsgBox("カード情報の読み込みが終了しました", vbInformation)     'AZUMA 追加 (VER621)
    Call MsgBox("カードデータの読み込みが終了しました", vbInformation)     'AZUMA 追加 (VER621)
    'AZUMA 修正 END (VER624)
    
    GoTo L_CMD_TAGREADUNITEND
    
L_CMD_TAGREADUNITERR:

    Screen.MousePointer = vbDefault     'AZUMA 追加 (VER632)
    'AZUMA 修正 START (VER648)
    'dummy = MsgBox("通信エラーを検出しました", vbExclamation)
    dummy = MsgBox("通信エラーを検出しました" & vbCrLf & "オプション画面の「応答時間」を追加して再度実行して下さい｡", vbCritical)
    'AZUMA 修正 END (VER648)
    'AZUMA 修正 START(VER606)
    'GoTo L_CMD_TAGREADUNITEND
    Exit Sub
    'AZUMA 修正 END(VER606)
    
L_CMD_TAGREADUNITEND:
    tmrSETUNIT.Enabled = True
    Screen.MousePointer = vbDefault
    SETUNIT.Visible = False
End Sub

'*************************************************************
'*
'*      ウインドウがアクテイブになったとき
'*  ACTION:初期設定を実行
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Activate()
    'AZUMA 削除 START (VER622)
'    usrREALTIMESTOP  'リアルタイム調査を中止する。
'
'
'    '----- 設定可能なユニットを追加------
'    CMB_SELUNIT.Clear
'
'    IX = 0
'    For i = 1 To 16
'        If pubUNITREVISION$(i) <> "" Then
'            CMB_SELUNIT.AddItem pubUNITIDNAME$(i)
'            pubCmbUNITReverse(IX) = i
'            IX = IX + 1
'        End If
'    Next
'
'    MAIN.tmrMAIN.Enabled = True
'
'    'AZUMA 追加 START(VER606)
'    If CMB_SELUNIT.ListCount > 0 Then
'        CMB_SELUNIT.ListIndex = 0
'    End If
'    'AZUMA 追加 END(VER606)
    'AZUMA 削除 END (VER622)
End Sub


'*************************************************************
'*
'*      ウインドウが非アクテイブになったとき
'*  ACTION:非アクテイブにしない
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Deactivate()

    ZOrder '最前面にする

End Sub

'*************************************************************
'*
'*      プログラムが立ち上がったとき
'*  ACTION:初期設定を実行
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Load()

    '-------- COMBO2にラッチタイプを設定 ------------
    Combo2.Clear
    Combo2.AddItem " 連続"
    Combo2.AddItem "パルス"
    Combo2.AddItem "トグル"
        
    'AZUMA 追加 START (VER622)
    'usrREALTIMESTOP  'リアルタイム調査を中止する。   'AZUMA 削除  (VER638)


    '----- 設定可能なユニットを追加------
    CMB_SELUNIT.Clear
            
    IX = 0
    For i = 1 To 16
        If pubUNITREVISION$(i) <> "" Then
            CMB_SELUNIT.AddItem pubUNITIDNAME$(i)
            pubCmbUNITReverse(IX) = i
            IX = IX + 1
        End If
    Next

    MAIN.tmrMAIN.Enabled = True

    'AZUMA 追加 START(VER606)
    If CMB_SELUNIT.ListCount > 0 Then
        CMB_SELUNIT.ListIndex = 0
    End If
    'AZUMA 追加 END (VER622)
        
'AZUMA 削除 START (VER608)
'※使ってないのでコメントアウト
'    If Left$(pubUNITREVISION$(1), 2) = "HT" Then
'        Label3(2).Enabled = False
'        Label3(3).Enabled = False
'        Label3(4).Enabled = False
'
'        Text3(1).Enabled = False
'        Text3(2).Enabled = False
'        Text3(3).Enabled = False
'        Check1.Enabled = False    '無効 （ﾊﾞｯﾌｧがﾌﾙのとき古い記憶を消す）
'
'        Label5(1).Enabled = False
'        Label6.Enabled = False
'
'        Text4.Enabled = False
'        Combo2.Enabled = False
'
'    End If
'AZUMA 削除 END (VER608)

End Sub


'*************************************************************
'*
'*      テキストボックスでENTERを押したとき
'*  ACTION:次のテキストボックスに移る
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Text3_KeyPress(Index As Integer, KeyAscii As Integer)

If KeyAscii = 13 Then 'Enterを押したとき
 If Index < 3 Then   '最終の項目でないとき
  If Text3(Index + 1).Enabled = True Then
    Text3(Index + 1).SetFocus
    Text3(Index + 1).SelStart = 0
    Text3(Index + 1).SelLength = Len(Text3(Index + 1).Text)
   End If
KeyAscii = 0
 End If
End If




End Sub

'*************************************************************
'*
'*      ３３３ｍSタイマ
'*  ACTION:ユニット時刻を読み取り
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub tmrSETUNIT_Timer()

    If SETUNIT.Visible = True Then

        Text1.Text = Now
    
        'C_GETDATEANDTIME$ = Chr$(112)  'AZUMA 削除 (VER645)
    
        If CMB_SELUNIT.ListIndex > 0 Then
            IX = CMB_SELUNIT.ListIndex
        Else
            IX = 0
        End If
    
        NUMUNITID = pubCmbUNITReverse(IX)
    
        'AZUMA 修正 START　(VER606)
        'MAIN.MSComm.Output = "@" + Chr$(NUMUNITID) + C_GETDATEANDTIME$
        If MAIN.MSComm.PortOpen = True Then
            MAIN.MSComm.Output = "@" + Chr$(NUMUNITID) + C_GETDATEANDTIME$
            'AZUMA 追加 START (VER652)
            usrRECDATA
            'AZUMA 追加 END (VER652)
        End If
        'AZUMA 修正 END　(VER606)
        
        'AZUMA 削除 START (VER652)
        'usrRECDATA
        'AZUMA 削除 END (VER652)
        
        If pubRCVCMD <> 113 Then
            Text2.Text = "受信できていません"
            GoTo L_SETTIME9
        End If
                
        'AZUMA 追加 START　(VER606)
        If UBound(pubRCVDATA) < 7 Then
            Text2.Text = "受信できていません"
            GoTo L_SETTIME9
        End If
        'AZUMA 追加 END　(VER606)
        
        tyear$ = Right$(Str((pubRCVDATA(3) + pubRCVDATA(4) * 256) + 2000), 4)
        tmonth$ = Right$(Str(pubRCVDATA(2) + 100), 2)
        tdate$ = Right$(Str(pubRCVDATA(1) + 100), 2)
        tHour$ = Right$(Str(pubRCVDATA(5) + 100), 2)
        tminute$ = Right$(Str(pubRCVDATA(6) + 100), 2)
        tsec$ = Right$(Str(pubRCVDATA(7) + 100), 2)
    
        Text2.Text = tyear$ + "/" + tmonth$ + "/" + tdate$ + " " + tHour$ + ":" + tminute$ + ":" + tsec$

    End If

L_SETTIME9:

End Sub
