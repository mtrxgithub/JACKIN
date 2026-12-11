VERSION 5.00
Begin VB.Form SETCOM 
   BorderStyle     =   3  '固定ﾀﾞｲｱﾛｸﾞ
   Caption         =   "通信ポートの設定"
   ClientHeight    =   5955
   ClientLeft      =   5130
   ClientTop       =   2295
   ClientWidth     =   5655
   Icon            =   "SETCOM.frx":0000
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'Z ｵｰﾀﾞｰ
   ScaleHeight     =   5955
   ScaleWidth      =   5655
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '画面の中央
   Visible         =   0   'False
   Begin VB.Frame frameVpn 
      Caption         =   "VPN接続"
      Height          =   4095
      Left            =   3840
      TabIndex        =   23
      Top             =   240
      Width           =   1575
      Begin VB.ComboBox cmbBaud 
         Height          =   300
         Index           =   2
         Left            =   120
         Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
         TabIndex        =   42
         Top             =   3600
         Width           =   1335
      End
      Begin VB.OptionButton OptionVpnCom 
         Caption         =   "COM 9"
         Height          =   255
         Index           =   8
         Left            =   360
         TabIndex        =   32
         Top             =   3240
         Width           =   1000
      End
      Begin VB.OptionButton OptionVpnCom 
         Caption         =   "COM 8"
         Height          =   255
         Index           =   7
         Left            =   360
         TabIndex        =   31
         Top             =   2880
         Width           =   1000
      End
      Begin VB.OptionButton OptionVpnCom 
         Caption         =   "COM 7"
         Height          =   255
         Index           =   6
         Left            =   360
         TabIndex        =   30
         Top             =   2520
         Width           =   1000
      End
      Begin VB.OptionButton OptionVpnCom 
         Caption         =   "COM 6"
         Height          =   255
         Index           =   5
         Left            =   360
         TabIndex        =   29
         Top             =   2160
         Width           =   1000
      End
      Begin VB.OptionButton OptionVpnCom 
         Caption         =   "COM 5"
         Height          =   255
         Index           =   4
         Left            =   360
         TabIndex        =   28
         Top             =   1800
         Width           =   1000
      End
      Begin VB.OptionButton OptionVpnCom 
         Caption         =   "COM 4"
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   27
         Top             =   1440
         Width           =   1000
      End
      Begin VB.OptionButton OptionVpnCom 
         Caption         =   "COM 3"
         Height          =   255
         Index           =   2
         Left            =   360
         TabIndex        =   26
         Top             =   1080
         Width           =   1000
      End
      Begin VB.OptionButton OptionVpnCom 
         Caption         =   "COM 2"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   25
         Top             =   720
         Width           =   1000
      End
      Begin VB.OptionButton OptionVpnCom 
         Caption         =   "COM 1"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   24
         Top             =   360
         Width           =   1000
      End
   End
   Begin VB.Frame frameLocal 
      Caption         =   "ローカル"
      Height          =   4095
      Left            =   240
      TabIndex        =   8
      Top             =   240
      Width           =   1575
      Begin VB.ComboBox cmbBaud 
         Height          =   300
         Index           =   0
         Left            =   120
         Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
         TabIndex        =   40
         Top             =   3600
         Width           =   1335
      End
      Begin VB.OptionButton Optioncom 
         Caption         =   "COM 9"
         Height          =   255
         Index           =   8
         Left            =   360
         TabIndex        =   17
         Top             =   3240
         Width           =   1000
      End
      Begin VB.OptionButton Optioncom 
         Caption         =   "COM 8"
         Height          =   255
         Index           =   7
         Left            =   360
         TabIndex        =   16
         Top             =   2880
         Width           =   1000
      End
      Begin VB.OptionButton Optioncom 
         Caption         =   "COM 7"
         Height          =   255
         Index           =   6
         Left            =   360
         TabIndex        =   15
         Top             =   2520
         Width           =   1000
      End
      Begin VB.OptionButton Optioncom 
         Caption         =   "COM 6"
         Height          =   255
         Index           =   5
         Left            =   360
         TabIndex        =   14
         Top             =   2160
         Width           =   1000
      End
      Begin VB.OptionButton Optioncom 
         Caption         =   "COM 5"
         Height          =   255
         Index           =   4
         Left            =   360
         TabIndex        =   13
         Top             =   1800
         Width           =   1000
      End
      Begin VB.OptionButton Optioncom 
         Caption         =   "COM 1"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   12
         Top             =   360
         Width           =   1000
      End
      Begin VB.OptionButton Optioncom 
         Caption         =   "COM 2"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   11
         Top             =   720
         Width           =   1000
      End
      Begin VB.OptionButton Optioncom 
         Caption         =   "COM 3"
         Height          =   255
         Index           =   2
         Left            =   360
         TabIndex        =   10
         Top             =   1080
         Width           =   1000
      End
      Begin VB.OptionButton Optioncom 
         Caption         =   "COM 4"
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   9
         Top             =   1440
         Width           =   1000
      End
   End
   Begin VB.Frame frameModem 
      Caption         =   "モデム"
      Height          =   4095
      Left            =   2040
      TabIndex        =   2
      Top             =   240
      Width           =   1575
      Begin VB.ComboBox cmbBaud 
         Height          =   300
         Index           =   1
         Left            =   120
         Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
         TabIndex        =   41
         Top             =   3600
         Width           =   1335
      End
      Begin VB.OptionButton OptionModemCom 
         Caption         =   "COM 9"
         Height          =   255
         Index           =   8
         Left            =   360
         TabIndex        =   22
         Top             =   3240
         Width           =   1000
      End
      Begin VB.OptionButton OptionModemCom 
         Caption         =   "COM 8"
         Height          =   255
         Index           =   7
         Left            =   360
         TabIndex        =   21
         Top             =   2880
         Width           =   1000
      End
      Begin VB.OptionButton OptionModemCom 
         Caption         =   "COM 7"
         Height          =   255
         Index           =   6
         Left            =   360
         TabIndex        =   20
         Top             =   2520
         Width           =   1000
      End
      Begin VB.OptionButton OptionModemCom 
         Caption         =   "COM 6"
         Height          =   255
         Index           =   5
         Left            =   360
         TabIndex        =   19
         Top             =   2160
         Width           =   1000
      End
      Begin VB.OptionButton OptionModemCom 
         Caption         =   "COM 5"
         Height          =   255
         Index           =   4
         Left            =   360
         TabIndex        =   18
         Top             =   1800
         Width           =   1000
      End
      Begin VB.OptionButton OptionModemCom 
         Caption         =   "COM 4"
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   6
         Top             =   1440
         Width           =   1000
      End
      Begin VB.OptionButton OptionModemCom 
         Caption         =   "COM 3"
         Height          =   255
         Index           =   2
         Left            =   360
         TabIndex        =   5
         Top             =   1080
         Width           =   1000
      End
      Begin VB.OptionButton OptionModemCom 
         Caption         =   "COM 2"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   4
         Top             =   720
         Width           =   1000
      End
      Begin VB.OptionButton OptionModemCom 
         Caption         =   "COM 1"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   3
         Top             =   360
         Width           =   1000
      End
   End
   Begin VB.CommandButton CMD_CAN 
      Caption         =   "キャンセル"
      Height          =   732
      Left            =   240
      Picture         =   "SETCOM.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   1
      Top             =   5040
      Width           =   1335
   End
   Begin VB.CommandButton CMD_RET 
      Caption         =   "戻る"
      Height          =   732
      Left            =   4080
      Picture         =   "SETCOM.frx":074C
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   0
      Top             =   5040
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "設定を有効にするには再度プログラムを立ち上げなおしてください"
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   4680
      Width           =   5175
   End
End
Attribute VB_Name = "SETCOM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



'AZUMA 削除 START (VER665)　※ボーレートは接続先ごとの選択欄(cmbBaud)に変更し、従来の枠とラジオボタンは削除した
''AZUMA 追加 START (VER644)
''*************************************************************
''*  115200BPSのラジオボタンを押したとき
''*  ACTION:通信ボーレートを設定
''*************************************************************
'Private Sub BAUD115200_Click()
'    MAIN.MSComm.Settings = 115200
'    BAUD1200 = False
'    BAUD2400 = False
'    BAUD4800 = False
'    BAUD9600 = False
'    BAUD38400 = False    'AZUMA 追加 (VER646)
'    BAUD115200 = True
'End Sub
''AZUMA 追加 END (VER644)

''*************************************************************
''*      1200BPSのラジオボタンを押したとき
''*  ACTION:通信ボーレートを設定
''*
''*   OUT:none    IN:none
''*   著者：KSC  作成：99.5.14   変更：
''*************************************************************
'Private Sub BAUD1200_Click()
'    MAIN.MSComm.Settings = 1200
'    BAUD1200 = True
'    BAUD2400 = False
'    BAUD4800 = False
'    BAUD9600 = False
'    BAUD38400 = False    'AZUMA 追加 (VER646)
'    BAUD115200 = False   'AZUMA 追加 (VER644)
'End Sub

''*************************************************************
''*      2400BPSのラジオボタンを押したとき
''*  ACTION:通信ボーレートを設定
''*
''*   OUT:none    IN:none
''*   著者：KSC  作成：99.5.14   変更：
''*************************************************************
'Private Sub BAUD2400_Click()
'    MAIN.MSComm.Settings = 2400
'    BAUD1200 = False
'    BAUD2400 = True
'    BAUD4800 = False
'    BAUD9600 = False
'    BAUD38400 = False    'AZUMA 追加 (VER646)
'    BAUD115200 = False   'AZUMA 追加 (VER644)
'End Sub

''AZUMA 追加 START (VER646)
''*************************************************************
''*  38400BPSのラジオボタンを押したとき
''*  ACTION:通信ボーレートを設定
''*************************************************************
'Private Sub BAUD38400_Click()
'    MAIN.MSComm.Settings = 38400
'    BAUD1200 = False
'    BAUD2400 = False
'    BAUD4800 = False
'    BAUD9600 = False
'    BAUD38400 = True
'    BAUD115200 = False
'End Sub
''AZUMA 追加 END (VER646)

''*************************************************************
''*      4800BPSのラジオボタンを押したとき
''*  ACTION:通信ボーレートを設定
''*
''*   OUT:none    IN:none
''*   著者：KSC  作成：99.5.14   変更：
''*************************************************************
'Private Sub BAUD4800_Click()
'    MAIN.MSComm.Settings = 4800
'    BAUD1200 = False
'    BAUD2400 = False
'    BAUD4800 = True
'    BAUD9600 = False
'    BAUD38400 = False    'AZUMA 追加 (VER646)
'    BAUD115200 = False   'AZUMA 追加 (VER644)
'End Sub

''*************************************************************
''*      9600BPSのラジオボタンを押したとき
''*  ACTION:通信ボーレートを設定
''*
''*   OUT:none    IN:none
''*   著者：KSC  作成：99.5.14   変更：
''*************************************************************
'Private Sub BAUD9600_Click()
'    MAIN.MSComm.Settings = 9600
'    BAUD1200 = False
'    BAUD2400 = False
'    BAUD4800 = False
'    BAUD9600 = True
'    BAUD38400 = False    'AZUMA 追加 (VER646)
'    BAUD115200 = False   'AZUMA 追加 (VER644)
'End Sub
'AZUMA 削除 END (VER665)

'*************************************************************
'*
'*      戻るボタンを押したとき
'*  ACTION:ウインドウを非表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CMD_RET_Click()
    'AZUMA 修正 START (VER604)
    'For i = 0 To 3
    For i = 0 To 8
    'AZUMA 修正 END (VER604)
        If SETCOM.Optioncom(i).Value = True Then
            SaveSetting "JACKIN", "Startup", "ComLocalNo", Str(i + 1) '通信ポート書き込み
        End If
        
        If SETCOM.OptionModemCom(i).Value = True Then
            SaveSetting "JACKIN", "Startup", "ComModemNo", Str(i + 1) 'MODEM通信ポート書き込み
        End If
        
        'AZUMA 削除 START (VER638)
'        'AZUMA 追加 START (VER612)
'        If SETCOM.OptionPiafsCom(i).Value = True Then
'            SaveSetting "JACKIN", "Startup", "ComPiafsNo", Str(i + 1) 'PIAFS通信ポート書き込み
'        End If
'        'AZUMA 追加 END (VER612)
        'AZUMA 削除 END (VER638)
        'AZUMA 追加 START (VER620)MSComm
        If SETCOM.OptionVpnCom(i).Value = True Then
            SaveSetting "JACKIN", "Startup", "ComVpnNo", Str(i + 1) 'VPN通信ポート書き込み
        End If
        'AZUMA 追加 END (VER620)
    Next
    'AZUMA 修正 START (VER963)
    'SaveSetting "JACKIN", "Startup", "CommportBaud", Str(Left(MAIN.MSComm.Settings, 4)) '通信ボーレート書き込み
    Dim iPoint As Integer
    iPoint = InStr(MAIN.MSComm.Settings, ",")
    'AZUMA 修正 START (VER665)
    'SaveSetting "JACKIN", "Startup", "CommportBaud", Mid(MAIN.MSComm.Settings, 1, iPoint - 1) '通信ボーレート書き込み
    '通信ポートの設定画面の選択欄(cmbBaud)から、接続先ごとにボーレートを保存する
    Dim iCmb As Integer
    For iCmb = 0 To 2
        If Val(cmbBaud(iCmb).Text) > 0 Then     '未選択の時は保存しない（0を保存すると次回起動時に設定が初期化される為）
            SaveSetting "JACKIN", "Startup", GetBaudKeyNameOf(GetBaudRoute(iCmb)), CStr(Val(cmbBaud(iCmb).Text)) '通信ボーレート書き込み
            If GetBaudRoute(iCmb) = pubCOMSELECT Then
                '接続中の接続先は通信ポートにも反映する
                MAIN.MSComm.Settings = Val(cmbBaud(iCmb).Text)
            End If
        End If
    Next
    'AZUMA 修正 END (VER665)
    'AZUMA 修正 END (VER963)
    If pubCardSetUNIT = "" Then
        pubCardSetUNIT = "1"
    End If
    'usrSAVEINIFILE
    
    SETCOM.Visible = False '通信ポート設定ﾀﾞｲｱﾛｸﾞﾎﾞｯｸｽ非表示
End Sub

'*************************************************************
'*
'*     キャンセルボタンを押したとき
'*  ACTION:ウインドウを非表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CMD_CAN_Click()
    SETCOM.Visible = False '通信ポート設定ﾀﾞｲｱﾛｸﾞﾎﾞｯｸｽ非表示
End Sub

'*************************************************************
'*
'*      ウインドウがアクテイブになったとき
'*  ACTION:初期化
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Activate()

    'AZUMA 追加 START (VER624)
    If pubAcType = 0 Then
        'ユーザーモード（機能制限あり）の時は、PHS接続、VPN接続、通信ボーレートは非表示とする
        'framePhs.Visible = False       'AZUMA 削除 (VER638)
        frameVpn.Visible = False
        'frameBaud.Visible = False      'AZUMA 削除 (VER665)　※従来のボーレートの枠は削除した
        Me.Width = 5500                'AZUMA 削除 (VER638)
    Else
        '管理者モード（機能制限なし）
        'framePhs.Visible = True        'AZUMA 削除 (VER638)
        frameVpn.Visible = True
        'frameBaud.Visible = True       'AZUMA 削除 (VER665)　※従来のボーレートの枠は削除した
        'Me.Width = 9200                 'AZUMA 削除 (VER638)
        'AZUMA 修正 START (VER665)
        'Me.Width = 7500                 'AZUMA 追加 (VER638)
        Me.Width = 5800                 '従来のボーレートの枠を削除した為、幅を詰める
        'AZUMA 修正 END (VER665)
    End If
    'AZUMA 追加 START (VER665)
    '接続先ごとのボーレート選択欄は管理者モードの時だけ表示する
    Dim iCmb As Integer
    For iCmb = 0 To 2
        cmbBaud(iCmb).Visible = (pubAcType <> 0)
    Next
    'AZUMA 追加 END (VER665)
    '戻るボタンの位置
    CMD_RET.Left = Me.Width - CMD_RET.Width - 200
    'AZUMA 追加 END (VER624)


    If F_ModemUse <> "Yes" Then 'モデムを使用していないときのみ設定可能

        '--------- ポートの設定 ----------
        'AZUMA 修正 START (VER604)
        'For i = 1 To 4
        For i = 1 To 9
        'AZUMA 修正 END (VER604)
            Optioncom(i - 1).Value = False
            OptionModemCom(i - 1).Value = False
        Next i
        
'        If (MAIN.MSComm.CommPort >= 1) And (MAIN.MSComm.CommPort <= 4) Then
'            Optioncom_Click (MAIN.MSComm.CommPort - 1)
'        End If
        
        dum$ = GetSetting("JACKIN", "Startup", "ComLocalNo")  'LOCAL通信ポート番号を読み込み
        Optioncom(Val(dum$) - 1).Value = True
        
        dum$ = GetSetting("JACKIN", "Startup", "ComModemNo")  'MODEM通信ポート番号を読み込み
        OptionModemCom(Val(dum$) - 1).Value = True
        
        'AZUMA 削除 START (VER638)
'        'AZUMA 追加 START (VER612)
'        dum$ = GetSetting("JACKIN", "Startup", "ComPiafsNo")  'PIAFS通信ポート番号を読み込み
'        If Val(dum$) = 0 Then
'            dum$ = 1
'        End If
'        OptionPiafsCom(Val(dum$) - 1).Value = True
'        'AZUMA 追加 END (VER612)
        'AZUMA 削除 END (VER638)
        'AZUMA 追加 START (VER620)
        dum$ = GetSetting("JACKIN", "Startup", "ComVpnNo")    'VPN通信ポート番号を読み込み
        If Val(dum$) = 0 Then
            dum$ = 1
        End If
        OptionVpnCom(Val(dum$) - 1).Value = True
        'AZUMA 追加 END (VER620)
         
        'AZUMA 追加 START (VER665)
        '--------- 接続先ごとの通信ボーレートの設定 ----------
        For iCmb = 0 To 2
            SetBaudCombo iCmb
        Next
        'AZUMA 追加 END (VER665)

        'AZUMA 削除 START (VER665)　※ボーレートは接続先ごとの選択欄(cmbBaud)に変更し、従来の枠とラジオボタンは削除した
'        '--------- 通信ボーレートの設定 ----------
'        BAUD1200 = False
'        BAUD2400 = False
'        BAUD4800 = False
'        BAUD9600 = False
'        BAUD38400 = False  'AZUMA 追加 (VER646)
'        BAUD115200 = False  'AZUMA 追加 (VER644)
       
'        'AZUMA  修正 START (VER644)
'        'Select Case Left$(MAIN.MSComm.Settings, 4)
'        Dim iPoint As Integer
'        iPoint = InStr(MAIN.MSComm.Settings, ",")
'        Select Case Mid(MAIN.MSComm.Settings, 1, iPoint - 1)
'        'AZUMA  修正 END (VER644)
        
'        Case "1200"
'            BAUD1200 = True
        
'        Case "2400"
'            BAUD2400 = True

'        Case "4800"
'            BAUD4800 = True

'        Case "9600"
'            BAUD9600 = True
            
'        'AZUMA 追加 START (VER646)
'        Case "38400"
'            BAUD38400 = True
'        'AZUMA 追加 END (VER646)
        
'        'AZUMA 追加 START (VER644)
'        Case "115200"
'            BAUD115200 = True
'        'AZUMA 追加 END (VER644)
'        End Select
        'AZUMA 削除 END (VER665)
        
        
Else
    SETCOM.Visible = False

    MsgBox ("モデム通信中は設定変更できません")
End If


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

ZOrder

End Sub

'*************************************************************
'*
'*      ウインドウがLOADされたとき
'*  ACTION:通信ポートを調べ、使えないポートのoptioncomを非活性
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub Form_Load()
    
    'AZUMA 追加 START (VER638)
    '接続先名を設定
    frameLocal.Caption = pubComName1
    frameModem.Caption = pubComName2
    frameVpn.Caption = pubComName3
    'AZUMA 追加 END (VER638)

    If F_ModemUse <> "Yes" Then
    
        TEMP = MAIN.MSComm.CommPort '設定をテンポラリに記憶
        temp2 = MAIN.MSComm.PortOpen
        '--------- ポート１を調査 ----
        'AZUMA 修正 START (VER604)
        'For i = 1 To 4
        For i = 1 To 9
        'AZUMA 修正 END (VER604)
            If MAIN.MSComm.PortOpen = True Then
                MAIN.MSComm.PortOpen = False
            End If
            MAIN.MSComm.CommPort = i 'Com1に設定
            On Error Resume Next '通信ポートを開けなかったときはメッセージを表示
            MAIN.MSComm.PortOpen = True
            If Err Then
                Optioncom(i - 1).Enabled = False        'オプションを非使用に設定
                OptionModemCom(i - 1).Enabled = False   'オプションを非使用に設定
                'AZUMA 削除 START (VER638)
'                'AZUMA 追加 START (VER612)
'                OptionPiafsCom(i - 1).Enabled = False   'オプションを非使用に設定
'                'AZUMA 追加 END (VER612)
                'AZUMA 削除 END (VER638)
                'AZUMA 追加 START (VER620)
                OptionVpnCom(i - 1).Enabled = False   'オプションを非使用に設定
                'AZUMA 追加 END (VER620)
            End If

        Next i
    
    
        MAIN.MSComm.PortOpen = False
        'On Error GoTo 0 'エラー時エラーとする
    
        MAIN.MSComm.CommPort = TEMP 'テンポラリに記憶を設定に戻す
        MAIN.MSComm.PortOpen = temp2
        '2008.9.3            If MAIN.MSComm.PortOpen = False Then
        '                MAIN.MSComm.PortOpen = True
        '            End If
    Else
        SETCOM.Visible = False
    End If
End Sub



'*************************************************************
'*
'*      COMPORTラジオボタンを押したとき
'*  ACTION:通信ポートを設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Optioncom_Click(Index As Integer)


 
        Optioncom(Index).Value = True
 

End Sub

'*************************************************************
'*
'*      MODEM COMPORTラジオボタンを押したとき
'*  ACTION:通信ポートを設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub OptionModemCom_Click(Index As Integer)



 
        OptionModemCom(Index).Value = True
 

End Sub

'AZUMA 追加 START (VER665)
'*************************************************************
'*  ボーレート選択欄(cmbBaud)の番号から接続先を取得する
'*
'*   vIndex  ：cmbBaudの番号（0：ﾛｰｶﾙﾎﾟｰﾄ　1：ﾓﾃﾞﾑ経由　2：VPN経由）
'*
'*   戻り値  ：接続先（pubCOMSELECTと同じ文字列）
'*************************************************************
Private Function GetBaudRoute(ByVal vIndex As Integer) As String

    Select Case vIndex
    Case 0
        GetBaudRoute = "LOCAL"     'ﾛｰｶﾙﾎﾟｰﾄ経由
    Case 1
        GetBaudRoute = "MODEM"     'ﾓﾃﾞﾑ経由
    Case Else
        GetBaudRoute = "VPN"       'VPN経由
    End Select

End Function

'*************************************************************
'*  ボーレート選択欄(cmbBaud)に保存値を表示する
'*
'*   vIndex  ：cmbBaudの番号（0：ﾛｰｶﾙﾎﾟｰﾄ　1：ﾓﾃﾞﾑ経由　2：VPN経由）
'*
'*   ※未設定の時は9600bpsを表示する
'*************************************************************
Private Sub SetBaudCombo(ByVal vIndex As Integer)
    Dim strBaud As String       '保存されているボーレート
    Dim iList As Integer

    '選択肢を設定する　※起動時のボーレートチェック(MAINのForm_Load)と同じ値にする
    If cmbBaud(vIndex).ListCount = 0 Then
        cmbBaud(vIndex).AddItem "1200bps"
        cmbBaud(vIndex).AddItem "2400bps"
        cmbBaud(vIndex).AddItem "4800bps"
        cmbBaud(vIndex).AddItem "9600bps"
        cmbBaud(vIndex).AddItem "38400bps"
        cmbBaud(vIndex).AddItem "115200bps"
    End If

    '保存値を読み込む　※未設定の時は9600
    strBaud = Trim(GetSetting("JACKIN", "Startup", GetBaudKeyNameOf(GetBaudRoute(vIndex)), "9600"))

    '一致する選択肢を表示する　※一致しない時は9600bps
    cmbBaud(vIndex).ListIndex = 3
    For iList = 0 To cmbBaud(vIndex).ListCount - 1
        If Val(cmbBaud(vIndex).List(iList)) = Val(strBaud) Then
            cmbBaud(vIndex).ListIndex = iList
            Exit For
        End If
    Next

End Sub
'AZUMA 追加 END (VER665)
