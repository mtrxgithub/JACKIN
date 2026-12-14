VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form SETSTATUS 
   Caption         =   "ユニットの状況表示設定"
   ClientHeight    =   6045
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5280
   Icon            =   "SETSTATUS.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6045
   ScaleWidth      =   5280
   StartUpPosition =   2  '画面の中央
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   360
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton CMD_INIT 
      Caption         =   "初期化"
      Height          =   855
      Left            =   1440
      Picture         =   "SETSTATUS.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   2
      Top             =   120
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdStatus 
      Height          =   4935
      Left            =   120
      TabIndex        =   1
      Top             =   1080
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   8705
      _Version        =   393216
      Rows            =   97
      Cols            =   3
      BackColorFixed  =   16777152
      AllowUserResizing=   1
   End
   Begin VB.CommandButton CMD_RET 
      Caption         =   "戻る"
      Height          =   855
      Left            =   3480
      Picture         =   "SETSTATUS.frx":074C
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   0
      Top             =   120
      Width           =   975
   End
End
Attribute VB_Name = "SETSTATUS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'AZUMA 追加 START (VER607)
'Private Const Row_Max As Long = 64
'Private Const Row_Max As Long = 66  'AZUMA 追加  (VER610)      'AZUMA 削除  (VER618)
'Private Const Row_Max As Long = 68  'AZUMA 追加  (VER618)      'AZUMA 削除  (VER619)
'Private Const Row_Max As Long = 73  'AZUMA 追加  (VER619)      'AZUMA 削除  (VER623)
'Private Const Row_Max As Long = 74  'AZUMA 追加  (VER623)      'AZUMA 削除  (VER624)
'Private Const Row_Max As Long = 79  'AZUMA 追加  (VER624)      'AZUMA 削除  (VER626)
'Private Const Row_Max As Long = 80  'AZUMA 追加  (VER626)      'AZUMA 削除  (VER628)
'Private Const Row_Max As Long = 81  'AZUMA 追加  (VER628)      'AZUMA 削除  (VER630)
'Private Const Row_Max As Long = 92  'AZUMA 追加  (VER630)      'AZUMA 削除  (VER637)
'Private Const Row_Max As Long = 94  'AZUMA 追加  (VER637)      'AZUMA 削除  (VER640)
'Private Const Row_Max As Long = 98  'AZUMA 追加  (VER640)      'AZUMA 削除  (VER642)
'Private Const Row_Max As Long = 99  'AZUMA 追加  (VER642)      'AZUMA 削除  (VER643)
'Private Const Row_Max As Long = 101  'AZUMA 追加  (VER643)     'AZUMA 削除  (VER647)
'Private Const Row_Max As Long = 106  'AZUMA 追加  (VER647)     'AZUMA 削除  (VER649)
'Private Const Row_Max As Long = 110  'AZUMA 追加  (VER649)     'AZUMA 削除  (VER651)
'Private Const Row_Max As Long = 123  'AZUMA 追加  (VER651)     'AZUMA 削除  (VER654)
'Private Const Row_Max As Long = 124  'AZUMA 追加  (VER654)     'AZUMA 削除  (VER657)
'Private Const Row_Max As Long = 141  'AZUMA 追加  (VER657)     'AZUMA 削除  (VER657)
'Private Const Row_Max As Long = 200  'AZUMA 追加  (VER659)     'AZUMA 削除  (VER660)
'Private Const Row_Max As Long = 204  'AZUMA 追加  (VER660)     'AZUMA 削除  (VER661)
'Private Const Row_Max As Long = 211  'AZUMA 追加  (VER661)     'AZUMA 削除  (VER663)
'Private Const Row_Max As Long = 216  'AZUMA 追加  (VER663)     'AZUMA 削除  (VER665)
'Private Const Row_Max As Long = 217  'AZUMA 追加  (VER665)     'AZUMA 削除  (VER666)
Private Const Row_Max As Long = 225  'AZUMA 追加  (VER666)
'AZUMA 追加 END (VER607)

'*************************************************************
'*
'* 設定→状況表示 ﾒﾆｭｰ選択時
'*   初期化ボタンを押したとき
'*  OUT:grdStatus     IN:none
'*   grdStatusの文字と色を初期化する
'*   著者：KSC  作成：99.7.23   変更：
'*************************************************************

Private Sub CMD_INIT_Click()
    'AZUMA 修正 START (VER657)
    Dim strName As String
    'AZUMA 修正 END (VER657)

    grdStatus.FillStyle = flexFillSingle '選択されたセルのみに設定

    '------- 文字色にデフォルトの黒色を設定 ------------------
    grdStatus.Col = 2 '文字色位置を選択
    
    'AZUMA 修正 START (VER607)
    'For Y = 1 To 54
    For Y = 1 To Row_Max
    'AZUMA 修正 END (VER607)
        grdStatus.Row = Y
        grdStatus.CellBackColor = 1 '黒色に設定
    Next
    
    vbColorBlack = 1
    vbColorBlue = QBColor(1 + 8)  '明るい青に設定
    vbColorGreen = QBColor(2 + 8) '明るい緑に設定
    vbColorSian = QBColor(3 + 8) '明るいｼｱﾝに設定
    vbColorRed = QBColor(4 + 8) '明るい赤に設定
    vbColorMazenda = QBColor(5 + 8) '明るいﾏｾﾞﾝﾀﾞに設定
    vbColorYellow = QBColor(6 + 8) '明るい黄に設定
    
    grdStatus.TextMatrix(1, 1) = "未登録ｶｰﾄﾞ"
    grdStatus.Row = 0 + 1
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    
    'AZUMA 修正 START (VER608)
'    grdStatus.TextMatrix(2, 1) = "ｱｸｾｽ禁止ｶｰﾄﾞ"
'    grdStatus.Row = 1 + 1
'    grdStatus.CellBackColor = vbColorRed '赤色に設定
'
'    grdStatus.TextMatrix(3, 1) = "一般ｶｰﾄﾞ"
'    grdStatus.TextMatrix(4, 1) = "ﾏｽﾀｰｶｰﾄﾞ"
    grdStatus.TextMatrix(2, 1) = "ｾﾙﾌｶｰﾄﾞ"
    'grdStatus.TextMatrix(3, 1) = "一般ｶｰﾄﾞ"    'AZUMA 削除 (VER663)
    grdStatus.TextMatrix(3, 1) = "通常解錠"     'AZUMA 追加 (VER663)
    grdStatus.TextMatrix(4, 1) = "ｱｸｾｽ禁止ｶｰﾄﾞ"
    grdStatus.Row = 3 + 1
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    'AZUMA 修正 END (VER608)
    grdStatus.TextMatrix(5, 1) = "一般ｶｰﾄﾞ 理由:0"
    grdStatus.TextMatrix(6, 1) = "一般ｶｰﾄﾞ 理由:1"
    grdStatus.TextMatrix(7, 1) = "一般ｶｰﾄﾞ 理由:2"
    grdStatus.TextMatrix(8, 1) = "一般ｶｰﾄﾞ 理由:3"
    grdStatus.TextMatrix(9, 1) = "一般ｶｰﾄﾞ 理由:4"
    grdStatus.TextMatrix(10, 1) = "一般ｶｰﾄﾞ 理由:5"
    grdStatus.TextMatrix(11, 1) = "一般ｶｰﾄﾞ 理由:6"
    grdStatus.TextMatrix(12, 1) = "一般ｶｰﾄﾞ 理由:7"
    grdStatus.TextMatrix(13, 1) = "一般ｶｰﾄﾞ 理由:8"
    grdStatus.TextMatrix(14, 1) = "一般ｶｰﾄﾞ 理由:9"
    grdStatus.TextMatrix(15, 1) = "ﾏｽﾀｰｶｰﾄﾞ 理由:0"
    grdStatus.TextMatrix(16, 1) = "ﾏｽﾀｰｶｰﾄﾞ 理由:1"
    grdStatus.TextMatrix(17, 1) = "ﾏｽﾀｰｶｰﾄﾞ 理由:2"
    grdStatus.TextMatrix(18, 1) = "ﾏｽﾀｰｶｰﾄﾞ 理由:3"
    grdStatus.TextMatrix(19, 1) = "ﾏｽﾀｰｶｰﾄﾞ 理由:4"
    grdStatus.TextMatrix(20, 1) = "ﾏｽﾀｰｶｰﾄﾞ 理由:5"
    grdStatus.TextMatrix(21, 1) = "ﾏｽﾀｰｶｰﾄﾞ 理由:6"
    grdStatus.TextMatrix(22, 1) = "ﾏｽﾀｰｶｰﾄﾞ 理由:7"
    grdStatus.TextMatrix(23, 1) = "ﾏｽﾀｰｶｰﾄﾞ 理由:8"
    grdStatus.TextMatrix(24, 1) = "ﾏｽﾀｰｶｰﾄﾞ 理由:9"
    
    grdStatus.TextMatrix(25, 1) = "提示がﾗｯﾁ時間より長く、ﾗｯﾁ開放"
    grdStatus.Row = 24 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    grdStatus.TextMatrix(26, 1) = "一般ｶｰﾄﾞをｽﾘｰﾌﾟﾓｰﾄﾞで提示"
    grdStatus.Row = 25 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    grdStatus.TextMatrix(27, 1) = "ｾｯﾄｱｯﾌﾟﾓｰﾄﾞ１"
    grdStatus.Row = 26 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(28, 1) = "ｾｯﾄｱｯﾌﾟﾓｰﾄﾞ２"
    grdStatus.Row = 27 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(29, 1) = "ｽﾘｰﾌﾟﾓｰﾄﾞ"
    grdStatus.Row = 28 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(30, 1) = "ｱｸｾｽﾓｰﾄﾞ"
    grdStatus.Row = 29 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(31, 1) = "正しくない暗証番号を入力"
    grdStatus.Row = 30 + 1
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    
    grdStatus.TextMatrix(32, 1) = "ｸﾚｼﾞｯﾄが残っていません"
    grdStatus.Row = 31 + 1
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    
    grdStatus.TextMatrix(33, 1) = "ｱﾗｰﾑがﾏｽﾀｰﾕｰｻﾞｰで取り消し"
    
    grdStatus.TextMatrix(34, 1) = "規定時間以上通行なし"
    
    grdStatus.TextMatrix(35, 1) = "押しﾎﾞﾀﾝが押されました"
    
    grdStatus.TextMatrix(36, 1) = "ﾘｾｯﾄ"
    grdStatus.Row = 35 + 1
    grdStatus.CellBackColor = vbColorYellow '黄色に設定
    
    grdStatus.TextMatrix(37, 1) = "ﾄﾞｱ無開放ｱﾗｰﾑ"
    grdStatus.Row = 36 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    grdStatus.TextMatrix(38, 1) = "ｾｯﾄ"
    grdStatus.Row = 37 + 1
    grdStatus.CellBackColor = vbColorGreen '緑色に設定
    
    grdStatus.TextMatrix(39, 1) = "ｱﾗｰﾑ"
    grdStatus.Row = 38 + 1
    grdStatus.CellBackColor = vbColorSian 'ｼｱﾝに設定
    
    grdStatus.TextMatrix(40, 1) = "電源投入"
    grdStatus.Row = 39 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    grdStatus.TextMatrix(41, 1) = "ｱｸｾｽ45日以上無し"
    grdStatus.Row = 40 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    grdStatus.TextMatrix(42, 1) = "ﾒｲﾝﾙｰﾌﾟﾀｲﾑｱｳﾄの結果"
    grdStatus.Row = 41 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    grdStatus.TextMatrix(43, 1) = "ﾃｽﾄﾓｰﾄﾞ"
    grdStatus.Row = 42 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(44, 1) = "電源断"
    grdStatus.Row = 43 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    '---------JACKIN 専用---------------
    
    'grdStatus.TextMatrix(45, 1) = "ﾄﾞｱｵｰﾌﾟﾝ中に操作"   'AZUMA 削除 (VER660)
    grdStatus.TextMatrix(45, 1) = "訪問者解錠中呼出"    'AZUMA 追加 (VER660)
    grdStatus.Row = 44 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    grdStatus.TextMatrix(46, 1) = "未登録番号"
    grdStatus.Row = 45 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    'grdStatus.TextMatrix(47, 1) = "電話する前にｷｬﾝｾﾙ"   'AZUMA 削除 (VER660)
    grdStatus.TextMatrix(47, 1) = "訪問者通話前取消"    'AZUMA 追加 (VER660)
    grdStatus.Row = 46 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    'grdStatus.TextMatrix(48, 1) = "相手応答無し"   'AZUMA 削除 (VER660)
    grdStatus.TextMatrix(48, 1) = "入居者呼出時間超過"    'AZUMA 追加 (VER660)
    grdStatus.Row = 47 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    'grdStatus.TextMatrix(49, 1) = "通話中ｷｬﾝｾﾙ"   'AZUMA 削除 (VER660)
    grdStatus.TextMatrix(49, 1) = "訪問者通話中取消"    'AZUMA 追加 (VER660)
    grdStatus.Row = 48 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    'grdStatus.TextMatrix(50, 1) = "通話時間ｵｰﾊﾞｰ"  'AZUMA 削除 (VER660)
    grdStatus.TextMatrix(50, 1) = "通話時間超過"   'AZUMA 追加 (VER660)
    grdStatus.Row = 49 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    'grdStatus.TextMatrix(51, 1) = "切断音検出"  'AZUMA 削除 (VER660)
    grdStatus.TextMatrix(51, 1) = "回線切断検出"   'AZUMA 追加 (VER660)
    grdStatus.Row = 50 + 1
    grdStatus.CellBackColor = vbColorMazenda 'ﾏｾﾞﾝﾀﾞに設定
    
    'grdStatus.TextMatrix(52, 1) = "相手切断"   'AZUMA 削除 (VER660)
    grdStatus.TextMatrix(52, 1) = "入居者切断"    'AZUMA 追加 (VER660)
    grdStatus.Row = 51 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    'grdStatus.TextMatrix(53, 1) = "電話による解錠OK"   'AZUMA 削除 (VER660)
    grdStatus.TextMatrix(53, 1) = "入居者解錠"    'AZUMA 追加 (VER660)
    grdStatus.Row = 52 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    'grdStatus.TextMatrix(54, 1) = "ﾊﾟｽﾜｰﾄﾞ解錠OK"   'AZUMA 削除 (VER660)
    grdStatus.TextMatrix(54, 1) = "ﾊﾟｽﾜｰﾄﾞ解錠"    'AZUMA 追加 (VER660)
    'AZUMA 追加 START (VER607)
    grdStatus.Row = 53 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(55, 1) = "ﾘﾚｰﾕﾆｯﾄ応答無し"
    grdStatus.Row = 54 + 1
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    
    grdStatus.TextMatrix(56, 1) = "電圧検出ﾕﾆｯﾄ応答無し"
    grdStatus.Row = 55 + 1
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    
    grdStatus.TextMatrix(57, 1) = "カケホーダイ用携帯応答無し"
    grdStatus.Row = 56 + 1
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    
    grdStatus.TextMatrix(58, 1) = "BLUETOOTH携帯応答無し"
    grdStatus.Row = 57 + 1
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    
    grdStatus.TextMatrix(59, 1) = "PIAFS通信中で応答無し"
    grdStatus.Row = 58 + 1
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    
    grdStatus.TextMatrix(60, 1) = "ICｶｰﾄﾞｾﾙﾌ登録"
    grdStatus.Row = 59 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(61, 1) = "電源ｵﾝ"
    grdStatus.Row = 60 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(62, 1) = "ｷｬﾝｾﾙｷｰ長押しﾘｾｯﾄ"
    grdStatus.Row = 61 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    'AZUMA 修正 START (VER637)
    'grdStatus.TextMatrix(63, 1) = "ｶｰﾄﾞ暗証番号設定"
    grdStatus.TextMatrix(63, 1) = "ｶｰﾄﾞ暗証番号登録"
    'AZUMA 修正 END (VER637)
    grdStatus.Row = 62 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(64, 1) = "ONLINE操作開始"
    grdStatus.Row = 63 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(65, 1) = "MODEM操作開始"
    grdStatus.Row = 64 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    'AZUMA 追加 END (VER607)
    'AZUMA 追加 START (VER610)
    grdStatus.TextMatrix(66, 1) = "VFD配線エラー"
    grdStatus.Row = 65 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(67, 1) = "呼出ボタン長押エラー"
    grdStatus.Row = 66 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    'AZUMA 追加 END (VER610)
    'AZUMA 追加 START (VER618)
    grdStatus.TextMatrix(68, 1) = "MODEM操作終了"
    grdStatus.Row = 67 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(69, 1) = "MODEM接続エラー"
    grdStatus.Row = 68 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    'AZUMA 追加 END (VER618)
    'AZUMA 追加 START (VER619)
    'grdStatus.TextMatrix(70, 1) = "通常解錠(着荷有)"   'AZUMA 削除 (VER663)
    grdStatus.TextMatrix(70, 1) = "解錠（着荷信号受信）"    'AZUMA 追加 (VER663)
    grdStatus.Row = 69 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(71, 1) = "宅配BOX解錠"
    grdStatus.Row = 70 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(72, 1) = "宅配BOX未登録カード"
    grdStatus.Row = 71 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(73, 1) = "宅配BOX未使用カード"
    grdStatus.Row = 72 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(74, 1) = "宅配BOX返信なし"
    grdStatus.Row = 73 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    'AZUMA 追加 END (VER619)
    
    'AZUMA 追加 START (VER623)
    'grdStatus.TextMatrix(75, 1) = "相手話し中"   'AZUMA 削除 (VER660)
    grdStatus.TextMatrix(75, 1) = "入居者応答なし"   'AZUMA 追加 (VER660)
    grdStatus.Row = 74 + 1
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    'AZUMA 追加 END (VER623)
    
    'AZUMA 追加 START (VER624)
    grdStatus.TextMatrix(76, 1) = "電話番号セルフ登録(電話番号削除)"
    grdStatus.Row = 76
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    'AZUMA 修正 START (VER628)
'    grdStatus.TextMatrix(77, 1) = "電話番号セルフ登録(電話番号登録)"
'    grdStatus.Row = 77
'    grdStatus.CellBackColor = vbColorBlue '青色に設定
'
'    grdStatus.TextMatrix(78, 1) = "電話番号セルフ登録(自宅携帯登録)"
'    grdStatus.Row = 78
'    grdStatus.CellBackColor = vbColorBlue '青色に設定
    grdStatus.TextMatrix(77, 1) = "電話番号セルフ登録(電話番号1個登録)"
    grdStatus.Row = 77
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(78, 1) = "電話番号セルフ登録(電話番号2個登録)"
    grdStatus.Row = 78
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    'AZUMA 修正 END (VER628)
    
    grdStatus.TextMatrix(79, 1) = "電話番号セルフ登録エラー"
    grdStatus.Row = 79
    grdStatus.CellBackColor = vvbColorRed '赤色に設定
    
    grdStatus.TextMatrix(80, 1) = "データ更新"
    grdStatus.Row = 80
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    'AZUMA 追加 END (VER624)
    
    'AZUMA 追加 START (VER626)
    grdStatus.TextMatrix(81, 1) = "INTERROR"
    grdStatus.Row = 81
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    'AZUMA 追加 END (VER626)
    
    'AZUMA 追加 START (VER628)
    grdStatus.TextMatrix(82, 1) = "電話番号セルフ登録(電話番号3個登録)"
    grdStatus.Row = 82
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    'AZUMA 追加 END (VER628)
    
    'AZUMA 追加 START (VER630)
    grdStatus.TextMatrix(83, 1) = "電話登録(シリアル)"
    grdStatus.Row = 83
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(84, 1) = "電話登録(パネル)"
    grdStatus.Row = 84
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(85, 1) = "電話登録(オンライン)"
    grdStatus.Row = 85
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(86, 1) = "電話登録(セルフ)"
    grdStatus.Row = 86
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(87, 1) = "電話登録(WEB)"
    grdStatus.Row = 87
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(88, 1) = "電話削除(シリアル)"
    grdStatus.Row = 88
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(89, 1) = "電話削除(パネル)"
    grdStatus.Row = 89
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(90, 1) = "電話削除(オンライン)"
    grdStatus.Row = 90
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(91, 1) = "電話削除(セルフ)"
    grdStatus.Row = 91
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(92, 1) = "電話削除(WEB)"
    grdStatus.Row = 92
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(93, 1) = "電話全削除"
    grdStatus.Row = 93
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    'AZUMA 追加 END (VER630)
    
    'AZUMA 追加 START (VER637)
    grdStatus.TextMatrix(94, 1) = "ｶｰﾄﾞ室番号登録"
    grdStatus.Row = 94
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(95, 1) = "解錠番号登録"
    grdStatus.Row = 95
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    'AZUMA 追加 END (VER637)
    
    'AZUMA 追加 START (VER640)
    grdStatus.TextMatrix(96, 1) = "パスワードセルフ登録"
    grdStatus.Row = 96
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(97, 1) = "パスワードセルフ削除"
    grdStatus.Row = 97
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(98, 1) = "パスワードセルフ登録エラー"
    grdStatus.Row = 98
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    
    grdStatus.TextMatrix(99, 1) = "パスワードセルフ削除エラー"
    grdStatus.Row = 99
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    'AZUMA 追加 END (VER640)
    
    'AZUMA 追加 START (VER642)
    grdStatus.TextMatrix(100, 1) = "通信障害エラー"
    grdStatus.Row = 100
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    'AZUMA 追加 END (VER642)
    
    'AZUMA 追加 START (VER643)
    grdStatus.TextMatrix(101, 1) = "NGERROR連続受信エラー"
    grdStatus.Row = 101
    grdStatus.CellBackColor = vbColorRed '赤色に設定
    
    grdStatus.TextMatrix(102, 1) = "ATZ受信による再起動"
    grdStatus.Row = 102
    'AZUMA 修正 START (VER647)
    'grdStatus.CellBackColor = vbColorRed '赤色に設定
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    'AZUMA 修正 END (VER647)
    'AZUMA 追加 END (VER643)
    
    'AZUMA 追加 START (VER647)
    grdStatus.TextMatrix(103, 1) = "MAILBOX解錠"
    grdStatus.Row = 103
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(104, 1) = "MAILBOX未登録ｶｰﾄﾞ"
    grdStatus.Row = 104
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(105, 1) = "MAILBOX使用停止ｶｰﾄﾞ"
    grdStatus.Row = 105
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    'grdStatus.TextMatrix(106, 1) = "通常解錠（返信無）"        'AZUMA 削除 (VER663)
    grdStatus.TextMatrix(106, 1) = "解錠（宅配BOX返信なし）"    'AZUMA 追加 (VER663)
    grdStatus.Row = 106
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    'AZUMA 追加 END (VER647)
    
    'AZUMA 追加 START (VER649)
    grdStatus.TextMatrix(107, 1) = "100V再起動"
    grdStatus.Row = 107
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(108, 1) = "100V再起動エラー"
    grdStatus.Row = 108
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(109, 1) = "100V再起動初期設定エラー"
    grdStatus.Row = 109
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(110, 1) = "100V再起動後電話発信"
    grdStatus.Row = 110
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    'AZUMA 追加 END (VER649)
    
    'AZUMA 追加 START (VER651)
    grdStatus.TextMatrix(111, 1) = "100V再起動初期設定完了"
    grdStatus.Row = 111
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(112, 1) = "BM83フィルタリング設定完了"
    grdStatus.Row = 112
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(113, 1) = "BM83フィルタリング設定エラー"
    grdStatus.Row = 113
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    
    grdStatus.TextMatrix(114, 1) = "BM83LASTデバイスHFP接続設定完了"
    grdStatus.Row = 114
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(115, 1) = "BM83LASTデバイスHFP接続設定エラー"
    grdStatus.Row = 115
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(116, 1) = "音量設定完了"
    grdStatus.Row = 116
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(117, 1) = "音量設定エラー"
    grdStatus.Row = 117
    grdStatus.CellBackColor = vbColorBlue '青色に設定
        
    grdStatus.TextMatrix(118, 1) = "BM83EVENTﾃﾞｰﾀMAXエラー"
    grdStatus.Row = 118
    grdStatus.CellBackColor = vbColorBlue '青色に設定
     
    grdStatus.TextMatrix(119, 1) = "BM83BUSYエラー"
    grdStatus.Row = 119
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(120, 1) = "BM83ACKエラー"
    grdStatus.Row = 120
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(121, 1) = "BM83切断エラー"
    grdStatus.Row = 121
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(122, 1) = "BM83SPP操作開始"
    grdStatus.Row = 122
    grdStatus.CellBackColor = vbColorBlue '青色に設定
    
    grdStatus.TextMatrix(123, 1) = "BM83SPP操作終了"
    grdStatus.Row = 123
    grdStatus.CellBackColor = vbColorBlue '青色に設定
   'AZUMA 追加 END (VER651)
    
    'AZUMA 追加 START (VER654)
    grdStatus.TextMatrix(124, 1) = "タッチパネル接続エラー"
    grdStatus.Row = 124
    grdStatus.CellBackColor = vbColorBlue '青色に設定
   'AZUMA 追加 END (VER654)
    
    'AZUMA 削除 START (VER659)
'    'AZUMA 追加 START (VER657)
'    For Y = 125 To Row_Max
'        Select Case Y
'        Case 125
'            strName = "BM83タイムアウトエラー"
'        Case 126
'            strName = "切断エラー"
'        Case 127
'            strName = "TCP/IP操作開始"
'        Case 128
'            strName = "TCP/IP操作終了"
'        Case 129
'            strName = "製造元設定完了"
'        Case 130
'            strName = "製造元設定エラー"
'        Case 131
'            strName = "音量設定完了"
'        Case 132
'            strName = "音量設定エラー"
'        Case 133
'            strName = "TCP/IPモード設定完了"
'        Case 134
'            strName = "TCP/IPモード設定エラー"
'        Case 135
'            strName = "SMSモード設定完了"
'        Case 136
'            strName = "SMSモード設定エラー"
'        Case 137
'            strName = "SMS CNMI設定完了"
'        Case 138
'            strName = "SMS CNMI設定エラー"
'        Case 139
'            strName = "FOTA無効化完了"
'        Case 140
'            strName = "FOTA無効化エラー"
'        Case 141
'            strName = "APN番号設定完了"
'        End Select
'        grdStatus.TextMatrix(Y, 1) = strName
'        grdStatus.Row = Y
'        grdStatus.CellBackColor = vbColorBlue '青色に設定
'    Next
'    'AZUMA 追加 END (VER657)
    'AZUMA 削除 END (VER659)
    
    'AZUMA 追加 START (VER659)
    For Y = 125 To Row_Max
        Select Case Y
        Case 125
            strName = "BM83タイムアウトエラー"
        Case 126
            strName = "CARDチェックサムエラー"
        Case 127
            strName = "SIM7600 切断エラー"
        Case 128
            strName = "SIM7600 TCP/IP操作開始"
        Case 129
            strName = "SIM7600 TCP/IP操作終了"
        Case 130
            strName = "SIM7600 TCP/IP接続エラー"
        Case 131
            strName = "SIM7600 ボーレート9600設定完了"
        Case 132
            strName = "SIM7600 ボーレート9600設定エラー"
        Case 133
            strName = "SIM7600 4G固定設定完了完了"
        Case 134
            strName = "SIM7600 4G固定設定完了エラー"
        Case 135
            strName = "SIM7600 リセット完了"
        Case 136
            strName = "SIM7600 リセットエラー"
        Case 137
            strName = "SIM7600 製造元設定完了"
        Case 138
            strName = "SIM7600 製造元設定エラー"
        Case 139
            strName = "SIM7600 スピーカー音量設定完了"
        Case 140
            strName = "SIM7600 スピーカー音量設定エラー"
        Case 141
            strName = "SIM7600 マイク音量設定完了"
        Case 142
            strName = "SIM7600 マイク音量設定エラー"
        Case 143
            strName = "SIM7600 TCP/IPモード設定完了"
        Case 144
            strName = "SIM7600 TCP/IPモード設定エラー"
        Case 145
            strName = "SIM7600 SMSモード設定完了"
        Case 146
            strName = "SIM7600 SMSモード設定エラー"
        Case 147
            strName = "SIM7600 SMS CNMI設定完了"
        Case 148
            strName = "SIM7600 SMS CNMI設定エラー"
        Case 149
            strName = "SIM7600 FOTA無効化完了"
        Case 150
            strName = "SIM7600 FOTA無効化エラー"
        Case 151
            strName = "SIM7600 NITZ自動更新無効化完了"
        Case 152
            strName = "SIM7600 NITZ自動更新無効化エラー"
        Case 153
            strName = "SIM7600 NTPサーバ名設定完了"
        Case 154
            strName = "SIM7600 NTPサーバ名設定エラー"
        Case 155
            strName = "SIM7600 同期完了"
        Case 156
            strName = "SIM7600 同期エラー"
        Case 157
            strName = "SIM7600 時刻更新完了"
        Case 158
            strName = "SIM7600 時刻更新エラー"
        Case 159
            strName = "SIM7600 WEBOPENER物件情報取得完了"
        Case 160
            strName = "SIM7600 WEBOPENER物件情報取得エラー"
        Case 161
            strName = "SIM7600 APN番号設定完了"
        Case 162
            strName = "SIM7600 SIM接続完了"
        Case 163
            strName = "SIM7600 SIM接続エラー"
        Case 164
            strName = "SIM7600 HTTP GET接続エラー"
        Case 165
            strName = "SIM7600 HTTP POST接続エラー"
        Case 166
            strName = "SIM7600 HTTP 死活確認エラー"
        Case 167
            strName = "SIM7600 再接続(切断)完了"
        Case 168
            strName = "SIM7600 再接続(切断)エラー"
        Case 169
            strName = "SIM7600 再接続(接続)完了"
        Case 170
            strName = "SIM7600 再接続(接続)エラー"
        Case 171
            strName = "SIM7600 SSL/TLS完了"
        Case 172
            strName = "SIM7600 SSL/TLSエラー"
        Case 173
            strName = "SIM7600 サーバ認証設定完了"
        Case 174
            strName = "SIM7600 サーバ認証設定エラー"
        Case 175
            strName = "MQTT CA証明書設定完了"
        Case 176
            strName = "MQTT CA証明書設定エラー"
        Case 177
            strName = "MQTT サービス開始完了"
        Case 178
            strName = "MQTT サービス開始エラー"
        Case 179
            strName = "MQTT クライアント生成完了"
        Case 180
            strName = "MQTT クライアント生成エラー"
        Case 181
            strName = "MQTT サーバ接続完了"
        Case 182
            strName = "MQTT サーバ接続エラー"
        Case 183
            strName = "MQTT SUBSCRIBE完了"
        Case 184
            strName = "MQTT SUBSCRIBEエラー"
        Case 185
            strName = "通話前にLINE解錠"
        Case 186
            strName = "LINE解錠"
        Case 187
            strName = "LINE既に解錠"
        Case 188
            strName = "LINEタイムアウト"
        Case 189
            strName = "LINE室番号不一致"
        Case 190
            strName = "室番号呼出開始"
        Case 191
            strName = "SIMダイヤルエラー"
        'AZUMA 修正 START (VER662)
        'Case 191
        Case 192
        'AZUMA 修正 END (VER662)
            strName = "MQTT切断検知"
        Case 193
            strName = "リセット（ダイヤルエラー）"
        Case 194
            'strName = "リセット（PHPエラー）"      'AZUMA 削除 (VER660)
            strName = "リセット（sessionRegｴﾗｰ）"   'AZUMA 追加 (VER660)
        Case 195
            strName = "異常検出"
        Case 196
            strName = "XDPSIM再起動"
        Case 197
            strName = "SIM7600 エコーオフ完了"
        Case 198
            strName = "SIM7600 エコーオフエラー"
        Case 199
            strName = "MQTT sessionReg送信エラー"
        Case 200
            strName = "MQTT unlock送信エラー"
        'AZUMA 追加 START (VER660)
        Case 201
            strName = "リセット（死活エラー）"
        Case 202
            'strName = "SIM7600再起動"              'AZUMA 削除 (VER664)
            strName = "SIM7600ハードリセット完了"   'AZUMA 追加 (VER664)
        Case 203
            'strName = "SIM7600再起動エラー"        'AZUMA 削除 (VER664)
            strName = "SIM7600ハードリセットエラー" 'AZUMA 追加 (VER664)
        Case 204
            strName = "オンライン設定連続エラー(5回)"
        'AZUMA 追加 END (VER660)
        'AZUMA 追加 START (VER661)
'                       K_ERR_ATNOREPLY         204 // AT応答無し連続エラー 　  ※30分連続してATコマンドの返信が無かった場合はインターホンの再起動を実行する
'                       K_OK_SIM7600_CLCC       205 // SIM7600 通話モニター無効化完了       ※エラー発生後に回復した時のみ設定
'                       K_ERR_SIM7600_CLCC      206 // SIM7600 通話モニター無効化エラー
'                       K_ERR_PPDDISCONNECT     207 // SIM7600 PPPD切断検知
'                       K_OK_BUKKENINFO         208 // 物件情報取得完了
'                       K_ERR_BUKKENINFO        209 // 物件情報取得エラー
'                       K_ERR_MQTT_SESSIONEXPI  210 // MQTT SessionExpiring送信エラー
        Case 205
            strName = "AT応答無し連続エラー"
        Case 206
            strName = "SIM7600 通話モニター無効化完了"
        Case 207
            strName = "SIM7600 通話モニター無効化エラー"
        Case 208
            strName = "SIM7600 PPPD切断検知"
        Case 209
            strName = "物件情報取得完了"
        Case 210
             strName = "物件情報取得エラー"
        Case 211
           'AZUMA 修正 START (VER622)
            'str3ame = "MQTT SessionExpiring送信エラー"
            strName = "MQTT SessionExpiring送信エラー"
           'AZUMA 修正 END (VER622)
       'AZUMA 追加 END (VER661)
        'AZUMA 追加 START (VER663)
'                        #define K_ROOMNO_START_184     211 // 室番号呼出開始(184:画像停止)
'                        #define K_ERR_DELETE_PICT      212 // ApiDeletePict送信エラー
'                        #define K_ERR_MAILBOXREPLY     213 // MAILBOX返信なし　※MAILBOXカードリーダーでMAILBOXからACK無し //AZUMA 追加 (VER3105)
'                        #define K_ERR_CHAAKARENZOKU    214 // 解錠(着荷信号連続ONエラー)   ※着荷アナウンス無し
'                        #define K_OK_CHAKKA_COMMAND    215 // 解錠（着荷コマンド受信） ※RS422コマンド返信（STX+荷物個数3桁＋ETX） //AZUMA 追加 (VER3109)
        Case 212
            strName = "室番号呼出開始(184:画像停止)"
        Case 213
            strName = "ApiDeletePict送信エラー"
        Case 214
            strName = "MAILBOX返信なし"
        Case 215
            strName = "解錠(着荷信号連続ONエラー) "
        Case 216
            strName = "解錠（着荷コマンド受信）"
       'AZUMA 追加 END (VER663)
       'AZUMA 追加 START (VER665)
        Case 217
            strName = "SIM7600 ボーレート115200→9600切替"
       'AZUMA 追加 END (VER665)
       'AZUMA 追加 START (VER666)
'                        #define K_OK_SELF_NEWRES_TD    217 // 電話番号セルフ登録 新規入居確認「はい」（%TD送信）
'                        #define K_SELF_NEWRES_NO       218 // 電話番号セルフ登録 新規入居確認「いいえ」
'                        #define K_SELF_NEWRES_NOANS    219 // 電話番号セルフ登録 新規入居確認 無応答（20秒）
'                        #define K_APP_BEFORECALL       220 // 通話前にアプリ解錠
'                        #define K_APP_OPEN             221 // アプリ解錠
'                        #define K_APP_ALREADY          222 // アプリ既に解錠
'                        #define K_APP_TIMEOUT          223 // アプリタイムアウト
'                        #define K_APP_ANOTHER          224 // アプリ室番号不一致
        Case 218
            strName = "セルフ登録 新規入居「はい」(%TD送信)"
        Case 219
            strName = "セルフ登録 新規入居「いいえ」"
        Case 220
            strName = "セルフ登録 新規入居 無応答"
        Case 221
            strName = "通話前にアプリ解錠"
        Case 222
            strName = "アプリ解錠"
        Case 223
            strName = "アプリ既に解錠"
        Case 224
            strName = "アプリタイムアウト"
        Case 225
            strName = "アプリ室番号不一致"
       'AZUMA 追加 END (VER666)
        End Select
        grdStatus.TextMatrix(Y, 1) = strName
        grdStatus.Row = Y
        grdStatus.CellBackColor = vbColorBlue '青色に設定
    Next
    'AZUMA 追加 END (VER659)
   
    '----文字色と背景色をテキストへ設定 ----
    
    'AZUMA 修正 START (VER607)
    'For Y = 0 To 54
    For Y = 0 To Row_Max
    'AZUMA 修正 END (VER607)
        grdStatus.Row = Y + 1
        grdStatus.Col = 2
        TEMP = grdStatus.CellBackColor
        grdStatus.Col = 1
        grdStatus.CellForeColor = TEMP
    Next
    
    
End Sub

Private Sub CMD_RET_Click()

    Open App.Path + "\" + "JACKIN.DAT" For Output As #1

    'AZUMA 修正 START (VER607)
    'For Y = 0 + 1 To 54 + 1 '各行のデーターを設定
    For Y = 1 To Row_Max + 1    '各行のデーターを設定
    'AZUMA 修正 END (VER607)

        temp1 = grdStatus.TextMatrix(Y, 1) 'テキストを設定
        grdStatus.Col = 2
        grdStatus.Row = Y
        temp2 = grdStatus.CellBackColor 'テキストの色を設定
        Print #1, temp1 + "," + Str(temp2)
  
    Next
    Close #1

    SETSTATUS.Visible = False '

End Sub

'*************************************************************
'*
'* 設定→状況表示 ﾒﾆｭｰ選択時
'*  OUT:grdStatus     IN:none
'*   grdStatusの文字と色を設定
'*   著者：KSC  作成：99.7.23   変更：
'*************************************************************
Private Sub Form_Load()

    '----グリッドを初期化 -----
    
    grdStatus.Cols = 3 '列を設定
    'AZUMA 修正 START (VER607)
    'grdStatus.Rows = 56 '行を設定
    grdStatus.Rows = Row_Max + 2 '行を設定
    'AZUMA 修正 END (VER607)
    
    grdStatus.ColWidth(0) = 500     '番号の項の長さ
    grdStatus.ColWidth(1) = 3500    '状況の項の長さ
    grdStatus.ColWidth(2) = 700     '文字色項の長さ
    
    
    grdStatus.TextMatrix(0, 0) = "ｺｰﾄﾞ" 'ユニットからのコード
    grdStatus.TextMatrix(0, 1) = "状況表示" 'コードに対する状況表示
    grdStatus.TextMatrix(0, 2) = "文字色" '文字色
    
    
    'AZUMA 修正 START (VER607)
    'For Y = 0 To 54 ' 番号を設定
    For Y = 0 To Row_Max ' 番号を設定
    'AZUMA 修正 END (VER607)
        grdStatus.TextMatrix(Y + 1, 0) = (Y) 'コード番号設定
    Next
    
    '-----------------

    CMD_INIT_Click 'グリッドに初期値を設定
    
    '---------- ファイルからデーターを読み込む ---------
    On Error GoTo SetStatusFileloadError 'エラー時は初期値を読み込んで終了
    
    Open App.Path + "\" + "JACKIN.DAT" For Input As #1
    
    'AZUMA 修正 START (VER607)
    'For Y = 0 + 1 To 54 + 1 '各行のデーターを設定
    For Y = 1 To Row_Max + 1 '各行のデーターを設定
    'AZUMA 修正 END (VER607)

        Input #1, temp1, temp2
        grdStatus.TextMatrix(Y, 1) = temp1 'テキストを設定
        grdStatus.Row = Y
        grdStatus.Col = 1
        grdStatus.CellForeColor = Val(temp2)    'テキストの色を設定
        grdStatus.Col = 2
        grdStatus.CellBackColor = Val(temp2)    '背景色の色を設定
    
    Next
    Close #1
    GoTo SetStatusFileloadEnd
    
    
SetStatusFileloadError:
    Close #1
    CMD_INIT_Click 'グリッドに初期値を設定
    
SetStatusFileloadEnd:

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    CMD_RET_Click  'データーセーブを実行

End Sub

Private Sub Form_Resize()

'----- フォームのRESIZEにあわせてグリッドのサイズも変更する-----

    If ScaleWidth > 200 Then
        grdStatus.Width = ScaleWidth - 200
    Else
        grdStatus.Width = 0
    End If
    
'---------
    If Height > 1500 Then
        grdStatus.Height = Height - 1550
    Else
        grdStatus.Height = 0
    End If


End Sub

Private Sub grdStatus_Click()

'*************************************************************
'*
'*
'*  ACTION:状況表示の設定および文字色の設定
'*
'*   OUT:STATUSmouse_col,STATUSmouse_row    IN:none
'*   著者：KSC  作成：99.7.8   変更：
'*************************************************************



If STATUSmouse_col = 1 Then
    grdStatus.Row = STATUSmouse_row

        On Error GoTo ErrHandler
    TEMP = InputBox("状況メッセージを入力してください", "", grdStatus.Text)
    If TEMP <> "" Then
        grdStatus.Text = TEMP
 '   Else                                                   99.9.1
 '       MsgBox ("何らかのメッセージを入力してください")        99.9.1
    End If
Else

    If STATUSmouse_col = 2 Then

        ' CancelError に真 (True) を設定します。
        CommonDialog1.CancelError = True
        On Error GoTo ErrHandler
        ' Flags プロパティを設定します。
        CommonDialog1.Flags = cdlCCRGBInit
        ' [色の設定] ダイアログ ボックスを表示します。
        CommonDialog1.ShowColor
        ' グリッドの背景色を選択された色にします。
        grdStatus.CellBackColor = CommonDialog1.Color '文字色をｾｯﾄ
        grdStatus.Col = 1
        grdStatus.CellForeColor = CommonDialog1.Color '文字の色をｾｯﾄ

    End If

End If


ErrHandler:
' ユーザーが [キャンセル] ボタンをクリックしました。


End Sub
