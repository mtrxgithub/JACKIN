VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form MAIN 
   Caption         =   "JACKIN カードリスト"
   ClientHeight    =   7620
   ClientLeft      =   3120
   ClientTop       =   2820
   ClientWidth     =   12135
   Icon            =   "FLEXMAIN.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'ｿｰｽ
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   PaletteMode     =   1  'Z ｵｰﾀﾞｰ
   ScaleHeight     =   7620
   ScaleWidth      =   12135
   StartUpPosition =   2  '画面の中央
   Begin VB.Timer TimerWait 
      Enabled         =   0   'False
      Interval        =   10
      Left            =   3480
      Top             =   5040
   End
   Begin VB.CommandButton Command_CARD 
      Caption         =   "編集"
      Height          =   735
      Left            =   3000
      Picture         =   "FLEXMAIN.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   6
      Top             =   120
      Width           =   975
   End
   Begin VB.CommandButton Command_LOAD 
      Caption         =   "開く"
      Height          =   735
      Left            =   120
      Picture         =   "FLEXMAIN.frx":BA2C
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   5
      Top             =   120
      Width           =   975
   End
   Begin VB.CommandButton Command_SAVE 
      Caption         =   "保存"
      Height          =   735
      Left            =   1200
      Picture         =   "FLEXMAIN.frx":BE6E
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   4
      Top             =   120
      Width           =   975
   End
   Begin VB.CommandButton Command_DOWNLOAD 
      Caption         =   "カード送信"
      Height          =   735
      Left            =   4080
      Picture         =   "FLEXMAIN.frx":C2B0
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   3
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton Command_TUKO 
      Caption         =   "履歴"
      DisabledPicture =   "FLEXMAIN.frx":C83A
      Height          =   735
      Left            =   6120
      Picture         =   "FLEXMAIN.frx":CB44
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   2
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton Command_TEL 
      Caption         =   "電話登録"
      Height          =   735
      Left            =   7320
      Picture         =   "FLEXMAIN.frx":2401E
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
   Begin VB.Timer tmrSETCARD 
      Interval        =   500
      Left            =   2880
      Top             =   5040
   End
   Begin VB.Timer tmrVALIDDATE 
      Enabled         =   0   'False
      Interval        =   2000
      Left            =   2280
      Top             =   5040
   End
   Begin MSFlexGridLib.MSFlexGrid grdCard 
      Height          =   3135
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   7455
      _ExtentX        =   13150
      _ExtentY        =   5530
      _Version        =   393216
      Rows            =   3040
      Cols            =   28
      BackColorFixed  =   16761024
      WordWrap        =   -1  'True
      SelectionMode   =   1
      AllowUserResizing=   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Timer tmrMAIN 
      Interval        =   10
      Left            =   1680
      Top             =   5040
   End
   Begin MSCommLib.MSComm MSComm 
      Left            =   720
      Top             =   4800
      _ExtentX        =   688
      _ExtentY        =   688
      _Version        =   393216
      DTREnable       =   -1  'True
      InBufferSize    =   25000
      RTSEnable       =   -1  'True
      InputMode       =   1
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   120
      Top             =   4920
      _ExtentX        =   688
      _ExtentY        =   688
      _Version        =   393216
   End
   Begin VB.Label lblSpeed 
      Alignment       =   2  '中央揃え
      BackColor       =   &H000000FF&
      BorderStyle     =   1  '実線
      Caption         =   $"FLEXMAIN.frx":38B38
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   11.25
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   8520
      TabIndex        =   7
      Top             =   240
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.Menu ファイル 
      Caption         =   "ﾌｧｲﾙ(&F)"
      WindowList      =   -1  'True
      Begin VB.Menu mnuOpen 
         Caption         =   "開く(&O)"
      End
      Begin VB.Menu mnuSave 
         Caption         =   "保存(&S)"
      End
      Begin VB.Menu mnuPrint 
         Caption         =   "印刷(&P)"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuMainend 
         Caption         =   "終了(&E)"
      End
   End
   Begin VB.Menu mnuTEL 
      Caption         =   "電話登録(&T)"
      Visible         =   0   'False
   End
   Begin VB.Menu EDIT 
      Caption         =   "編集(&E)"
      Begin VB.Menu mnuSetcard 
         Caption         =   "カード(&C)"
      End
      Begin VB.Menu mnuSetterm 
         Caption         =   "項目(&T)"
      End
      Begin VB.Menu mnuSearchfirst 
         Caption         =   "検索(&Ctrl+F)"
      End
      Begin VB.Menu mnuSearch 
         Caption         =   "再検索(&F3)"
      End
   End
   Begin VB.Menu TERMINALCOM 
      Caption         =   "通行(&C)"
      Begin VB.Menu mnuDownload 
         Caption         =   "履歴(&R)"
      End
      Begin VB.Menu mnuRealtime 
         Caption         =   "ﾘｱﾙﾀｲﾑ表示(&S)"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuABSENT 
         Caption         =   "出退社表示(&A)"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
      Begin VB.Menu mnuROOM 
         Caption         =   "在室表示(&R)"
         Enabled         =   0   'False
         Visible         =   0   'False
      End
   End
   Begin VB.Menu SETTING 
      Caption         =   "設定(&S)"
      Begin VB.Menu mnuSettag2 
         Caption         =   "カード送信(&T)"
      End
      Begin VB.Menu mnuSetcom 
         Caption         =   "通信ポート(&C)"
      End
      Begin VB.Menu mnuSetunit 
         Caption         =   "ユニット(&U)"
      End
      Begin VB.Menu mnuSetunitname 
         Caption         =   "ユニット名"
      End
      Begin VB.Menu mnuDiallist 
         Caption         =   "ダイアルリスト"
      End
      Begin VB.Menu mnuSetstatus 
         Caption         =   "状況表示"
      End
      Begin VB.Menu OPTIONLINE 
         Caption         =   "-"
      End
      Begin VB.Menu mnuOption 
         Caption         =   "オプション"
      End
   End
   Begin VB.Menu mnuRemoteset 
      Caption         =   "ﾘﾓｰﾄ(&R)"
   End
   Begin VB.Menu mnuVersion 
      Caption         =   "ﾊﾞｰｼﾞｮﾝ"
   End
End
Attribute VB_Name = "MAIN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'AZUMA 追加 START (VER624)
Private Sub Command_CARD_Click()
    
    mnuSetcard_Click
    
End Sub
'AZUMA 追加 END (VER624)

'AZUMA 追加 START (VER624)
Private Sub Command_DOWNLOAD_Click()

    mnuSettag2_Click

End Sub
'AZUMA 追加 END (VER624)

'AZUMA 追加 START (VER624)
Private Sub Command_TUKO_Click()
    mnuDownload_Click
End Sub
'AZUMA 追加 END (VER624)

'AZUMA 追加 START (VER624)
Private Sub Command_TEL_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
    'AZUMA 追加 START (VER625)
    '列幅をGColWidthに設定
    Call SetGColWidth
    
    '電話ﾘｽﾄ画面の各列の幅をSET
    Call SetTelColWidth(TELNUM.grdTEL)
    'AZUMA 追加 END (VER625)
    
    TELNUM.Visible = False '一旦消す
    
    TELNUM.Visible = True '電話番号設定リストを表示する
    
End Sub
'AZUMA 追加 END (VER624)


'AZUMA 追加 START (VER625)
Private Sub SetGColWidth()
    
    '列幅をGColWidthに設定
    For X = GCroom To GCaccess16
        If grdCard.ColWidth(X) > 0 Then
            '幅が0以外は設定する※ユーザーモードの時に強制的に0にされている場合がある為
            GColWidth(X) = grdCard.ColWidth(X)
        End If
    Next
End Sub
'AZUMA 追加 END (VER625)


'AZUMA 追加 START (VER624)
Private Sub Command_LOAD_Click()
    mnuOpen_Click
End Sub
'AZUMA 追加 END (VER624)

'AZUMA 追加 START (VER624)
Private Sub Command_SAVE_Click()
    mnuSave_Click
End Sub
'AZUMA 追加 END (VER624)

'AZUMA 削除 START (VER607)
'Private Sub COMMAND_Click()
'
'    FORMCOMMAND.Visible = True
'
'
'
'End Sub
'AZUMA 削除 END (VER607)

Private Sub grdCard_KeyPress(KeyAscii As Integer)

    pubKEYASCII = KeyAscii  'スピードカード設定を終了するため

End Sub

Private Sub mnuABSENT_Click()
'*************************************************************
'*
'*      出退社表示ルーチン
'*  ACTION:出退社表示
'*
'*   OUT:none    IN:commevent
'*   著者：KSC  作成：2001.12.1   変更：
'*************************************************************

    ABSENT.Visible = True

End Sub

'AZUMA 削除 START (VER607)
'Private Sub mnuNEW_Click()
'
'    TEMP = SOPTION.Check1.Value '自動読み込みの値を一旦保持する
'
'    Form_Load  '初期値をセットする
'
'    SOPTION.Check1.Value = TEMP '自動読み込みの値を一旦保持する
'
'End Sub
'AZUMA 削除 END (VER607)

Private Sub mnuROOM_Click()
'*************************************************************
'*
'*      在室表示ルーチン
'*  ACTION:在室表示
'*
'*   OUT:none    IN:commevent
'*   著者：KSC  作成：2001.12.1   変更：
'*************************************************************

    ROOM.Visible = True

End Sub

'*************************************************************
'*
'*      通信ポート割り込みルーチン
'*  ACTION:通信エラーをクリア
'*
'*   OUT:none    IN:commevent
'*   著者：KSC  作成：99.9.16   変更：
'*************************************************************

Private Sub mscomm_oncomm()

    If MSComm.CommEvent > 1000 Then
    
     '   MsgBox ("通信エラー" + Str(main.MSComm.CommEvent))
    End If

End Sub
 

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)

    mnuMainend_Click
    
    If F_MAINENDCANCEL = 1 Then '終了をキャンセルの場合
    
        Cancel = True
    End If


End Sub

'*************************************************************
'*
'* 設定→ﾀﾞｲｱﾙﾘｽﾄ ﾒﾆｭｰ選択時
'*
'*  OUT:DIALLIST.DAT ファイル出力    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuDiallist_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
    DIALUP.Show vbModal

End Sub

'*************************************************************
'*
'* 通行→ﾘｱﾙﾀｲﾑ表示 ﾒﾆｭｰ選択時
'*
'*  OUT:ﾘｱﾙﾀｲﾑ表示ｳｲﾝﾄﾞｳを表示 ファイル出力    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuRealtime_Click()

    REALTIME.Visible = True

End Sub


'*************************************************************
'*
'* メインウインドウアクテイブ時
'*
'*  OUT:none    IN:カード設定ファイル
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub Form_Activate()

    'grdCard.ColAlignment(8) = 2 'すべて中央揃え

    'AZUMA 削除 START (VER625)
    ''AZUMA 追加 START (VER624)
    'If pubAcType = 0 Then
    '    'ユーザーモード（機能制限あり）の時は電話番号関連の項目を非表示にする
    '    grdCard.ColWidth(3) = 0      '電話番号の幅
    '    grdCard.ColWidth(4) = 0      'ﾌｧﾐﾘｰ表示の幅
    '    grdCard.ColWidth(6) = 0      '呼出番号の幅
    '    grdCard.ColWidth(7) = 0      '電話ﾘｽﾄの幅
    '    For X = 12 To 12 + 15   'アクセス可能ドア表示列の幅の設定
    '        grdCard.ColWidth(X) = 0
    '    Next
    'Else
    '    '管理者モード（機能制限なし）
    '    grdCard.ColWidth(3) = 1200      '電話番号の幅
    '    grdCard.ColWidth(4) = 2000      'ﾌｧﾐﾘｰ表示の幅
    '    grdCard.ColWidth(6) = 1000      '呼出番号の幅
    '    grdCard.ColWidth(7) = 1000      '電話ﾘｽﾄの幅
    '    For X = 12 To 12 + 15   'アクセス可能ドア表示列の幅の設定
    '        grdCard.ColWidth(X) = 400
    '    Next
    'End If
    'grdCard.ColWidth(0) = 500       '番号列の幅
    'grdCard.ColWidth(1) = 700       '室番号の幅
    'grdCard.ColWidth(2) = 1000      '氏名の幅
    'grdCard.ColWidth(5) = 800       '備考の幅
    'grdCard.ColWidth(8) = 1200      'ｶｰﾄﾞ固有番号の幅
    'grdCard.ColWidth(9) = 1000      '暗証番号の幅
    'grdCard.ColWidth(10) = 0        '写真の幅   ※非表示に変更
    'grdCard.ColWidth(11) = 1000     'ｶｰﾄﾞ種類の幅
    ''AZUMA 追加 END (VER624)
    'AZUMA 削除 END (VER625)
    
    grdCard.Col = 0   '項目を再表示
    grdCard.Row = 0
    For X = 1 To 10
        grdCard.Col = X
        grdCard.Text = DTgrdCARD(X, Y)
    Next
    
    '---------------- mainのウインドウにファイル名を追加する--------------
    '---------------- mainのウインドウにファイル名を追加する--------------
    'AZUMA 修正 START (VER607)
    'MAIN.Caption = "JackIn2010 " + pubDestination + pubCARDFilename 'ファイル名を表示
    'AZUMA 修正 START (VER624)
    'MAIN.Caption = "JackIn2013 " + pubDestination + pubCARDFilename 'ファイル名を表示
    'MAIN.Caption = "JackIn2013 カードリスト " + pubDestination + pubCARDFilename 'ファイル名を表示     'VER658 削除
    MAIN.Caption = "カードリスト " + pubDestination + pubCARDFilename 'ファイル名を表示      　　'VER658 追加
    'AZUMA 修正 END (VER624)
    'AZUMA 修正 END (VER607)
    TELNUM.Caption = "電話リスト " + pubDestination + pubCARDFilename 'ファイル名を表示

    MAIN.tmrMAIN.Enabled = True

End Sub


'*************************************************************
'*
'* Ctrl＋F 押下時
'*
'*  ACTION: 検索を行なう OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
 
    '---- Ctrl+Fを押したとき -----------

    If Shift = vbCtrlMask And (KeyCode = Asc("F") Or KeyCode = Asc("f")) Then
       TEXTSEARCHFIRST '文字を設定して検索するとき
       KeyCode = 0
    End If
    
    '---- F3 を押したとき -----------
    If KeyCode = vbKeyF3 Then
        TEXTSEARCH '前回検索した文字を再検索
        KeyCode = 0
    End If
    
End Sub

'*************************************************************
'*
'*      ACTION: 検索文字列を入力する
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub TEXTSEARCHFIRST()

    MAINSEARCHTEXT = InputBox("検索文字列を入力してください")
    TEXTSEARCH


End Sub


'*************************************************************
'*
'*      ACTION: 検索文字列を検索しアクテイブにする
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub TEXTSEARCH()
   
    If MAINSEARCHTEXT <> "" Then
        If MAIN.grdCard.RowSel <> 0 Then
                                        '現在のカソールが０でない場合
            MAINSEARCHY = MAIN.grdCard.RowSel '最初のY値を覚えておく=MAINSEARCHY
            MAINSEARCHX = MAIN.grdCard.ColSel '最初のX値を覚えておく=MAINSEARCHX

        Else
            MAINSEARCHY = 1 '１に強制的に変更
            'AZUMA 修正 START (VER624)
            'MAINSEARCHX = 0 '0に強制的に変更 （ルーチン上で+1され x=1､y=1から検索される)
            MAINSEARCHX = 1 '0に強制的に変更 （ルーチン上で+1され x=1､y=1から検索される)
            'AZUMA 修正 END (VER624)
        End If



        IY = MAINSEARCHY
        Screen.MousePointer = vbHourglass 'マウスに砂時計を表示

        IXSTART = (MAINSEARCHX + 1)
        If IXSTART = MAIN.grdCard.Cols Then
            IXSTART = 1
            IY = IY + 1
            If IY = MAIN.grdCard.Rows Then
                IY = 1
            End If

        End If
        Do
            dummy = DoEvents() '割り込みルーチンを処理
            For IX = IXSTART To (grdCard.Cols - 1)
                TEMP = Val(InStr(1, grdCard.TextMatrix(IY, IX), MAINSEARCHTEXT))
                If TEMP <> 0 Then  '見つかった場合
                    ' 停止したところが最初と同じだった場合
                    'AZUMA 削除 START (VER624)
'                    If IX = MAINSEARCHX And IY = MAINSEARCHY Then
'                        MsgBox ("検索が終了しました")
'                        GoTo L_TEXTSERCHEND
'                    Else
                    'AZUMA 削除 END (VER624)
                        grdCard.Col = IX
                        If IX = grdCard.Cols - 1 Then
                            grdCard.ColSel = IX
                        Else
                            grdCard.ColSel = IX + 1
                        End If

                        grdCard.Row = IY - 1
                        grdCard.RowSel = IY


                        If grdCard.ColIsVisible(IX) = False Then
                            grdCard.LeftCol = IX
                        End If

                        If grdCard.RowIsVisible(IY) = False Then
                            grdCard.TopRow = IY
                        End If

                        Exit Do '*** 一致による検出終了
                    'AZUMA 削除 START (VER624)
                    'End If
                    'AZUMA 削除 END (VER624)
                End If

                ' 最初と同じところに至った場合
                If IX = MAINSEARCHX And IY = MAINSEARCHY Then
                    MsgBox ("検索が終了しました")
                    GoTo L_TEXTSERCHEND
                End If

            Next IX

            IXSTART = 1

            If IY = grdCard.Rows - 1 Then
                IY = 1
            Else
                IY = IY + 1
            End If

        Loop While Not (IY = MAINSEARCHY And IX = MAINSEARCHX)

    End If
L_TEXTSERCHEND:
    Screen.MousePointer = vbDefault
End Sub

'*************************************************************
'*
'*      プログラムを立ち上げたとき
'*  ACTIONT:初期化実施
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Load()

    usrWAIT10MS (1)

    'AZUMA 追加 START (VER625)
    'デバッグモードか確認する(デバッグモードはpubDEBUGにvbYesを設定)
    Call ChkDebugMode
    'AZUMA 追加 END (VER625)
    ' pubDEBUG = MsgBox("デバッグ中ですか？", vbYesNo)
    'AZUMA 削除 START (VER624)
    'pubDEBUG = vbYes
    'AZUMA 削除 END (VER624)
    pubcmdline = Command() '起動時の引数を読み込む

    usrSET_CONSTANT    '定数をセットする
    'AZUMA 修正 START (VER604)
    'For X = 1 To 10
    'DTgrdCARD(X, 0) = "項目" + Str(X) '項目名の設定
    'Next
    'DTgrdCARD(1, 0) = "室番号"   '室番号の設定
    'DTgrdCARD(2, 0) = "氏名"   '氏名の設定
    'DTgrdCARD(3, 0) = "電話番号"   '電話番号の設定
    'DTgrdCARD(6, 0) = "呼出番号"   '呼出番号の設定
    '
    'DTgrdCARD(8, 0) = "固有番号"   '目次の設定
    DTgrdCARD(1, 0) = "室番号"      '室番号の設定
    DTgrdCARD(2, 0) = "氏名"        '氏名の設定
    DTgrdCARD(3, 0) = "電話番号"    '電話番号の設定
    DTgrdCARD(4, 0) = "ﾌｧﾐﾘｰ表示"   'ﾌｧﾐﾘｰ表示の設定
    DTgrdCARD(5, 0) = "備考"        '備考の設定
    DTgrdCARD(6, 0) = "呼出番号"    '呼出番号の設定
    DTgrdCARD(7, 0) = "電話ﾘｽﾄ"     '電話ﾘｽﾄの設定
    DTgrdCARD(8, 0) = "ｶｰﾄﾞ固有番号" 'ｶｰﾄﾞ固有番号の設定
    'AZUMA 修正 START (VER637)
    'DTgrdCARD(9, 0) = "暗証番号"    '暗証番号の設定
    'AZUMA 修正 START (VER638)
    'DTgrdCARD(9, 0) = "メモリ番号"   'メモリ番号の設定  ※暗証番号は使用していない為変更（ﾊﾟｽﾜｰﾄﾞ解錠時の暗証番号はｶｰﾄﾞ固有番号に表示される）
    DTgrdCARD(9, 0) = "暗証番号"   '暗証番号の設定  ※カード編集用に戻す
    'AZUMA 修正 END (VER638)
    'AZUMA 修正 END (VER637)
    DTgrdCARD(10, 0) = "写真"       '写真の設定
    'AZUMA 修正 END (VER604)
    DTgrdCARD(11, 0) = "ｶｰﾄﾞ種類"
    
    For X = 12 + 0 To 12 + 15
        DTgrdCARD(X, 0) = Str(X - 11)
    Next
    'AZUMA 修正 START (VER604)
'    grdCard.ColWidth(0) = 600 ' 番号列の幅
'    grdCard.ColWidth(1) = 800 ' 室番号の幅
'    For X = 2 To 11      '列の幅の設定
'        grdCard.ColWidth(X) = 800
'    Next
'    For X = 12 To 12 + 15   'アクセス可能ドア表示列の幅の設定
'        grdCard.ColWidth(X) = 300
'    Next
    'AZUMA 削除 START (VER624)
'    grdCard.ColWidth(0) = 500       '番号列の幅
'    grdCard.ColWidth(1) = 700       '室番号の幅
'    grdCard.ColWidth(2) = 1000      '氏名の幅
'    grdCard.ColWidth(3) = 1200      '電話番号の幅
'    grdCard.ColWidth(4) = 2000      'ﾌｧﾐﾘｰ表示の幅
'    grdCard.ColWidth(5) = 800       '備考の幅
'    grdCard.ColWidth(6) = 1000      '呼出番号の幅
'    grdCard.ColWidth(7) = 1000      '電話ﾘｽﾄの幅
'    grdCard.ColWidth(8) = 1200      'ｶｰﾄﾞ固有番号の幅
'    grdCard.ColWidth(9) = 1000      '暗証番号の幅
'    grdCard.ColWidth(10) = 1000     '写真の幅
'    grdCard.ColWidth(11) = 1000     'ｶｰﾄﾞ種類の幅
'    For X = 12 To 12 + 15   'アクセス可能ドア表示列の幅の設定
'        grdCard.ColWidth(X) = 400
'    Next
    'AZUMA 修正 END (VER604)
    'AZUMA 削除 END (VER624)
    
    'AZUMA 追加 START (VER625)
    'GColWidthに列幅の初期値を設定
    GColWidth(GCno) = 500        'No
    GColWidth(GCroom) = 700      '室番号
    GColWidth(GCname) = 1000     '氏名
    GColWidth(GCtel) = 1200      '電話番号
    GColWidth(GCfamily) = 2000    'ﾌｧﾐﾘｰ表示
    GColWidth(GCbikou) = 1200    '備考
    GColWidth(GCcallno) = 1000   '呼出番号
    GColWidth(GCtellist) = 1000  '電話ﾘｽﾄ
    GColWidth(GCcardno) = 1500   'ｶｰﾄﾞ固有番号
    GColWidth(GCpassword) = 1000 'メモリ番号←暗証番号  VER637から変更（暗証番号は使用していない為）
    GColWidth(GCphoto) = 0       '写真  ※非表示に変更
    GColWidth(GCcardtype) = 1000 'ｶｰﾄﾞ種類
    For X = GCaccess1 To GCaccess16
        GColWidth(X) = 400      'アクセス可能ドア表示
    Next
    'AZUMA 追加 END (VER625)
    
    grdCard.Col = 0       '列の名前の表示
    grdCard.Row = 0
    For X = 1 To 27
        grdCard.Col = X
        grdCard.Text = DTgrdCARD(X, Y)
    Next
    
    'AZUMA 修正 START (VER638)
    'For Y = 1 To 2000   ' 行番号の設定
    For Y = 1 To K_CARDMAXNUM   ' 行番号の設定
    'AZUMA 修正 END (VER638)
        DTgrdCARD(0, Y) = Y
    Next
    
    'AZUMA 修正 START (VER638)
    'For Y = 1 To 2000
    For Y = 1 To K_CARDMAXNUM
    'AZUMA 修正 END (VER638)
        grdCard.TextMatrix(Y, 0) = DTgrdCARD(0, Y)
    Next
    
    '--------- 見出し画面を表示 -----------------------

    MIDASHI.Visible = True
        
    '----------- 設定ファイルを読み取る ---------------
    pubCARDMaxY = 0 '読み込みカード数を０にセット
        
    ConfigVersion$ = GetSetting("JACKIN", "Startup", "Version")
        
    If ConfigVersion$ <> "4.0.0" Then ' 条件データーが見つからないとき
        response = MsgBox("条件ファイルが見つかりません。デフォルトに戻します。", vbExclamation)

L_loadini:
        
        SAVECFGINI      'デフォルト初期ファイルを書き込む
            
    End If
    If pubDEBUG = vbYes Then
        On Error GoTo 0
    Else
        On Error GoTo 0 'L_loadini
    End If
            
    usrWAIT10MS (100)
        
    COMSELECT.Show vbModal
    dum$ = GetSetting("JACKIN", "Startup", "Savetime")   '設定時刻を読み込み(空よみ）
       
    If pubCOMSELECT = "MODEM" Then
        dum$ = GetSetting("JACKIN", "Startup", "ComModemNo")  'MODEM通信ポート番号を読み込み
        pubWaitModem = 100

    'AZUMA 修正 START (VER604)
    'Else
    ElseIf pubCOMSELECT = "LOCAL" Then
    'AZUMA 修正 END (VER604)
        dum$ = GetSetting("JACKIN", "Startup", "ComLocalNo")  'LOCAL通信ポート番号を読み込み
        pubWaitModem = 0
    'AZUMA 削除 START (VER638)
'    'AZUMA 追加 START (VER612)
'    ElseIf pubCOMSELECT = "PIAFS" Then
'        dum$ = GetSetting("JACKIN", "Startup", "ComPiafsNo")  'PIAFS通信ポート番号を読み込み
'        pubWaitModem = 100
'    'AZUMA 追加 END (VER612)
    'AZUMA 削除 END (VER638)
    'AZUMA 追加 START (VER620)
    ElseIf pubCOMSELECT = "VPN" Then
        dum$ = GetSetting("JACKIN", "Startup", "ComVpnNo")    'VPN通信ポート番号を読み込み
        'AZUMA 修正 START (VER645)
        'pubWaitModem = 0
        pubWaitModem = 300
       'AZUMA 修正 END (VER645)
    'AZUMA 追加 END (VER620)
    Else
        response = MsgBox("接続先が選択されませんでした", vbExclamation)
        GoTo L_load_option
    'AZUMA 追加 END (VER604)
    End If
         
    '----- 通信ポート番号のﾁｪｯｸ ------
    'AZUMA 修正 START (VER604)
    'If (Val(dum$) >= 1) And (Val(dum$) <= 4) Then
    '    response = MsgBox("通信ポートの番号が異常です", vbExclamation)
    '    GoTo L_loadini  ' 1以上4以下でないとき初期化
    If (Val(dum$) < 1) And (Val(dum$) > 9) Then
        response = MsgBox("通信ポートの番号が異常です", vbExclamation)
        GoTo L_load_option
    'AZUMA 修正 END (VER604)
    End If
    
    If MAIN.MSComm.PortOpen = False Then
        MAIN.MSComm.CommPort = Val(dum$) '通信ポート番号を設定
    End If
    pubDestination = "COM" + Right(dum$, 1) + ": "
    
    'AZUMA 追加 START (VER604)
L_load_option:
    'AZUMA 追加 END (VER604)
    
    'AZUMA 修正 START (VER665)
    'dum$ = GetSetting("JACKIN", "Startup", "CommportBaud")   '通信ボーレートを読み込み
    '接続先ごとのボーレートを読み込む　※未設定の時は9600
    dum$ = "9600"
    If GetBaudKeyName() <> "" Then
        dum$ = GetSetting("JACKIN", "Startup", GetBaudKeyName(), "9600")   '通信ボーレートを読み込み
    End If
    If Trim(dum$) = "" Then
        dum$ = "9600"
    End If
    'AZUMA 修正 END (VER665)
 
    '----- 通信ﾎﾞｰﾚｰﾄのﾁｪｯｸ ------
       
    'AZUMA 修正 START (VER644)
    'If dum$ = " 1200" Or dum$ = " 2400" Or dum$ = " 4800" Or dum$ = " 9600" Then
    dum$ = Trim(dum$)
    'AZUMA 修正 START (VER646)
    'If dum$ = "1200" Or dum$ = "2400" Or dum$ = "4800" Or dum$ = "9600" Or dum$ = "115200" Then
    If dum$ = "1200" Or dum$ = "2400" Or dum$ = "4800" Or dum$ = "9600" Or dum$ = "38400" Or dum$ = "115200" Then
    'AZUMA 修正 END (VER646)
    'AZUMA 修正 END (VER644)
    
    Else
        response = MsgBox("通信ボーレートが異常です。デフォルトに戻します", vbExclamation)

        GoTo L_loadini '一致しない場合初期化
    End If
    
    MAIN.MSComm.Settings = Val(dum$) '通信ボーレートを設定
    
    'AZUMA 修正 START (VER614)
    'If MAIN.MSComm.PortOpen = True Then
    '    MAIN.MSComm.PortOpen = False
    '    MsgBox ("指定された通信ポートは既に別のソフトで使われています")
    'Else
    '    On Error Resume Next '通信ポートを開けなかったときはメッセージを表示
    '    MAIN.MSComm.PortOpen = True
    '    If Err Then
    '        MsgBox Error$ + "通信ポートを他のソフトが使用しているか、指定されたポートは存在しません。" _
    '         + vbcr + vblf + "他のソフトを終了するかポートを変更して再起動してください", 48 '"通信ポートは既に開かれています"を表示
    '        ' SETCOM.Show vbModal
    '        GoTo L_load_mainend
    '        'End               'ﾌﾟﾛｸﾞﾗﾑを強制終了させる
    '    End If
    'End If
    If pubCOMSELECT <> "" Then
        '接続先が選択された時にチェック
        If MAIN.MSComm.PortOpen = True Then
            MAIN.MSComm.PortOpen = False
            pubCOMSELECT = ""
            MsgBox ("指定された通信ポートは既に別のソフトで使われています")
        Else
            On Error Resume Next '通信ポートを開けなかったときはメッセージを表示
            MAIN.MSComm.PortOpen = True
            If Err Then
                MsgBox Error$ + "通信ポートを他のソフトが使用しているか、指定されたポートは存在しません。" _
                 + vbcr + vblf + "他のソフトを終了するかポートを変更して再起動してください", 48 '"通信ポートは既に開かれています"を表示
                pubCOMSELECT = ""
            End If
        End If
    End If
    'AZUMA 修正 END (VER614)
        
    '----- 読み取りユニットの設定 ------
       
    '  On Error GoTo L_loadini 'エラー時は再設定を行なう
        
    dum$ = GetSetting("JACKIN", "Startup", "CardSetUnit") '読み取りユニットID読み込み
    TEMP = Val(dum$)
    
    If TEMP > 0 And TEMP <= 16 Then
        pubCardSetUNIT = TEMP
    Else
        response = MsgBox("読み取りユニット番号が異常です", vbExclamation + vbOKOnly)
        pubCardSetUNIT = 1 '2008.9.3
    End If
                
    '----- 立ち上げ時にｶｰﾄﾞﾌｧｲﾙを自動で読み込むチェック設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Check1")  '立ち上げ時にｶｰﾄﾞﾌｧｲﾙを自動で読み込むチェック
    If Val(dum$) = 0 Or Val(dum$) = 1 Then
        SOPTION.Check1.Value = Val(dum$)
    End If
    '----- ｶｰﾄﾞﾌｧｲﾙ変更時セーブするデイレクトリ設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Check8", "0") 'ｶｰﾄﾞﾌｧｲﾙ変更時セーブするかどうか
    SOPTION.Check8.Value = Val(dum$)
    '----- 10カード設定読み込み ------
    'AZUMA 修正 START (VER624)
    'dum$ = GetSetting("JACKIN", "SOPTION", "Check9", "1") 'スピードカード設定読み込み
    dum$ = GetSetting("JACKIN", "SOPTION", "Check9", "0") 'スピードカード設定読み込み
    'AZUMA 修正 END (VER624)
    SOPTION.Check9.Value = Val(dum$)
    'AZUMA 削除 START (VER605)
'    If SOPTION.Check9.Value = 1 Then ' スピードカード設定モードでは不要な列は列幅０にする
'
'          '列の幅の設定
'        grdCard.ColWidth(3) = 100     ' 電話番号の列
'        grdCard.ColWidth(4) = 100     ' 項目４の列
'        grdCard.ColWidth(5) = 100     ' 項目５の列
'        grdCard.ColWidth(6) = 100     ' 項目６の列
'        grdCard.ColWidth(7) = 100     ' 項目７の列
'        grdCard.ColWidth(9) = 100     ' 項目９の列
'        grdCard.ColWidth(10) = 100     ' 項目10の列
'        grdCard.ColWidth(11) = 100     ' 項目11の列
'
'        grdCard.ColWidth(8) = 1000
'
'        For X = 12 To 12 + 15   'アクセス可能ドア表示列の幅の設定
'            grdCard.ColWidth(X) = 100
'        Next
'    End If
    'AZUMA 削除 END (VER605)
    '----- 立ち上げ時に読み込むｶｰﾄﾞﾌｧｲﾙ設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Text1") '立ち上げ時に読み込むｶｰﾄﾞﾌｧｲﾙ
    SOPTION.Text1 = dum$

    '----- ｶｰﾄﾞﾌｧｲﾙ変更時セーブするデイレクトリ設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Text8", App.Path + "\backup") 'ｶｰﾄﾞﾌｧｲﾙ変更時セーブするデイレクトリ設定
    If Dir(dum$, vbDirectory) = "" Then 'デイレクトリがないときは作る
        On Error Resume Next 'フォルダ作成エラー時は回避する　AZUMA 追加 (VER624)
        MkDir dum$
    End If
           
    SOPTION.Text8 = dum$
            
    '----- リアルタイム表示時の画像格納デイレクトリ設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Text2") 'リアルタイム表示時の画像格納デイレクトリ
    SOPTION.Text2 = dum$
    
    '----- 記憶アクセスレポートの収納ﾃﾞｲﾚｸﾄﾘ設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Text3") '記憶アクセスレポートの収納ﾃﾞｲﾚｸﾄﾘ
    SOPTION.Text3 = dum$
    
    '----- ﾘｱﾙﾀｲﾑアクセスレポートの収納ﾃﾞｲﾚｸﾄﾘ設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Text4") 'ﾘｱﾙﾀｲﾑアクセスレポートの収納ﾃﾞｲﾚｸﾄﾘ
    SOPTION.Text4 = dum$
    
    '----- ﾘｱﾙﾀｲﾑアクセスレポートを作るかどうかのチェック設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Check2") 'ﾘｱﾙﾀｲﾑアクセスレポートを作るかどうかのチェック
    SOPTION.Check2.Value = Val(dum$)
    
    '----- ﾘｱﾙﾀｲﾑアクセスで一定時間後に画像を消去するかどうかのチェック設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Check3") 'ﾘｱﾙﾀｲﾑアクセスで一定時間後に画像を消去するかどうかのチェック
    SOPTION.Check3.Value = Val(dum$)
    
    '----- 通行記録、月報ﾚﾎﾟｰﾄ作成時に月日と時刻を別桁にするかどうかのチェック設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Check4") '通行記録、月報ﾚﾎﾟｰﾄ作成時に月日と時刻を別桁にする
    SOPTION.Check4.Value = Val(dum$)
    
    '----- ﾘｱﾙﾀｲﾑアクセスで一定時間後に画像を消去する場合の時間設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Text5") 'ﾘｱﾙﾀｲﾑアクセスで一定時間後に画像を消去する場合の時間
    SOPTION.Text5.Text = dum$
    
    '----- ﾓﾃﾞﾑの初期化情報を読み込み------
    dum$ = GetSetting("JACKIN", "SOPTION", "Text7") 'ﾓﾃﾞﾑの初期化情報
    
    If Left$(dum$, 2) = "AT" Or Left$(dum$, 2) = "at" Then
    
    Else
        'AZUMA 修正 START (VER638)
        'dum$ = "ATE0%C0\N5\A0S0=1W0"
        dum$ = "ATQ0E0S0=10S30=60"
        'AZUMA 修正 END (VER638)
    End If
    
    SOPTION.Text7.Text = dum$
    
    '----- プログラム起動時他のウインドウを最初に表示するかどうかのチェック設定 ------
    SOPTION.Option1.Value = GetSetting("JACKIN", "SOPTION", "Option1", "1") '起動時通常表示のウインドウを最初に表示するかどうかのチェック
    
    SOPTION.Option2.Value = GetSetting("JACKIN", "SOPTION", "Option2", "0") '起動時リアルタイム表示のウインドウを最初に表示するかどうかのチェック
    
    SOPTION.Option3.Value = GetSetting("JACKIN", "SOPTION", "Option3", "0") '起動時出退社表示のウインドウを最初に表示するかどうかのチェック
    
    
    SOPTION.Option4.Value = GetSetting("JACKIN", "SOPTION", "Option4", "0") '起動時在室表示のウインドウを最初に表示するかどうかのチェック
            
    '--------- 印刷項目の設定　オプション　----------------
    
     For i = 0 To 26
         SOPTION.CheckItem(i).Value = Val(GetSetting("JACKIN", "SOPTION", "CheckItem" + Str(i), "1"))
     Next i
    
    '----- ｶｰﾄﾞ情報をユニットに設定時 個別設定モードを使用 チェック設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Check5") '１：個別設定モードを使用
    SOPTION.Check5.Value = Val(dum$)
    
    '----- 出退社表示においてアクセス時刻を表示するかどうか チェック設定 ------
    dum$ = GetSetting("JACKIN", "SOPTION", "Check6", "0") '１：アクセス時刻を表示するか？
    SOPTION.Check6.Value = Val(dum$)
    
    TempFlag$ = ""
    For i = 1 To 16                                                                  'ユニット名を読み込む
        pubUNITIDNAME$(i) = GetSetting("JACKIN", "UNITNAME", "UNITNAME" + Str(i))
        If pubUNITIDNAME$(i) <> "" Then
            TempFlag$ = "1"
        End If
    Next
    
    If TempFlag$ = "" Then
        response = MsgBox("ユニット名が見つかりません。デフォルトに戻します。", vbExclamation)
    
        GoTo L_loadini 'すべてのファイルネームが””なら初期化
    End If
    '------------------ 出退社表示の記憶---------------
    SOPTION.Text_ABSENTGRID_COLS.Text = GetSetting("JACKIN", "SOPTION", "Text_ABSENTGRID_COLS") '出退社表示表示列数を書き込む
    
    ABSENT.ABSENTGRID.Cols = Val(SOPTION.Text_ABSENTGRID_COLS.Text) ' 出退社表示システムの列数設定
    For i = 0 To (Val(SOPTION.Text_ABSENTGRID_COLS.Text) - 1)
        ABSENT.ABSENTGRID.ColWidth(i) = Val(GetSetting("JACKIN", "ABSENT", "ABSENTGRIDCOLWIDTH" + Str(i)))
        If ABSENT.ABSENTGRID.ColWidth(i) = 0 Then
            ABSENT.ABSENTGRID.ColWidth(i) = 3060
        End If
       
    Next
        
    '------------------ 出退社表示のフォント設定---------------
    
    ABSENT.ABSENTGRID.Font.Name = GetSetting("JACKIN", "SOPTION", "ABSENTGRIDFontName", "ＭＳ Ｐゴシック") '出退社表示フォント名を書き込む
    ABSENT.ABSENTGRID.Font.Size = GetSetting("JACKIN", "SOPTION", "ABSENTGRIDFontSize", "36") '出退社表示フォントサイズを書き込む
    ABSENT.ABSENTGRID.Font.Bold = GetSetting("JACKIN", "SOPTION", "ABSENTGRIDFontBold", "False") '出退社表示フォントボールドを書き込む
    ABSENT.ABSENTGRID.Font.Italic = GetSetting("JACKIN", "SOPTION", "ABSENTGRIDFontItalic", "False") '出退社表示フォントイタリックを書き込む
    ABSENT.ABSENTGRID.ForeColor = GetSetting("JACKIN", "SOPTION", "ABSENTGRIDForeColor", vbBlack) '出退社表示フォント文字色を書き込む


    '----- 出退社ユニットの記憶 -------
    For i = 0 To 15
        SOPTION.ABSENTUNITGRID.TextMatrix(i, 1) = GetSetting("JACKIN", "SOPTION", "ABSENTUNITGRID" + Str(i)) '"出社","退社","-" 設定
        SOPTION.ABSENTUNITGRID.Row = i
        SOPTION.ABSENTUNITGRID.Col = 1
         
        TEMP = Val(GetSetting("JACKIN", "SOPTION", "ABSENTUNITGRIDCOLOR" + Str(i)))
        If TEMP = 0 Then
            If SOPTION.ABSENTUNITGRID.TextMatrix(i, 1) = "出社" Then
                TEMP = vbGreen
            End If
         
            If SOPTION.ABSENTUNITGRID.TextMatrix(i, 1) = "退社" Then
                TEMP = vbRed
            End If
        End If
        SOPTION.ABSENTUNITGRID.CellBackColor = TEMP
        SOPTION.ABSENTUNITGRID.Col = 2
        SOPTION.ABSENTUNITGRID.CellBackColor = TEMP
    Next

    '------------------ 在室表示の記憶---------------
    '----　最大UNIT検出の記憶

    SOPTION.TextUNITMAX.Text = GetSetting("JACKIN", "SOPTION", "TextUNITMAX") 'UNITMAX

    '----　パスワードの記憶

    SOPTION.TextPASSWORD.Text = GetSetting("JACKIN", "SOPTION", "TextPASSWORD") 'Password
    SOPTION.TextPASSWORD2.Text = GetSetting("JACKIN", "SOPTION", "TextPASSWORD2") 'Password

    '----出退社表示の表の幅記憶 ------
    For i = 0 To ABSENT.ABSENTGRID.Cols - 1
        ABSENT.ABSENTGRID.ColWidth(i) = Val(GetSetting("JACKIN", "ABSENT", "ABSENTGRIDCOLWIDTH")) 'セルの幅
    Next

    '--------- 自動記録の記憶　-------
    SOPTION.CheckRECORDTIME.Value = Val(GetSetting("JACKIN", "SOPTION", "CHECKRECORDTIME")) '自動記録するかどうかのチェック
    SOPTION.TextPERIODMONTH.Text = GetSetting("JACKIN", "SOPTION", "PERIODMONTH") '月間レポートの区切り日
        
    'AZUMA 追加 START (VER620)
    '----　応答時間の記憶
    SOPTION.txtResponsetime.Text = Val(GetSetting("JACKIN", "SOPTION", "RESPONSETIME")) '応答時間
    'AZUMA 削除 START (VER654)
    'pubRESPONSETIME = Val(SOPTION.txtResponsetime.Text)
    'AZUMA 削除 END (VER654)
    'AZUMA 追加 END (VER620)
    'AZUMA 追加 START (VER624)
    '----　アカウント種類の記憶
    SOPTION.cmbAcType.ListIndex = Val(GetSetting("JACKIN", "SOPTION", "ACTYPE")) 'アカウント種類
    pubAcType = SOPTION.cmbAcType.ListIndex
    'アカウント種類の設定値により機能を制限する
    SetAcType
    'AZUMA 追加 END (VER624)
    
    '--------- 有効期限設定項目を設定　-------
    pubVALID_TERM = Val(GetSetting("JACKIN", "SOPTION", "VALIDTERM", 0))  '
    On Error GoTo 0

    If pubVALID_TERM = 0 Then
       mnuSettag2.Enabled = True '「カード登録ファイルを設定する」のメニューを有効にする
    Else
       mnuSettag2.Enabled = False '「カード登録ファイルを設定する」のメニューを無効にする
    End If
    

    '****************** AT コマンドでモデム検出 *********
    
    'AZUMA 修正 START (VER614)
    'MAIN.MSComm.Output = "ECHOOFF" + vbcr + vblf
    'usrWAIT10MS (10 + pubWaitModem)
    'pubRCVDATA = MAIN.MSComm.Input
    If pubCOMSELECT <> "" Then
        'ユニットと接続している時
        MAIN.MSComm.Output = "ECHOOFF" + vbcr + vblf
        usrWAIT10MS (10 + pubWaitModem)
        pubRCVDATA = MAIN.MSComm.Input
    End If
    'AZUMA 修正 END (VER614)
    

    'AZUMA 修正 START (VER612)
    'If pubCOMSELECT = "MODEM" Then
    'AZUMA 修正 START (VER638)
    'If pubCOMSELECT = "MODEM" Or pubCOMSELECT = "PIAFS" Then
    If pubCOMSELECT = "MODEM" Then
    'AZUMA 修正 END (VER638)
    'AZUMA 修正 START (VER612)
    
        '**MODEM使用時********************************
    
        MAIN.MSComm.Output = "ATZ" + vbcr + vblf
            
        usrWAIT10MS (5 + pubWaitModem)
    
        pubRCVDATA = MAIN.MSComm.Input
        '**********************************

        MAIN.MSComm.InputLen = 1 '長さ1で読み取り
        MAIN.MSComm.InBufferCount = 0
        dummy = DoEvents() '割り込みルーチンを処理
        'AZUMA 修正 START (VER616)
        'MAIN.MSComm.Output = "ATE0" + vbcr + vblf
        MAIN.MSComm.Output = "ATE0Q0" + vbcr + vblf
        'AZUMA 修正 END (VER616)
    
        RCVLEN = 0
        pubRCVCMD = 0

        usrWAIT10MS (200 + pubWaitModem)


        Dim b(5)
    
        MAIN.MSComm.InputLen = MAIN.MSComm.InBufferCount
            
        If MAIN.MSComm.InBufferCount >= 3 Then
            pubRCVDATA = MAIN.MSComm.Input
    
    
            BOUND = UBound(pubRCVDATA)
            ReDim Preserve pubRCVDATA(BOUND) As Byte
    
            For i = 0 To BOUND - 1
                If pubRCVDATA(i) = Asc("O") And pubRCVDATA(i + 1) = Asc("K") Then
                    DIALUP.Show vbModal
                    F_MODEM = vbYes  'モデム使用中YES
                    MAIN.MSComm.Handshaking = comRTS
                    GoTo L_load_main2
                Else
                    MAIN.MSComm.Handshaking = comNone
                    F_MODEM = vbNo  'モデム使用中NO
                End If
            Next
    
        End If
    

        If pubCOMSELECT = "MODEM" And F_MODEM <> vbYes Then
            response = MsgBox("モデムを検出できません", vbExclamation + vbOKOnly)
        End If
        
        'AZUMA 削除 START (VER638)
'        'AZUMA 修正 START (VER612)
'        'If pubCOMSELECT = "MODEM" Then
'        If pubCOMSELECT = "PIAFS" And F_MODEM <> vbYes Then
'            response = MsgBox("PHSモデムを検出できません", vbExclamation + vbOKOnly)
'        End If
'        'AZUMA 修正 START (VER612)
        'AZUMA 削除 END (VER638)

L_load_main2:
    
        Do While DIALUP.Visible = True
    
            dummy = DoEvents() '割り込みルーチンを処理
        Loop

    End If

    '******************** Revisionの受信 ****************
    f_nounit = 0

    'AZUMA 削除 START (VER652)
'    'AZUMA 修正 START (VER645)
'    'RECWAITTIME = 100 '1000mS 受信待ち 空読み用
'    If RECWAITTIME < 100 Then
'        RECWAITTIME = 100 '1000mS 受信待ち 空読み用
'    End If
'    'AZUMA 修正 END (VER645)
'
'    usrRECDATA
    'AZUMA 削除 END (VER652)

    If MAIN.MSComm.PortOpen = True Then ' ポートが開いているときのみ以下を実行

        '--------------FLEIXをONする-------------
        MAIN.MSComm.Output = "FLEXION" + vbcr + vblf

        'AZUMA 修正 START (VER645)
        'RECWAITTIME = 50 '500mS 受信待ち
        'AZUMA 修正 START (VER652)
'        If RECWAITTIME < 50 Then
'            RECWAITTIME = 50 '500mS 受信待ち
'        End If
'        'AZUMA 修正 END (VER645)
'        usrRECDATA
        '2秒待つ
        Wait10ms (200 + SOPTION.txtResponsetime.Text)
        'AZUMA 修正 END (VER652)

        '--------------エコーをオフする-------------
        'MAIN.MSComm.Output = "ECHOOFF" + vbcr + vblf
        
        'AZUMA 修正 START (VER645)
        'RECWAITTIME = 99 '990mS 受信待ち
        'AZUMA 削除 START (VER652)
        'If RECWAITTIME < 99 Then
        '    RECWAITTIME = 99 '990mS 受信待ち
        'End If
        ''AZUMA 修正 END (VER645)
        'usrRECDATA
        'AZUMA 削除 END (VER652)

        TEMP = Val(SOPTION.TextUNITMAX.Text)
        If TEMP = 0 Or TEMP > 16 Then
            TEMP = 16
        End If
        
        'AZUMA 削除 START (VER620)
        'pubRESPONSETIME = 0 ' ユニットID検出時の応答までの時間
        'AZUMA 削除 END (VER620)
        pubRESPONSETIME = 0 ' ユニットID検出時の応答までの時間      'AZUMA 追加 (VER651)
        pubRESPONSETIMEWORSTUNIT = 0 ' ユニットID検出時の応答までの時間
        
        
        For i = 1 To TEMP
            MIDASHI.Label1.Caption = "ユニット " + Str(i) + " 検出中"
        
            MAIN.MSComm.Output = "@" + Chr$(i) + C_GETREVISION$
            'AZUMA 削除 START (VER652)
'            'AZUMA 修正 START (VER645)
'            'RECWAITTIME = 150 '500mS 受信待ち
'            If RECWAITTIME < 150 Then
'                RECWAITTIME = 150 '500mS 受信待ち
'            End If
'            'AZUMA 修正 END (VER645)
            'AZUMA 削除 END (VER652)
            usrRECDATA

            If (pubRCVCMD = 102) And (pubRCVUNITID = i) Then
                f_nounit = 1
                REVLEN = pubRCVDATA(0)
            
                pubUNITREVISION$(i) = ""
                For j = 1 To REVLEN
                    pubUNITREVISION$(i) = pubUNITREVISION$(i) + Chr(pubRCVDATA(j))
                
                    If j = 7 And Left$(pubUNITREVISION$(i), 1) = "T" Then
                    
                        M_VERSION(i) = Val(Mid$(pubUNITREVISION$(i), 2, 4))
                        If M_VERSION(i) >= 400 Then  'ver 0400以上の場合
                            M_TELTOUROKUMAX(i) = 256 * pubRCVDATA(6) + pubRCVDATA(7)
                        End If
                    End If
                Next
            End If
            '        If F_MODEM = vbYes Then  'モデム使用中待ち時間を作る
            '            usrCLEARTIMER
            
            '            Do While pubTimer1s < 2
            
            '                dummy = DoEvents() '割り込みルーチンを処理
            '            Loop
            '        End If
        Next

        '******* パソコンの時刻をﾕﾆｯﾄに設定 ************
        
         '        SETUNIT.CMD_SETTIME_Click 'すべてのユニットに時刻を設定
        '*** メッセージを表示 ****---------------------
        If f_nounit = 1 Then
    
            MSG$ = "ユニットを検出しました" + vbcr + vblf
            For i = 1 To 16
                'Ver4.00以降の場合は数値を文字に変換する　T○○○○△△□□　○○○○：Ver　文字
               '                                                            △△: 2ﾊﾞｲﾄ数値　電話最大　□□:シリアル番号
               If pubUNITREVISION$(i) = "" Then
                    M_VERSION(i) = 0
                    M_TELTOUROKUMAX(i) = 0
                    M_SERIAL(i) = 0
               Else
                    If Left$(pubUNITREVISION$(i), 1) = "T" Then
                   
                        M_VERSION(i) = Val(Mid$(pubUNITREVISION$(i), 2, 4))
                        If M_VERSION(i) >= 400 Then  'ver 0400以上の場合
                            '   M_TELTOUROKUMAX(i) = 256 * AscB(Mid$(pubUNITREVISION$(i), 6, 1)) + AscB(Mid$(pubUNITREVISION$(i), 7, 1))
                            '   読み取りルーチンで計算している
                           M_SERIAL(i) = Val((Mid$(pubUNITREVISION$(1), 8, 2)))
                       Else
                           M_TELTOUROKUMAX(i) = Val(Mid$(pubUNITREVISION$(1), 6, 2)) * 10
                           M_SERIAL(i) = Val(Mid$(pubUNITREVISION$(1), 8, 2))
                
                       End If
                       'AZUMA 修正 START (VER656)
                       'MSG$ = MSG$ + "ユニット番号" + Str(i) + " : " + pubUNITIDNAME$(i) + " Ver" + Str(M_VERSION(i)) + _
                       '    " 電話最大:" + Str(M_TELTOUROKUMAX(i)) + " ｼﾘｱﾙNo.:0CBC" + Right(Str(M_SERIAL(i)), Len(Str(M_SERIAL(i))) - 1) + vbcr + vblf
                       MSG$ = MSG$ + "ユニット番号" + Str(i) + " : " + pubUNITIDNAME$(i) + " Ver" + Str(M_VERSION(i)) + _
                           " 電話最大:" + Str(M_TELTOUROKUMAX(i)) + vbcr + vblf
                       'AZUMA 修正 END (VER656)
                    Else
                        M_VERSION(i) = 0    'FLEXI SCANの場合
                        M_TELTOUROKUMAX(i) = 0
                        M_SERIAL(i) = 0
                        MSG$ = MSG$ + "ユニット番号" + Str(i) + " : " + pubUNITIDNAME$(i) + " Ver" + pubUNITREVISION$(i) + vbcr + vblf
                    End If
                End If
            Next
         
            MSG$ = MSG$ + vbcr + vblf + "応答時間：" + Str(10 * pubRESPONSETIME) + "ミリ秒" + vbcr + vblf ' レスポンス時間を表示
         
            response = MsgBox(MSG$, vbInformation) 'UNIT ID 番号 VER を表示
    
        Else
            'unit id を受信できなかったとき
            response = MsgBox("ユニットと通信できませんでした。" + vbcr + "接続を確認してください。", vbExclamation)
            'AZUMA 追加 START (VER625)
             pubCOMSELECT = ""
            'AZUMA 追加 START (VER625)
    
    
        End If

    End If ' ポートが開いているときのみ以上を実行
L_load_mainend:
    
    '--------- 見出し画面を表示終了 -----------------------
    '        MIDASHI.Label1.Caption = ""
    
     '   MIDASHI.Visible = False
        
        
    '-------- ｶｰﾄﾞ登録ﾌｧｲﾙを自動的に読み込む--------
    'cmdline = Command() '起動時の引数を読み込む  一番最初に書いている
     ' If pubcmdline <> "" Then
     '           pubCARDFilename = Mid$(pubcmdline, 2, Len(pubcmdline) - 2)
      '         F_AUTOLOAD = 1
      '         mnuOpen_Click
     ' Else
            '---- カード登録ファイルを自動読み込み-----
            If SOPTION.Check1.Value = 1 Then
                pubCARDFilename = SOPTION.Text1
               F_AUTOLOAD = 1
               mnuOpen_Click
            End If
     ' End If
          
    Screen.MousePointer = vbHourglass 'マウスに砂時計を表示
    ABSENT.Form_Load    ' カード情報が読み込まれた状態で再度設定する。
    ROOM.Form_Load    ' カード情報が読み込まれた状態で再度設定する。

    ABSENT.pubSETABSENTGRID    ' 出退社表示を設定
   
           
    '2002.1.30       Unload DOWNLOAD  'download formをリセットする
           
    Screen.MousePointer = vbDefault 'マウスを通常表示
          
    '--------- 見出し画面を表示終了 -----------------------
    MIDASHI.Visible = False
    '---------- リアルタイム表示のウインドウを最初に表示する
    '---------- がチェックされているときメインを最小にﾘｱﾙﾀｲﾑ表示を最大にする

    If SOPTION.Option2.Value = True Then
        MAIN.WindowState = 1 'ﾒｲﾝの画面を最小にする。
        REALTIME.WindowState = 0
        REALTIME.Visible = True 'ﾘｱﾙﾀｲﾑ画面を表示
    End If

    '---------- 出退社表示のウインドウを最初に表示する
    '---------- がチェックされているときメインを最小にﾘｱﾙﾀｲﾑ表示を最大にする
    
    If SOPTION.Option3.Value = True Then
        MAIN.WindowState = 1 'ﾒｲﾝの画面を最小にする。
        ABSENT.WindowState = vbMaximized
        ABSENT.Visible = True '出退社表示画面を表示
    End If

    '---------- 在室表示のウインドウを最初に表示する
    '---------- がチェックされているときメインを最小にﾘｱﾙﾀｲﾑ表示を最大にする
    
    If SOPTION.Option4.Value = True Then
        MAIN.WindowState = 1 'ﾒｲﾝの画面を最小にする。
        ROOM.WindowState = vbMaximized
        ROOM.Visible = True '在室表示画面を表示
    End If
    
    'AZUMA 削除 START (VER638)
    'If SOPTION.Option1.Value = False Then ' 通常ウインドウを最初に表示しないときはリアルタイム調査を開始
    '                                        '2004.9.13
    ''---------- 出退社の画面を動作させる---------------
    '    pubREALTIMEENABLE = vbTrue            'リアルタイム調査をOKにする
    '    usrREALTIMESTART  'リアルタイム調査を開始する。
    'End If
    'AZUMA 削除 END (VER638)

    '------- パスワードが設定されているときは入力されるまでメイン画面を表示しない ---
    
    '-------パスワードが設定されているときはメイン画面を表示しない----
    If SOPTION.TextPASSWORD.Text <> "" Then
        SPASSWORD.Visible = True
    
LABELPASSWORD:
        SPASSWORD.Text1.Text = ""
        SPASSWORD.Text1.SetFocus
        SPASSWORD.Text1.SelStart = 0
       
       '------------- 他のフォームがVISIBLEの時はその画面を前にする----
        If ABSENT.Visible = True Then
            ABSENT.SetFocus
        End If
       
        If ROOM.Visible = True Then
            ROOM.SetFocus
        End If
    
        If REALTIME.Visible = True Then
            REALTIME.SetFocus
        End If

        While SPASSWORD.Visible = True
            a = DoEvents()
            If Right$(SPASSWORD.Text1.Text, 1) = Chr$(13) Then
                SPASSWORD.Visible = False  'returnが入ったときOKボタンを押したのと同じ効果
            End If
        Wend
    
        If SOPTION.TextPASSWORD.Text <> SPASSWORD.Text1.Text Then
           SPASSWORD.Visible = True
           SPASSWORD.Label2.Visible = True
           SPASSWORD.Text1 = ""
           GoTo LABELPASSWORD
        End If
    End If
        
    'AZUMA 削除 START (VER638)
'    '--------- 有効期限設定項目を設定　-------
'
'    '    pubVALID_TERM = Val(GetSetting("JACKIN", "SOPTION", "VALIDTERM", 0))  '
'    If pubVALID_TERM >= 1 And pubVALID_TERM <= 7 Then
'        usrREALTIMESTOP
'        MAIN.tmrVALIDDATE.Enabled = True
'    End If
    'AZUMA 削除 END (VER638)
    
FORMLOADEND:

End Sub



'*************************************************************
'*
'*      ﾒｲﾝ画面サイズを変更したとき
'*  ACTION:グリッドのサイズ変更
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub Form_Resize()

    If ScaleWidth > 100 Then
        grdCard.Width = ScaleWidth - 150
    Else
        grdCard.Width = 0
    End If
    
'---------
    If Height > 1000 Then
        'AZUMA 修正 START (VER624)
        'grdCard.Height = Height - 850
        grdCard.Height = Height - grdCard.Top - 850
        'AZUMA 修正 END (VER624)
    Else
        grdCard.Height = 0
    End If

End Sub

'*************************************************************
'*
'*      プログラムの終了時
'*  ACTION:初期化設定ファイルをセーブ
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Terminate()

    mnuMainend_Click

End Sub

'*************************************************************
'*
'*      プログラムの終了時
'*  ACTION:初期化設定ファイルをセーブ
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Unload(Cancel As Integer)

    mnuMainend_Click

End Sub

'*************************************************************
'*
'*      メイングリッドをダブルクリックしたとき
'*  ACTION:ソートもしくはカードの編集
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub grdCard_DblClick()
    'AZUMA 追加 START (VER625)
    Dim mouse_row As Integer
    Dim mouse_col As Integer
    'AZUMA 追加 START (VER625)
    Dim i As Integer
    i = 0
    'AZUMA 追加 END (VER625)
    
    mouse_row = grdCard.MouseRow
    mouse_col = grdCard.MouseCol
    'AZUMA 追加 END (VER625)

    On Error GoTo CARDDBLCLICK_ERROR


    If mouse_row = 0 Then 'ソート行をﾀﾞﾌﾞﾙｸﾘｯｸしたとき
        Screen.MousePointer = vbHourglass
    
        'sort_mouse_col = mouse_col  'コラムの値が狂わないよう別の変数に確保        'AZUMA 削除 (VER625)
        
        'AZUMA 修正 START (VER624)
        'TEMP = MsgBox("この操作を行うとユニットの記憶と食い違いが生じエラーを発生することがあります" + Chr$(13) _
        '            + "ソートを行った場合は" + Chr$(13) _
        '            + "1. 変更したカード登録ファイルを必ずセーブ" + Chr$(13) _
        '            + "2. ソート後に、「設定」→「カード登録情報をユニットに設定」を実行" + Chr$(13) _
        '            + "3. 現在のユニット内の通行記憶は無効となります" + Chr$(13) _
        '            + "それでもよろしいですか？", vbOKCancel + vbExclamation)
        TEMP = MsgBox("ソートを行いますか？" & vbCrLf & _
                      "ソート後のデータを、ユニットに送信するとユニットのデータと食い違いが生じ" & vbCrLf & _
                      "エラーが発生することがあります｡ " & vbCrLf & _
                      "また現在のユニット内の履歴は無効となります。" & vbCrLf & _
                      "よろしいですか？", vbOKCancel + vbExclamation)
        'AZUMA 修正 END (VER624)
        If TEMP = vbOK Then
            'AZUMA 修正 START (VER625)
            'If sort_mouse_col <> 0 Then
            '    grdCard.Col = sort_mouse_col
            If mouse_col <> 0 Then
                grdCard.Col = mouse_col
            'AZUMA 修正 END (VER625)
                 grdCard.RowSel = pubCARDMaxY
                grdCard.Row = 1
                
                 grdCard.Rows = pubCARDMaxY + 1
                 
                '-------------
                '時刻のソートを行うために最後の列に時刻情報を追加する
                grdCard.Cols = grdCard.Cols + 2 '時刻,ユニットの列を追加する。
                For Y = 1 To pubCARDMaxY
                    grdCard.TextMatrix(Y, grdCard.Cols - 2) = GetSetting("JACKIN", "ABSENT", "pubABSENTDATE" + Str(Y), "")
                    grdCard.TextMatrix(Y, grdCard.Cols - 1) = GetSetting("JACKIN", "ABSENT", "pubUNITNo" + Str(Y), "")
                 
                Next Y
                '-------------
                If SORTORDERCARD = 0 Then '昇順のとき
    
                    grdCard.Sort = 2   '降順ソートを行う
                    KCARDCOL = 8       'ｶｰﾄﾞの列番号
     
                    For Y = 1 To pubCARDMaxY
                        If grdCard.TextMatrix(Y, KCARDCOL) = "" Then
                            grdCard.Rows = Y
                            GoTo L_GRID2
                        End If
                    Next
     
L_GRID2:
                    grdCard.Sort = 1   '昇順ソートを行う
                    grdCard.Rows = 2001
                    SORTORDERCARD = 1 '次の回は降順
                Else
                    grdCard.Sort = 2   '降順ソートを行う
                    grdCard.Rows = 2001
                    SORTORDERCARD = 0 '次の回は昇順
                End If
    
                grdCard.Col = 0
                grdCard.Row = 0
                grdCard.RowSel = 1
                grdCard.Row = pubCARDMaxY
                ' grdCard.Text = "ｿｰﾄ→"
                
                For Y = 1 To pubCARDMaxY
                    grdCard.TextMatrix(Y, 0) = Y
                    
                    pubABSENTDATE$(Y) = grdCard.TextMatrix(Y, grdCard.Cols - 1) '時刻情報を読み込む
    
                    For X = 1 To grdCard.Cols - 1 - 1 '時刻情報の行はコピーしない
                        DTgrdCARD(X, Y) = grdCard.TextMatrix(Y, X)
                    Next
    
                Next
  
                For Y = 1 To pubCARDMaxY     'ソートした時刻データを書き直す。
                    SaveSetting "JACKIN", "ABSENT", "pubABSENTDATE" + Str(Y), grdCard.TextMatrix(Y, grdCard.Cols - 2)
                    pubABSENTDATE$(Y) = grdCard.TextMatrix(Y, grdCard.Cols - 2)
                    
                    SaveSetting "JACKIN", "ABSENT", "pubUNITNo" + Str(Y), grdCard.TextMatrix(Y, grdCard.Cols - 1)
                    pubABSENTUNIT(Y) = grdCard.TextMatrix(Y, grdCard.Cols - 1)
                
                Next Y
                grdCard.Cols = grdCard.Cols - 2 ' 時刻情報の列を削除する
                    
                'AZUMA 削除 START (VER638)
'                '-------- 有効期限機能がONになっている場合は再設定を行う---------
'                If pubVALID_TERM <> 0 Then
'                   pubVALIDDATEtoday = "" '設定日付をクリア
'                   pubVALIDDATEminute = "" '設定分をクリア
'                   usrREALTIMESTOP
'                End If
                'AZUMA 削除 END (VER638)
            End If
        End If ' MSGBOX OK の　END　IF

    Else

        If (mouse_col = pubVALID_TERM) And (mouse_row <= pubCARDMaxY) And pubVALID_TERM <> 0 Then
    
            pubVALIDDATEmousecol = mouse_col
            pubVALIDDATEmouserow = mouse_row
            
            SETVALIDDATE.FORMVALIDDATESET              'VALIDDATE フォームを表示
            SETVALIDDATE.Show vbModal, Me
        Else
            'usrREALTIMESTOP            'AZUMA 削除  (VER638)
            
            If SOPTION.Check9 = 1 Then ' スピードカード設定モードが有効な場合
                'AZUMA 追加 START (VER624)
                If lblSpeed.Visible = True Then
                    'スピードカード設定中
                    Exit Sub
                End If
                'AZUMA 追加 END (VER624)
                'AZUMA 追加 START (VER653)
                '端末からカード情報を得る  ※設定前にかざしたカード番号クリアの為に開始時にコマンド送信 ※C_GETTAGでクリアも行っている
                MAIN.MSComm.Output = "@" + Chr$(pubCardSetUNIT) + C_GETTAG$
                'AZUMA 追加 START (VER653)
                response = MsgBox("スピードカード設定を行いますか？" + vbcr + vblf + "スピードカード設定はどれかキーを押すと終了します", vbYesNo)
                If response = vbNo Then
                    SETCARD.Show       '通常の設定
                Else
                    lblSpeed.Visible = True     'AZUMA 追加 (VER624)
                    pubCardSetUNIT = 1          'AZUMA 追加 (VER632)
                    SETCARD.Form_Load
                    SETCARD.Text1(8).Text = ""  '読み取りデータをキャンセル
                    pubKEYASCII = 0             '読み取り文字をキャンセル
                    SETCARD.Form_Activate       'カード読み取りルーチンをセット
                    
                    grdCard.Col = 8 ' カードデータの列 VER506
                    'AZUMA 修正 START (VER638)
                    'For Y = 1 To 2000
                    For Y = 1 To K_CARDMAXNUM
                    'AZUMA 修正 START (VER638)
                        grdCard.Row = Y ' 行番号をコピーする
                        grdCard.CellBackColor = vbWhite '色を白色にする
                    Next
                    '------------------何かキーを押されるまでスピードカード設定モード----------------------------------
                    'SETCARD.Show
                    'SETCARD.Form_Deactivate
                    'AZUMA 修正 START (VER624)
                    'MAIN.tmrSETCARD = True
                    'MAIN.tmrSETCARD.Enabled = True 'AZUMA 削除 (VER655)
                    'AZUMA 修正 END (VER624)
                    Y = MAIN.grdCard.RowSel '表のｱｸﾃｲﾌﾞ場所を指示
                    SETCARD.Text1(8).Text = ""  'カード番号が入力されている行から開始した場合に次の行に移動するバグ対応     'AZUMA 追加 (VER624)

LSPEEDREAD1:
                    grdCard.Col = 8 ' カードデータの列
                    grdCard.Row = SETCARD.Text1(0).Text ' 行番号をコピーする
                    grdCard.CellBackColor = vbYellow '色を黄色にする
LSPEEDREAD2:
                    'AZUMA 修正 START (VER655)
                    'response = DoEvents() '割り込みルーチン有効
                    If i > 10000 Then
                        i = 0
                        DoEvents    '割り込みルーチン有効 ※ループ中は1000回に一回実行。頻繁に実行するとイベントが発生しなくなる
                    Else
                        i = i + 1
                    End If
                    If pubKEYASCII <> 0 Then      ' 何か押されたとき
                        If lblSpeed.Visible = True Then
                            'スピードカード設定が終わっていない時は終わらせる
                            Call EndSpeed
                        End If
                        GoTo LSPEEDREADEND
                    End If
                    'AZUMA 追加 END (VER655)
                    'AZUMA 修正 START (VER607)
                    'If SETCARD.Text1(8).Text <> "" Then  'カードデータが読まれた場合
                    If Val(SETCARD.Text1(8).Text) > 0 Then 'カードデータが読まれた場合
                    'AZUMA 修正 END (VER607)
                        SETCARD.CmdAdd_Click
                        SETCARD.Text1(8).Text = "" ' 読み取りデータをキャンセル
'                         If Y < 2000 Then
'                            Y = Y + 1
'                        End If
                        GoTo LSPEEDREAD1
                    End If
                    
                    'AZUMA 削除 START (VER655)
'                    If pubKEYASCII <> 0 Then      ' 何か押されたとき
'                        'AZUMA 修正 START (VER624)
'                        'SETCARD.Form_Deactivate
'                        'grdCard.CellBackColor = vbWhite '色を白色にする
'                        'response = MsgBox("スピードカード設定を終了します。", vbOKOnly)
'                        'スピードカード設定を終了する
'                        Call EndSpeed
'                        'AZUMA 修正 END (VER624)
'                        GoTo LSPEEDREADEND
'                    End If
                    'AZUMA 削除 END (VER655)
                    GoTo LSPEEDREAD2
LSPEEDREADEND:
                End If
            Else
                SETCARD.Show       '通常の設定

            End If
        End If
         
    End If

    GoTo CARDDBLCLICK_END

CARDDBLCLICK_ERROR:
    
    dummy = MsgBox("エラー" + Str(Err.Number) + Error$(Err.Number), vbOKOnly + vbExclamation)
    SETCARD.Visible = True
    SETCARD.Visible = False
    
CARDDBLCLICK_END:
    Screen.MousePointer = vbDefault

End Sub

'AZUMA 削除 START (VER607)
''*************************************************************
''*
''*      設定→項目 メニュー選択時
''*  ACTION:項目名設定ウインドウを開く
''*
''*   OUT:none    IN:none
''*   著者：KSC  作成：99.5.14   変更：
''*************************************************************
'
'Private Sub item_Click()
'SETTERM.Show vbModal
'
'End Sub
'AZUMA 削除 END (VER607)

'*************************************************************
'*
'*      設定→状況 メニュー選択時
'*  ACTION:状況設定ウインドウを開く
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.7.5   変更：
'*************************************************************
Private Sub mnuSetstatus_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
   SETSTATUS.Show vbModal

End Sub

'*************************************************************
'*
'*      バージョン メニュー選択時
'*  ACTION:バージョンウインドウを開く
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuVersion_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
    VERSION.Show vbModal
End Sub

'*************************************************************
'*
'*      プログラムの終了時
'*  ACTION:初期化設定ファイルをセーブ
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub mnuMainend_Click()

    F_MAINENDCANCEL = 0
    'AZUMA 修正 START (VER621)
    'If F_EDITCARDFILE = 1 Then
    ''------ データー保存が必要な場合 --------
    '    TEMP = MsgBox("データーを保存して終了しますか？", vbExclamation + vbYesNo)
    '
    '    If TEMP = vbNo Then  'NOのとき
    '        GoTo L_End         'プログラムの終了
    '    Else                 'cancelのとき
    '        F_EDITCARDFILE = 0 'フラグをキャンセル
    '        Cancel = True '終了をキャンセル
    '        F_MAINENDCANCEL = 1 '終了を途中でキャンセルフラグセット
    '        mnuSave_Click         'カードファイルをセーブする画面にする
    '        GoTo L_End         'プログラムの終了
    '    End If
    'Else
    ''------ データー保存が必要ない場合 --------
    '    TEMP = MsgBox("終了してよろしいですか？", vbExclamation + vbOKCancel)
    '
    '    If TEMP = vbOK Then  'OKのとき
    '        GoTo L_End         'プログラムの終了
    '    Else                 'cancelのとき
    '        Cancel = True '終了をキャンセル
    '        F_MAINENDCANCEL = 1 '終了を途中でキャンセルフラグセット
    '    End If
    '
    'End If
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    '------ データー保存が必要な場合 --------
    If F_EDITCARDFILE = 1 Then
        If MsgBox("データを保存しますか？", vbExclamation + vbYesNo) = vbYes Then
            F_EDITCARDFILE = 0 'フラグをキャンセル
            mnuSave_Click      'カードファイルをセーブする画面にする
        End If
    End If
    
    '------ プログラム終了確認 --------
    If MsgBox("終了してよろしいですか？", vbExclamation + vbOKCancel) = vbOK Then
        '終了する
        GoTo L_End         'プログラムの終了
    Else
        '終了しない
        Cancel = True       '終了をキャンセル
        F_MAINENDCANCEL = 1 '終了を途中でキャンセルフラグセット
    End If
    'AZUMA 修正 END (VER621)
    GoTo LL_END
    
L_End:

    'AZUMA 修正 START (VER621)
    'If F_MAINENDCANCEL = 0 And MAIN.MSComm.PortOpen = True Then
    If MAIN.MSComm.PortOpen = True Then
    'AZUMA 修正 END (VER621)
            
        'AZUMA 修正 START (VER635)
        ''AZUMA 追加 START (VER617)
        'If F_PiafsUse = "Yes" Then
        '    'PIAFS通信の時はCAMMAILでシリアル通信をモニタしているのでFLEXIOFFして再起動させる
        '    MAIN.MSComm.Output = "FLEXIOFF" + vbcr + vblf
        '
        'End If
        ''AZUMA 追加 END (VER617)
        'カードリーダー対応の為、常に終了後は再起動させる
        MAIN.MSComm.Output = "FLEXIOFF" + vbcr + vblf
        'AZUMA 修正 END (VER635)
        
        'AZUMA 修正 START (VER638)
'        MAIN.MSComm.Output = "+++"
'        usrCLEARTIMER 'timer をクリア
'
'        Do While pubTimer1s < 2    '2秒待つ
'            dummy = DoEvents() '割り込みルーチンを処理
'        Loop
'
'        MAIN.MSComm.Output = "ATZ" + vbcr + vblf
        If F_ModemUse = "Yes" Then 'モデム使用時 "Yes"設定
            MAIN.MSComm.Output = "+++"
            usrCLEARTIMER 'timer をクリア
            Do While pubTimer1s < 2    '2秒待つ
                dummy = DoEvents() '割り込みルーチンを処理
            Loop
            MAIN.MSComm.Output = "ATZ" + vbcr + vblf
        End If
        'AZUMA 修正 END (VER638)
        MAIN.MSComm.DTREnable = False
    End If
    
    End         'プログラムの終了
 

LL_END:
End Sub

'*************************************************************
'*
'*      編集→検索 メニュー選択時
'*  ACTION:文字列を検索
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuSearch_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
    TEXTSEARCH

End Sub

'*************************************************************
'*
'*      編集→再検索 メニュー選択時
'*  ACTION:文字列を検索
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuSearchfirst_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)

    TEXTSEARCHFIRST
    
End Sub

'*************************************************************
'*
'*      ファイル→カード登録ファイルを開く メニュー選択時
'*  ACTION:カード登録ファイルを表に設定
'*
'*   OUT:ｶｰﾄﾞ登録ファイル    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Public Sub mnuOpen_Click()

    Dim X, Y As Integer
    
    On Error GoTo L_OPENCLICKEND

    If F_AUTOLOAD = 1 Then GoTo L_OPENCLICK
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
    'AZUMA 追加 START (VER624)
    If MsgBox("カードデータと電話番号データを一緒に読み込みます。よろしいですか？", vbYesNo + vbExclamation) = vbNo Then
        Exit Sub
    End If
    'AZUMA 追加 END (VER624)

    TEMP = CommonDialog1.FileName
    CommonDialog1.FileName = "*.crd"
    CommonDialog1.Filter = "カード登録ファイル(*.crd)|*.crd"
    CommonDialog1.FilterIndex = 1
    CommonDialog1.ShowOpen  'ﾌｧｲﾙをｵｰﾌﾟﾝする

    If CommonDialog1.FileName <> "" Then 'もしFILENAMEが""でないとき
        If CommonDialog1.FileName = "*.crd" Then GoTo L_OPENCLICKEND

        'AZUMA 削除 START (VER638)
        'If TEMP <> CommonDialog1.FileName Then
        '    usrREALTIMESTOP         ' ﾘｱﾙﾀｲﾑ、出退社、在室表示をストップする
        'End If
        'AZUMA 削除 END (VER638)
        pubCARDFilename = CommonDialog1.FileName

L_OPENCLICK:
        If pubDEBUG <> vbYes Then
           On Error GoTo L_OPENCLICKERR
        Else
            On Error GoTo 0
        End If
     
        'AZUMA 追加 START (VER606)
        ' FileSystemObject (FSO) の新しいインスタンスを生成する
        'AZUMA 修正 START (VER624)
'        Dim cFso As FileSystemObject
'        Set cFso = New FileSystemObject
'
'        ' ファイルが存在しているかどうか確認する
'        If cFso.FileExists(pubCARDFilename) = False Then
'            Call MsgBox("読み込んだカード登録ファイルが見つかりません", vbExclamation)
'            GoTo L_OPENCLICKEND
'        End If
'
'        ' 不要になった時点で参照を解放する (Terminate イベントを早めに起こす)
'        Set cFso = Nothing
'        'AZUMA 追加 END (VER606)
        
        '※Windows10でscrrun.dll (FileSystemObject)が使えないためDirに変更
        If Dir(pubCARDFilename) = "" Then
            Call MsgBox("読み込んだカード登録ファイルが見つかりません", vbExclamation)
            GoTo L_OPENCLICKEND
        End If
        
        'AZUMA 修正 END (VER624)
     
        Screen.MousePointer = vbHourglass       'AZUMA 追加 (VER624)
     
        If F_AUTOLOAD = 0 Then
            Open pubCARDFilename For Input As #1
        '   SOPTION.Text1.Text = CommonDialog1.FileName    2002.7.24 止めた
        Else
            Open pubCARDFilename For Input As #1
        End If
    '    On Error GoTo 0

        Dim w(27)
        
        Input #1, w(1), w(2), w(3), w(4), w(5), w(6), w(7), w(8), w(9), w(10), _
                  w(11), w(12), w(13), w(14), w(15), w(16), w(17), w(18), w(19), w(20), _
                  w(21), w(22), w(23), w(24), w(25), w(26), w(27)
        
        'AZUMA 削除 START (VER624)
        '※アカウントの種類により非表示の列もある為、幅変更はしない
        'For X = 1 To 10
        '    grdCard.ColWidth(X) = Val(w(X)) '各行の幅をSET
        'Next
        
        'AZUMA 削除 END (VER624)
        
        'AZUMA 追加 START (VER625)
        '列幅を設定する
        For X = GCroom To GCaccess16
            GColWidth(X) = Val(w(X)) '各行の幅をSET
        Next
        
        'ｶｰﾄﾞﾘｽﾄ画面の各列の幅をSET
        Call SetCardColWidth(grdCard)
        
        '電話ﾘｽﾄ画面の各列の幅をSET
        Call SetTelColWidth(TELNUM.grdTEL)
        'AZUMA 追加 END (VER625)

        '--------------------------

        Y = 0
        Erase DTgrdCARD 'DTgrdCARDをすべてクリアする
        Erase DTgrdTEL 'DTgrdTELをすべてクリアする
  
        Do While Not EOF(1)
            Input #1, DTgrdCARD(1, Y), DTgrdCARD(2, Y), DTgrdCARD(3, Y), DTgrdCARD(4, Y), DTgrdCARD(5, Y), DTgrdCARD(6, Y), DTgrdCARD(7, Y), DTgrdCARD(8, Y), DTgrdCARD(9, Y), DTgrdCARD(10, Y), _
                       DTgrdCARD(11, Y), _
                       DTgrdCARD(12, Y), DTgrdCARD(13, Y), DTgrdCARD(14, Y), DTgrdCARD(15, Y), DTgrdCARD(16, Y), DTgrdCARD(17, Y), DTgrdCARD(18, Y), DTgrdCARD(19, Y), DTgrdCARD(20, Y), _
                       DTgrdCARD(21, Y), DTgrdCARD(22, Y), DTgrdCARD(23, Y), DTgrdCARD(24, Y), DTgrdCARD(25, Y), DTgrdCARD(26, Y), DTgrdCARD(27, Y)
        
            If DTgrdCARD(1, Y) = "TELPHONELIST" Then
                SETUNIT.Text4.Text = LTrim(DTgrdCARD(2, Y)) 'PASSWORDを読み込む  2010.10.28 LTRIM追加
                
        '------  現在モデムで接続していてパスワードが違う場合は警告を出す　------------------------
                If F_ModemUse = "Yes" Then 'モデム使用時 "Yes"設定
                    If Val(SETUNIT.Text4.Text) <> Val(DIALUP.Text5.Text) Then ' 読み込んだファイルと現在のパスワードが不一致の場合
                        response = MsgBox("パスワードが違います.別の場所のファイルを読み込んでいませんか？", vbOKOnly + vbExclamation)
                    End If
                End If
                TEMP = "TELPHONELIST"
                For X = 1 To 27
                    DTgrdCARD(X, Y) = ""
                Next X
                Exit Do
            End If
            Y = Y + 1
        Loop
        pubCARDMaxY = Y - 1
 
        '---------------------------------
        pubTELMaxY = 0
        If TEMP = "TELPHONELIST" Then
            Y = 1
            Do While Not EOF(1)
                Input #1, DTgrdTEL(0, Y), DTgrdTEL(1, Y), DTgrdTEL(2, Y), DTgrdTEL(3, Y), DTgrdTEL(4, Y), DTgrdTEL(5, Y), DTgrdTEL(6, Y), DTgrdTEL(7, Y)
                Y = Y + 1
            Loop
            pubTELMaxY = Y - 1
        End If
 
        Close #1
        
        '--------- 再表示を行う--------
        '--- 電話番号ﾘｽﾄの前の情報をすべて消す -----
        If TEMP = "TELPHONELIST" Then
           TEMP = TELNUM.grdTEL.Rows
           TELNUM.grdTEL.Rows = 1
           TELNUM.grdTEL.Rows = TEMP
        
           ' ----- 表およびDTgrdTELに行番号を設定 -----
           'AZUMA 修正 START (VER638)
           'For Y = 1 To 500
           For Y = 1 To K_TELMAXNUM
           'AZUMA 修正 END (VER638)
               DTgrdTEL(0, Y) = Y
           Next
        
           'AZUMA 修正 START (VER638)
           'For Y = 1 To 500
           For Y = 1 To K_TELMAXNUM
           'AZUMA 修正 END (VER638)
               TELNUM.grdTEL.TextMatrix(Y, 0) = DTgrdTEL(0, Y)
           Next
        
           For Y = 0 To pubTELMaxY
               For X = 1 To 7
                   TELNUM.grdTEL.TextMatrix(Y, X) = DTgrdTEL(X, Y)
        
                   If DTgrdTEL(X, Y) <> "" Then
                       pubTELMaxY = Y
                   End If
               Next X
               If Y Mod 100 = 0 Then
               dummy = DoEvents() '割り込みルーチンを処理
               End If
           Next Y
        End If
 
        '--- 前の情報をすべて消す -----
        TEMP = grdCard.Rows
        grdCard.Rows = 1
        grdCard.Rows = TEMP
        
        ' ----- 表およびDTgrdCARDに行番号を設定 -----
        'AZUMA 修正 START (VER638)
        'For Y = 1 To 2000
        For Y = 1 To K_CARDMAXNUM
        'AZUMA 修正 END (VER638)
            DTgrdCARD(0, Y) = Y
        Next

        'AZUMA 修正 START (VER638)
        'For Y = 1 To 2000
        For Y = 1 To K_CARDMAXNUM
        'AZUMA 修正 END (VER638)
            grdCard.TextMatrix(Y, 0) = DTgrdCARD(0, Y)
        Next
 
        For Y = 0 To pubCARDMaxY
            For X = 1 To 27
                grdCard.TextMatrix(Y, X) = DTgrdCARD(X, Y)
        
                '----- 有効期限機能を設定しているときは高さを調整する-----
                If pubVALID_TERM = X Then
                    TEMP = (200 * (Len(DTgrdCARD(X, Y)) \ 35)) + 25
                    If TEMP = 25 Then TEMP = 225
                    If TEMP <> MAIN.grdCard.RowHeight(Y) Then
                        If MAIN.grdCard.RowHeight(Y) < 225 Then
                            MAIN.grdCard.RowHeight(Y) = 225
                        Else
                            MAIN.grdCard.RowHeight(Y) = TEMP
                        End If
                    End If
                End If
        
                If DTgrdCARD(X, Y) <> "" Then
                    pubCARDMaxY = Y
                End If
        
            Next X
            If Y Mod 100 = 0 Then
            dummy = DoEvents() '割り込みルーチンを処理
            End If
        Next Y

    End If
    'AZUMA 削除 START (VER638)
    '-------- 有効期限機能がONになっている場合は再設定を行う---------
    'If pubVALID_TERM <> 0 Then
    '    pubVALIDDATEtoday = "" '設定日付をクリア
    '    pubVALIDDATEminute = "" '設定分をクリア
    '    usrREALTIMESTOP
    'End If
    'AZUMA 削除 END (VER638)

    'AZUMA 削除 START
'    '---------------------- スピードカード設定機能時は不要な列は幅ゼロにする------------------
'    If SOPTION.Check9.Value = 1 Then ' スピードカード設定モードでは不要な列は列幅０にする
'        '列の幅の設定
'        grdCard.ColWidth(3) = 100   ' 電話番号の列
'        grdCard.ColWidth(4) = 100     ' 項目４の列
'        grdCard.ColWidth(5) = 100     ' 項目５の列
'        grdCard.ColWidth(6) = 100     ' 項目６の列
'        grdCard.ColWidth(7) = 100     ' 項目７の列
'        grdCard.ColWidth(9) = 100     ' 項目９の列
'        grdCard.ColWidth(10) = 100     ' 項目10の列
'        grdCard.ColWidth(11) = 100     ' 項目11の列
'        For X = 12 To 12 + 15   'アクセス可能ドア表示列の幅の設定
'            grdCard.ColWidth(X) = 100
'        Next
'    End If
    'AZUMA 削除 END

    'AZUMA 削除 START (VER625)
    ''---------------- mainのウインドウにファイル名を追加する--------------
    ''AZUMA 修正 START (VER624)
    ''MAIN.Caption = "JACKIN " + pubDestination + pubCARDFilename 'ファイル名を表示
    'MAIN.Caption = "JACKIN2013 カードリスト " + pubDestination + pubCARDFilename 'ファイル名を表示
    ''AZUMA 修正 END (VER624)
    'TELNUM.Caption = "電話リスト " + pubDestination + pubCARDFilename 'ファイル名を表示
    'AZUMA 削除 END (VER625)
    
    'AZUMA 追加 START (VER658)
    '---------------- mainのウインドウにファイル名を追加する--------------
    MAIN.Caption = "カードリスト " + pubDestination + pubCARDFilename 'ファイル名を表示
    TELNUM.Caption = "電話リスト " + pubDestination + pubCARDFilename 'ファイル名を表示
    'AZUMA 追加 END (VER658)
   
    
    
    Screen.MousePointer = vbDefault       'AZUMA 追加 (VER624)

    GoTo L_OPENCLICKEND

L_OPENCLICKERR:
    dummy = MsgBox("読み込んだカード登録ファイルが見つからないか異常があります", vbExclamation)
    Close #1
    
L_OPENCLICKEND:
    F_AUTOLOAD = 0

End Sub


'AZUMA 削除 START (VER607)
''*************************************************************
''*
''*      ファイル→プリンタの設定 メニュー選択時
''*  ACTION:プリンタを設定
''*
''*   OUT:none    IN:none
''*   著者：KSC  作成：99.5.14   変更：
''*************************************************************
'
'Private Sub mnuPrinterset_Click()
'On Error GoTo L_PRINTERSETEND
'
'CommonDialog1.Flags = &H40 'コモンダイアログ フラグの初期化
'CommonDialog1.ShowPrinter 'プリンタ設定ダイアログを開く
'L_PRINTERSETEND:
'End Sub
'AZUMA 削除 END (VER607)

'*************************************************************
'*
'*      リモート メニュー選択時
'*  ACTION:リモートでユニットを制御
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuRemoteset_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
    REMOTE.Show vbModal

End Sub


'*************************************************************
'*
'*      ファイル→カード登録ファイルを保存 メニュー選択時
'*  ACTION:カード登録ファイルを保存
'*
'*   OUT:none    IN:ｶｰﾄﾞ登録ファイル
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Public Sub mnuSave_Click()
    'AZUMA 追加 START(VER629)
    Dim strTemp As String
    'AZUMA 追加 END(VER629)
    
    'AZUMA 修正 START(VER614)
    'On Error GoTo L_SAVE_click_END
    On Error GoTo LSAVE_click_ERR
    'AZUMA 修正 END(VER614)
    
    If F_AUTOSAVE = 0 Then
    
        'AZUMA 追加 START (VER624)
        'スピードカード設定中は強制終了する
        Call CheckSpeed
        'AZUMA 追加 END (VER624)
        'AZUMA 追加 START (VER624)
        If MsgBox("カードデータと電話番号データを一緒に保存します。よろしいですか？", vbYesNo + vbExclamation) = vbNo Then
            Exit Sub
        End If
        ''AZUMA 追加 END (VER624)
        
        If pubCARDFilename = "" Then
            'AZUMA 修正 START(VER604)
            'CommonDialog1.FileName = "SAMPLE.crd"
            CommonDialog1.FileName = "JKDATA.crd"
            'AZUMA 修正 END(VER604)
        Else
            CommonDialog1.FileName = pubCARDFilename
        End If
        
        'If F_MAINENDCANCEL <> 1 Then       'AZUMA 削除 (VER621)
        CommonDialog1.CancelError = True
        CommonDialog1.Filter = "カード登録ファイル(*.crd)|*.crd"
        CommonDialog1.FilterIndex = 1
        CommonDialog1.ShowSave  'ﾌｧｲﾙをｾｰﾌﾞする
        F_EDITCARDFILE = 0 'フラグをキャンセル      'AZUMA 追加 (VER621)
        'End If                             'AZUMA 削除 (VER621)
    Else
        CommonDialog1.FileName = pubCARDFilename
    End If 'F_AUTOSAVEのendif

    '--------------セーブを開始する前に電話番号ﾘｽﾄを整列させる-------------------
    TELNUM.Form_Activate
    TELNUM.SORTHEYABANGOU

    Open CommonDialog1.FileName For Output As #1

    'AZUMA 修正 START (VER625)
    'TEMP = ""
    'For X = 1 To 27      '列の幅の設定
    '    If X = 27 Then
    '        TEMP = TEMP + Chr$(&H22) + Str(grdCard.ColWidth(X)) + Chr$(&H22)
    '    Else
    '        TEMP = TEMP + Chr$(&H22) + Str(grdCard.ColWidth(X)) + Chr$(&H22) + ","
    '    End If
    'Next
    '列幅をGColWidthに設定
    Call SetGColWidth
    '列幅をGColWidth→ファイルに設定
    TEMP = ""
    For X = GCroom To GCaccess16
        TEMP = TEMP + Chr$(&H22) + Str(GColWidth(X)) + Chr$(&H22)
        If X <> GCaccess16 Then
            TEMP = TEMP + ","
        End If
    Next
    'AZUMA 修正 END (VER625)

    Print #1, TEMP     '各行の幅をＳＡＶＥ
    
     '-------------カード情報を書き込む-------------
    For Y = 0 To pubCARDMaxY
        TEMP = ""
        For X = 1 To 27
            'AZUMA 修正 START (VER629)
            'If X = 27 Then
            '    TEMP = TEMP + Chr$(&H22) + DTgrdCARD(X, Y) + Chr$(&H22)
            'Else
            '    TEMP = TEMP + Chr$(&H22) + DTgrdCARD(X, Y) + Chr$(&H22) + ","
            'End If
            '文字列から前後の空白文字＆CRLFを外す
            strTemp = RemoveSpCrlf(DTgrdCARD(X, Y))
            If X = 27 Then
                TEMP = TEMP + Chr$(&H22) + strTemp + Chr$(&H22)
            Else
                TEMP = TEMP + Chr$(&H22) + strTemp + Chr$(&H22) + ","
            End If
            'AZUMA 修正 END (VER629)
        Next X
        Print #1, TEMP
    Next Y

    '-------------電話番号情報を書き込む-------------
    TEMP = Chr$(&H22) + "TELPHONELIST" + Chr$(&H22)
    
    If SETUNIT.Text4.Text <> "" Then
       TEMP = TEMP + "," + Chr$(&H22) + SETUNIT.Text4.Text + Chr$(&H22) 'PASSWORDを記録する
    Else
        'AZUMA 修正 START (VER606)
       'TEMP = TEMP + "," + Chr$(&H22) + "1234" + Chr$(&H22) 'デフォルトの値１２３４を記録する
       TEMP = TEMP + "," + Chr$(&H22) + "8341" + Chr$(&H22) 'デフォルトの値8341を記録する
        'AZUMA 修正 END (VER606)
    End If
    
    For i = 3 To 27
       TEMP = TEMP + "," + Chr$(&H22) + "T" + Chr$(&H22)
    Next i
    
    Print #1, TEMP
 
    For Y = 1 To pubTELMaxY
        TEMP = Chr$(&H22) + "T" + Chr$(&H22) + ","
        For X = 1 To 7
            'AZUMA 修正 START (VER629)
            'If X = 7 Then
            '    TEMP = TEMP + Chr$(&H22) + DTgrdTEL(X, Y) + Chr$(&H22)
            'Else
            '    TEMP = TEMP + Chr$(&H22) + DTgrdTEL(X, Y) + Chr$(&H22) + ","
            'End If
            '文字列から前後の空白文字＆CRLFを外す
            strTemp = RemoveSpCrlf(DTgrdTEL(X, Y))
            If X = 7 Then
                TEMP = TEMP + Chr$(&H22) + strTemp + Chr$(&H22)
            Else
                TEMP = TEMP + Chr$(&H22) + strTemp + Chr$(&H22) + ","
            End If
            'AZUMA 修正 END (VER629)
        Next X
        Print #1, TEMP
    Next Y


    pubCARDFilename = CommonDialog1.FileName
    '---------------- mainのウインドウにファイル名を追加する--------------
    'AZUMA 修正 START (VER624)
    'MAIN.Caption = "JACKIN " + pubDestination + pubCARDFilename 'ファイル名を表示
    'MAIN.Caption = "JACKIN2013 カードリスト " + pubDestination + pubCARDFilename 'ファイル名を表示     'AZUMA 削除 (VER658)
    MAIN.Caption = "カードリスト " + pubDestination + pubCARDFilename 'ファイル名を表示          'AZUMA 追加 (VER658)
    'AZUMA 修正 END (VER624)
    TELNUM.Caption = "電話リスト " + pubDestination + pubCARDFilename 'ファイル名を表示

    GoTo L_SAVE_click_END

LSAVE_click_ERR:

    MsgBox ("正常に書き込みができません")

L_SAVE_click_END:

    Close #1

End Sub

'AZUMA 追加 START (VER624)
'*************************************************************
'*  文字列から前後の空白文字と改行（CRLF）を外す
'*************************************************************
Private Function RemoveSpCrlf(ByVal vstrData As String) As String
    Dim strTemp As String

    strTemp = Trim(vstrData)
    strTemp = Replace(strTemp, vbcr, "")
    strTemp = Replace(strTemp, vblf, "")
    
    RemoveSpCrlf = strTemp
End Function
'AZUMA 追加 END (VER624)



'*************************************************************
'*
'*      編集→カード メニュー選択時
'*  ACTION:カード登録ファイル編集ウインドウを開く
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuSetcard_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
    'AZUMA 修正 START (VER624)
    'SETCARD.Show vbModal
    SETCARD.Show
    'AZUMA 修正 END (VER624)
    
End Sub

'*************************************************************
'*
'*      設定→通信ポート メニュー選択時
'*  ACTION:通信ポート設定ウインドウを開く
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuSetcom_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
    SETCOM.Show vbModal '通信ポート設定ﾀﾞｲｱﾛｸﾞﾎﾞｯｸｽ表示
End Sub


Private Sub mnuSettag2_Click()
    
    'AZUMA 追加 START (VER625)
    If pubCOMSELECT = "" Then
        '未選択
        Call MsgBox("ユニットと接続されていません", vbCritical)
        Exit Sub
    End If
    'AZUMA 追加 START (VER625)
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)

    SETTAGTOUNIT.Show vbModal 'カード情報をユニットに設定ﾀﾞｲｱﾛｸﾞﾎﾞｯｸｽ表示

End Sub


'AZUMA 削除 START (VER607)
''*************************************************************
''*
''*      設定→ｶｰﾄﾞ登録ファイル情報をユニットに設定 メニュー選択時
''*  ACTION:ユニットにｶｰﾄﾞ登録ファイル情報を設定
''*
''*   OUT:none    IN:none
''*   著者：KSC  作成：99.5.14   変更：
''*************************************************************
'
'Private Sub mnuSettag_Click()
'
'    '*********** UNIT の受信エラーを防ぐ ***********
'    resoponse = 0 '問い合わせメッセージの結果をリセット
'
'    '  MAIN.MSComm.Output = "@" + "*" + C_GETREVISION$
'
'    TEMP = MsgBox("現在ユニットに設定されている情報は上書きされ消去されます。よろしいですか？", vbExclamation + vbOKCancel)
'
'    If TEMP = vbCancel Then
'        GoTo L_SETTAGEND
'    End If
'
'    For Y = 1 To 2000
'
'        '----CARD TAG VALUE ﾁｪｯｸ-----
'        On Error GoTo L_VALUEERR
'        TEMP = Val(DTgrdCARD(8, Y))
'
'        '----PASSWORD ﾁｪｯｸ-----
'        On Error GoTo L_PASSWORDERR
'        TEMP = Val(DTgrdCARD(9, Y))
'
'        '----CARD STATUS ﾁｪｯｸ-----
'        On Error GoTo L_STATUSERR
'        dum$ = DTgrdCARD(11, Y)
'
'        Select Case dum$
'
'            Case "未使用"
'            Case "通常"
'            Case "ﾏｽﾀｰ"
'            Case "中断"
'            Case "ｾﾙﾌ"  'AZUMA 追加 (VER607)
'            Case ""
'
'            Case Else
'            GoTo L_STATUSERR
'        End Select
'
'    Next Y
'
'    On Error GoTo 0
'    GoTo L_SETTAGOUTPUT
''--------ERROR MESSAGE---------------------
'L_VALUEERR:
'    response = MsgBox(Str(Y) + "行の固有番号にｴﾗｰがあります", vbExclamation)
'    GoTo L_SETTAGEND
'
'L_PASSWORDERR:
'    response = MsgBox(Str(Y) + "行の暗証番号にｴﾗｰがあります", vbExclamation)
'    GoTo L_SETTAGEND
'
'L_STATUSERR:
'    response = MsgBox(Str(Y) + "行のｶｰﾄﾞ種類にｴﾗｰがあります", vbExclamation)
'    GoTo L_SETTAGEND
''------------------------------------------
'
'L_SETTAGOUTPUT:
'
'    If Left$(pubUNITREVISION$(1), 2) = "HT" Then
'        GoTo L_SETTAG_HANDYTERMINAL
'    End If
'
'    '--------------------- JACKIN用 ｶｰﾄﾞ情報設定ルーチン---------------
'    For ID = 1 To 16
'
'        If pubUNITREVISION$(ID) <> "" Then
'
'            '-------------- カード情報を個別設定モードで設定時 ジャンプ -------
'            If SOPTION.Check5.Value = 1 Then GoTo L_MNUSETTAGKOBETU 'チェック時ジャンプ
'
'            '----- 100mS WAIT ------
'            usrWait10ms (1) '100mS WAIT
'
'            ASUML = 0
'            ASUMH = 0
'
'            '---- MESSAGE WINDOW SET ----
'
'            MESSAGE.ProgressBar1.Min = 0
'            MESSAGE.ProgressBar1.Max = 2000
'            MESSAGE.Visible = True
'
'            MESSAGE.Label1 = pubUNITIDNAME$(ID) + "にカード情報を設定しています"
'            MESSAGE.Label2 = "一括設定モード"
'
'            '--- 送信バッファが空になるまで待つ -----
'            Do While MSComm.OutBufferCount <> 0
'                dummy = DoEvents() '割り込みルーチンを処理
'            Loop
'
'            MAIN.MSComm.Output = "@" + Chr$(ID) + C_DOWNLOADTAGDATABASE$
'
'            For Y = 1 To 2000
'
'                MESSAGE.ProgressBar1.Value = Y
'
'                dummy = DoEvents() '割り込みを許す
'
'                ReDim SENDDATA(6) As Byte
'
'                '---TAG VALUE SET ---
'                AMOD = Val(DTgrdCARD(8, Y))
'                For i = 0 To 3
'                    SYO = AMOD \ (256 ^ (3 - i))
'                    AMOD = AMOD Mod (256 ^ (3 - i))
'                    SENDDATA(3 - i) = SYO
'                Next i
'
'                '--- TAG STATUS ---
'                If DTgrdCARD(11 + ID, Y) = "-" Or DTgrdCARD(11 + ID, Y) = "－" Then
'                    SENDDATA(4) = 1
'                Else
'                    Select Case DTgrdCARD(11, Y)
'
'                    Case "通常"
'                        SENDDATA(4) = 2
'                    'AZUMA 修正 START (VER607)
'                    'Case "ﾏｽﾀｰ"
'                    '    SENDDATA(4) = 3
'                    'Case "中断"
'                    '    SENDDATA(4) = 1
'                    Case "ﾏｽﾀｰ"     '旧バージョン対応（ﾏｽﾀｰも通常にする）
'                        SENDDATA(4) = 2
'                    Case "中断"
'                        SENDDATA(4) = 3
'                    Case "ｾﾙﾌ"      'ICｶｰﾄﾞｾﾙﾌ登録
'                        SENDDATA(4) = 1
'                    'AZUMA 修正 END (VER607)
'                    Case ""
'                        SENDDATA(4) = 0
'                    Case Else
'                        SENDDATA(4) = 0
'                    End Select
'                End If
'
'                '--- TAG PIN ---
'                SENDDATA(5) = Val(DTgrdCARD(9, Y)) Mod 256 '9項目めを設定
'                SENDDATA(6) = Val(DTgrdCARD(9, Y)) \ 256   '10項目めを設定
'
'                '--- CHECK SUM ---
'
'                ASUML = ASUML Xor SENDDATA(2) Xor SENDDATA(0) Xor SENDDATA(4) Xor CByte(Y Mod 256) Xor SENDDATA(5)
'                 '------
'
'                ASUMH = ASUMH Xor SENDDATA(3) Xor SENDDATA(1) Xor 0 Xor CByte(Y \ 256) Xor SENDDATA(6)
'
'                MAIN.MSComm.Output = SENDDATA
'            Next Y
'
'            ReDim SENDDATA(1) As Byte
'
'            SENDDATA(0) = ASUML
'            SENDDATA(1) = ASUMH
'            MAIN.MSComm.Output = SENDDATA
'
'            '--- Check download status ---
'
'            '------- 100mS WAIT
'            usrCLEARTIMER
'
'            RESPONSEWAITTIME = SOPTION.Text6
'
'            Do While pubTimer10ms < (RESPONSEWAITTIME / 10)
'
'                dummy = DoEvents() '割り込みルーチンを処理
'            Loop
'
'            MAIN.MSComm.Output = "@" + Chr$(ID) + C_GETDOWNLOADSTATUS$
'
'            usrRECDATA
'
'            If pubRCVCMD <> 115 Or pubRCVDATA(0) <> CCMD_OK Then '問い合わせコマンドに応答が異常の場合
'L_MNUSETTAGKOBETU:
'
'                '---- ユニットに対して個別設定を試みる -----
'                MAIN.MSComm.Output = "@" + Chr$(ID) + C_CLEARTAGDATABASE$
'
'                usrRECDATA
'
'                If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合
'
'                    GoTo L_MNUSETTAGUNITERROR
'                End If
'
'                ReDim SENDDATA(8) As Byte
'                MESSAGE.ProgressBar1.Min = 0
'                MESSAGE.ProgressBar1.Max = pubCARDMaxY
'                MESSAGE.Visible = True
'
'                MESSAGE.Label1 = pubUNITIDNAME$(ID) + "にカード情報を設定しています"
'
'                For Y = 1 To pubCARDMaxY '各Y番号毎に設定を行う
'                    MESSAGE.Label2 = "個別設定モード" + Str(Y) + "/" + Str(pubCARDMaxY)
'                    MESSAGE.ProgressBar1.Value = Y
'
'                    '------ 各項目のデーターを設定 ------
'
'                    '---TAG VALUE SET ---
'                    AMOD = Val(DTgrdCARD(8, Y))
'                    For i = 0 To 3
'                       SYO = AMOD \ (256 ^ (3 - i))
'                       AMOD = AMOD Mod (256 ^ (3 - i))
'                       SENDDATA(3 - i) = SYO
'                    Next i
'
'                    '--- TAG STATUS ---
'                    If DTgrdCARD(11 + ID, Y) = "-" Or DTgrdCARD(11 + ID, Y) = "－" Then
'                        SENDDATA(4) = 1
'                    Else
'                        Select Case DTgrdCARD(11, Y)
'
'                        Case "通常"
'                            SENDDATA(4) = 2
'                        'AZUMA 修正 START (VER607)
'                        'Case "ﾏｽﾀｰ"
'                        '    SENDDATA(4) = 3
'                        'Case "中断"
'                        '    SENDDATA(4) = 1
'                        Case "ﾏｽﾀｰ"     '旧バージョン対応（ﾏｽﾀｰも通常にする）
'                            SENDDATA(4) = 2
'                        Case "中断"
'                            SENDDATA(4) = 3
'                        Case "ｾﾙﾌ"      'ICｶｰﾄﾞｾﾙﾌ登録
'                            SENDDATA(4) = 1
'                        'AZUMA 修正 END (VER607)
'                        Case ""
'                            SENDDATA(4) = 0
'                        Case Else
'                            SENDDATA(4) = 0
'                        End Select
'                    End If
'
'                    '--- tag position set ----
'                    SENDDATA(5) = Y Mod 256
'                    SENDDATA(6) = Y \ 256
'
'                    '--- TAG PIN ---
'                    SENDDATA(7) = Val(DTgrdCARD(9, Y)) Mod 256 '9項目めを設定
'                    SENDDATA(8) = Val(DTgrdCARD(9, Y)) \ 256   '10項目めを設定
'
'                    '---- ADD A TAG OUTPUT ---
'
'                    If Val(DTgrdCARD(8, Y)) <> 0 Then 'TAG VALUE が０のときはパス
'
'                        MAIN.MSComm.Output = "@" + Chr$(ID) + C_ADDATAG$
'                        MAIN.MSComm.Output = SENDDATA
'
'                        usrRECDATA
'
'                        If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合
'                            GoTo L_MNUSETTAGUNITERROR
'                        End If
'                     End If 'TAG VALUE が０のときはパスのEND IF
'                Next Y
'
'                GoTo L_MNUSETTAGUNITNEXT
'
'L_MNUSETTAGUNITERROR:
'                response = MsgBox(pubUNITIDNAME$(ID) + "に正常にｶｰﾄﾞ情報をセットできませんでした" + vbcr + "続行しますか", vbExclamation + vbYesNo)
'                If response = vbNo Then
'                    Exit For
'                End If
'            End If   '問い合わせコマンドに応答が異常の場合
'
'L_MNUSETTAGUNITNEXT:
'        End If ' pubUNITREVISION$(ID)<>"" のENDIF
'    Next ID
'
'    '---- 結果によってメッセージを変える -----
'    If response = 0 Then
'        response = MsgBox("すべてのユニットにｶｰﾄﾞ情報をセットしました", vbInformation)
'    End If
'
'    GoTo L_SETTAGEND
'    '------------ JACKINｶｰﾄﾞ設定ルーチン終了-------------
'
'
'    '------------ HANDY TERMINAL ｶｰﾄﾞ設定ルーチン-------------
'    ';     （h）ｶｰﾄﾞ情報の設定 (ADD A TAG)
'    ';      Ｐ→Ｃ： 「@ UNITID 83
'    ';           <TAG VALUE>      4BYTE
'    ';                   ; 10000-387420489 1610612736-1879048191
'    ';           <TAG STATUS>     1BYTE  (0-3)
'    ';           <TAG POSITION>   2BYTE  (0-2000)
'    ';           <TAG PIN>    2BYTE  (0-65535)
'    ';      Ｃ→Ｐ： 「！ UNITID 100 RESPONSECODE
'
'
'L_SETTAG_HANDYTERMINAL:
'
'    ID = 1
'    '---- MESSAGE WINDOW SET ----
'
'    MESSAGE.ProgressBar1.Min = 0
'    MESSAGE.ProgressBar1.Max = pubCARDMaxY
'    MESSAGE.Show vbModal
'
'    For Y = 1 To pubCARDMaxY    ' 設定ｶｰﾄﾞのＦＯＲ
'        MESSAGE.ProgressBar1.Value = Y
'        MESSAGE.Label1 = pubUNITIDNAME$(ID) + "にｶｰﾄﾞ情報を設定しています"
'        MESSAGE.Label2 = ""
'
'        ReDim SENDDATA(8) As Byte
'
'        '---TAG VALUE SET ---
'        AMOD = Val(DTgrdCARD(8, Y))
'        For i = 0 To 3
'            SYO = AMOD \ (256 ^ (3 - i))
'            AMOD = AMOD Mod (256 ^ (3 - i))
'            SENDDATA(3 - i) = SYO
'        Next i
'
'        '--- TAG STATUS ---
'        If DTgrdCARD(11 + ID, Y) = "-" Or DTgrdCARD(11 + ID, Y) = "－" Then
'            SENDDATA(4) = 1
'        Else
'            Select Case DTgrdCARD(11, Y)
'
'            Case "通常"
'                SENDDATA(4) = 2
'            'AZUMA 修正 START (VER607)
'            'Case "ﾏｽﾀｰ"
'            '    SENDDATA(4) = 3
'            'Case "中断"
'            '    SENDDATA(4) = 1
'            Case "ﾏｽﾀｰ"     '旧バージョン対応（ﾏｽﾀｰも通常にする）
'                SENDDATA(4) = 2
'            Case "中断"
'                SENDDATA(4) = 3
'            Case "ｾﾙﾌ"      'ICｶｰﾄﾞｾﾙﾌ登録
'                SENDDATA(4) = 1
'            'AZUMA 修正 END (VER607)
'            Case ""
'                SENDDATA(4) = 0
'            Case Else
'                SENDDATA(4) = 0
'            End Select
'        End If
'
'        '--- TAG POSITION -------
'        SENDDATA(5) = Y Mod 256
'        SENDDATA(6) = Y \ 256
'
'        PINCODE = Val(DTgrdCARD(9, Y))
'
'        If PINCODE < 0 Then
'            PINCODE = PINCODE + 65536
'        End If
'
'        '--- TAG PIN ---
'        SENDDATA(7) = (PINCODE) Mod 256 '9項目め MOD 256 を設定
'        SENDDATA(8) = (PINCODE) \ 256   '9項目め \   256 を設定
'
'        MAIN.MSComm.Output = "@" + Chr$(ID) + C_ADDATAG$
'
'        MAIN.MSComm.Output = SENDDATA
'
'        '--- CMD OK の受信 -----
'        For II = 1 To 5
'
'            usrRECDATA
'            If pubRCVCMD = 100 Then
'                GoTo L_SETTAG9
'            End If
'        Next
'
'L_SETTAG9:
'    Next Y
'
'L_SETTAGEND:
'    MESSAGE.Visible = False
'
'End Sub
'AZUMA 削除 END (VER607)


'*************************************************************
'*
'*      編集→項目 メニュー選択時
'*  ACTION:項目設定ウインドウを開く
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuSetterm_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)

    SETTERM.Show vbModal
    

End Sub

'*************************************************************
'*
'*      設定→ユニット メニュー選択時
'*  ACTION:ユニット設定ウインドウを開く
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuSetunit_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
    'AZUMA 修正 START (VER620)
    'SETUNIT.Show vbModal
    SETUNIT.Visible = True
    'AZUMA 修正 END (VER620)
End Sub

'*************************************************************
'*
'*      設定→ｵﾌﾟｼｮﾝ メニュー選択時
'*  ACTION:オプション設定ウインドウを開く
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuOption_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
    SOPTION.Show vbModal


End Sub

'*************************************************************
'*
'*      設定→ユニット名 メニュー選択時
'*  ACTION:ユニット名 設定ウインドウを開く
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub mnuSetunitname_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    'AZUMA 追加 END (VER624)
    
    UNITNAME.Show vbModal
End Sub

Private Sub mnuPrint_Click()
    '---------- 印刷の設定ダイアログを表示---------
    'CommonDialog1.Flags = 0
    CommonDialog1.CancelError = True
    On Error GoTo LENDmenuprint
    
    Printer.TrackDefault = True
    CommonDialog1.Orientation = GetSetting("JACKIN", "PRINTER", "ORIENTATION", 2) 'ランドスケープ　デフォルト横
    
    CommonDialog1.Flags = cdlPDNoSelection + cdlPDUseDevModeCopies + cdlPDHidePrintToFile + cdlPDReturnIC '選択したプリンタの名前を返す
    CommonDialog1.ShowPrinter 'プリンタ設定ダイアログを開く
    
    Printer.Orientation = CommonDialog1.Orientation
    SaveSetting "JACKIN", "PRINTER", "ORIENTATION", CommonDialog1.Orientation '縦横をセーブ
    
     
    
    
    a = Printer.DeviceName
    
    NumCopies = CommonDialog1.Copies
    For pagenumber = 1 To NumCopies
    
        Screen.MousePointer = vbHourglass
    
        '--------- 用紙の幅を測定 --------------
    
        If GridWidthRate = 0 Then
            grdwidthX = 1000
            For X = 0 To 27
                If X = 0 Or (Sgn(X) * SOPTION.CheckItem(Abs(X - 1)).Value) = 1 Then
                    grdwidthX = grdwidthX + grdCard.ColWidth(X)
                End If
            Next
            GridWidthRate = (Printer.ScaleWidth - 1000) / grdwidthX - 0.01 '0.01は右側ラインのため
        End If
    
        If GridWidthRate > 1 Then GridWidthRate = 1 '　サイズ最大１を超えさせない
    
            With Printer.Font
                .Name = "ＭＳ ゴシック"
                .Size = 8 * GridWidthRate
                .Bold = False
            End With
    
    
            ' Printer.ScaleWidth = Printer.ScaleWidth * GridWidthRate + 10 ' グリッドの幅を横幅に設定 10は最右の線用
    
            '---------- 表のプリント -----------
            
            MAXX = (Printer.ScaleWidth)
            MAXY = (Printer.ScaleHeight)
            Y = 0
            DYSTART = 1000
            DY = DYSTART
            '------------ タイトル、時間を表示 --------
            For Y = 1 To pubCARDMaxY
                DX = 1000
                If DY = DYSTART Then
                '---- タイトルを書く ----------
                    Printer.CurrentX = DX
                    Printer.CurrentY = DY
                    Printer.Print "JACKIN カード登録情報", Now
                    DY = DY + 400
    
                    For X = 0 To 27
                        If X = 0 Or (Sgn(X) * SOPTION.CheckItem(Abs(X - 1)).Value) = 1 Then
                           
                           Printer.Line (DX, DY)-(DX + grdCard.ColWidth(X) * GridWidthRate, DY + grdCard.RowHeight(Y) * GridWidthRate), vbWhite, BF
                           Printer.Line (DX, DY)-(DX + grdCard.ColWidth(X) * GridWidthRate, DY + grdCard.RowHeight(Y) * GridWidthRate), , B
                           Printer.CurrentX = DX + 10
                           Printer.CurrentY = DY + 10
                           Printer.Print DTgrdCARD(X, 0)
                           DX = DX + grdCard.ColWidth(X) * GridWidthRate
                        End If
                    Next
                    DY = DY + grdCard.RowHeight(0) * GridWidthRate
            
                End If
                '---- 表を書く ----------
                DX = 1000
                For X = 0 To 27
                    If X = 0 Or (Sgn(X) * SOPTION.CheckItem(Abs(X - 1)).Value) = 1 Then
                       Printer.Line (DX, DY)-(DX + grdCard.ColWidth(X) * GridWidthRate, DY + grdCard.RowHeight(Y) * GridWidthRate), vbWhite, BF
                       Printer.Line (DX, DY)-(DX + grdCard.ColWidth(X) * GridWidthRate, DY + grdCard.RowHeight(Y) * GridWidthRate), , B
                       Printer.CurrentX = DX + 10
                       Printer.CurrentY = DY + 5
                       
                       If (X = pubVALID_TERM) And (X <> 0) And ((Len(DTgrdCARD(X, Y)) \ 35) > 1) Then
                         For i = 1 To (Len(DTgrdCARD(X, Y)) \ 35)
                           Printer.Print Mid$(DTgrdCARD(X, Y), 1 + (i - 1) * 35, 35) '複数行の印刷
                           Printer.CurrentY = DY + 5 + i * (grdCard.RowHeight(Y) / (Len(DTgrdCARD(X, Y)) \ 35)) * GridWidthRate
                           Printer.CurrentX = DX + 10
                         Next i
                       Else
                           Printer.Print DTgrdCARD(X, Y) '1行の印刷
                       End If
                       DX = DX + grdCard.ColWidth(X) * GridWidthRate
                    End If
                Next
                DY = DY + grdCard.RowHeight(Y) * GridWidthRate
    
                '---- 下部の残りが500以下もしくは次の行印刷後500以下になったらページを変える
    
                If (DY > (MAXY - 500)) Or ((Y <> pubCARDMaxY) And (DY + grdCard.RowHeight(Y + 1) * GridWidthRate) > (MAXY - 500)) Then
                    DY = DYSTART
                    Printer.EndDoc
               
                    Printer.Orientation = CommonDialog1.Orientation
                
                    With Printer.Font
                        .Name = "ＭＳ ゴシック"
                        .Size = 8 * GridWidthRate
                        .Bold = False
                    End With
            
                End If
                DoEvents
            Next Y
    
            Printer.EndDoc
    
            Screen.MousePointer = vbDefault
    
        Next pagenumber ' 印刷部数のNEXT
    'Printer.ScaleWidth = TempPrinterScalewidth


LENDmenuprint:

End Sub

'*************************************************************
'*
'*      通行→通行記憶の読み込み メニュー選択時
'*  ACTION:通行記憶の読み込みウインドウを開く
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub mnuDownload_Click()
    
    'AZUMA 追加 START (VER624)
    'スピードカード設定中は強制終了する
    Call CheckSpeed
    
    On Error Resume Next
    'AZUMA 追加 END (VER624)
    
    DOWNLOAD.Show vbModal

End Sub


'*************************************************************
'*
'*
'*  ACTION:デフォルトの初期化ファイルを書き込む
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub SAVECFGINI()
                
    SaveSetting "JACKIN", "Startup", "Version", "4.0.0"
    SaveSetting "JACKIN", "Startup", "Savetime", Now
    SaveSetting "JACKIN", "Startup", "ComLocalNo", "1"  '通信ポート書き込み
    SaveSetting "JACKIN", "Startup", "ComModemNo", "1"  'MODEM通信ポート書き込み
    SaveSetting "JACKIN", "Startup", "ComPiafsNo", "1"  'PIAFS通信ポート書き込み    'AZUMA 追加 (VER620)
    SaveSetting "JACKIN", "Startup", "ComVpnNo", "1"    'VPN通信ポート書き込み      'AZUMA 追加 (VER620)
    'SaveSetting "JACKIN", "Startup", "CommportBaud", " 9600" '通信ボーレート書き込み   'AZUMA 削除 (VER644)
    SaveSetting "JACKIN", "Startup", "CommportBaud", "9600" '通信ボーレート書き込み     'AZUMA 追加 (VER644)
    SaveSetting "JACKIN", "Startup", "CardSetUnit", "1"   '設定用ユニット
    SaveSetting "JACKIN", "SOPTION", "Check1", "0"  '立ち上げ時にｶｰﾄﾞﾌｧｲﾙを自動で読み込むチェック
    SaveSetting "JACKIN", "SOPTION", "Check2", "0"  '0:ﾘｱﾙﾀｲﾑｱｸｾｽﾚﾎﾟｰﾄを作成しない
    SaveSetting "JACKIN", "SOPTION", "Check3", "1" 'ﾘｱﾙﾀｲﾑアクセスで一定時間後に画像を消去する
    SaveSetting "JACKIN", "SOPTION", "Check5", "1" 'ｶｰﾄﾞ情報をユニットに設定時 個別設定モードを使用せず一括設定モード
    'AZUMA 修正 START (VER624)
    'SaveSetting "JACKIN", "SOPTION", "Check9", "1" 'ｽﾋﾟｰﾄﾞカード設定機能有効
    SaveSetting "JACKIN", "SOPTION", "Check9", "0" 'ｽﾋﾟｰﾄﾞカード設定機能有効
    'AZUMA 修正 END (VER624)
    
    'AZUMA 修正 START (VER624)
    'SaveSetting "JACKIN", "SOPTION", "Text1", "C:\Program Files\JACKIN\sample\サンプル.CRD" '立ち上げ時に読み込むｶｰﾄﾞﾌｧｲﾙ
    SaveSetting "JACKIN", "SOPTION", "Text1", App.Path & "\JKDATA.CRD" '立ち上げ時に読み込むｶｰﾄﾞﾌｧｲﾙ
    'AZUMA 修正 START (VER624)
    SaveSetting "JACKIN", "SOPTION", "Text2", "C:\Program Files\JACKIN\sample"  'リアルタイム表示時の画像格納デイレクトリ
    SaveSetting "JACKIN", "SOPTION", "Text3", "C:\JACKIN月報"  '記憶アクセスレポートの収納ﾃﾞｲﾚｸﾄﾘ
    SaveSetting "JACKIN", "SOPTION", "Text4", "C:\Program Files\JACKIN\sample"  'ﾘｱﾙﾀｲﾑアクセスレポートの収納ﾃﾞｲﾚｸﾄﾘ
    SaveSetting "JACKIN", "SOPTION", "Text5", "10"  'ﾘｱﾙﾀｲﾑアクセスで一定時間後に画像を消去する場合の時間
    'AZUMA 修正 START (VER638)
    'SaveSetting "JACKIN", "SOPTION", "Text7", "ATE0F0W0\N5%C0\A0S0=1"  'ﾓﾃﾞﾑの初期化ﾃﾞｰﾀｰを設定
    SaveSetting "JACKIN", "SOPTION", "Text7", "ATQ0E0S0=10S30=60"  'ﾓﾃﾞﾑの初期化ﾃﾞｰﾀｰを設定
    'AZUMA 修正 END (VER638)
    
    SaveSetting "JACKIN", "SOPTION", "Option1", Str(SOPTION.Option1.Value)   '初期表示画面　通常
    SaveSetting "JACKIN", "SOPTION", "Option2", Str(SOPTION.Option2.Value)   '　：　リアルタイム
    SaveSetting "JACKIN", "SOPTION", "Option3", Str(SOPTION.Option3.Value)   '　：　出退社
    SaveSetting "JACKIN", "SOPTION", "Option4", Str(SOPTION.Option4.Value)   '　：　在室
    
    '----- UNITNAMEの記憶 -------
    For i = 1 To 16
        SaveSetting "JACKIN", "UNITNAME", "UNITNAME" + Str(i), "Unit ID" + Str(i)
    Next
          
    '------------------ 出退社表示の記憶---------------
    SaveSetting "JACKIN", "SOPTION", "Text_ABSENTGRID_COLS", "4"  '出退社表示表示列数を書き込む
    
    For i = 0 To 3
       SaveSetting "JACKIN", "ABSENT", "ABSENTGRIDCOLWIDTH" + Str(i), "3060"
    Next



    '----- 出退社ユニットの記憶 -------
    For i = 0 To 15
        SaveSetting "JACKIN", "SOPTION", "ABSENTUNITGRID" + Str(i), "－" '"出社","退社","-" 設定記録
    Next

    '------------------ 在室表示の記憶---------------
    
    '----　最大検出ユニットの記憶
    'AZUMA 修正 START (VER624)
    'SaveSetting "JACKIN", "SOPTION", "TextUNITMAX", "4"  'UNITMAXを書き込む
    SaveSetting "JACKIN", "SOPTION", "TextUNITMAX", "1"  'UNITMAXを書き込む
    'AZUMA 修正 END (VER624)
    '----　パスワードの記憶
    SaveSetting "JACKIN", "SOPTION", "TextPASSWORD", ""  'Passwordを書き込む (何もなし）
    SaveSetting "JACKIN", "SOPTION", "TextPASSWORD2", ""  'Passwordを書き込む (何もなし）
    
    '----出退社表示の表の幅記憶 ------
    For i = 0 To ABSENT.ABSENTGRID.Cols - 1
        SaveSetting "JACKIN", "ABSENT", "ABSENTGRIDCOLWIDTH", 3060  'セルの幅を書き込む
    Next
    
    '--------- 印刷内容の項目の記憶　-------
    For i = 0 To 26
        SOPTION.CheckItem(i).Value = "1"
    Next i

             
    '--------- 自動記録の記憶　-------
    SaveSetting "JACKIN", "SOPTION", "CHECKRECORDTIME", "0" '自動記録するかどうかのチェック
    SaveSetting "JACKIN", "SOPTION", "RECORDTIME", "18:00" '自動記録する時刻
    SaveSetting "JACKIN", "SOPTION", "PERIODMONTH", "1" '月間レポートの区切り日
 
    'AZUMA 追加 START (VER620)
    '--------- 応答時間を書き込む　-------
    SaveSetting "JACKIN", "SOPTION", "RESPONSETIME", "200" '応答時間を書き込む
    'AZUMA 追加 END (VER620)
 
End Sub

'AZUMA 追加 START (VER638)
Private Sub TimerWait_Timer()
    
    '待ち時間計測用のタイマーをカウントアップする
    'AZUMA 修正 START (VER657)
    'If pubTimer10msWait < 1000 Then
    If pubTimer10msWait < 5000 Then
    'AZUMA 修正 END (VER657)
        pubTimer10msWait = pubTimer10msWait + 1
    End If
    
End Sub
'AZUMA 追加 END (VER638)

'*************************************************************
'*
'*
'*  ACTION:マウスの位置の読み込み タイマの設定を行なう
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub tmrMAIN_Timer()

    'mouse_col = grdCard.MouseCol       'AZUMA 削除 (VER625)
    'mouse_row = grdCard.MouseRow       'AZUMA 削除 (VER625)
    
    'DOWNLOADmouse_col = DOWNLOAD.grdLoad.MouseCol      'AZUMA 削除 (VER625)
    'DOWNLOADmouse_row = DOWNLOAD.grdLoad.MouseRow      'AZUMA 削除 (VER625)
    
    'AZUMA 削除 START (VER638)
    'REALTIMEmouse_col = REALTIME.grdReal.MouseCol
    'REALTIMEmouse_row = REALTIME.grdReal.MouseRow
    'AZUMA 削除 END (VER638)
    
    DIALmouse_col = DIALUP.grdDial.MouseCol
    DIALmouse_row = DIALUP.grdDial.MouseRow
    
    STATUSmouse_col = SETSTATUS.grdStatus.MouseCol
    STATUSmouse_row = SETSTATUS.grdStatus.MouseRow
    
    'TELNUMmouse_col = TELNUM.grdTEL.MouseCol           'AZUMA 削除 (VER625)
    'TELNUMmouse_row = TELNUM.grdTEL.MouseRow           'AZUMA 削除 (VER625)
    
    usrSETTIMER10MS

End Sub

Private Sub tmrVALIDDATE_Timer()

    '-------有効期間のチェックを実施----------
    If pubVALIDDATEminute <> Minute(Now) Then
        usrCHECKVALIDDATE
    End If
End Sub

'*************************************************************
'*
'*      有効期間設定
'*  ACTION:1分毎に呼ばれる　VALIDDATEに従いカード有効・無効を設定
'*
'*   INPUT:timer ,有効期間の項目
'*   OUTPUT: ユニットへ設定
'*   著者：KSC  作成：2001.6.17   変更：
'*************************************************************
Public Sub usrCHECKVALIDDATE()
    If pubVALIDDATEtoday = Day(Now) Then   'すでにpubVALIDDATEstart,pubVALIDDATEend設定時は
        '-------- 時刻が一致したらユニットのカード有効・無効を設定する------
  
        Erase pubVALIDTIMEUNITIDNOW            ' 今回のアクセスで設定したかどうかの判断　vbYes=設定済み
    
        For i = 0 To (pubVALIDTIMEMaxNUM - 1)
            If pubVALIDTIME(i, 1) <= Format(Now, "yyyy/mm/dd hh:nn:ss") And _
                pubVALIDTIME(i, 2) > Format(Now, "yyyy/mm/dd hh:nn:ss") Then '(i,1)=STARTTIME (i,2)=ENDTIME
                '--------------有効設定を行う----------------
                pubVALIDTIMEColor = 0
                For NumVALIDUNITID = 1 To 16
                    pubVALIDTIMEY = pubVALIDTIME(i, 0) '番号を設定
                    If pubUNITREVISION$(NumVALIDUNITID) <> "" Then
                        If pubVALIDTIMEUNITID(pubVALIDTIMEY, NumVALIDUNITID) <> vbYes Then 'まだ有効設定されていない場合
                    
                            If grdCard.TextMatrix(pubVALIDTIMEY, 11 + NumVALIDUNITID) = "○" Then 'ユニットがある場合
                                pubVALIDTIMEsuspend = vbNo '有効設定する
                            Else
                                pubVALIDTIMEsuspend = vbYes '無効設定する
                            End If
                            pubVALIDUNITID = NumVALIDUNITID
                            pubADDATAG  'タグ有効・無効を設定する
                            If pubVALIDDATEtoday = "" Then
                                GoTo L_SETEND '途中で編集された場合はすぐ終わる
                            End If
                            grdCard.Col = 11 + NumVALIDUNITID
                            grdCard.Row = pubVALIDTIMEY
                            If pubRCVDATA(0) <> CCMD_OK Then    '受信コマンドがCMD_OKでないとき
                                grdCard.CellBackColor = vbMagenta   '正常でないため項目を赤表示
                                pubVALIDTIMEColor = vbMagenta       'エラーを設定
                     
                            Else '受信コマンドがOKの時
                                grdCard.CellBackColor = vbGreen   '正常項目を緑表示
                                pubVALIDTIMEUNITID(pubVALIDTIMEY, NumVALIDUNITID) = vbYes      'すでに有効設定したことを覚えさせる。
                                pubVALIDTIMEUNITIDNOW(pubVALIDTIMEY) = vbYes         '今回のアクセスで設定した場合
                            End If
                        End If
                    End If   'pubUNITREVISION$(NumVALIDUNITID)のEnd If
                Next NumVALIDUNITID
                '-----------------　有効期間に色を設定---------
                grdCard.Col = pubVALID_TERM
                grdCard.Row = pubVALIDTIMEY
                If pubVALIDTIMEColor = vbMagenta Then
                    grdCard.CellBackColor = vbMagenta   '正常でないため項目を赤表示
                Else
                    grdCard.CellBackColor = vbGreen   '正常項目を緑表示
                End If
            Else
    
                pubVALIDTIMEY = pubVALIDTIME(i, 0) '番号を設定
                If pubVALIDTIMEUNITIDNOW(pubVALIDTIMEY) <> vbYes Then    'すでに設定されている場合は除外
                    '--------------無効設定を行う----------------
                    pubVALIDTIMEColor = 0
                    For NumVALIDUNITID = 1 To 16
                        pubVALIDTIMEY = pubVALIDTIME(i, 0) '番号を設定
                        If pubUNITREVISION$(NumVALIDUNITID) <> "" And _
                            grdCard.TextMatrix(pubVALIDTIMEY, 11 + NumVALIDUNITID) = "○" Then 'ユニットがある場合
                            If pubVALIDTIMEUNITID(pubVALIDTIMEY, NumVALIDUNITID) <> vbNo Then 'まだ無効設定されていない場合
                
                                pubVALIDTIMEsuspend = vbYes '無効設定する
                                pubVALIDUNITID = NumVALIDUNITID
                                pubADDATAG  'タグ有効・無効を設定する
                                If pubVALIDDATEtoday = "" Then GoTo L_SETEND '途中で編集された場合はすぐ終わる
                  
                                    grdCard.Col = 11 + NumVALIDUNITID
                                    grdCard.Row = pubVALIDTIMEY
                                    If pubRCVDATA(0) <> CCMD_OK Then    '受信コマンドがCMD_OKでないとき
                                        grdCard.CellBackColor = vbRed   '正常でないため項目を赤表示
                                        pubVALIDTIMEColor = vbRed       'エラーを設定
                                    
                                    Else '受信コマンドがOKの時
                                        grdCard.CellBackColor = &HFFFFC0         '正常項目を薄青表示
                                        pubVALIDTIMEUNITID(pubVALIDTIMEY, NumVALIDUNITID) = vbNo      'すでに有効設定したことを覚えさせる。
                                    End If
                                End If
                            End If   'pubUNITREVISION$(NumVALIDUNITID)のEnd If
                    Next NumVALIDUNITID
                    '-----------------　有効期間に色を設定---------
                    grdCard.Col = pubVALID_TERM
                    grdCard.Row = pubVALIDTIMEY
                    If pubVALIDTIMEColor = vbRed Then
                        grdCard.CellBackColor = vbRed   '正常でないため項目を赤表示
                    Else
                        grdCard.CellBackColor = &HFFFFC0         '正常項目を薄青表示
                    End If
                End If 'tempPubVALIDTIMENUNITIDの　Endif
            End If
        
L_VALIDTIMENEXT:
        Next i
    
L_VALIDTIMEEND:
  '-----------------------------------------------------------------------------
        pubVALIDDATEminute = Minute(Now) '有効・無効設定を行った後は1分毎にチェック

    Else   'pubVALIDDATEを設定する
 
        Screen.MousePointer = vbHourglass 'マウスに砂時計を表示

        pubVALIDDATEtoday = Day(Now) '日付を設定
        '----------本日の各カードのスタート時刻、終了時刻を設定--------------
        Erase pubVALIDTIME ' 配列をEMPTYにする
        Erase pubVALIDTIMEUNITID
        On Error GoTo L_SETERROR
    
        pubVALIDTIMENUM = 0
    
        For Y = 1 To pubCARDMaxY   'カード最大番号まで調査
            For i = ((Len(DTgrdCARD(pubVALID_TERM, Y)) \ 35) - 1) To 0 Step -1
    
                TEMPSTART = Format(Mid$(DTgrdCARD(pubVALID_TERM, Y), 2 + i * 35, 16) + ":00", "yyyy/mm/dd hh:nn:00")
                TEMPEND = Format(Mid$(DTgrdCARD(pubVALID_TERM, Y), 19 + i * 35, 16) + ":00", "yyyy/mm/dd hh:nn:00")
 
                '-------- 本日の場合は変数に設定を行う---------
                TEMPNOW = Format(Now, "yyyy/mm/dd hh:nn:ss")
                If Format(TEMPSTART, "yyyy/mm/dd") <= Format(TEMPNOW, "yyyy/mm/dd") And _
                    Format(TEMPNOW, "yyyy/mm/dd") <= Format(TEMPEND, "yyyy/mm/dd") Then
                    '--- pubVALIDTIME (pubVALIDTIMEnum,0)=Y ,1)=start ,2)=end
                    '　　　　　　　　　,3)=vbON(有効設定終了) or vbOFF(無効設定終了)
                    '--- もし　pubVALIDTIME (pubVALIDTIMEnum,0)=0であれば　そこでデータ終了
                    '---
                 
                    pubVALIDTIME(pubVALIDTIMENUM, 0) = Y            '固有番号を設定
                    pubVALIDTIME(pubVALIDTIMENUM, 1) = TEMPSTART    '開始時刻を設定
                    pubVALIDTIME(pubVALIDTIMENUM, 2) = TEMPEND      '終了時刻を設定
                    pubVALIDTIMENUM = pubVALIDTIMENUM + 1
                End If
                '-------- 日付が本日より古い場合は削除する---------
                If Format(TEMPEND, "yyyy/mm/dd") < Format(Now, "yyyy/mm/dd") Then
                    DTgrdCARD(pubVALID_TERM, Y) = Left$(DTgrdCARD(pubVALID_TERM, Y), i * 35) + _
                                              Right$(DTgrdCARD(pubVALID_TERM, Y), Len(DTgrdCARD(pubVALID_TERM, Y)) - (i + 1) * 35)
                    grdCard.TextMatrix(Y, pubVALID_TERM) = DTgrdCARD(pubVALID_TERM, Y)
                  
                    If grdCard.RowHeight(Y) >= 400 Then
                        grdCard.RowHeight(Y) = grdCard.RowHeight(Y) - 200
                    End If
                  
                    If grdCard.TextMatrix(Y, pubVALID_TERM) = "" Then
                        grdCard.Col = pubVALID_TERM
                        grdCard.Row = Y
                        grdCard.CellBackColor = vbWhite     '何もないときは色を白に戻す
                        For IX = 1 To 16
                            grdCard.Col = 11 + IX
                            grdCard.CellBackColor = vbWhite     '何もないときは色を白に戻す
                        Next IX
                    End If
                End If
            Next i
    
            GoTo L_SETERROREND

L_SETERROR:
            grdCard.Col = pubVALID_TERM
            grdCard.Row = Y
            If grdCard.Text <> "" Then
                grdCard.CellBackColor = vbRed
            End If
            Resume L_SETERROREND
L_SETERROREND:
        Next Y
 
        pubVALIDTIMEMaxNUM = pubVALIDTIMENUM
        Screen.MousePointer = vbDefault 'マウスを通常に戻す
    End If
L_SETEND:
End Sub




'*************************************************************
'*
'*      200mS毎にユニットからｶｰﾄﾞ情報読み取り
'*  ACTION:固有番号を読み取り
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub tmrSETCARD_Timer()
    
    'If SETCARD.Visible = True Then
        'SETCARD.ZOrder '最前面に表示
    
    'AZUMA 追加 START (VER614)
    If pubCOMSELECT = "" Then
        'ユニットと未接続の時はでる
        Exit Sub
    End If
    'AZUMA 追加 END (VER614)
    
    'AZUMA 追加 START (VER655)
    If lblSpeed.Visible = False And SETCARD.Visible = False Then
        'スピードカード設定中ではない＆カード登録編集画面が表示されていない時はでる
        Exit Sub
    End If
    'AZUMA 追加 END (VER655)

    '---------- 通信モードを固有番号取得モードに ----
    
    On Error GoTo L_TMRSETERROR
                             
    '端末からカード情報を得る
    MAIN.MSComm.Output = "@" + Chr$(pubCardSetUNIT) + C_GETTAG$
    On Error GoTo 0
    FGETACCESSRECORD = 10 - 1 '10byteを受信したら返るようにする

    usrRECDATA ' RETURN COMMAND
                          
    If pubRCVCMD = 98 Then
    
        Sum = 0
        For i = 0 To 3
           Sum = Sum + pubRCVDATA(i) * 256 ^ i
        Next
                              
        If Sum <> 0 Then
            For i = 1 To 3
    
                Beep
            Next
        
            SETCARD.Text1(8).Text = (Sum)
            'AZUMA 追加 START (VER607)
            '通常に設定
            SETCARD.CmbTagkind.ListIndex = 1
            'AZUMA 追加 END (VER607)
        End If
    End If
                  
    GoTo L_TMRSETEND
L_TMRSETERROR:
    TEMP = MsgBox("読み取りユニットにアクセスできません", vbCritical + vbOK)
    'tmrSETCARD.Enabled = False 'AZUMA 削除 (VER655)

L_TMRSETEND:
    'End If

End Sub

'AZUMA 追加 START (VER624)
'*************************************************************
'*  スピードカード設定が設定中の場合は終了させる
'*************************************************************
Private Sub CheckSpeed()
    If lblSpeed.Visible = True Then
        'スピードカード設定中の為、スピードカード設定を終了してpubKEYASCIIに「128」を設定する
        
        'スピードカード設定を終了させる
        Call EndSpeed
        
        '終了済みの場合はpubKEYASCII = 128に設定しておく
        pubKEYASCII = 128
        
    End If
End Sub
'AZUMA 追加 END (VER624)

'AZUMA 追加 START (VER624)
'*************************************************************
'*  スピードカード設定の強制終了
'*************************************************************
Private Sub EndSpeed()
    Dim iRow As Integer
    Dim iCol As Integer

    'アクティブセルを保持
    iRow = grdCard.Row
    iCol = grdCard.Col

    '全カード番号のセルを白設定
    grdCard.Col = 8
    'AZUMA 修正 START (VER638)
    'For Y = 1 To 2000
    For Y = 1 To K_CARDMAXNUM
    'AZUMA 修正 END (VER638)
        grdCard.Row = Y                 '行番号
        grdCard.CellBackColor = vbWhite '色を白色にする
    Next
    
    'アクティブセルを戻す
    grdCard.Row = iRow
    grdCard.Col = iCol
    
    'AZUMA 追加 START (VER625)
    'カードタイマーをオフする
    'MAIN.tmrSETCARD.Enabled = False    'AZUMA 削除 (VER655)
    'AZUMA 追加 END (VER625)
   
    If pubKEYASCII = 128 Then
        'CheckSpeedモジュールで終了済み(pubKEYASCIIが128に設定される事で判断する)の時は出る
        pubKEYASCII = 0
        Exit Sub
    End If

    'AZUMA 削除 START (VER653)
    ''カード設定画面を非アクティブにする
    'SETCARD.Form_Deactivate
    'AZUMA 削除 END (VER653)
    
    response = MsgBox("スピードカード設定を終了します。", vbOKOnly)
    
    '「スピードカード設定中」を非表示
    lblSpeed.Visible = False
End Sub
'AZUMA 追加 END (VER624)



