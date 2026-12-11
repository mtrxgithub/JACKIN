VERSION 5.00
Begin VB.Form SETCARD 
   BorderStyle     =   3  '固定ﾀﾞｲｱﾛｸﾞ
   Caption         =   "カード登録編集"
   ClientHeight    =   6870
   ClientLeft      =   2010
   ClientTop       =   765
   ClientWidth     =   8835
   Icon            =   "SETCARD.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'Z ｵｰﾀﾞｰ
   ScaleHeight     =   6870
   ScaleWidth      =   8835
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '画面の中央
   Begin VB.Frame frameNo 
      BorderStyle     =   0  'なし
      Caption         =   "Frame2"
      Height          =   1815
      Left            =   0
      TabIndex        =   53
      Top             =   0
      Width           =   5000
      Begin VB.TextBox Text1 
         Height          =   375
         IMEMode         =   3  'ｵﾌ固定
         Index           =   0
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   1
         Text            =   "Text1"
         Top             =   480
         Width           =   2655
      End
      Begin VB.TextBox Text1 
         Height          =   375
         IMEMode         =   3  'ｵﾌ固定
         Index           =   1
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   4
         Text            =   "Text1"
         Top             =   960
         Width           =   2655
      End
      Begin VB.TextBox Text1 
         Height          =   375
         IMEMode         =   4  '全角ひらがな
         Index           =   2
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   5
         Text            =   "Text1"
         Top             =   1440
         Width           =   2655
      End
      Begin VB.CommandButton Cmd_BEFORE 
         Height          =   375
         Left            =   4560
         Picture         =   "SETCARD.frx":030A
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   2
         ToolTipText     =   "一つ前のカードへ移動"
         Top             =   240
         Width           =   375
      End
      Begin VB.CommandButton Cmd_NEXT 
         Height          =   375
         Left            =   4560
         Picture         =   "SETCARD.frx":074C
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   3
         ToolTipText     =   "一つ後のカードへ移動"
         Top             =   600
         Width           =   375
      End
      Begin VB.Label Label1 
         Alignment       =   1  '右揃え
         Caption         =   "室番号"
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   56
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  '右揃え
         Caption         =   "氏名"
         Height          =   255
         Index           =   1
         Left            =   0
         TabIndex        =   55
         Top             =   1560
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   1  '右揃え
         Caption         =   "メモリ番号"
         Height          =   255
         Left            =   120
         TabIndex        =   54
         Top             =   600
         Width           =   1455
      End
   End
   Begin VB.Frame frameButton 
      BorderStyle     =   0  'なし
      Caption         =   "frameButton"
      Height          =   1095
      Left            =   0
      TabIndex        =   52
      Top             =   5880
      Width           =   6855
      Begin VB.CommandButton CmdReturn 
         Caption         =   "設定＆戻る"
         Height          =   732
         Left            =   960
         Picture         =   "SETCARD.frx":0B8E
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   14
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton CmdDelete 
         Caption         =   "削除"
         Height          =   732
         Left            =   2400
         Picture         =   "SETCARD.frx":0FD0
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   15
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "キャンセル"
         Height          =   732
         Left            =   3840
         Picture         =   "SETCARD.frx":1412
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   16
         Top             =   120
         Width           =   1095
      End
      Begin VB.CommandButton CmdAdd 
         Caption         =   "設定＆次へ"
         Height          =   732
         Left            =   5280
         Picture         =   "SETCARD.frx":1854
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   17
         Top             =   120
         Width           =   1092
      End
   End
   Begin VB.Frame frameBikou 
      BorderStyle     =   0  'なし
      Caption         =   "Frame1"
      Height          =   495
      Left            =   0
      TabIndex        =   50
      Top             =   2760
      Width           =   4815
      Begin VB.TextBox Text1 
         Height          =   375
         IMEMode         =   4  '全角ひらがな
         Index           =   5
         Left            =   1800
         MaxLength       =   50
         TabIndex        =   8
         Text            =   "Text1"
         Top             =   120
         Width           =   2655
      End
      Begin VB.Label Label1 
         Alignment       =   1  '右揃え
         Caption         =   "備考"
         Height          =   255
         Index           =   4
         Left            =   0
         TabIndex        =   51
         Top             =   240
         Width           =   1575
      End
   End
   Begin VB.Frame frameUnit 
      Caption         =   "アクセス可能ユニット"
      Height          =   3255
      Left            =   5280
      TabIndex        =   49
      Top             =   480
      Width           =   3375
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID １６"
         Height          =   180
         Index           =   15
         Left            =   1800
         TabIndex        =   35
         Top             =   2880
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID １５"
         Height          =   180
         Index           =   14
         Left            =   1800
         TabIndex        =   34
         Top             =   2640
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID １４"
         Height          =   180
         Index           =   13
         Left            =   1800
         TabIndex        =   33
         Top             =   2400
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID １３"
         Height          =   180
         Index           =   12
         Left            =   1800
         TabIndex        =   32
         Top             =   2160
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID １２"
         Height          =   180
         Index           =   11
         Left            =   1800
         TabIndex        =   31
         Top             =   1920
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID １１"
         Height          =   180
         Index           =   10
         Left            =   1800
         TabIndex        =   30
         Top             =   1680
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID １０"
         Height          =   180
         Index           =   9
         Left            =   1800
         TabIndex        =   29
         Top             =   1440
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID ９"
         Height          =   180
         Index           =   8
         Left            =   1800
         TabIndex        =   28
         Top             =   1200
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID ８"
         Height          =   180
         Index           =   7
         Left            =   240
         TabIndex        =   27
         Top             =   2880
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID ７"
         Height          =   180
         Index           =   6
         Left            =   240
         TabIndex        =   26
         Top             =   2640
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID ６"
         Height          =   180
         Index           =   5
         Left            =   240
         TabIndex        =   25
         Top             =   2400
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID ５"
         Height          =   180
         Index           =   4
         Left            =   240
         TabIndex        =   24
         Top             =   2160
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID ４"
         Height          =   180
         Index           =   3
         Left            =   240
         TabIndex        =   23
         Top             =   1920
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID ３"
         Height          =   180
         Index           =   2
         Left            =   240
         TabIndex        =   22
         Top             =   1680
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID ２"
         Height          =   180
         Index           =   1
         Left            =   240
         TabIndex        =   21
         Top             =   1440
         Width           =   1452
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Unit ID １"
         Height          =   180
         Index           =   0
         Left            =   240
         TabIndex        =   20
         Top             =   1200
         Width           =   1452
      End
      Begin VB.CommandButton CmdInhibit 
         Caption         =   "オール禁止"
         Height          =   732
         Left            =   1680
         Picture         =   "SETCARD.frx":1C96
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   19
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton CmdPermit 
         Caption         =   "オール許可"
         Height          =   732
         Left            =   240
         Picture         =   "SETCARD.frx":20D8
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   18
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Frame frameTel2 
      BorderStyle     =   0  'なし
      Caption         =   "Frame1"
      Height          =   975
      Left            =   0
      TabIndex        =   45
      Top             =   3240
      Width           =   7935
      Begin VB.TextBox Text1 
         Height          =   375
         IMEMode         =   3  'ｵﾌ固定
         Index           =   6
         Left            =   1800
         MaxLength       =   4
         TabIndex        =   9
         Text            =   "Text1"
         Top             =   120
         Width           =   2655
      End
      Begin VB.TextBox Text1 
         Height          =   375
         IMEMode         =   4  '全角ひらがな
         Index           =   7
         Left            =   1800
         TabIndex        =   10
         Text            =   "Text1"
         Top             =   600
         Width           =   2655
      End
      Begin VB.CheckBox CheckTELCOPY 
         Caption         =   "電話ﾘｽﾄに電話番号を登録する"
         Height          =   255
         Left            =   4560
         TabIndex        =   46
         Top             =   720
         Width           =   3135
      End
      Begin VB.Label Label1 
         Alignment       =   1  '右揃え
         Caption         =   "呼出番号"
         Height          =   255
         Index           =   5
         Left            =   0
         TabIndex        =   48
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  '右揃え
         Caption         =   "電話ﾘｽﾄ"
         Height          =   255
         Index           =   6
         Left            =   0
         TabIndex        =   47
         Top             =   720
         Width           =   1575
      End
   End
   Begin VB.Frame frameTel1 
      BorderStyle     =   0  'なし
      Height          =   975
      Left            =   0
      TabIndex        =   42
      Top             =   1800
      Width           =   5000
      Begin VB.TextBox Text1 
         Height          =   375
         IMEMode         =   3  'ｵﾌ固定
         Index           =   3
         Left            =   1800
         MaxLength       =   16
         TabIndex        =   6
         Text            =   "Text1"
         Top             =   120
         Width           =   2655
      End
      Begin VB.TextBox Text1 
         Height          =   375
         IMEMode         =   4  '全角ひらがな
         Index           =   4
         Left            =   1800
         TabIndex        =   7
         Text            =   "Text1"
         Top             =   600
         Width           =   2655
      End
      Begin VB.Label Label1 
         Alignment       =   1  '右揃え
         Caption         =   "電話番号"
         Height          =   255
         Index           =   2
         Left            =   0
         TabIndex        =   44
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  '右揃え
         Caption         =   "ﾌｧﾐﾘｰ表示"
         Height          =   255
         Index           =   3
         Left            =   0
         TabIndex        =   43
         Top             =   720
         Width           =   1575
      End
   End
   Begin VB.Frame frameCard 
      BorderStyle     =   0  'なし
      Height          =   1575
      Left            =   0
      TabIndex        =   36
      Top             =   4200
      Width           =   7695
      Begin VB.ComboBox CmbTagkind 
         Height          =   300
         ItemData        =   "SETCARD.frx":251A
         Left            =   1800
         List            =   "SETCARD.frx":252A
         Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
         TabIndex        =   13
         Top             =   1080
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         Height          =   375
         IMEMode         =   3  'ｵﾌ固定
         Index           =   8
         Left            =   1800
         MaxLength       =   11
         TabIndex        =   11
         Text            =   "Text1"
         Top             =   120
         Width           =   2655
      End
      Begin VB.TextBox Text1 
         Height          =   375
         IMEMode         =   3  'ｵﾌ固定
         Index           =   9
         Left            =   1800
         MaxLength       =   5
         TabIndex        =   12
         Text            =   "Text1"
         Top             =   600
         Width           =   2655
      End
      Begin VB.ComboBox CmbReadunit 
         Height          =   300
         Left            =   5040
         Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
         TabIndex        =   0
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label3 
         Alignment       =   1  '右揃え
         Caption         =   "カードの種類"
         Height          =   375
         Left            =   360
         TabIndex        =   41
         Top             =   1155
         Width           =   1215
      End
      Begin VB.Label Label1 
         Alignment       =   1  '右揃え
         Caption         =   "ｶｰﾄﾞ固有番号"
         Height          =   255
         Index           =   7
         Left            =   0
         TabIndex        =   40
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label1 
         Alignment       =   1  '右揃え
         Caption         =   "暗証番号"
         Height          =   255
         Index           =   8
         Left            =   0
         TabIndex        =   39
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label4 
         Caption         =   "読み取りユニット"
         Height          =   255
         Index           =   0
         Left            =   5040
         TabIndex        =   38
         Top             =   120
         Width           =   1575
      End
      Begin VB.Image Image1 
         Height          =   480
         Left            =   4440
         Picture         =   "SETCARD.frx":2547
         Top             =   120
         Width           =   480
      End
      Begin VB.Label Label4 
         Caption         =   "暗証番号は1～65535の値"
         Height          =   255
         Index           =   1
         Left            =   4560
         TabIndex        =   37
         Top             =   720
         Width           =   2415
      End
   End
End
Attribute VB_Name = "SETCARD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CheckTELCOPY_Click()

    If Text1(7).Text = "" Then
        CheckTELCOPY.Value = 1
        Text1(7).Text = "登録"
    Else
        CheckTELCOPY.Value = 0
        Text1(7).Text = ""
    End If


End Sub

Private Sub Cmd_BEFORE_Click()
    pubVALIDDATEtoday = "" '設定日付をクリア
    pubVALIDDATEminute = "" '設定分をクリア


    SETMAINGRIDDATA
    If pubResponse = "ERROR" Then
        GoTo Cmd_BEFORE_Click_END
    End If



    REDISPMAINGRID


Cmd_BEFORE_Click_END:
   ' SETCARD.Visible = False
    '-------- 有効期限機能がONになっている場合は再設定を行う---------
    If pubVALID_TERM <> 0 Then
        pubVALIDDATEtoday = "" '設定日付をクリア
        pubVALIDDATEminute = "" '設定分をクリア
        'usrREALTIMESTOP        'AZUMA 削除  (VER638)
    End If

    pubFILEBACKUP   ' ｶｰﾄﾞ登録ﾌｧｲﾙをセーブする
    Y = Val(Text1(0).Text)
    If Y > 1 Then
        MAIN.grdCard.RowSel = Y - 1
        Form_Activate   ' 再表示を行う
    End If

    SETCARD.Visible = True

End Sub

Private Sub Cmd_NEXT_Click()

    SETCARD.CmdAdd_Click '設定アンド次へと同じ

End Sub

'*************************************************************
'*
'*      設定＆次へ
'*  ACTION:メインウインドウの表への情報設定 ＆次の行の情報表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************



Public Sub CmdAdd_Click()
                      '登録ボタンを押すのと同じ
    SETMAINGRIDDATA
    If pubResponse = "ERROR" Then
    
        'AZUMA 修正 START (VER625)
        'GoTo Cmdadd_Click_END
        Exit Sub
        'AZUMA 修正 END (VER625)
    End If
    MAIN.grdCard.CellBackColor = vbWhite '色を白色にする

    
    REDISPMAINGRID
    
    Y = Val(Text1(0).Text)
    'AZUMA 修正 START (VER638)
    'If Y <> 2000 Then
    If Y <> K_CARDMAXNUM Then
    'AZUMA 修正 END (VER638)
        MAIN.grdCard.RowSel = Y + 1
        Form_Activate '再表示
    End If

Cmdadd_Click_END:

    pubFILEBACKUP   ' ｶｰﾄﾞ登録ﾌｧｲﾙをセーブする


End Sub

'*************************************************************
'*
'*      削除ボタンを押したとき
'*  ACTION:メインウインドウの表の情報削除
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：2002.4.9
'*************************************************************
Private Sub CmdDelete_Click()

    'AZUMA 追加 START (VER625)
    Dim Y As Integer
    
    '削除開始と同時にカード番号の読み取りをしないようにする
    MAIN.tmrSETCARD.Enabled = False 'タグ読み取りタイマーをオフ
    'AZUMA 追加 END (VER625)
    
    '------- 有効期限機能が設定されており、現在有効の場合は無効設定する---------
    Y = Text1(0).Text
    MAIN.grdCard.Row = Y
    MAIN.grdCard.Col = pubVALID_TERM

    If pubVALID_TERM <> 0 And MAIN.grdCard.CellBackColor = vbGreen Then

        TEMP = MsgBox("このカードには有効期限機能で有効設定がなされていますので削除できません。" + _
                Chr$(13) + "有効期限を削除してから、カードの削除を行ってください。", vbOKOnly + vbExclamation)
        GoTo Lcmddeleteend
    '  MAIN.tmrVALIDDATE.Enabled = False     '有効期限機能を停止
    '  MAIN.grdCard.CellBackColor = vbWhite   '正常項目を白表示
    
    '  For pubVALIDUNITID = 1 To 16
    '               pubVALIDTIMEY = Y  '番号を設定
    '           If pubUNITREVISION$(pubVALIDUNITID) <> "" And _
    '               MAIN.grdCard.TextMatrix(pubVALIDTIMEY, 11 + pubVALIDUNITID) = "○" Then 'ユニットがある場合
    '
    '                pubVALIDTIMEsuspend = vbYes '無効設定する
    '                pubADDATAG  'タグ無効を設定する
    '
    '                  MAIN.grdCard.Col = 11 + pubVALIDUNITID
    '                  MAIN.grdCard.Row = pubVALIDTIMEY
    '                If pubRCVDATA(0) <> CCMD_OK Then    '受信コマンドがCMD_OKでないとき
    '                  MAIN.grdCard.CellBackColor = vbMagenta   '正常でないため項目を赤表示
    '                  pubVALIDTIMEColor = vbMagenta       'エラーを設定
    '
    '                Else '受信コマンドがOKの時
    '                  MAIN.grdCard.CellBackColor = vbWhite   '正常項目を白表示
    '                End If
    '            End If
    '  Next pubVALIDUNITID
    '  MAIN.tmrVALIDDATE.Enabled = True     '有効期限機能を再開

    End If

    'AZUMA 修正 START (VER624)
    'TEMP = MsgBox("この変更を行った場合、ユニットにカード登録情報を再設定し、" + Chr$(13) + _
    '    "通行記憶を全て削除する必要があります。よろしいですか？", vbExclamation + vbYesNo)
    TEMP = MsgBox("削除した場合、ユニットにカードデータを再送信し、" + Chr$(13) + _
                  "履歴を全て削除する必要があります。よろしいですか？", vbExclamation + vbYesNo)
    'AZUMA 修正 END (VER624)

    If TEMP = vbNo Then GoTo Lcmddeleteend

    If pubVALID_TERM = 0 Then 'タグ有効期限機能がOFFの時
        'AZUMA 修正 START (VER624)
        'TEMP = MsgBox("カード登録ファイルのこの行を削除して、以下の行を詰めますか？", vbExclamation + vbYesNo)
        TEMP = MsgBox("このカード番号を削除して以下の行を詰めますか？", vbExclamation + vbYesNo)
        'AZUMA 修正 END (VER624)
        Screen.MousePointer = vbHourglass 'マウスに砂時計を表示     'AZUMA 追加 (VER625)
        If TEMP = vbNo Then
            'Y = Text1(0).Text     'クリック直後に保持しているので設定不要     ’AZUMA 削除 (VER625)
            For X = 1 To 27
                DTgrdCARD(X, Y) = ""
                'AZUMA 追加 START (VER625)
                MAIN.grdCard.TextMatrix(Y, X) = ""
                'AZUMA 追加 END (VER625)
            Next
        Else
            '-------------- 削除した行以下を詰める　-------------
            'Y = Val(Text1(0).Text)     'クリック直後に保持しているので設定不要     ’AZUMA 削除 (VER625)
            '-----
            If Y <= pubCARDMaxY Then
                For DY = Y To pubCARDMaxY
                    For X = 1 To 27
                        If DY <> pubCARDMaxY Then
                            DTgrdCARD(X, DY) = DTgrdCARD(X, DY + 1)
                            MAIN.grdCard.TextMatrix(DY, X) = MAIN.grdCard.TextMatrix(DY + 1, X)
                        Else
                            DTgrdCARD(X, DY) = ""
                            MAIN.grdCard.TextMatrix(DY, X) = ""
                        End If
                    Next
                    '------ アクセス時刻とユニットの記憶を詰める ----------------------------------
                    temppubNOWDATE$ = GetSetting("JACKIN", "ABSENT", "pubABSENTDATE" + Str(DY + 1), "")
                    SaveSetting "JACKIN", "ABSENT", "pubABSENTDATE" + Str(DY), temppubNOWDATE$
            
                    temppubUnitNo = Val(GetSetting("JACKIN", "ABSENT", "pubUNITNo" + Str(DY + 1), ""))
                    SaveSetting "JACKIN", "ABSENT", "pubUNITNo" + Str(DY), Str(temppubUnitNo)
    
                Next DY
                pubCARDMaxY = pubCARDMaxY - 1
    
            End If
        '----
        End If
    Else 'タグ有効期限機能がOFFの時
        '-------- 有効期限機能がONになっている場合はユニットに再設定を行う---------
        'Y = Text1(0).Text      'クリック直後に保持しているので設定不要     ’AZUMA 削除 (VER625)

        For X = 1 To 27
            DTgrdCARD(X, Y) = ""
        Next

        'MAIN.tmrSETCARD.Enabled = False 'タグ読み取りタイマーを停止    'AZUMA 削除 (VER625)
        pubVALIDTIMEsuspend = 0 '未登録タグ設定する
        For pubVALIDUNITID = 1 To 16
            If pubUNITREVISION$(pubVALIDUNITID) <> "" Then
                pubVALIDTIMEY = Y  '番号を設定
    
                pubADDATAG  'タグ無効を設定する
            End If
        Next
    
        'MAIN.tmrSETCARD.Enabled = True 'タグ読み取りタイマーを開始     'AZUMA 削除 (VER625)

    End If

    MAIN.grdCard.RowSel = Y
    Form_Activate '再表示

    REDISPMAINGRID


Lcmddeleteend:
    'AZUMA 追加 START (VER625)
    '削除中にオフしていたカード番号の読み取りを再開する
    MAIN.tmrSETCARD.Enabled = True 'タグ読み取りタイマーを開始 'AZUMA 削除 (VER655)
    Screen.MousePointer = vbDefault 'マウスを通常に戻す
    'AZUMA 追加 END (VER625)
End Sub



'*************************************************************
'*
'*     戻るボタンを押したとき
'*  ACTION:メインウインドウの表の情報再表示 ウインドウの不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CmdReturn_Click()

    pubVALIDDATEtoday = "" '設定日付をクリア
    pubVALIDDATEminute = "" '設定分をクリア


    SETMAINGRIDDATA
    If pubResponse = "ERROR" Then
        GoTo Cmdreturn_Click_END
    End If

    REDISPMAINGRID

Cmdreturn_Click_END:
   ' SETCARD.Visible = False
    '-------- 有効期限機能がONになっている場合は再設定を行う---------
    If pubVALID_TERM <> 0 Then
        pubVALIDDATEtoday = "" '設定日付をクリア
        pubVALIDDATEminute = "" '設定分をクリア
        'usrREALTIMESTOP         'AZUMA 削除 (VER638)
    End If

    pubFILEBACKUP   ' ｶｰﾄﾞ登録ﾌｧｲﾙをセーブする
    SETCARD.Visible = False

    'AZUMA 追加 START (VR625)
    'カード番号受信を無効とする
    'MAIN.tmrSETCARD.Enabled = False    'AZUMA 削除 (VER655)
    'AZUMA 追加 END (VR625)

End Sub
'*************************************************************
'*
'*
'*  ACTION:メインウインドウの表の情報設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub SETMAINGRIDDATA()
    
    F_EDITCARDFILE = 1 'カードファイルをEDITした場合設定
    
    pubResponse = ""

    'AZUMA 修正 START (VER607)
    'If Text1(0).Text <> "" And Text1(8).Text <> "" Then
    If Text1(0).Text <> "" Then
        'AZUMA 修正 START (VER645)
        'If Text1(8).Text = "" And Text1(9).Text = "" Then
        '    '暗証番号とｶｰﾄﾞ番号の両方が空欄の時はでる
        'AZUMA 削除 START (VER647)
        'If Text1(1).Text = "" And Text1(8).Text = "" And Text1(9).Text = "" Then
        '    '室番号、暗証番号、ｶｰﾄﾞ番号が空欄の時はでる
        ''AZUMA 修正 END (VER645)
        '    Exit Sub
        'End If
        'AZUMA 削除 END (VER647)
    'AZUMA 修正 END (VER607)

        '----- 暗証番号をチェックする ----
        If Left$(Text1(9).Text, 2) <> "" And Left$(Text1(9).Text, 2) <> "&" Then
        
            '--------------文字に数字以外が含まれていないかチェック--------------
            If (Str$(Val(Text1(9).Text)) <> " " + Text1(9).Text) Or (Len(Text1(9).Text) > 6) Or (Val(Text1(9).Text) > 65535) Then
                pubResponse = MsgBox("設定しようとした暗証番号に誤りがあります", vbCritical)
                pubResponse = "ERROR"
                '--- カードテキストボックスをアクテイブにする -----
                Text1(9).SetFocus
                Text1(9).SelStart = 0
                Text1(9).SelLength = Len(Text1(9).Text)
        
                GoTo L_SETMAINGRIDDATAEND
            End If
        End If

        TAGVALUE = Val(Text1(8).Text) ' ｶｰﾄﾞの値を数値化
    
        '------ 文字列のチェック ------
        'AZUMA 修正 START (VER607)
        'If Str$(TAGVALUE) <> (" " + Text1(8).Text) Then  '文字に数字以外が含まれていないかチェック
        '    GoTo L_SETMAINGRIDERR_TAGVALUE
        'End If
         If TAGVALUE > 0 Then
            If Str$(TAGVALUE) <> (" " + Text1(8).Text) Then  '文字に数字以外が含まれていないかチェック
                GoTo L_SETMAINGRIDERR_TAGVALUE
            End If
        End If
        'AZUMA 修正 END (VER607)
    
        If Len(Text1(8).Text) > 10 Then
            GoTo L_SETMAINGRIDERR_TAGVALUE
        End If
    
        If TAGVALUE >= 0 Then ' VER506 And TAGVALUE <= 2147483647 Then
    
            '---- 同じ値のカードがないか調査する----
            Dim IY As Integer
        
            Y = Val(Text1(0).Text)
            'AZUMA 修正 START (VER607)
'            For IY = 1 To pubCARDMaxY
'                If TAGVALUE = Val(DTgrdCARD(8, IY)) Then
'                    If IY <> Y Then '自分自身の番号でないときのみ
'                        pubResponse = MsgBox(Str(IY) + "番に同じ番号のカードがあります", vbCritical)
'                        pubResponse = "ERROR"
'                        GoTo L_SETMAINGRIDDATAEND
'                    End If
'                End If
'            Next IY
            If TAGVALUE > 0 Then
                For IY = 1 To pubCARDMaxY
                    If TAGVALUE = Val(DTgrdCARD(8, IY)) Then
                        If IY <> Y Then '自分自身の番号でないときのみ
                            pubResponse = MsgBox(Str(IY) + "番に同じ番号のカードがあります", vbCritical)
                            pubResponse = "ERROR"
                            GoTo L_SETMAINGRIDDATAEND
                        End If
                    End If
                Next IY
            End If
            'AZUMA 修正 END (VER607)
            '---- 項目内容を転写する ---
            Y = Val(Text1(0).Text)
            'AZUMA 修正 START (VER624)
            'For X = 1 To 10 '項目内容の書き込み
            For X = 1 To 9 '項目内容の書き込み
            'AZUMA 修正 END (VER624)
                DTgrdCARD(X, Y) = Text1(X)
            Next

            Select Case CmbTagkind.ListIndex 'Combo boxによるセレクト

                Case 0      '未使用の場合
                    DTgrdCARD(11, Y) = "未使用"

                Case 1      '通常の場合
                    DTgrdCARD(11, Y) = "通常"

                'AZUMA 修正 START (VER607)
                'Case 2      'ﾏｽﾀｰの場合
                'DTgrdCARD(11, Y) = "ﾏｽﾀｰ"
                '
                'Case 3      '中断の場合
                'DTgrdCARD(11, Y) = "中断"

                Case 2      'ｾﾙﾌの場合
                    DTgrdCARD(11, Y) = "ｾﾙﾌ"

                Case 3      '中断の場合
                    DTgrdCARD(11, Y) = "中断"
                'AZUMA 修正 END (VER607)

            End Select

            'アクセス可能ドアの設定
            For i = 0 To 15
                If Check1(i).Value = 0 Then
                DTgrdCARD(12 + i, Y) = "－"
                Else
                DTgrdCARD(12 + i, Y) = "○"
                End If
            Next
       Else
L_SETMAINGRIDERR_TAGVALUE:

            pubResponse = MsgBox("設定しようとした固有番号に誤りがあります", vbCritical)
            pubResponse = "ERROR"
            If SETCARD.Visible = True Then 'VER506
                '--- カードテキストボックスをアクテイブにする -----
                Text1(8).SetFocus
                Text1(8).SelStart = 0
                Text1(8).SelLength = Len(Text1(8).Text)
            End If
        End If
    End If
    
    If Y > pubCARDMaxY Then
        pubCARDMaxY = Y
    End If
    
L_SETMAINGRIDDATAEND:

End Sub
'*************************************************************
'*
'*
'*  ACTION:メインウインドウの表の指定行情報設定
'*
'*   OUT:none    IN:Val(Text1(0).Text)
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub REDISPMAINGRID()

    '表の再表示
    Y = Val(Text1(0).Text)
    
    For X = 1 To 27
        MAIN.grdCard.TextMatrix(Y, X) = DTgrdCARD(X, Y)
    Next

End Sub

'*************************************************************
'*
'*      読み取りユニットコンボの選択時
'*  ACTION:読み取りユニットの設定
'*
'*   OUT:none    IN:Val(Text1(0).Text)
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CmbReadunit_Click()
    'MAIN.tmrSETCARD.Enabled = False     'AZUMA 削除 (VER655)
    
    pubCardSetUNIT = pubCmbUNITReverse(CmbReadunit.ListIndex)
    'AZUMA 削除 START (VER653)
'    MAIN.MSComm.Output = "@" + Chr$(pubCardSetUNIT) + C_SETMODE$ + CM_ACCESSMODE$
'
'
'    pubTimer10msSTART = Timer
'    pubTimer10ms = 0
'    Do While pubTimer10ms < 10  ' ---- 100mS待ち
'        dummy = DoEvents() '割り込みルーチンを処理
'        usrSETTIMER10MS
'    Loop
'    '----- Unit 読み取り情報を空読み -----------
'    MAIN.MSComm.Output = "@" + Chr$(pubCardSetUNIT) + C_GETTAG$
'
'    usrRECDATA ' RETURN COMMAND
    'AZUMA 削除 END (VER653)

    'MAIN.tmrSETCARD.Enabled = True      'AZUMA 削除 (VER655)

End Sub

'AZUMA 削除 START (VER625)
''*************************************************************
''*
''*      ファイル選択コマンドを押したとき
''*  ACTION:写真のファイル情報選択
''*
''*   OUT:none    IN:none
''*   著者：KSC  作成：99.5.14   変更：
''*************************************************************
'
'Private Sub CmdFileselect_Click()
'
'
'    MAIN.tmrSETCARD.Enabled = False
'    MAIN.CommonDialog1.CancelError = True
'    On Error GoTo CMDFILESELECTEND
'
'    If Right$(SOPTION.Text2.Text, 1) = "\" Then
'        MAIN.CommonDialog1.FileName = SOPTION.Text2.Text + "*.JPG"
'    Else
'        MAIN.CommonDialog1.FileName = SOPTION.Text2.Text + "\" + "*.JPG"
'    End If
'
'    MAIN.CommonDialog1.ShowOpen  'ﾌｧｲﾙをｵｰﾌﾟﾝする
'    If MAIN.CommonDialog1.FileName <> "" Or MAIN.CommonDialog1.FileName <> "*.JPG" Then
'        SETCARD.Text1(10).Text = MAIN.CommonDialog1.FileName
'    End If
'
'    SETCARD.Visible = True
'    MAIN.tmrSETCARD.Enabled = True
'
'CMDFILESELECTEND:
'    MAIN.CommonDialog1.CancelError = False
'End Sub
'AZUMA 削除 END (VER625)

'*************************************************************
'*
'*      キャンセルコマンドを押したとき
'*  ACTION:ウインドウの不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub cmdCANCEL_Click()
    
    SETCARD.Visible = False

    'AZUMA 追加 START (VR625)
    'カード番号受信を無効とする
    'MAIN.tmrSETCARD.Enabled = False    'AZUMA 削除 (VER655)
    'AZUMA 追加 END (VR625)
End Sub

'*************************************************************
'*
'*      オール許可コマンドを押したとき
'*  ACTION:すべての進入許可チェックをチェック済みにする
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub CmdPermit_Click()
    '--------- オール許可 -------------

    For i = 0 To 15
        Check1(i).Value = 1 ' すべての進入許可チェックをチェック済みにする
    Next
        

End Sub

'*************************************************************
'*
'*      オール禁止コマンドを押したとき
'*  ACTION:すべての進入許可チェックを未チェックにする
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CmdInhibit_Click()
    '--------- オール禁止 -------------

    For i = 0 To 15
        Check1(i).Value = 0 ' すべての進入許可チェックを未チェックにする
    Next

End Sub

'*************************************************************
'*
'*      ウインドウがアクテイブになったとき
'*  ACTION:情報の表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Public Sub Form_Activate()
    'AZUMA 追加 START (VER624)
    Dim blnSet As Boolean
    'AZUMA 追加 END (VER624)
    '-------------------------------------------
    Y = 0
    'AZUMA 修正 START (VER624)
    'For X = 1 To 10     '項目名を表示
    For X = 1 To 9     '項目名を表示
    'AZUMA 修正 END (VER624)
        Label1(X - 1).Caption = DTgrdCARD(X, Y)
        
        '-----  有効期間の場合は書き換える----
        If X = pubVALID_TERM Then
            Label1(X - 1).Caption = "有効期限"
        End If
        'AZUMA 追加 START (VER624)
        '全て表示する
        Label1(X - 1).Visible = True
        Text1(X).Visible = True
        'AZUMA 追加 END (VER624)
    Next
    
    'AZUMA 追加 START (VER624)
    If pubAcType = 0 Then
        'ユーザーモード（機能制限あり）の時は電話番号関連の項目を非表示にする
        
        'フォームサイズの調整
        Me.Width = 7500
    
        'フレームの幅調整
        frameUnit.Visible = False      'アクセス可能ユニット
        frameTel1.Visible = False       '電話①
        frameTel2.Visible = False      '電話②
        frameBikou.Top = frameNo.Top + frameNo.Height
        frameCard.Top = frameBikou.Top + frameBikou.Height
        
        'AZUMA 追加 START (VER656)
        CmdDELETE.Visible = False      '削除ボタン
        'AZUMA 追加 END (VER656)
    Else
        '管理者モード（機能制限なし）
        
        'フォームサイズの幅調整
        Me.Width = 9000
    
        'フレームの調整
        frameUnit.Visible = True        'アクセス可能ユニット
        frameTel1.Visible = True        '電話①
        frameTel2.Visible = True       '電話②
        frameBikou.Top = frameTel1.Top + frameTel1.Height
        frameCard.Top = frameTel2.Top + frameTel2.Height
    End If
    
    'ボタン位置の調整
    frameButton.Top = frameCard.Top + frameCard.Height
    'フォームの高さ調整
    Me.Height = frameButton.Top + frameButton.Height + 500
    'AZUMA 追加 END (VER624)

    Y = MAIN.grdCard.RowSel '表のｱｸﾃｲﾌﾞ場所を指示

    If Y = 0 Then
        Y = 1
    End If

    'AZUMA 修正 START (VER624)
    'For X = 0 To 10    '内容を表示
    For X = 0 To 9    '内容を表示
    'AZUMA 修正 END (VER624)
        Text1(X).Text = DTgrdCARD(X, Y)
    Next
    
    '-------------------------電話登録の項目------------------------------------
    If Text1(7).Text = "" Then
        Text1(7).Text = "登録"
        CheckTELCOPY_Click
    Else
        Text1(7).Text = ""
         CheckTELCOPY_Click
    End If
    
    '----------         カード種類を表示
    Select Case DTgrdCARD(11, Y)
        Case "未使用"
            CmbTagkind.ListIndex = 0
        Case "通常"
            CmbTagkind.ListIndex = 1
        'AZUMA 修正 START (VER607)
        'Case "ﾏｽﾀｰ"
        '    CmbTagkind.ListIndex = 2
        Case "ﾏｽﾀｰ"     '旧バージョン対応　ﾏｽﾀｰも通常に設定する
            CmbTagkind.ListIndex = 1
        Case "ｾﾙﾌ"
            CmbTagkind.ListIndex = 2
        'AZUMA 修正 END (VER607)
        Case "中断"
            CmbTagkind.ListIndex = 3
    End Select

    '----------
    For X = 12 To 27    'チェックをｾｯﾄ
        If DTgrdCARD(X, Y) = "－" Or DTgrdCARD(X, Y) = "-" Then
            Check1(X - 12).Value = 0
        Else
            Check1(X - 12).Value = 1
        End If
    Next

    '---------- チェックのキャプションをセット------
    For i = 1 To 16
        Check1(i - 1).Caption = pubUNITIDNAME$(i)
        If pubUNITREVISION$(i) <> "" Then
            Check1(i - 1).ForeColor = &H80000012
        Else
            Check1(i - 1).ForeColor = &H80000011
        End If
    Next
  
    '------------ 読み取りユニットを設定---------------------
    K = 0
    CmbReadunit.Clear '読み取りユニットセレクトを消去
        
    For i = 1 To 16
        If pubUNITREVISION$(i) <> "" Then
            CmbReadunit.AddItem pubUNITIDNAME$(i)   '項目に追加
            pubCmbUNITReverse(K) = i
            If i = pubCardSetUNIT Then
               CmbReadunit.ListIndex = K 'ユニットを選択
            End If
           K = K + 1
        End If
    Next
    
    '-------------------------有効期間の項目を編集禁止------------------------------------
    For i = 1 To 7
        If i = pubVALID_TERM Then
         Text1(i).Enabled = False
        Else
         Text1(i).Enabled = True
        End If
    Next
    '-------------------------------------------------------------
                         '端末をテストモードにセット
    ' -------  MAIN.MSComm.Output = "@" + Chr$(pubCmbUNITReverse(pubCardSetUNIT)) + C_SETMODE$ + CM_TAGCOMMSMODE$
                            
     '                        usrRECDATA ' RETURN COMMAND
    '-------------------------------------------------------------
        
    'AZUMA 削除 START (VER653)
    'MAIN.tmrSETCARD.Enabled = True
    'AZUMA 削除 END (VER653)
    
    'usrREALTIMESTOP   'リアルタイム調査をストップする。                'AZUMA 削除  (VER638)
            
End Sub

'*************************************************************
'*
'*      ウインドウが非アクテイブになったとき
'*  ACTION:非アクテイブにしない
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

'AZUMA 削除 START (VER653)
'Public Sub Form_Deactivate()
'
'    MAIN.tmrSETCARD.Enabled = False
'    'ZOrder
'
'End Sub
'AZUMA 削除 END (VER653)


'*************************************************************
'*
'*      プログラム立ち上がり時
'*  ACTION:初期化
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Public Sub Form_Load()

    '---- CMB_TAGKINDにカードの種類をセット -----

        'AZUMA 削除 START (VER607)
        '↓ﾌﾟﾛﾊﾟﾃｨｳｨﾝﾄﾞｳのListﾌﾟﾛﾊﾟﾃｨで設定に変更
        
        'CmbTagkind.AddItem "未使用"
        'CmbTagkind.AddItem "通常"
        'CmbTagkind.AddItem "ﾏｽﾀｰ"
        'CmbTagkind.AddItem "中断"
        'AZUMA 削除 END (VER607)

    CmbTagkind.ListIndex = 1 '標準的な表示を”通常”にセット
    
    'usrREALTIMESTOP   'リアルタイム調査をストップする。                    'AZUMA 削除 (VER638)
    'AZUMA 追加 START (VER653)
    'MAIN.tmrSETCARD.Enabled = True     'AZUMA 削除 (VER655)
    'AZUMA 追加 END (VER653)
        
End Sub

'AZUMA 追加 START (VER653)
Private Sub Form_Unload(Cancel As Integer)
    'MAIN.tmrSETCARD.Enabled = False    'AZUMA 削除 (VER655)
End Sub
'AZUMA 追加 END (VER653)

'*************************************************************
'*
'*      テキストウインドウでENTERを押したとき
'*  ACTION:次のテキストウインドウに移動
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Text1_KeyPress(Index As Integer, KeyAscii As Integer)


    If KeyAscii = 13 Then 'Enterを押したとき
        'AZUMA 修正 START (VER624)
        'If Index < 10 Then    '最終の項目でないとき
        If Index < 9 Then    '最終の項目でないとき
        'AZUMA 修正 END (VER624)
            If pubVALID_TERM = 0 Then   '開始期間の編集は行わない
                'AZUMA 追加 START (VER625)
                If Text1(Index + 1).Visible = False Then
                    '次のテキストボックスが非表示の時は移動しない
                    Exit Sub
                End If
                'AZUMA 追加 END (VER625)
            
                Text1(Index + 1).SetFocus
                Text1(Index + 1).SelStart = 0
                Text1(Index + 1).SelLength = Len(Text1(Index + 1).Text)
            Else
                'AZUMA 追加 START (VER625)
                If Text1(Index + 2).Visible = False Then
                    '次のテキストボックスが非表示の時は移動しない
                    Exit Sub
                End If
                'AZUMA 追加 END (VER625)
                Text1(Index + 2).SetFocus
                Text1(Index + 2).SelStart = 0
                Text1(Index + 2).SelLength = Len(Text1(Index + 2).Text)
            End If
            KeyAscii = 0
        End If
    End If

 
End Sub




