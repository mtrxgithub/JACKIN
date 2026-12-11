VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form DIALUP 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "モデム接続選択"
   ClientHeight    =   8445
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9420
   Icon            =   "DIALUP.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8445
   ScaleWidth      =   9420
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '画面の中央
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   1680
      Top             =   6480
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton CMD_DIALSAVE 
      Caption         =   "ﾘｽﾄからﾌｧｲﾙを作成"
      Height          =   375
      Left            =   6960
      TabIndex        =   14
      Top             =   600
      Width           =   2175
   End
   Begin VB.CommandButton CMD_DIALOPEN 
      Caption         =   "ﾌｧｲﾙからﾘｽﾄを読み込む"
      Height          =   375
      Left            =   6960
      TabIndex        =   13
      Top             =   120
      Width           =   2175
   End
   Begin VB.TextBox Text6 
      Alignment       =   2  '中央揃え
      Height          =   270
      Left            =   2640
      TabIndex        =   6
      Text            =   "0"
      Top             =   360
      Width           =   255
   End
   Begin VB.CommandButton CMD_RET 
      Caption         =   "戻る"
      Height          =   732
      Left            =   5880
      Picture         =   "DIALUP.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   10
      Top             =   6360
      Width           =   855
   End
   Begin VB.TextBox DIALTEXT 
      Height          =   1095
      Left            =   120
      ScrollBars      =   2  '垂直
      TabIndex        =   21
      Top             =   7200
      Width           =   9135
   End
   Begin VB.Frame Frame1 
      Caption         =   "ダイアル"
      Height          =   855
      Left            =   4560
      TabIndex        =   20
      Top             =   120
      Width           =   2055
      Begin VB.OptionButton OptionPULSE 
         Caption         =   "パルス"
         Height          =   255
         Left            =   240
         TabIndex        =   8
         Top             =   480
         Width           =   975
      End
      Begin VB.OptionButton OptionTONE 
         Caption         =   "トーン"
         Height          =   180
         Left            =   240
         TabIndex        =   7
         Top             =   240
         Width           =   975
      End
   End
   Begin VB.CommandButton CMD_CANCEL 
      Caption         =   "ｷｬﾝｾﾙ"
      Height          =   732
      Left            =   6960
      Picture         =   "DIALUP.frx":074C
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   11
      Top             =   6360
      Width           =   855
   End
   Begin VB.TextBox Text5 
      Alignment       =   2  '中央揃え
      Height          =   270
      Left            =   8160
      MaxLength       =   12
      TabIndex        =   4
      Top             =   5640
      Width           =   975
   End
   Begin VB.CheckBox Check1 
      Caption         =   "外線呼出し番号を使用"
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   360
      Width           =   2175
   End
   Begin VB.CommandButton CMD_CONECT 
      Caption         =   "接続"
      Height          =   732
      Left            =   8040
      Picture         =   "DIALUP.frx":0B8E
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   12
      Top             =   6360
      Width           =   1215
   End
   Begin VB.CommandButton CMD_SAVE 
      Caption         =   "設定"
      Height          =   732
      Left            =   240
      Picture         =   "DIALUP.frx":0FD0
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   9
      Top             =   6360
      Width           =   975
   End
   Begin MSFlexGridLib.MSFlexGrid grdDial 
      Height          =   4215
      Left            =   120
      TabIndex        =   17
      Top             =   1080
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   7435
      _Version        =   393216
      Rows            =   999
      Cols            =   5
      BackColorFixed  =   16761024
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.TextBox Text3 
      Height          =   270
      Left            =   3360
      TabIndex        =   2
      Top             =   5640
      Width           =   2655
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Left            =   240
      MaxLength       =   3
      TabIndex        =   0
      Top             =   5640
      Width           =   615
   End
   Begin VB.TextBox Text2 
      Height          =   270
      Left            =   960
      TabIndex        =   1
      Top             =   5640
      Width           =   2295
   End
   Begin VB.TextBox Text4 
      Height          =   270
      Left            =   6120
      MaxLength       =   16
      TabIndex        =   3
      Top             =   5640
      Width           =   1935
   End
   Begin VB.Label Label4 
      Caption         =   "ｼﾘｱﾙ番号"
      Height          =   255
      Index           =   1
      Left            =   1080
      TabIndex        =   23
      Top             =   5400
      Width           =   975
   End
   Begin VB.Label Label5 
      ForeColor       =   &H000000C0&
      Height          =   255
      Left            =   1800
      TabIndex        =   22
      Top             =   6000
      Width           =   2295
   End
   Begin VB.Label Label4 
      Caption         =   "パスワード"
      Height          =   255
      Index           =   0
      Left            =   8160
      TabIndex        =   19
      Top             =   5400
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "登録番号"
      Height          =   255
      Left            =   240
      TabIndex        =   18
      Top             =   5400
      Width           =   735
   End
   Begin VB.Label Label2 
      Caption         =   "電話番号"
      Height          =   255
      Left            =   6240
      TabIndex        =   16
      Top             =   5400
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "接続先名"
      Height          =   255
      Left            =   3360
      TabIndex        =   15
      Top             =   5400
      Width           =   855
   End
End
Attribute VB_Name = "DIALUP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'AZUMA 追加 START (VER610)
Dim intSortCol    As Integer    '前回ソートした列
Dim intSortNarabi As Integer    'ソート用並び替え方法 0:昇順   1：降順
                                '1:一般的な昇順 2:一般的な降順 3:数値の昇順 4:数値の降順 5:文字列の昇順 6:文字列の降順
Private Const SORT_SHOU = 0     '昇順
Private Const SORT_KOU = 1      '降順
'AZUMA 追加 END (VER610)




'*************************************************************
'*
'*      ファイル→ダイアルアップ登録ファイルを保存 メニュー選択時
'*  ACTION:ダイアルアップ登録ファイルを保存
'*
'*   OUT:none    IN:ｶｰﾄﾞ登録ファイル
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************


Private Sub CMD_DIALOPEN_Click()

    response = MsgBox("接続先ﾘｽﾄのﾌｧｲﾙを読み込もうとしています。本当に実行しますか？", vbYesNo + vbExclamation)
    If response <> vbYes Then
      GoTo L_OPENDIALUPEND
    End If
    
    
    Dim X, Y As Integer
    
    On Error GoTo L_OPENDIALUPEND
        
    If CommonDialog1.FileName = "" Then 'もしFILENAMEが""の時
        CommonDialog1.FileName = "*.dup"
    End If
    
    TEMP = CommonDialog1.FileName
    CommonDialog1.FileName = "*.dup"
    CommonDialog1.Filter = "接続先ファイル(*.dup)|*.dup"
    CommonDialog1.FilterIndex = 1
    CommonDialog1.ShowOpen  'ﾌｧｲﾙをｵｰﾌﾟﾝする
    
    pubDIALUPFilename = CommonDialog1.FileName
    
L_OPENDIALUP:
    ' If pubDEBUG <> vbYes Then
        On Error GoTo L_OPENDIALUPERR
    ' Else
    '     On Error GoTo 0
    ' End If
         
    Open pubDIALUPFilename For Input As #1
             
    
    Dim w(6)
    
    '----- 最初に各種設定を読み込む
    Input #1, w(1), w(2), w(3), w(4), w(5)  'DIALLIST Ver1.0",日付,外線使用の有無,外線番号
    
    Check1.Value = Val(w(3)) '外線番号使用有り無し
    Text6.Text = w(4)      ' 外線番号
    If w(5) = "1" Then
        OptionPULSE.Value = 1 'トーン：０　パルス：１
        OptionTONE.Value = 0 'トーン：０　パルス：１
    Else
        OptionPULSE.Value = 0 'トーン：０　パルス：１
        OptionTONE.Value = 1 'トーン：０　パルス：１
    End If
    
    '----　幅を読み込む
    Input #1, w(1), w(2), w(3), w(4), w(5)
    
    For X = 0 To grdDial.Cols - 1
        grdDial.ColWidth(X) = Val(w(X + 1)) '各行の幅をSET
    Next
    
     '--------------------------
    
    Y = 1
    '--- 前の情報をすべて消す -----
    TEMP = grdDial.Rows
    grdDial.Rows = 1
    grdDial.Rows = TEMP
    
      
    Do While Not EOF(1)
    
        If (Y >= grdDial.Rows) Then grdDial.Rows = Y + 1
        
        Input #1, w(1), w(2), w(3), w(4), w(5)
        For X = 1 To 5
            grdDial.TextMatrix(Y, X - 1) = w(X)
        Next X
        Y = Y + 1
    Loop
    
    Close #1
    
    
    GoTo L_OPENDIALUPEND
    
L_OPENDIALUPERR:
    
    dummy = MsgBox("読み込んだ接続先ファイルが見つからないか異常があります", vbExclamation)
    Close #1
L_OPENDIALUPEND:
End Sub

Private Sub CMD_DIALSAVE_Click()
    On Error GoTo L_SAVEDIALUPEND


    response = MsgBox("接続先ﾘｽﾄのﾌｧｲﾙを作成しようとしています。本当に実行しますか？", vbYesNo + vbExclamation)
    If response <> vbYes Then
        GoTo L_SAVEDIALUPEND
    End If

    If CommonDialog1.FileName = "" Then 'もしFILENAMEが""の時

        CommonDialog1.FileName = "*.dup"

    End If

    CommonDialog1.CancelError = True
    CommonDialog1.Filter = "接続先ファイル(*.dup)|*.dup"
    CommonDialog1.FilterIndex = 1
    CommonDialog1.ShowSave  'ﾌｧｲﾙをｾｰﾌﾞする


    '--------------セーブを開始する前に電話番号ﾘｽﾄを整列させる-------------------


    Open CommonDialog1.FileName For Output As #1
    
    'その他の設定を最初に書き込む
    
    TEMP = ""
    TEMP = TEMP + "DIALLIST Ver1.0" + Chr$(&H22) + "," + Chr$(&H22) + CStr(Now) + Chr$(&H22) + "," + Chr$(&H22)
    TEMP = TEMP + Str(Check1.Value) + Chr$(&H22) + "," + Chr$(&H22) '外線呼び出しなし
    TEMP = TEMP + Text6.Text + Chr$(&H22) + "," + Chr$(&H22) '外線呼び出し番号
    
    If OptionTONE.Value = True Then
        TEMP = TEMP + "0" + Chr$(&H22)  'トーン
    Else
        TEMP = TEMP + "1" + Chr$(&H22)  'パルス
    End If
    Print #1, TEMP     '設定情報をＳＡＶＥ
    
    
    TEMP = ""
    For X = 0 To (grdDial.Cols - 1)     '列の幅の設定
        If X = (grdDial.Cols - 1) Then
            TEMP = TEMP + Chr$(&H22) + Str(grdDial.ColWidth(X)) + Chr$(&H22)
        Else
            TEMP = TEMP + Chr$(&H22) + Str(grdDial.ColWidth(X)) + Chr$(&H22) + ","
        End If
    
    Next
    
    Print #1, TEMP     '各行の幅をＳＡＶＥ
     '-------------接続先情報を書き込む-------------
    For Y = 1 To grdDial.Rows - 1
        TEMP = ""
        For X = 0 To (grdDial.Cols - 1)
        
            If X = (grdDial.Cols - 1) Then
                TEMP = TEMP + Chr$(&H22) + grdDial.TextMatrix(Y, X) + Chr$(&H22)
            Else
                TEMP = TEMP + Chr$(&H22) + grdDial.TextMatrix(Y, X) + Chr$(&H22) + ","
            End If
        
        Next X
        Print #1, TEMP
    
    Next Y
    '---------------------------------
    GoTo L_SAVEDIALUPEND
    
L_SAVEDIALUPERR:
    
    MsgBox ("正常に書き込みができません")
    
L_SAVEDIALUPEND:
    
    Close #1

End Sub

'*************************************************************
'*          設定ボタン押下時
'*
'*  ACTION:ダイアルリストファイルにデーターを書き込む
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub CMD_SAVE_Click()

    '---- 電話番号に数字以外が含まれているかﾁｪｯｸ -----
    
    For i = 1 To Len(Text4.Text)
    
        TEMP = Mid$(Text4.Text, i, 1)
        
        If TEMP >= "0" And TEMP <= "9" Or TEMP = "-" Or TEMP = "*" Or TEMP = "#" Then
          GoTo SETDATA
        Else
            GoTo SETERR3 '電話番号に可能な文字以外が入っている場合はエラー
        End If
    
SETDATA:
    Next
    
    
    '--------- 設定データを確認し登録する ------
    
    On Error GoTo 0
    
    'AZUMA 修正 START (VER610)
    'If (Val(Text1.Text) > 99) Or (Val(Text1.Text) = 0) Then GoTo SETERR1
    '   '設定番号が99より大きいか0の場合エラー
    If (Val(Text1.Text) > 999) Or (Val(Text1.Text) = 0) Then GoTo SETERR1
       '設定番号が999より大きいか0の場合エラー
    'AZUMA 修正 END (VER610)
    
    '表の行数が足りない場合は増やす。---------
    If (Val(Text1.Text) + 1) > grdDial.Rows Then
        'AZUMA 修正 START (VER610)
        'grdDial.Rows = Val(Text1.Text) + 1
        intOldMax = grdDial.Rows
        intNewMax = Val(Text1.Text)
        grdDial.Rows = intNewMax + 1
        For intNo = intOldMax To intNewMax
            grdDial.TextMatrix(intNo, 0) = intNo
        Next
        grdDial.Row = intNewMax
        'AZUMA 修正 END (VER610)
    End If
    
    ''------ DATAの設定 -----
    'AZUMA 修正 START (VER610)
    'NUM = Val(Text1.Text)
    NUM = grdDial.Row
    If grdDial.TextMatrix(NUM, 0) <> Text1.Text Then
        If MsgBox("登録番号" & Text1.Text & "は設定済みです。上書きしますか？", vbCritical + vbYesNo) = vbNo Then
            Exit Sub
        End If
        For intNo = 1 To grdDial.Rows
            If grdDial.TextMatrix(intNo, 0) = Text1.Text Then
                NUM = intNo
                Exit For
            End If
        Next
    End If
    'AZUMA 修正 END (VER610)
    
    grdDial.TextMatrix(NUM, 0) = Text1.Text '登録番号を設定
    grdDial.TextMatrix(NUM, 1) = Text2.Text 'ｼﾘｱﾙ番号を設定
    grdDial.TextMatrix(NUM, 2) = Text3.Text '接続先名を設定
    grdDial.TextMatrix(NUM, 3) = Text4.Text 'ダイアル番号を設定
    grdDial.TextMatrix(NUM, 4) = Text5.Text 'パスワードを設定
    
    DIALLISTSET 'DIALLIST FILEを設定する
    GoTo SETEND

SETERR1:
    'AZUMA 修正 START (VER610)
    'response = MsgBox("番号は１以上９９以下でなければなりません", vbCritical)
    response = MsgBox("番号は１以上９９９以下でなければなりません", vbCritical)
    'AZUMA 修正 END (VER610)
    GoTo SETEND
        
SETERR3:
    response = MsgBox("電話番号に数字以外が含まれています", vbCritical)
    GoTo SETEND
        
        
SETEND:

End Sub


'*************************************************************
'*          接続ボタン押下時
'*
'*  ACTION:選択された相手に接続
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub CMD_CONECT_Click() '接続のコマンド---------

    CMD_CONECT.Enabled = False '　ボタンを無効化
    
    '------ モデムの初期化 -----
    
    If F_ModemUse = "Yes" Then
      GoTo L_DIALEND
    End If
       
    'AZUMA 削除 START (VER638)
'    'AZUMA 追加 START(VER604)
'    '------ PIAFS通信対応 -----
'    'AZUMA 修正 START (VER612)
'    'If InStr(Text4.Text, "##") > 0 Then     '##でPIAFS通信を判断する
'    If pubCOMSELECT = "PIAFS" Then
'    'AZUMA 修正 END (VER612)
'        'PIAFS通信開始
'        If PiafsConnection = True Then
'            'PIAFS通信接続完了
'            GoTo L_DIALEND
'        Else
'            'PIAFS通信接続エラー
'            GoTo L_DIALERR
'        End If
'    End If
'    'AZUMA 追加 END(VER604)
    'AZUMA 削除 END (VER638)
    
    MAIN.MSComm.Output = "ATZ0" + vbcr + vblf  'モデムを初期化
    
    '---- 500mS WAIT -------
    usrWAIT10MS (50)
    
    'AZUMA 修正 END (VER617)
    'MAIN.MSComm.Output = SOPTION.Text7.Text + vbcr + vblf
    'モデムを初期化
    'AZUMA 修正 START (VER638)
'    If pubCOMSELECT = "PIAFS" Then
'        'PIAFS通信
'        MAIN.MSComm.Output = "ATQ0&WE0S0=1S30=60X0" + vbcr + vblf
'                            'Q0  :リザルトコードをパソコンに返す（OK,ERROR,CONNECT)
'                            'E0  :エコーバッックしない
'                            'S0=1:1回目の呼出音で着信に応えます
'                            'S30=60 : 10分間送受信がないと自動切断　S30=1で10秒の為、10分×60秒÷10=60
'                            'X0 : 拡張リザルトコード表示なし(CONNECT の後の通信速度を表示しない為)
'    Else
'        'モデム通信
'        MAIN.MSComm.Output = SOPTION.Text7.Text + vbcr + vblf
'    End If
    'モデム通信
    MAIN.MSComm.Output = SOPTION.Text7.Text + vbcr + vblf
    'AZUMA 修正 END (VER638)
    'AZUMA 修正 END (VER617)
    
    '---- 2S WAIT -------
    
    usrWAIT10MS (200)
    
    
    If OptionTONE.Value = True Then
    
        MSG$ = "T" 'トーンダイアルの場合
    Else
        MSG$ = "P" 'パルスダイアルの場合
    End If
    
    If Check1.Value = True Then
    
        MSG$ = MSG$ + Text6.Text + "///" '外線呼び出し番号＋WAITコマンドを追加
    
    End If
        
    
    MSG$ = "ATD" + MSG$ + Text4.Text + vbcr + vblf
    
    MAIN.MSComm.DTREnable = True
    MAIN.MSComm.InBufferCount = 0
    MAIN.MSComm.Output = MSG$
    DIALTEXT.Text = MSG$
    
    usrWAIT10MS (1)
    
    MAIN.MSComm.InBufferCount = 0
    
    '-------- 60秒間 リターンを待つ ---
    usrCLEARTIMER 'timer をクリア
    
    Do While pubTimer1s < 90
     
        If MAIN.MSComm.InBufferCount <> 0 Then GoTo L_DIALDETECT
         
        
        Label5.Caption = pubDestination + "切断まであと" + Str(90 - Int(pubTimer1s)) + "秒"
        dummy = DoEvents() '割り込みルーチンを処理
    
    Loop
    Label5.Caption = ""
    GoTo L_DIALERR
    
    '-------- 5秒間 CONNECTを待つ ---       'AZUMA 修正 (VER606)
L_DIALDETECT:
    Label5.Caption = ""
    usrCLEARTIMER 'timer をクリア
    
    'Do While pubTimer1s <= 2    '2秒待つ   'AZUMA 削除 (VER606)
    Do While pubTimer1s <= 5    '5秒待つ    'AZUMA 追加 (VER606)
    
        If MAIN.MSComm.InBufferCount >= 10 Then
            GoTo L_DIALDETECT2
        End If
        dummy = DoEvents() '割り込みルーチンを処理
    Loop
    
    GoTo L_DIALERR
    
    '--- 受信したのは CONNECT？ ------
L_DIALDETECT2:
    MAIN.MSComm.InputLen = MAIN.MSComm.InBufferCount
    pubRCVDATA = MAIN.MSComm.Input
    BOUND = UBound(pubRCVDATA)
    If BOUND <= 0 Then GoTo L_DIALERR
        ReDim Preserve pubRCVDATA(BOUND) As Byte
    
    If BOUND < 8 Then
        GoTo L_DIALERR
    End If
    
    For i = 0 To BOUND - 1
        If (pubRCVDATA(i) = Asc("C")) And (pubRCVDATA(i + 1) = Asc("O")) Then
            GoTo L_DIAL1
        End If
    Next
    
    
    GoTo L_DIALERR
L_DIAL1:
        
    'For j = i To (i + 6)
    '    If pubRCVDATA(j) <> Asc(Mid$("CONNECT", j - i + 1, 1)) Then
    '        GoTo L_DIALERR
    '    End If
    'Next
    
    For i = 0 To BOUND
        DIALTEXT.Text = DIALTEXT.Text + Chr$(pubRCVDATA(i))
    Next
    
    pubTimer10ms = 0
    Do While pubTimer10ms < 199    '990m秒待つ
        dummy = DoEvents() '割り込みルーチンを処理
    Loop
    
    
    
    MAIN.MSComm.InputMode = comInputModeText '入力をテキストモードに
    
    MAIN.MSComm.InputLen = MAIN.MSComm.InBufferCount
    
    DIALTEXT.Text = DIALTEXT.Text + MAIN.MSComm.Input
    
    'U+passwordを送る
    
    If DIALUP.Text5.Text = "" Then
        SPASSWORD.Show vbModal
        
        If SPASSWORD.Text1.Text <> "" Then
            DIALUP.Text5.Text = SPASSWORD.Text1.Text
        End If
    End If
    usrWAIT10MS (200)
    MAIN.MSComm.Output = "ECHOOFF" + vbcr + vblf '20100921
    
    usrWAIT10MS (100)
    
    MAIN.MSComm.InBufferCount = 0 ' ゴミを削除　20100921
    
    usrWAIT10MS (100)
    
    MAIN.MSComm.Output = "U" + DIALUP.Text5.Text + vbcr + vblf
    
    
    usrWAIT10MS (200)
    
    If MAIN.MSComm.InputLen < 5 Then
        response = MsgBox("パスワード応答がありません", vbOKOnly + vbExclamation)
    
        GoTo L_DIALERR
    End If
    
    MAIN.MSComm.InputLen = MAIN.MSComm.InBufferCount
    
    TEMP$ = MAIN.MSComm.Input
    DIALTEXT.Text = DIALTEXT.Text + TEMP$
    
    
    'AZUMA 修正 START (VER643)
    'If Mid(TEMP$, 4, 4) <> "UNIT" Then
    If InStr(TEMP, "UNIT") = 0 Then        'ECHOOFFの返信も残る場合がある為、InStrで実行
    'AZUMA 修正 END (VER643)
    
        response = MsgBox("パスワードが違います", vbOKOnly + vbExclamation)
        GoTo L_DIALERR
    End If
    
    response = MsgBox("接続しました", vbInformation)
    
    
    MAIN.MSComm.InputMode = comInputModeBinary '入力をバイナリモードに
    
    
    
    F_ModemUse = "Yes" 'モデム使用時 "Yes"設定
    F_PiafsUse = ""     'Piafsモデム使用時　"Yes"設定       'AZUMA 追加 (VER604)
    pubDestination = Text3.Text + ":" ' 接続先名
    
    DIALUP.Visible = False
    MAIN.MSComm.InBufferCount = 0
    GoTo L_DIALEND



L_DIALERR:
    On Error Resume Next 'AZUMA 追加 (VER604)
    MAIN.MSComm.DTREnable = False
    response = MsgBox("接続できませんでした", vbCritical)

L_DIALEND:
  CMD_CONECT.Enabled = True  '　ボタンを有効化

End Sub



'*************************************************************
'*          キャンセルボタン押下時
'*
'*  ACTION:ダイアルアップウインドウを非表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub CMD_CANCEL_Click() 'キャンセルコマンドルーチン

    DIALUP.Visible = False
    MAIN.MSComm.Output = "ATZ" + vbcr + vblf


End Sub


'*************************************************************
'*          キャンセルボタン押下時
'*
'*  ACTION:ダイアルアップウインドウを非表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub CMD_RET_Click() '戻るコマンドルーチン

    DIALLISTSET
    DIALUP.Visible = False
    MAIN.MSComm.Output = "ATZ" + vbcr + vblf

End Sub


'*************************************************************
'*          グリッドクリック時
'*
'*  ACTION:グリッドのデーターをテキストボックスに転写
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub grdDIAL_Click() 'グリッドをクリックした時、その内容を転写
    'AZUMA 修正 START (VER610)
    'If DIALmouse_row <> 0 Then
    '    Text1.Text = grdDial.TextMatrix(DIALmouse_row, 0)
    '    Text2.Text = grdDial.TextMatrix(DIALmouse_row, 1)
    '    Text3.Text = grdDial.TextMatrix(DIALmouse_row, 2)
    '    Text4.Text = grdDial.TextMatrix(DIALmouse_row, 3)
    '    Text5.Text = grdDial.TextMatrix(DIALmouse_row, 4)
    'End If
    With grdDial
        If .MouseRow > 0 Then
            Text1.Text = .TextMatrix(.MouseRow, 0)
            Text2.Text = .TextMatrix(.MouseRow, 1)
            Text3.Text = .TextMatrix(.MouseRow, 2)
            Text4.Text = .TextMatrix(.MouseRow, 3)
            Text5.Text = .TextMatrix(.MouseRow, 4)
        Else
            Exit Sub
        End If
    End With
    'AZUMA 修正 END (VER610)
    
    If Text3.Text <> "" And (F_ModemUse <> "Yes") Then
    
        response = MsgBox(Text3.Text + "にダイアルしますか？", vbYesNo)
        If response = vbYes Then
            CMD_CONECT_Click      ' ダイアルアップし接続する
        End If
    End If

End Sub

'*************************************************************
'*          ウインドウ非アクテイブ時
'*
'*  ACTION:非アクテイブにしない （STOPのみで終了）
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub Form_Deactivate() 'DIALUPﾌｫｰﾑがDEACTIVEになったとき
    ZOrder
End Sub



Private Sub Form_Load()
L_DIALFORMSET:
    
    grdDial.ColWidth(0) = 800 ' 番号列の幅
    'AZUMA 修正 START (VER610)
    'grdDial.ColWidth(1) = 1500 ' ｼﾘｱﾙ番号の幅
    'grdDial.ColWidth(2) = 2000 ' 接続先の幅
    'grdDial.ColWidth(3) = 1500 ' 電話番号の幅
    grdDial.ColWidth(1) = 2500 ' ｼﾘｱﾙ番号の幅
    grdDial.ColWidth(2) = 2000 ' 接続先の幅
    grdDial.ColWidth(3) = 1800 ' 電話番号の幅
    'AZUMA 修正 END (VER610)
    grdDial.ColWidth(4) = 1000 ' パスワードの幅
    
    grdDial.TextMatrix(0, 0) = "登録番号"
    grdDial.TextMatrix(0, 1) = "ｼﾘｱﾙ番号"
    grdDial.TextMatrix(0, 2) = "接続先"
    grdDial.TextMatrix(0, 3) = "電話番号"
    grdDial.TextMatrix(0, 4) = "パスワード"
    
    'AZUMA 追加 START (VER610)
    intSortCol = 0              '前回ソートした列に0列を設定
    intSortNarabi = SORT_SHOU   'ソート用並び替え方法 0:昇順
    'AZUMA 追加 END (VER610)
    
    On Error GoTo L_DIALFORMLOADERR
    
    
    DIALLISTNAME$ = GetSetting("JACKIN", "Diallist", "DialListName")
    DIALLISTTIME$ = GetSetting("JACKIN", "Diallist", "DialListTime")
    
    If DIALLISTNAME$ = "" Then GoTo L_DIALFORMLOADERR '記憶されていないとき初期化
    
    
    
    Check1.Value = Val(GetSetting("JACKIN", "Diallist", "GaisenYobidasiAri")) '外線呼出し番号を有効にするかどうか
    
    Text6.Text = GetSetting("JACKIN", "Diallist", "GaisenYobidasiBangou") ' 外線呼び出しに使用する番号
    
    If Val(GetSetting("JACKIN", "Diallist", "ToneOrPulse")) = 0 Then 'トーン信号：１
        OptionTONE_Click
    Else
        OptionPULSE_Click
    End If
    
    
    grdDial.ColWidth(0) = Val(GetSetting("JACKIN", "Diallist", "ColWidth0"))
    grdDial.ColWidth(1) = Val(GetSetting("JACKIN", "Diallist", "ColWidth1"))
    grdDial.ColWidth(2) = Val(GetSetting("JACKIN", "Diallist", "ColWidth2"))
    grdDial.ColWidth(3) = Val(GetSetting("JACKIN", "Diallist", "ColWidth3"))
    grdDial.ColWidth(4) = Val(GetSetting("JACKIN", "Diallist", "ColWidth4"))
    
    NUM = Val(GetSetting("JACKIN", "Diallist", "grdTotalNumber"))
    
    
    grdDial.Rows = NUM + 1
    
    For Y = 1 To NUM
        grdDial.TextMatrix(Y, 0) = GetSetting("JACKIN", "Diallist", "grdNum" + Str(Y))
        grdDial.TextMatrix(Y, 1) = GetSetting("JACKIN", "Diallist", "grdSerial" + Str(Y))
        grdDial.TextMatrix(Y, 2) = GetSetting("JACKIN", "Diallist", "grdName" + Str(Y))
        grdDial.TextMatrix(Y, 3) = GetSetting("JACKIN", "Diallist", "grdTelNum" + Str(Y))
        grdDial.TextMatrix(Y, 4) = GetSetting("JACKIN", "Diallist", "grdPass" + Str(Y))
    
    Next
    
    GoTo L_DIALFORMLOADEND
    
    
L_DIALFORMLOADERR:
    
    SETDIALLISTDEFAULT
    GoTo L_DIALFORMSET
    
L_DIALFORMLOADEND:

End Sub


'ダイアルリストをデフォルトに戻す

Public Sub SETDIALLISTDEFAULT()

    response = MsgBox("ダイアルリストが見つかりません。デフォルトに戻します", vbCritical)
    
    
    
    'デフォルトのダイアルリストファイルを書き込む
    
    SaveSetting "JACKIN", "Diallist", "DialListName", "DIALLIST Ver1.0 "
    SaveSetting "JACKIN", "Diallist", "DialListTime", CStr(Now)
    
    SaveSetting "JACKIN", "Diallist", "GaisenYobidasiAri", "0" '外線呼び出しなし
    SaveSetting "JACKIN", "Diallist", "GaisenYobidasiBangou", "0" '外線呼び出し番号
    SaveSetting "JACKIN", "Diallist", "ToneOrPulse", "0" 'トーン
    
    'AZUMA 修正 START (VER610)
    'SaveSetting "JACKIN", "Diallist", "ColWidth0", "500" ' Col(0)の幅
    'SaveSetting "JACKIN", "Diallist", "ColWidth1", "1500" ' Col(1)の幅
    'SaveSetting "JACKIN", "Diallist", "ColWidth2", "1500" ' Col(2)の幅
    SaveSetting "JACKIN", "Diallist", "ColWidth0", "800" ' Col(0)の幅
    SaveSetting "JACKIN", "Diallist", "ColWidth1", "2500" ' Col(1)の幅
    SaveSetting "JACKIN", "Diallist", "ColWidth2", "2500" ' Col(2)の幅
    'AZUMA 修正 END (VER610)
    SaveSetting "JACKIN", "Diallist", "ColWidth3", "1800" ' Col(3)の幅
    SaveSetting "JACKIN", "Diallist", "ColWidth4", "1000" ' Col(4)の幅
    
    
    SaveSetting "JACKIN", "Diallist", "grdTotalNumber", "1"
    
    SaveSetting "JACKIN", "Diallist", "grdNum" + Str(1), "1"
    SaveSetting "JACKIN", "Diallist", "grdSerial" + Str(1), "100"
    SaveSetting "JACKIN", "Diallist", "grdName" + Str(1), "東京マンション"
    SaveSetting "JACKIN", "Diallist", "grdTelNum" + Str(1), "03-1234-5678"
    'AZUMA 修正 START (VER606)
    'SaveSetting "JACKIN", "Diallist", "grdPass" + Str(1), "1234"
    SaveSetting "JACKIN", "Diallist", "grdPass" + Str(1), "8341"
    'AZUMA 修正 END (VER606)



End Sub

'ダイアルリストを書き込む

Private Sub DIALLISTSET()

    SaveSetting "JACKIN", "Diallist", "DialListName", "DIALLIST Ver1.0 "
    SaveSetting "JACKIN", "Diallist", "DialListTime", CStr(Now)
    
    SaveSetting "JACKIN", "Diallist", "GaisenYobidasiAri", Str(Check1.Value) '外線呼び出しなし
    SaveSetting "JACKIN", "Diallist", "GaisenYobidasiBangou", Text6.Text '外線呼び出し番号
    
    If OptionTONE.Value = True Then
        SaveSetting "JACKIN", "Diallist", "ToneOrPulse", "0" 'トーン
    Else
        SaveSetting "JACKIN", "Diallist", "ToneOrPulse", "1" 'パルス
    End If
    
    SaveSetting "JACKIN", "Diallist", "ColWidth0", Str(grdDial.ColWidth(0)) ' Col(0)の幅
    SaveSetting "JACKIN", "Diallist", "ColWidth1", Str(grdDial.ColWidth(1)) ' Col(1)の幅
    SaveSetting "JACKIN", "Diallist", "ColWidth2", Str(grdDial.ColWidth(2)) ' Col(2)の幅
    SaveSetting "JACKIN", "Diallist", "ColWidth3", Str(grdDial.ColWidth(3)) ' Col(3)の幅
    SaveSetting "JACKIN", "Diallist", "ColWidth4", Str(grdDial.ColWidth(4)) ' Col(4)の幅
    
    
    SaveSetting "JACKIN", "Diallist", "grdTotalNumber", Str(grdDial.Rows - 1) '桁数を読み込む
    
    
    For Y = 1 To grdDial.Rows - 1
        'AZUMA 修正 START (VER610)
        'SaveSetting "JACKIN", "Diallist", "grdNum" + Str(Y), Str(Y)
        SaveSetting "JACKIN", "Diallist", "grdNum" + Str(Y), grdDial.TextMatrix(Y, 0)
        'AZUMA 修正 END (VER610)
        SaveSetting "JACKIN", "Diallist", "grdSerial" + Str(Y), grdDial.TextMatrix(Y, 1)
        SaveSetting "JACKIN", "Diallist", "grdName" + Str(Y), grdDial.TextMatrix(Y, 2)
        SaveSetting "JACKIN", "Diallist", "grdTelNum" + Str(Y), grdDial.TextMatrix(Y, 3)
        SaveSetting "JACKIN", "Diallist", "grdPass" + Str(Y), grdDial.TextMatrix(Y, 4)
            
    Next


End Sub

Private Sub Form_Terminate()
    DIALUP.Visible = False
    DIALLISTSET 'ﾀﾞｲｱﾙﾘｽﾄをセーブする
End Sub

Private Sub OptionTONE_Click()

    OptionTONE.Value = 1
    OptionPULSE.Value = 0


End Sub

Private Sub OptionPULSE_Click()
    OptionTONE.Value = 0
    OptionPULSE.Value = 1

End Sub


'AZUMA 追加 START(VER604)
'*************************************************************
'*  PIAFS通信対応
'*
'*   戻り値　True :PIAFSモデム接続完了
'*         　False:PIAFSモデム接続不可
'*   著者：AZUMA  作成：2014.12.12
'*************************************************************

Private Function PiafsConnection() As Boolean
    Dim MSG         As String
    Dim TEMP        As String
    Dim strInput    As String
    
    PiafsConnection = False
    
    '-------- モデムを初期化① ---
    PiafsOut ("ATZ" + vbcr + vblf)
    
    '-------- モデムを初期化② ---
    PiafsOut (SOPTION.Text7.Text + vbcr + vblf)
    
    '-------- ダイヤル ---
    PiafsOut ("ATD" + Text4.Text + vbcr + vblf)
    
    '-------- モデム受信設定 ---
    MAIN.MSComm.InBufferCount = 0
    MAIN.MSComm.InputMode = comInputModeText '入力をテキストモードに
    MAIN.MSComm.InputLen = 0
    
    '-------- timer をクリア ---
    usrCLEARTIMER
    
    '-------- CONNECTを待つ ---
    TEMP = ""
    Do While pubTimer1s < 60
        If MAIN.MSComm.InBufferCount > 10 Then
            'コマンド受信
            TEMP = TEMP & PiafsInput
            If InStr(TEMP, "CONNECT") > 0 Then
                'CONNECT受信
                GoTo L_DIAL1
            End If
        End If
        Label5.Caption = pubDestination + "切断まであと" + Str(60 - Int(pubTimer1s)) + "秒"
        DoEvents
    Loop
    'エラー表示
    response = MsgBox("PIAFSモデムの応答がありません", vbOKOnly + vbExclamation)
    Exit Function

L_DIAL1:
    '-------- パスワードを待つ ---
    TEMP = ""
    Do While pubTimer1s < 60
        If MAIN.MSComm.InBufferCount > 10 Then
            'コマンド受信
            TEMP = TEMP & PiafsInput
            If InStr(TEMP, "パスワード") > 0 Then
                'パスワード受信
                GoTo L_DIAL2
            End If
        End If
        Label5.Caption = pubDestination + "切断まであと" + Str(60 - Int(pubTimer1s)) + "秒"
        DoEvents
    Loop
    'エラー表示
    response = MsgBox("インターホンからの応答がありません", vbOKOnly + vbExclamation)
    Exit Function

L_DIAL2:
    '-------- パスワードを入力させる ---
    If DIALUP.Text5.Text = "" Then
        SPASSWORD.Show vbModal
        If SPASSWORD.Text1.Text <> "" Then
            DIALUP.Text5.Text = SPASSWORD.Text1.Text
        End If
    End If
    usrWAIT10MS (50)    '500ms待つ
    
    '-------- U+passwordを送る ---
    PiafsOut ("U" + DIALUP.Text5.Text + vbcr + vblf)
    usrWAIT10MS (50)    '500ms待つ
    
    TEMP = ""
    Do While pubTimer1s < 5 '5秒待つ
        If MAIN.MSComm.InBufferCount > 4 Then
            'コマンド受信
            TEMP = TEMP & PiafsInput
            If InStr(TEMP, "UNIT") > 0 Then
                'UNIT受信
                GoTo L_DIAL3
            End If
            If InStr(TEMP, "NG") > 0 Then
                response = MsgBox("パスワードが違います", vbOKOnly + vbExclamation)
                'AZUMA 追加 START (VER612)
                PiafsOut ("+++" + vbcr + vblf)
                usrWAIT10MS (50)    '500ms待つ
                PiafsOut ("ATH" + vbcr + vblf)
                'AZUMA 追加 END (VER612)
                Exit Function
            End If
        End If
        DoEvents
    Loop
    'エラー表示
    response = MsgBox("パスワード応答がありません", vbOKOnly + vbExclamation)
    Exit Function

L_DIAL3:
    '-------- ECHOOFFを送る ---
    PiafsOut ("ECHOOFF" + vbcr + vblf)
    
    usrWAIT10MS (50)    '500ms待つ
    
    'コマンド受信
    TEMP = TEMP & PiafsInput
    
    response = MsgBox("接続しました", vbInformation + vbApplicationModal)
    
    MAIN.MSComm.InputMode = comInputModeBinary '入力をバイナリモードに
    
    F_ModemUse = "Yes" 'モデム使用時 "Yes"設定
    F_PiafsUse = "Yes"  'Piafsモデム使用時　"Yes"設定
    pubDestination = Text3.Text + ":" ' 接続先名
    
    DIALUP.Visible = False
    MAIN.MSComm.InBufferCount = 0
    PiafsConnection = True
    
End Function
'AZUMA 追加 END(VER604)

'AZUMA 追加 START(VER604)
'*************************************************************
'*  PIAFS送信対応
'*
'*   strOut　PIAFS送信コマンド設定
'*
'*   著者：AZUMA  作成：2014.12.12
'*************************************************************

Private Sub PiafsOut(ByVal strOut As String)
    
    '画面表示
    DIALTEXT.SelText = strOut
    
    'PIAFS送信
    MAIN.MSComm.Output = strOut
    '送信待ち
    Do
         DoEvents
    Loop Until MAIN.MSComm.OutBufferCount = 0
    
End Sub
'AZUMA 追加 END(VER604)

'AZUMA 追加 START(VER604)
'*************************************************************
'*  PIAFS受信対応
'*
'*   戻り値　PIAFSコマンド受信
'*
'*   著者：AZUMA  作成：2014.12.12
'*************************************************************

Private Function PiafsInput() As String
    Dim strInput As String
    
    'PIAFS受信
    strInput = MAIN.MSComm.Input
    
    '画面表示
    DIALTEXT.SelText = strInput
    
    '戻り値設定
    PiafsInput = strInput
    
End Function
'AZUMA 追加 END(VER604)


'AZUMA 追加 START (VER610)
Private Sub grdDial_DblClick()
'*************************************************************
'*
'*  grdDialをダブルクリックしたとき
'*  ACTION:ソート
'*
'*   OUT:none    IN:none
'*   著者：AZUMA  作成：2015.9.24 (VER610)   変更：
'*************************************************************
    Dim iCnt As Integer
    Dim iSpaceRow As Integer
    Dim iShou As Integer
    Dim iKou As Integer

    With grdDial
        If .MouseRow > 0 Then
            '見出し以外は処理しない
            Exit Sub
        End If
        
        'ソート
        Screen.MousePointer = vbHourglass

        '並び替え方法設定
        If intSortCol = .MouseCol Then
            If intSortNarabi = SORT_SHOU Then
                '降順に設定
                intSortNarabi = SORT_KOU
            Else
                '昇順に設定
                intSortNarabi = SORT_SHOU
            End If
        Else
            intSortCol = .MouseCol
            intSortNarabi = SORT_SHOU
        End If
        
        Select Case intSortCol
        Case 0, 4
            '登録番号、ﾊﾟｽﾜｰﾄﾞ
            iShou = 3   '数字で昇順
            iKou = 4    '数字で降順
        Case 1, 2, 3
            'シリアル番号、接続先名、電話番号
            iShou = 5   '文字列で昇順
            iKou = 6    '文字列で降順
        End Select
        
        'ソート列設定
        .Col = intSortCol
        
        'ソート行範囲設定
        .Row = 1
        .RowSel = .Rows - 1
        iSpaceRow = .Rows          '空白行の開始位置
        
        '昇順の時も一旦降順でソートして空白を後ろに移動してから、空白以外だけ後で昇順でソートする
        .Sort = iKou
        For iCnt = 1 To .Rows - 1
            If .TextMatrix(iCnt, intSortCol) = "" Then
                iSpaceRow = iCnt    '空白行の開始位置
                Exit For
            End If
        Next
    
        If intSortNarabi = SORT_SHOU Then
            '昇順で並び替え
            .RowSel = iSpaceRow - 1
            .Sort = iShou
        End If
            
        If iSpaceRow < .Rows - 1 Then
            '空白行が2行以上ある時は登録番号で昇順並び替え
            .Col = 0
            .Row = iSpaceRow
            .RowSel = .Rows - 1
            .Sort = 3
        End If
        Screen.MousePointer = vbDefault

    End With
End Sub
'AZUMA 追加 END (VER610)

