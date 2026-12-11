VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form DOWNLOAD 
   Caption         =   "履歴の読み込み"
   ClientHeight    =   8355
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   13710
   Icon            =   "DOWNLOAD.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   PaletteMode     =   1  'Z ｵｰﾀﾞｰ
   ScaleHeight     =   8355
   ScaleMode       =   0  'ﾕｰｻﾞｰ
   ScaleWidth      =   22534.25
   StartUpPosition =   2  '画面の中央
   Visible         =   0   'False
   Begin VB.CommandButton CMD_READCARDHIS 
      Caption         =   "ｶｰﾄﾞ履歴読取"
      Height          =   735
      Left            =   1560
      Picture         =   "DOWNLOAD.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   11
      Top             =   120
      Width           =   1215
   End
   Begin VB.CommandButton CMD_CHUSHI 
      Caption         =   "読取中止"
      Enabled         =   0   'False
      Height          =   732
      Left            =   4200
      Picture         =   "DOWNLOAD.frx":0894
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   10
      Top             =   120
      Width           =   1092
   End
   Begin VB.CommandButton CMD_READTELHIS 
      Caption         =   "電話履歴読取"
      Height          =   735
      Left            =   2880
      Picture         =   "DOWNLOAD.frx":4C98E
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   9
      Top             =   120
      Width           =   1215
   End
   Begin VB.CheckBox Check1 
      Caption         =   "本日データのみ保存"
      Height          =   735
      Left            =   6960
      TabIndex        =   8
      Top             =   120
      Width           =   1215
   End
   Begin MSFlexGridLib.MSFlexGrid grdLoad 
      Height          =   4695
      Left            =   120
      TabIndex        =   7
      Top             =   960
      Width           =   11055
      _ExtentX        =   19500
      _ExtentY        =   8281
      _Version        =   393216
      Rows            =   21
      Cols            =   14
      BackColor       =   12648447
      BackColorFixed  =   16761024
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.CommandButton CMD_PRINT 
      Caption         =   "印刷"
      Height          =   735
      Left            =   120
      Picture         =   "DOWNLOAD.frx":4CF18
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   6
      Top             =   5880
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton CMD_SAVE 
      Caption         =   "保存"
      Height          =   732
      Left            =   5760
      Picture         =   "DOWNLOAD.frx":4D222
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   5
      Top             =   120
      Width           =   1095
   End
   Begin VB.ComboBox CmbEraseunit 
      Height          =   300
      Left            =   8520
      Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
      TabIndex        =   4
      Top             =   480
      Width           =   1335
   End
   Begin VB.ComboBox CmbReadunit 
      Height          =   300
      Left            =   120
      Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
      TabIndex        =   1
      Top             =   480
      Width           =   1335
   End
   Begin VB.CommandButton CMD_RET 
      Caption         =   "戻る"
      Height          =   732
      Left            =   10080
      Picture         =   "DOWNLOAD.frx":4D664
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   0
      Top             =   120
      Width           =   1092
   End
   Begin MSComDlg.CommonDialog downDialog 
      Left            =   1320
      Top             =   5880
      _ExtentX        =   688
      _ExtentY        =   688
      _Version        =   393216
   End
   Begin VB.Label Label2 
      Caption         =   "履歴消去ﾕﾆｯﾄ"
      Height          =   255
      Left            =   8520
      TabIndex        =   3
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "履歴読取ﾕﾆｯﾄ"
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   240
      Width           =   1335
   End
End
Attribute VB_Name = "DOWNLOAD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'AZUMA 追加 START (VER638)
Private pChushiFlag As Boolean      '読取中止用フラグ
'AZUMA 追加 END (VER638)

Private Sub Check1_Click()

    SaveSetting "JACKIN", "DOWNLOAD", "Check1", Str(Check1.Value) '本日分のみセーブするのチェック記憶

End Sub

'AZUMA 追加 START (VER638)
'AZUMA 修正 START (VER638)
'Private Sub CmbReadunit_Click()
Private Sub CMD_READCARDHIS_Click()
'AZUMA 修正 END (VER638)
     
    If pubDEBUG <> vbYes Then ' デバッグ中ではないとき
        On Error GoTo L_COMBO2ERR
    End If
    If pubCOMSELECT = "" Then
        '未選択
        Call MsgBox("ユニットと接続されていません", vbCritical)
        Exit Sub
    End If
    
    Dim IY As Integer
    Screen.MousePointer = vbHourglass 'マウスに砂時計を表示

    If CmbReadunit.ListIndex = -1 Then GoTo L_COMBO1END 'コンボボックスが選択されていないとき
    
    'pubCardSetUNIT=読み込みユニットNo
    pubCardSetUNIT = pubCmbUNITReverse(CmbReadunit.ListIndex)
    
    'コマンド送信
    MAIN.MSComm.Output = "@" + Chr$(pubCardSetUNIT) + C_GETTRANSACTIONRANGE$
    
    'データ受信
    usrRECDATA
    
    If pubRCVCMD = 117 Then
    
       On Error GoTo L_COMBO1ERR
       M_NUMBEROFTRANSACTION = CSng(CSng(pubRCVDATA(2)) + pubRCVDATA(3) * 256#)
       STARTPOSITION = CSng(CSng(pubRCVDATA(0)) + pubRCVDATA(1) * 256#)
       If STARTPOSITION = 0 Then
          '繰り返しバッファフラグが立っていないとき
          'M_NUMBEROFTRANSACTIONから描画を開始する
          STARTPOSITION = M_NUMBEROFTRANSACTION - 1
       Else
          '繰り返しバッファフラグが立っているとき
         'STARTPOSITIONから描画を開始して0まで描画したらK_CARDBUF_HISMAXから描画する
          STARTPOSITION = STARTPOSITION - 1
       End If
    End If
    
    If M_NUMBEROFTRANSACTION > Max_NUMBEROFTRANSACTION Then
        Max_NUMBEROFTRANSACTION = M_NUMBEROFTRANSACTION
    End If
    
    '----- 表を再構築 ---------
    grdLoad.Rows = 1
    grdLoad.Rows = M_NUMBEROFTRANSACTION + 1
    
    '----- 表をクリアする
    For Y = 1 To M_NUMBEROFTRANSACTION
        grdLoad.Row = Y
        For X = 1 To 13
           grdLoad.TextMatrix(Y, X) = ""
        Next
    Next
    'FGETACCESSRECORD = 18 - 1  'このフラグをセットしていると１８バイト受信するとタイムアウト
    
    'FGETACCESSRECORDに設定したバイト数を受信したらusrRECDATAでループから出る
    If Val(Mid$(pubUNITREVISION$(pubCmbUNITReverse(CmbReadunit.ListIndex)), 2, 4)) >= 812 Then
       'VER812以降は室番号を含む為、受信するデータは20バイト
       FGETACCESSRECORD = 20 - 1   '先頭の!は含まない為-1する
    Else
       'VER812より前は室番号を含まない為、受信するデータは18バイト
       FGETACCESSRECORD = 18 - 1   '先頭の!は含まない為-1する
    End If
            
    Dim iRow As Integer
    iRow = 0
    
    'ボタンEnable設定
    Call SetButtonEnable(True)
    
    '新しい順に上から設定する
    For Y = M_NUMBEROFTRANSACTION To 1 Step -1
    
        '履歴を取得するポジションを設定する
        ReDim SENDDATA(1) As Byte
        SENDDATA(0) = STARTPOSITION Mod 256 ' START POSITION (LSB)
        SENDDATA(1) = STARTPOSITION \ 256    ' START POSITION (MSB)
        
        'コマンド送信前に10ms待つ
        Wait10ms (1)
        
        'コマンド送信
        MAIN.MSComm.Output = "@" + Chr$(pubCardSetUNIT) + C_GETACCESSRECORD$  ' for HANDY TERMINAL
        MAIN.MSComm.Output = SENDDATA
        On Error GoTo 0
    
        'データ受信
        usrRECDATA
    
        'Ｐ→Ｃ： 「@ UNITID 95  ;
        ' <STARTPOSITION>
        'Ｃ→Ｐ： 「！ UNITID 96
        ' <TAG POSITION>      2BYTE
        ' <TRANS TAG VALUE>   4BYTE
        ' <TRANS TYPE>        1BYTE
        ' <TRANS YEAR>        1BYTE
        ' <TRANS MONTH>       1BYTE
        ' <TRANS DATE>        1BYTE
        ' <TRANS HOUR>        1BYTE
        ' <TRANS MINUTE>      1BYTE
    
        '---- HANDY TERMINAL ------
        If pubRCVCMD = 96 Then
    
            TRANSTAGPOS = pubRCVDATA(0) + pubRCVDATA(1) * 256
        
            TRANSTAGVALUE = 0
            For i = 0 To 3
                TRANSTAGVALUE = TRANSTAGVALUE + pubRCVDATA(2 + i) * 256 ^ i
            Next
        
            '日時
            If pubRCVDATA(7) > 90 Then
                tyear$ = Str(1900 + pubRCVDATA(7))
            Else
                tyear$ = Str(2000 + pubRCVDATA(7))
            End If
            tmonth$ = Right$(Str(pubRCVDATA(8) + 100), 2)
            tdate$ = Right$(Str(pubRCVDATA(9) + 100), 2)
            tHour$ = Right$(Str(pubRCVDATA(10) + 100), 2)
            tminute$ = Right$(Str(pubRCVDATA(11) + 100), 2)
        
            UNITTIME$ = tyear$ + "/" + tmonth$ + "/" + tdate$ + " " + tHour$ + ":" + tminute$
            
            '---- 設定番号を設定 ----
            With grdLoad
                iRow = iRow + 1    '行番号
                .TextMatrix(iRow, 0) = iRow
                '--- TAG値を設定 -----------------
                .TextMatrix(iRow, 1) = UNITTIME$  '時刻の表示
                .TextMatrix(iRow, 2) = pubUNITIDNAME$(pubCardSetUNIT)
                TRANSTYPE = pubRCVDATA(6)
                usrMSGTRANSACTIONTYPE 'TRANSTYPE→TYPEMSG$に状況をセット
                .TextMatrix(iRow, 3) = TYPEMSG$
                If TRANSTAGVALUE <> 0 Then
                    .TextMatrix(iRow, 11) = Str(TRANSTAGVALUE)
                End If
                '---室番号
                If UBound(pubRCVDATA) >= 13 Then
                    Dim lngTemp As Long
                    lngTemp = Val(pubRCVDATA(12)) * 256 + Val(pubRCVDATA(13))       '未登録カードの室番号に9999以上が設定されているバグのオーバーフロー対応
                    .TextMatrix(iRow, 4) = lngTemp
                End If
                '---メモリ番号
                .TextMatrix(iRow, 12) = TRANSTAGPOS
                
                '履歴をスクロールして設定中のデータが表示されるようにする
                If iRow > 20 Then
                    .TopRow = iRow - 20
                End If
            End With
            
            '読取中止フラグが押されたら出る
            If pChushiFlag Then
                Exit For
            End If
        Else  'pubRCVCMD=96のELSE
             response = MsgBox("ユニットの応答が有りません。", vbCritical)
             GoTo L_COMBO1END
        End If 'pubRCVCMD=96のENDIF
        
        '次に描画するデータのポジションを設定する
        STARTPOSITION = STARTPOSITION - 1
        If STARTPOSITION = -1 Then
            '繰り返しバッファフラグが立っている時に0まで書き込んだらK_CARDBUF_HISMAXから描画する
            STARTPOSITION = K_CARDBUF_HISMAX - 1
        End If
    
    Next Y
    FGETACCESSRECORD = 0    'このフラグをセットしているとXXバイト受信するとタイムアウト

    GoTo L_COMBO1END
   
L_COMBO1ERR:
    MsgBox ("読み取る値に異常があります。記憶消去ﾕﾆｯﾄを実行してください")
    GoTo L_COMBO1END
   
L_COMBO2ERR:
     'AZUMA 修正 START (VER648)
   'ummy = MsgBox("通信エラーを検出しました", vbExclamation)
   dummy = MsgBox("通信エラーを検出しました" & vbCrLf & "オプション画面の「応答時間」を追加して再度実行して下さい｡", vbCritical)
    'AZUMA 修正 END (VER648)
    GoTo L_COMBO1END
   
L_COMBO1END:
    'ボタンEnable設定
    SetButtonEnable (False)
    Screen.MousePointer = vbDefault
    
End Sub
'AZUMA 追加 END (VER638)


'AZUMA 削除 START (VER638)
'Private Sub CmbReadunit_Click()
'
'    If pubDEBUG <> vbYes Then ' デバッグ中ではないとき
'        On Error GoTo L_COMBO2ERR
'    End If
'    'AZUMA 追加 START (VER625)
'    If pubCOMSELECT = "" Then
'        '未選択
'        Call MsgBox("ユニットと接続されていません", vbCritical)
'        Exit Sub
'    End If
'    'AZUMA 追加 END (VER625)
'
'    usrREALTIMESTOP  'リアルタイム調査をストップする。
'
'
'    Dim IY As Integer
'    Screen.MousePointer = vbHourglass 'マウスに砂時計を表示
'
'    If CmbReadunit.ListIndex = -1 Then GoTo L_COMBO1END 'コンボボックスが選択されていないとき
'
'    pubCardSetUNIT = pubCmbUNITReverse(CmbReadunit.ListIndex)
'    'pubCardSetUNIT=読み込みユニットNo
'    'End If
'
'     If Left$(pubUNITREVISION$(pubCardSetUNIT), 1) <> "T" Then 'TELLOCKSでないとき
'
'         '----- FLEXI SCAN ROUTINE ------------------------------------------------------------------
'
'         MAIN.MSComm.Output = "@" + Chr$(pubCardSetUNIT) + C_GETTRANSACTIONDATABASE$ + Chr$(0)
'
'         usrRECDATA
'
'         If pubRCVCMD = 97 Then
'
'             PSTARTPOSITION = CInt(pubRCVDATA(0)) + CInt(pubRCVDATA(1)) * 256
'             M_NUMBEROFTRANSACTION = CInt(pubRCVDATA(2)) + CInt(pubRCVDATA(3)) * 256
'
'             If M_NUMBEROFTRANSACTION > Max_NUMBEROFTRANSACTION Then
'                     Max_NUMBEROFTRANSACTION = M_NUMBEROFTRANSACTION
'             End If
'             '----- 表を再構築 ---------
'
'             grdLoad.Rows = M_NUMBEROFTRANSACTION + 1
'
'             '----- 表をクリアする 但し項目のところはそのまま
'             TEMP = grdLoad.Rows
'             grdLoad.Rows = 1
'             grdLoad.Rows = TEMP
'             If TEMP < 21 Then
'                 grdLoad.Rows = 21
'             End If
'
'             nowdate$ = Format(Now, "yyyy/mm/dd hh:nn") '99.9.1
'             F_UNMATCH = 0  'カード登録ファイルの設定番号とユニットの設定が一致していないフラグクリア
'
'             For Y = 1 To M_NUMBEROFTRANSACTION
'                 i = Y - 1
'
'                 TRANSTAGPOS = (CSng(pubRCVDATA(4 + i * 11)) + CSng(pubRCVDATA(5 + i * 11)) * 256)
'                 TRANSTIME = CSng(pubRCVDATA(6 + i * 11)) + CSng(pubRCVDATA(7 + i * 11)) * 256
'                 TRANSEVENTCOUNT = CSng(pubRCVDATA(8 + i * 11)) + CSng(pubRCVDATA(9 + i * 11)) * 256
'
'                 TRANSTAGVALUE = 0
'
'                 For j = 0 To 3
'                     TRANSTAGVALUE = TRANSTAGVALUE + CSng(pubRCVDATA(10 + j + i * 11)) * (256 ^ j)
'                 Next
'                 TAGVALUE = (TRANSTAGVALUE)
'
'                 TRANSTYPE = CSng(pubRCVDATA(14 + i * 11))
'
'                 '------ 表のTRANSTAGPOS に値がセットされているかチェック ----
'
'                 If TRANSTAGVALUE <> Val(DTgrdCARD(8, TRANSTAGPOS)) And TRANSTAGPOS <> 0 Then
'                     For IY = 1 To pubCARDMaxY '一致する値を表から探し出す。
'                         If TRANSTAGVALUE = Val(DTgrdCARD(8, IY)) Then
'                             TRANSTAGPOS = IY
'                             GoTo LTAGVALUEERR
'                         End If
'                     Next IY
'
'LTAGVALUEERR:
'
'                     If F_UNMATCH = 0 Then ' まだウオーニングメッセージを出していないとき
'                         F_UNMATCH = MsgBox("警告：カード登録ファイルの設定番号とユニットの設定が一致していません" + vbcr + "カード登録ファイル情報のユニットへの設定" + vbcr + "およびユニットの通行記憶消去を行なってください。", vbExclamation)
'                     End If
'
'                    '-------エラー部分を 赤色にセット -------
'
'             '                IY = M_NUMBEROFTRANSACTION - Y + 1
'             '            For i = 1 To grdLoad.Cols - 1
'             '                grdLoad.Row = IY
'             '                grdLoad.Col = i
'             '                grdLoad.CellBackColor = &HFF&          '赤色を設定
'             '            Next
'                 End If
'
'                 '---- 設定番号を設定 ----
'
'                 grdLoad.TextMatrix(Y, 0) = Y
'
'                 '--- TAG値を設定 -----------------
'
'                 IY = M_NUMBEROFTRANSACTION - Y + 1
'
'                     nowdate$ = Format(DateAdd("n", -1 * TRANSTIME, nowdate$), "yyyy/mm/dd hh:nn")
'
'                     grdLoad.TextMatrix(IY, 1) = nowdate$
'
'                     'If Right$(dum$, 1) = ":" Then
'                      '       Nowdate$ = Left$(DateAdd("n", -1 * TRANSTIME, Nowdate$), 13)
'                       '  Else
'                        '     Nowdate$ = Left$(DateAdd("n", -1 * TRANSTIME, Nowdate$), 14)
'                     'End If
'                     grdLoad.TextMatrix(IY, 2) = pubUNITIDNAME$(pubCardSetUNIT)
'
'                     usrMSGTRANSACTIONTYPE 'TRANSTYPE→TYPEMSG$に状況をセット
'
'                     grdLoad.TextMatrix(IY, 3) = TYPEMSG$
'
'                     If TAGVALUE <> 0 Then
'                         grdLoad.TextMatrix(IY, 11) = Str(TAGVALUE)
'                     End If
'
'                     If ((TAGVALUE = Val(DTgrdCARD(8, TRANSTAGPOS))) Or ((Left(TYPEMSG$, 7) = "ﾊﾟｽﾜｰﾄﾞ"))) And TRANSTAGPOS <> 0 Then
'                         For IX = 1 To 10
'                             grdLoad.TextMatrix(IY, IX + 3) = DTgrdCARD(IX, TRANSTAGPOS)
'                         Next
'                     End If
'
'
'                     '-------- エラー時 色の設定を行なう -------
'                     grdLoad.Row = IY
'                     For i = 3 To grdLoad.Cols - 1
'                         grdLoad.Col = i
'                         grdLoad.CellForeColor = TYPEMSGCOLOR          '色を設定
'                     Next
'
'                 Next
'
'            Else  'pubRCVCMD=97のELSE
'
'                 response = MsgBox("ユニットの応答が有りません。", vbCritical)
'
'            End If 'pubRCVCMD=97のENDIF
'
'         '----- ユニット SCAN ROUTINE ------------------------------------------------------------------
'
'     Else    'TELLOCKS SCAN or HANDY TERMINAL用 ELSE
'         '----- FLEXI SCAN ROUTINE ------------------------------------------------------------------
'
'         'AZUMA 修正 START (VER628)
'         'MAIN.MSComm.Output = "@" + Chr$(1) + C_GETTRANSACTIONRANGE$
'         MAIN.MSComm.Output = "@" + Chr$(pubCardSetUNIT) + C_GETTRANSACTIONRANGE$
'         'AZUMA 修正 END (VER628)
'
'         usrRECDATA
'
'          If pubRCVCMD = 117 Then
'
'             On Error GoTo L_COMBO1ERR
'             STARTPOSITION = CSng(CSng(pubRCVDATA(0)) + pubRCVDATA(1) * 256#)
'             M_NUMBEROFTRANSACTION = CSng(CSng(pubRCVDATA(2)) + pubRCVDATA(3) * 256#)
'         End If
'
'
'         If M_NUMBEROFTRANSACTION > Max_NUMBEROFTRANSACTION Then
'                 Max_NUMBEROFTRANSACTION = M_NUMBEROFTRANSACTION
'         End If
'
'         '----- 表を再構築 ---------
'         grdLoad.Rows = 1
'         'AZUMA 修正 START (VER625)
'         'grdLoad.Rows = M_NUMBEROFTRANSACTION + 2
'         grdLoad.Rows = M_NUMBEROFTRANSACTION + 1
'         'AZUMA 修正 END (VER625)
'
'         '----- 表をクリアする
'         'AZUMA 修正 START (VER625)
'         'For Y = 1 To M_NUMBEROFTRANSACTION + 1
'         For Y = 1 To M_NUMBEROFTRANSACTION
'         'AZUMA 修正 END (VER625)
'                 grdLoad.Row = Y
'             For X = 1 To 13
'                     grdLoad.TextMatrix(Y, X) = ""
'             Next
'         Next
'         'AZUMA 修正 START (VER626)
'         'FGETACCESSRECORD = 18 - 1  'このフラグをセットしていると１８バイト受信するとタイムアウト
'
'         'FGETACCESSRECORDに設定したバイト数を受信したらusrRECDATAでループから出る
'         If Val(Mid$(pubUNITREVISION$(CmbReadunit.ListIndex + 1), 2, 4)) >= 812 Then
'            'VER812以降は室番号を含む為、受信するデータは20バイト
'            FGETACCESSRECORD = 20 - 1   '先頭の!は含まない為-1する
'         Else
'            'VER812より前は室番号を含まない為、受信するデータは18バイト
'            FGETACCESSRECORD = 18 - 1   '先頭の!は含まない為-1する
'         End If
'         'AZUMA 修正 END (VER626)
'
'         For Y = 1 To M_NUMBEROFTRANSACTION
'
'             ReDim SENDDATA(1) As Byte
'             SENDDATA(0) = STARTPOSITION Mod 256 ' START POSITION (LSB)
'             SENDDATA(1) = STARTPOSITION \ 256    ' START POSITION (MSB)
'
'
'             'AZUMA 修正 START (VER628)
'             'MAIN.MSComm.Output = "@" + Chr$(1) + C_GETACCESSRECORD$   ' for HANDY TERMINAL
'             MAIN.MSComm.Output = "@" + Chr$(pubCardSetUNIT) + C_GETACCESSRECORD$  ' for HANDY TERMINAL
'             'AZUMA 修正 END (VER628)
'             MAIN.MSComm.Output = SENDDATA
'             On Error GoTo 0
'
'             usrRECDATA
'
'
' '    ;      Ｐ→Ｃ： 「@ UNITID 95  ;
'';           <STARTPOSITION>
'
'';          Ｃ→Ｐ： 「！ UNITID 96
'';               <TAG POSITION>      2BYTE
'';           <TRANS TAG VALUE>   4BYTE
'';           <TRANS TYPE>        1BYTE
'
'';           <TRANS YEAR>        1BYTE
'';           <TRANS MONTH>       1BYTE
'';           <TRANS DATE>        1BYTE
'';           <TRANS HOUR>        1BYTE
'';           <TRANS MINUTE>      1BYTE
'
'             '---- HANDY TERMINAL ------
'             If pubRCVCMD = 96 Then
'
'                TRANSTAGPOS = pubRCVDATA(0) + pubRCVDATA(1) * 256
'
'                TRANSTAGVALUE = 0
'                For i = 0 To 3
'                    TRANSTAGVALUE = TRANSTAGVALUE + pubRCVDATA(2 + i) * 256 ^ i
'                Next
'                TRANSTYPE = pubRCVDATA(6)
'
'                If pubRCVDATA(7) > 90 Then
'                    tyear$ = Str(1900 + pubRCVDATA(7))
'
'                Else
'                    tyear$ = Str(2000 + pubRCVDATA(7))
'
'                End If
'
'                tmonth$ = Right$(Str(pubRCVDATA(8) + 100), 2)
'                tdate$ = Right$(Str(pubRCVDATA(9) + 100), 2)
'                tHour$ = Right$(Str(pubRCVDATA(10) + 100), 2)
'                tminute$ = Right$(Str(pubRCVDATA(11) + 100), 2)
'
'                UNITTIME$ = tyear$ + "/" + tmonth$ + "/" + tdate$ + " " + tHour$ + ":" + tminute$
'
'                '---- 設定番号を設定 ----
'                grdLoad.Col = 0
'                grdLoad.Row = Y
'                grdLoad.TextMatrix(Y, 0) = (Y)
'
'                '--- TAG値を設定 -----------------
'
'                '列の名前の表示
'
'                grdLoad.Col = 1
'                grdLoad.Text = UNITTIME$  '時刻の表示
'
'                grdLoad.Col = 2
'                grdLoad.Text = pubUNITIDNAME$(pubCardSetUNIT)
'
'                usrMSGTRANSACTIONTYPE 'TRANSTYPE→TYPEMSG$に状況をセット
'                grdLoad.Col = 3
'                grdLoad.Text = TYPEMSG$
'
'                grdLoad.Col = 11
'                If TRANSTAGVALUE <> 0 Then
'                    grdLoad.Text = Str(TRANSTAGVALUE)
'                End If
'
'                'AZUMA 追加 START (VER611)
'                '---室番号
'                If UBound(pubRCVDATA) >= 13 Then
'                    grdLoad.Col = 4
'                    'AZUMA 修正 START (VER631)
'                    'grdLoad.Text = pubRCVDATA(12) * 256 + pubRCVDATA(13)
'                    Dim lngTemp As Long
'                    lngTemp = Val(pubRCVDATA(12)) * 256 + Val(pubRCVDATA(13))       '未登録カードの室番号に9999以上が設定されているバグのオーバーフロー対応
'                    grdLoad.Text = lngTemp
'                    'AZUMA 修正 END (VER631)
'                End If
'                'AZUMA 追加 END (VER611)
'
'                'AZUMA 追加 START (VER637)
'                '---メモリ番号
'                grdLoad.Col = 12
'                grdLoad.Text = TRANSTAGPOS
'                'AZUMA 追加 END (VER637)
'
'                'AZUMA 修正 START (VER632)
'                'If ((TRANSTAGVALUE = Val(DTgrdCARD(8, TRANSTAGPOS))) Or ((Left(TYPEMSG$, 7) = "ﾊﾟｽﾜｰﾄﾞ"))) And TRANSTAGPOS <> 0 Then
'                '    For IX = 1 To 10
'                '        grdLoad.Col = IX + 3
'                '        grdLoad.Text = DTgrdCARD(IX, TRANSTAGPOS)
'                '    Next
'                'End If
'                'AZUMA 削除 START (VER637)
'                '「ﾊﾟｽﾜｰﾄﾞ解錠」「ｶｰﾄﾞ室番号登録」で室番号が表示されない為、削除
'                'If TRANSTAGPOS <= 2000 Then
'                '    If ((TRANSTAGVALUE = Val(DTgrdCARD(8, TRANSTAGPOS))) Or ((Left(TYPEMSG$, 7) = "ﾊﾟｽﾜｰﾄﾞ"))) And TRANSTAGPOS <> 0 Then
'                '        For IX = 1 To 10
'                '            grdLoad.Col = IX + 3
'                '            grdLoad.Text = DTgrdCARD(IX, TRANSTAGPOS)
'                '        Next
'                '    End If
'                'End If
'                'AZUMA 削除 END (VER637)
'                'AZUMA 修正 END (VER632)
'             Else  'pubRCVCMD=96のELSE
'
'                 response = MsgBox("ユニットの応答が有りません。", vbCritical)
'                 GoTo L_COMBO1END
'
'             End If 'pubRCVCMD=96のENDIF
'
'
'             STARTPOSITION = STARTPOSITION + 1
'             If STARTPOSITION = 4096 Then 'K_CARDHISMAXと同じか？
'                 STARTPOSITION = 0
'             End If
'
'         Next Y
'         FGETACCESSRECORD = 0    'このフラグをセットしているとXXバイト受信するとタイムアウト
'
'         '----- TELLOCKS SCAN ROUTINE ------------------------------------------------------------------
'     End If ' HT OR TELLOCKS のＩＦ ＥＮＤ
'
'     GoTo L_COMBO1END
'
'L_COMBO1ERR:
'    MsgBox ("読み取る値に異常があります。記憶消去ﾕﾆｯﾄを実行してください")
'    GoTo L_COMBO1END
'
'L_COMBO2ERR:
'    dummy = MsgBox("通信エラーを検出しました", vbExclamation)
'    GoTo L_COMBO1END
'
'L_COMBO1END:
'
'    Screen.MousePointer = vbDefault
'    usrREALTIMESTART  'リアルタイム調査を再開する。
'
'End Sub
'AZUMA 削除 END (VER638)

'AZUMA 追加 START (VER638)
'---------------------------------------------
'  履歴読取時に各ボタンのEnabled設定を行う
' ※読み取り中に他の処理を実行するとエラーになる為
'
'   blnFlag：True設定時は履歴読取を開始するため、
'            読取中止ボタンのみ操作可能になる
'
'---------------------------------------------
Private Sub SetButtonEnable(ByVal blnFlag As Boolean)
    Dim ChushiFlag As Boolean   '読取中止ボタン用
    Dim SonotaFlag As Boolean   'その他のボタン用

    If blnFlag Then
        '読取開始
        ChushiFlag = True
        SonotaFlag = False
    Else
        '読取終了
        ChushiFlag = False
        SonotaFlag = True
    End If

    'ボタン設定
    CMD_CHUSHI.Enabled = ChushiFlag         '読取中止
    
    CmbReadunit.Enabled = SonotaFlag        'カード履歴読み取りユニット
    CMD_READCARDHIS.Enabled = SonotaFlag     'ｶｰﾄﾞ電話履歴読込       'AZUMA 追加　(VER647)
    CMD_READTELHIS.Enabled = SonotaFlag     '電話履歴読込
    CMD_SAVE.Enabled = SonotaFlag           '保存
    CmbEraseunit.Enabled = SonotaFlag       '履歴消去ﾕﾆｯﾄ
    CMD_RET.Enabled = SonotaFlag            '戻る
    
    '読取中止フラグの設定
    pChushiFlag = SonotaFlag
    
End Sub
'AZUMA 追加 END (VER638)

Private Sub CmbEraseunit_Click2()

    pubResponse = MsgBox("履歴が消えますが、それでもよろしいですか？", vbYesNo + vbQuestion)
    If pubResponse = vbNo Then GoTo L_COMBO2END

    'usrREALTIMESTOP  'リアルタイム調査をストップする。     'AZUMA 削除  (VER638)

    If CmbEraseunit.ListIndex = -1 Then GoTo L_COMBO2END
    
    MEMERASEUNIT = pubCmbUNITReverse(CmbEraseunit.ListIndex)

    MAIN.MSComm.Output = "@" + Chr$(MEMERASEUNIT) + C_GETTRANSACTIONRANGE$

    usrRECDATA
    
    If pubRCVCMD = 117 Then
         PSTARTPOSITION = 0
       ' PSTARTPOSITION = CInt(pubRCVDATA(0)) + CInt(pubRCVDATA(1)) * 256
       ' M_NUMBEROFTRANSACTION = CInt(pubRCVDATA(2)) + CInt(pubRCVDATA(3)) * 256
    Else
        response = MsgBox("ユニットが反応しません", vbCritical)
        GoTo L_COMBO2END
    
    End If
'---------------------------------------------------
    ReDim SENDDATA(5) As Byte
    SENDDATA(0) = pubRCVDATA(0)
    SENDDATA(1) = pubRCVDATA(1)
    
    SENDDATA(2) = pubRCVDATA(2)
    SENDDATA(3) = pubRCVDATA(3)

    SENDDATA(4) = pubRCVDATA(0) Xor pubRCVDATA(2)
    SENDDATA(5) = pubRCVDATA(1) Xor pubRCVDATA(3)

    MAIN.MSComm.InBufferCount = 0 '受信データーのクリア
    MAIN.MSComm.Output = "@" + Chr$(MEMERASEUNIT) + C_CLEARTRANSACTIONDATABASE$
    MAIN.MSComm.Output = SENDDATA
    
    'AZUMA 削除 START (VER652)
'    Screen.MousePointer = vbHourglass
'
'    '--- ３秒間待つ ----------
'     usrCLEARTIMER ' タイマをクリアする
'     Do While pubTimer1s < 4
'        dummy = DoEvents() '割り込みルーチンを処理
'        If MAIN.MSComm.InBufferCount <> 0 Then
'            pubTimer1s = 10
'        End If
'     Loop
'
'    Screen.MousePointer = vbDefault
    'AZUMA 削除 END (VER652)

    F_RECBUFFERCLEAR = 1
    usrRECDATA
    F_RECBUFFERCLEAR = 0
    
    If pubRCVCMD = 100 Then
        response = MsgBox(pubUNITIDNAME$(MEMERASEUNIT) + "の履歴を消去しました。", vbInformation)
    Else  'pubRCVCMD=97のELSE
        response = MsgBox("ユニットの応答が有りません。", vbCritical)
    End If 'pubRCVCMD=97のENDIF
   
L_COMBO2END:

    'usrREALTIMESTART  'リアルタイム調査を再開する。        'AZUMA 削除  (VER638)

End Sub

'AZUMA 追加 START (VER638)
Private Sub CMD_CHUSHI_Click()
    '履歴取得中なら中止する
    pChushiFlag = True
End Sub
'AZUMA 追加 END (VER638)


'AZUMA 追加 START (VER638)
Private Sub CMD_READTELHIS_Click()
    Dim strNum As String
   
    If pubCOMSELECT = "" Then
        '未選択
        Call MsgBox("ユニットと接続されていません", vbCritical)
        Exit Sub
    End If
    'AZUMA 削除 START (VER647)
    'If pubUNITREVISION$(1) = "" Then
    '    'ユニット1と接続されていない
    '    Call MsgBox("電話履歴受信対象のユニット「1」と接続されていません", vbCritical)
    '    Exit Sub
    'End If
    'AZUMA 削除 END (VER647)
    
    Dim IY As Integer
    Screen.MousePointer = vbHourglass 'マウスに砂時計を表示

    'AZUMA 修正 START (VER647)
    'ID = 1
    ''pubCardSetUNIT=読み込みユニットNo
    'pubCardSetUNIT = pubCmbUNITReverse(1)
    '
    ' 'コマンド送信
    'MAIN.MSComm.Output = "@" + Chr$(1) + C_GETTELTRANSACTIONRANGE$
    ID = pubCmbUNITReverse(CmbReadunit.ListIndex)
    
    'pubCardSetUNIT=読み込みユニットNo
    pubCardSetUNIT = pubCmbUNITReverse(CmbReadunit.ListIndex)

     'コマンド送信
     MAIN.MSComm.Output = "@" + Chr$(ID) + C_GETTELTRANSACTIONRANGE$
    'AZUMA 修正 END (VER647)
     'データ取得
     usrRECDATA
 
     If pubRCVCMD = 117 Then
         On Error GoTo L_TELHIS1ERR
         M_NUMBEROFTRANSACTION = CSng(CSng(pubRCVDATA(2)) + pubRCVDATA(3) * 256#)
         STARTPOSITION = CSng(CSng(pubRCVDATA(0)) + pubRCVDATA(1) * 256#)
         If STARTPOSITION = 0 Then
            '繰り返しバッファフラグが立っていないとき
            'M_NUMBEROFTRANSACTIONから描画を開始する
            STARTPOSITION = M_NUMBEROFTRANSACTION - 1
         Else
            '繰り返しバッファフラグが立っているとき
            'STARTPOSITIONから描画を開始して0まで描画したらK_TELBUF_HISMAXから描画する
            STARTPOSITION = STARTPOSITION - 1
         End If
     End If

     If M_NUMBEROFTRANSACTION > Max_NUMBEROFTRANSACTION Then
         Max_NUMBEROFTRANSACTION = M_NUMBEROFTRANSACTION
     End If
     '----- 表を再構築 ---------
     grdLoad.Rows = 1
     grdLoad.Rows = M_NUMBEROFTRANSACTION + 1

     '----- 表をクリアする
     For Y = 1 To M_NUMBEROFTRANSACTION
         grdLoad.Row = Y
         For X = 1 To 13
             grdLoad.TextMatrix(Y, X) = ""
         Next
     Next
 
     FGETACCESSRECORD = 22 - 1  'このフラグをセットしていると22バイト受信するとタイムアウト
 
     Dim iRow As Integer
     iRow = 0
     
     'ボタンEnable設定
     Call SetButtonEnable(True)
     
     '新しい順に上から設定する
     For Y = M_NUMBEROFTRANSACTION To 1 Step -1
   
       '履歴を取得するポジションを設定する
        ReDim SENDDATA(1) As Byte
        SENDDATA(0) = STARTPOSITION Mod 256    ' START POSITION (LSB)
        SENDDATA(1) = STARTPOSITION \ 256      ' START POSITION (MSB)
        
        'コマンド送信前に10ms待つ
        Wait10ms (1)
        
        'コマンド送信
        'AZUMA 修正 START (VER647)
        'MAIN.MSComm.Output = "@" + Chr$(1) + C_GETTELACCESSRECORD$   ' for TEL TELLOCK TERMINAL
        MAIN.MSComm.Output = "@" + Chr$(ID) + C_GETTELACCESSRECORD$   ' for TEL TELLOCK TERMINAL
        'AZUMA 修正 END (VER647)
        MAIN.MSComm.Output = SENDDATA
        
        'データ受信
        usrRECDATA
 
       'Ｐ→Ｃ： 「@ UNITID 122  ;
       '<STARTPOSITION>
       'Ｃ→Ｐ： 「！ UNITID 96
       '<TEL POSITION>      2BYTE
       '<TRANS TEL NUMBER>   8BYTE
       '<TRANS TYPE>        1BYTE
       '<TRANS YEAR>        1BYTE
       '<TRANS MONTH>       1BYTE
       '<TRANS DATE>        1BYTE
       '<TRANS HOUR>        1BYTE
       '<TRANS MINUTE>      1BYTE

        '---- HANDY TERMINAL ------
        If pubRCVCMD = 96 Then
            pubTELHEYANUM = Str(1000 * (pubRCVDATA(0) \ 16) + 100 * (pubRCVDATA(0) Mod 16) + _
                             10 * (pubRCVDATA(1) \ 16) + 1 * (pubRCVDATA(1) Mod 16))
            TELNUMBER = ""
            For i = 0 To 15
                If (i Mod 2) = 0 Then
                    '上位4ビット
                    strNum = pubRCVDATA(2 + Int(i / 2)) \ 16
                Else
                    '下位4ビット
                    strNum = pubRCVDATA(2 + Int(i / 2)) Mod 16
                End If
                If strNum <= 9 Then
                    TELNUMBER = TELNUMBER + Chr(&H30 + strNum)
                Else
                    Exit For
                End If
            Next
           
            '日時
            If pubRCVDATA(11) > 90 Then
                tyear$ = Str(1900 + pubRCVDATA(11))
            Else
                tyear$ = Str(2000 + pubRCVDATA(11))
            End If
            tmonth$ = Right$(Str(pubRCVDATA(12) + 100), 2)
            tdate$ = Right$(Str(pubRCVDATA(13) + 100), 2)
            tHour$ = Right$(Str(pubRCVDATA(14) + 100), 2)
            tminute$ = Right$(Str(pubRCVDATA(15) + 100), 2)
            UNITTIME$ = tyear$ + "/" + tmonth$ + "/" + tdate$ + " " + tHour$ + ":" + tminute$
   
            '---- 設定番号を設定 ----
            grdLoad.Col = 0
            With grdLoad
                iRow = iRow + 1    '行番号
               .TextMatrix(iRow, 0) = iRow
                '--- TEL値を設定 -----------------
                .TextMatrix(iRow, 1) = UNITTIME$  '時刻の表示
                .TextMatrix(iRow, 2) = pubUNITIDNAME$(ID)
                TRANSTYPE = pubRCVDATA(10)
                usrMSGTRANSACTIONTYPE 'TRANSTYPE→TYPEMSG$に状況をセット
                .TextMatrix(iRow, 3) = TYPEMSG$
                .TextMatrix(iRow, 4) = pubTELHEYANUM  '部屋番号をコピーする
                .TextMatrix(iRow, 6) = TELNUMBER  '電話番号をコピーする
                
                '履歴をスクロールして設定中のデータが表示されるようにする
                If iRow > 20 Then
                    .TopRow = iRow - 20
                End If
            End With
            
            '読取中止フラグが押されたら出る
            If pChushiFlag Then
                Exit For
            End If
       
        Else  'pubRCVCMD=96のELSE

            response = MsgBox("ユニットの応答が有りません。", vbCritical)
            GoTo L_TELHIS1END
    
        End If 'pubRCVCMD=96のENDIF

        '次に描画するデータのポジションを設定する
        STARTPOSITION = STARTPOSITION - 1
        If STARTPOSITION = -1 Then
            '繰り返しバッファフラグが立っている時に0まで書き込んだらK_CARDBUF_HISMAXから描画する
           STARTPOSITION = K_TELBUF_HISMAX - 1
        End If
 
     Next Y
     FGETACCESSRECORD = 0    'このフラグをセットしているとXXバイト受信するとタイムアウト

   
    GoTo L_TELHIS1END
L_TELHIS1ERR:
    MsgBox ("読み取る値に異常があります。記憶消去ﾕﾆｯﾄを実行してください")
   
L_TELHIS1END:
    'ボタンEnable設定
    Call SetButtonEnable(False)
    Screen.MousePointer = vbDefault
    
End Sub
'AZUMA 追加 END (VER638)



'AZUMA 削除 START (VER638)
'Private Sub CMD_READTELHIS_Click()
'    Dim strNum As String                 'AZUMA 追加 (VER618)
'
'    'AZUMA 追加 START (VER625)
'    If pubCOMSELECT = "" Then
'        '未選択
'        Call MsgBox("ユニットと接続されていません", vbCritical)
'        Exit Sub
'    End If
'    'AZUMA 追加 START (VER625)
'    'AZUMA 追加 START (VER633)
'    If pubUNITREVISION$(1) = "" Then
'        'ユニット1と接続されていない
'        Call MsgBox("電話履歴受信対象のユニット「1」と接続されていません", vbCritical)
'        Exit Sub
'    End If
'    'AZUMA 追加 START (VER633)
'
'    usrREALTIMESTOP  'リアルタイム調査をストップする。
'
'    Dim IY As Integer
'    Screen.MousePointer = vbHourglass 'マウスに砂時計を表示
'
'    ID = 1
'    pubCardSetUNIT = pubCmbUNITReverse(1)
'    'pubCardSetUNIT=読み込みユニットNo
'    'End If
'
'    If Left$(pubUNITREVISION$(ID), 1) = "T" Then 'TELLOCKSのとき
'
'        MAIN.MSComm.Output = "@" + Chr$(1) + C_GETTELTRANSACTIONRANGE$
'
'        usrRECDATA
'
'        If pubRCVCMD = 117 Then
'            On Error GoTo L_TELHIS1ERR
'            STARTPOSITION = CSng(CSng(pubRCVDATA(0)) + pubRCVDATA(1) * 256#) '+ 1   2008.9.1 はずした
'            M_NUMBEROFTRANSACTION = CSng(CSng(pubRCVDATA(2)) + pubRCVDATA(3) * 256#)
'        End If
'
'        If M_NUMBEROFTRANSACTION > Max_NUMBEROFTRANSACTION Then
'            Max_NUMBEROFTRANSACTION = M_NUMBEROFTRANSACTION
'        End If
'        '----- 表を再構築 ---------
'        grdLoad.Rows = 1
'        'AZUMA 修正 START (VER625)
'        'grdLoad.Rows = M_NUMBEROFTRANSACTION + 2
'        grdLoad.Rows = M_NUMBEROFTRANSACTION + 1
'        'AZUMA 修正 END (VER625)
'
'        '----- 表をクリアする
'        'AZUMA 修正 START (VER625)
'        'For Y = 1 To M_NUMBEROFTRANSACTION + 1
'        For Y = 1 To M_NUMBEROFTRANSACTION
'        'AZUMA 修正 END (VER625)
'            grdLoad.Row = Y
'            For X = 1 To 13
'                grdLoad.TextMatrix(Y, X) = ""
'            Next
'        Next
'
'        FGETACCESSRECORD = 22 - 1  'このフラグをセットしていると22バイト受信するとタイムアウト
'
'        For Y = 1 To M_NUMBEROFTRANSACTION
'
'            ReDim SENDDATA(1) As Byte
'            SENDDATA(0) = STARTPOSITION Mod 256 ' START POSITION (LSB)
'            SENDDATA(1) = STARTPOSITION \ 256    ' START POSITION (MSB)
'
'            MAIN.MSComm.Output = "@" + Chr$(1) + C_GETTELACCESSRECORD$   ' for TEL TELLOCK TERMINAL
'            MAIN.MSComm.Output = SENDDATA
'            usrRECDATA
'
'
'    '    ;      Ｐ→Ｃ： 「@ UNITID 122  ;
'';           <STARTPOSITION>
'
'';          Ｃ→Ｐ： 「！ UNITID 96
'';           <TEL POSITION>      2BYTE
'';           <TRANS TEL NUMBER>   8BYTE
'';           <TRANS TYPE>        1BYTE
'
'';           <TRANS YEAR>        1BYTE
'';           <TRANS MONTH>       1BYTE
'';           <TRANS DATE>        1BYTE
'';           <TRANS HOUR>        1BYTE
'';           <TRANS MINUTE>      1BYTE
'
'            '---- HANDY TERMINAL ------
'            If pubRCVCMD = 96 Then
'                pubTELHEYANUM = Str(1000 * (pubRCVDATA(0) \ 16) + 100 * (pubRCVDATA(0) Mod 16) + _
'                                 10 * (pubRCVDATA(1) \ 16) + 1 * (pubRCVDATA(1) Mod 16))
'                TELNUMBER = ""
'                For i = 0 To 15
'                    'AZUMA 修正 START (VER618)
'                    'If (i Mod 2) = 0 Then
'                    '    If Chr(&H30 + (pubRCVDATA(2 + Int(i / 2)) / 16)) <= 9 Then
'                    '        TELNUMBER = TELNUMBER + Chr(&H30 + (pubRCVDATA(2 + Int(i / 2)) \ 16))
'                    '    Else
'                    '        Exit For
'                    '    End If
'                    'Else
'                    '    If Chr(&H30 + (pubRCVDATA(2 + Int(i / 2)) Mod 16)) <= 9 Then
'                    '        TELNUMBER = TELNUMBER + Chr(&H30 + (pubRCVDATA(2 + Int(i / 2)) Mod 16))
'                    '    Else
'                    '        Exit For
'                    '    End If
'                    'End If
'                    If (i Mod 2) = 0 Then
'                        '上位4ビット
'                        strNum = pubRCVDATA(2 + Int(i / 2)) \ 16
'                    Else
'                        '下位4ビット
'                        strNum = pubRCVDATA(2 + Int(i / 2)) Mod 16
'                    End If
'                    If strNum <= 9 Then
'                        TELNUMBER = TELNUMBER + Chr(&H30 + strNum)
'                    Else
'                        Exit For
'                    End If
'                    'AZUMA 修正 END (VER618)
'                Next
'
'                TRANSTYPE = pubRCVDATA(10)
'
'                If pubRCVDATA(11) > 90 Then
'                    tyear$ = Str(1900 + pubRCVDATA(11))
'                Else
'                    tyear$ = Str(2000 + pubRCVDATA(11))
'                End If
'
'                tmonth$ = Right$(Str(pubRCVDATA(12) + 100), 2)
'                tdate$ = Right$(Str(pubRCVDATA(13) + 100), 2)
'                tHour$ = Right$(Str(pubRCVDATA(14) + 100), 2)
'                tminute$ = Right$(Str(pubRCVDATA(15) + 100), 2)
'
'                UNITTIME$ = tyear$ + "/" + tmonth$ + "/" + tdate$ + " " + tHour$ + ":" + tminute$
'
'                '---- 設定番号を設定 ----
'
'                grdLoad.Col = 0
'                grdLoad.Row = Y
'                grdLoad.TextMatrix(Y, 0) = (Y)
'
'                '--- TEL値を設定 -----------------
'
'                '列の名前の表示
'
'                grdLoad.Col = 1
'                grdLoad.Text = UNITTIME$  '時刻の表示
'
'                grdLoad.Col = 2
'                grdLoad.Text = pubUNITIDNAME$(ID)
'
'                usrMSGTRANSACTIONTYPE 'TRANSTYPE→TYPEMSG$に状況をセット
'                grdLoad.Col = 3
'                grdLoad.Text = TYPEMSG$
'
'                grdLoad.TextMatrix(Y, 4) = pubTELHEYANUM  '部屋番号をコピーする
'                grdLoad.TextMatrix(Y, 6) = TELNUMBER  '電話番号をコピーする
'
'                'AZUMA 削除 START (VER625)
'                'TELNUM.Form_Activate    '電話設定表を設定しなおす
'                'AZUMA 削除 END (VER625)
'
'                'AZUMA 削除 START (VER624)
'                '※ファミリー表示の番号選択で2番以降に対応できていいない為、削除する
'                'For IY = 1 To pubTELMaxY
'                '
'                '    '--------------------------
'                '    tempbuf = ""
'                '    For j = 1 To Len(DTgrdTEL(3, IY))
'                '        TEMP = Mid(DTgrdTEL(3, IY), j, 1)
'                '        If (TEMP <> "-") And (TEMP <> " ") Then
'                '            tempbuf = tempbuf + TEMP
'                '        End If
'                '    Next j
'                '    '--------------------------
'                '
'                '    If (Val(pubTELHEYANUM) = Val(DTgrdTEL(1, IY))) And (TYPEMSG$ <> "未登録番号") Then
'                '        For IX = 2 To 7
'                '
'                '            grdLoad.Col = IX + 3
'                '            grdLoad.Text = DTgrdTEL(IX, IY)
'                '            If IX = 3 Then
'                '                If (tempbuf <> TELNUMBER) Then
'                '                   grdLoad.CellBackColor = vbRed
'                '
'                '                Else
'                '                   grdLoad.CellBackColor = vbBlack
'                '
'                '                End If
'                '            End If
'                '        Next IX
'                '        Exit For
'                '    End If
'                'Next IY
'                'AZUMA 削除 END (VER624)
'            Else  'pubRCVCMD=96のELSE
'
'                response = MsgBox("ユニットの応答が有りません。", vbCritical)
'                GoTo L_TELHIS1END
'
'            End If 'pubRCVCMD=96のENDIF
'
'            STARTPOSITION = STARTPOSITION + 1
'            If STARTPOSITION = 1024 Then 'K_TELBUFHISMAXと同じか？
'                STARTPOSITION = 0
'            End If
'
'        Next Y
'        FGETACCESSRECORD = 0    'このフラグをセットしているとXXバイト受信するとタイムアウト
'
'
'        '----- TELLOCKS SCAN ROUTINE ------------------------------------------------------------------
'
'
'    End If ' HT OR TELLOCKS のＩＦ ＥＮＤ
'
'    GoTo L_TELHIS1END
'L_TELHIS1ERR:
'    MsgBox ("読み取る値に異常があります。記憶消去ﾕﾆｯﾄを実行してください")
'
'L_TELHIS1END:
'
'    Screen.MousePointer = vbDefault
'    usrREALTIMESTART  'リアルタイム調査を再開する。
'
'End Sub
'AZUMA 削除 END (VER638)


Private Sub CmbEraseunit_Click()
    
    'AZUMA 追加 START (VER625)
    If pubCOMSELECT = "" Then
        '未選択
        Call MsgBox("ユニットと接続されていません", vbCritical)
        Exit Sub
    End If
    'AZUMA 追加 START (VER625)

    pubResponse = MsgBox("履歴が消えますが、それでもよろしいですか？", vbYesNo + vbQuestion)
    
    If pubResponse = vbNo Then GoTo L_COMBO2END

    'usrREALTIMESTOP  'リアルタイム調査をストップする。         'AZUMA 削除  (VER638)

    If CmbEraseunit.ListIndex = -1 Then GoTo L_COMBO2END
    
    MEMERASEUNIT = pubCmbUNITReverse(CmbEraseunit.ListIndex)

    MAIN.MSComm.Output = "@" + Chr$(MEMERASEUNIT) + C_GETTRANSACTIONRANGE$

    usrRECDATA

    If pubRCVCMD = 117 Then
          PSTARTPOSITION = 0
        ' PSTARTPOSITION = CInt(pubRCVDATA(0)) + CInt(pubRCVDATA(1)) * 256
        ' M_NUMBEROFTRANSACTION = CInt(pubRCVDATA(2)) + CInt(pubRCVDATA(3)) * 256
    Else
        response = MsgBox("ユニットが反応しません", vbCritical)
        GoTo L_COMBO2END

    End If
    '---------------------------------------------------
    ReDim SENDDATA(5) As Byte
    SENDDATA(0) = pubRCVDATA(0)
    SENDDATA(1) = pubRCVDATA(1)
    SENDDATA(2) = pubRCVDATA(2)
    SENDDATA(3) = pubRCVDATA(3)
    SENDDATA(4) = pubRCVDATA(0) Xor pubRCVDATA(2)
    SENDDATA(5) = pubRCVDATA(1) Xor pubRCVDATA(3)

    MAIN.MSComm.InBufferCount = 0 '受信データーのクリア
    
    MAIN.MSComm.Output = "@" + Chr$(MEMERASEUNIT) + C_CLEARTRANSACTIONDATABASE$
    MAIN.MSComm.Output = SENDDATA
    'AZUMA 削除 START (VER652)
'
'    Screen.MousePointer = vbHourglass
'
'    '--- ３秒間待つ ----------
'    usrCLEARTIMER ' タイマをクリアする
'    Do While pubTimer1s < 4
'
'        dummy = DoEvents() '割り込みルーチンを処理
'        If MAIN.MSComm.InBufferCount <> 0 Then
'            pubTimer1s = 10
'        End If
'    Loop
'
'    Screen.MousePointer = vbDefault
    'AZUMA 削除 END (VER652)

    F_RECBUFFERCLEAR = 1
    usrRECDATA
    F_RECBUFFERCLEAR = 0

    If pubRCVCMD = 100 Then
        response = MsgBox(pubUNITIDNAME$(MEMERASEUNIT) + "の履歴を消去しました。", vbInformation)
    Else  'pubRCVCMD=97のELSE
        response = MsgBox("ユニットの応答が有りません。", vbCritical)
    End If 'pubRCVCMD=97のENDIF

L_COMBO2END:

    'usrREALTIMESTART  'リアルタイム調査を再開する。            'AZUMA 削除  (VER638)

End Sub

Private Sub CMD_SAVE_Click()

    If M_NUMBEROFTRANSACTION > 0 Then
        adate$ = Format(Date, "YYYYMMDD")

        On Error GoTo LSAVEERR
        downDialog.FileName = SOPTION.Text3.Text + "\" + "T" + adate$ + " " + pubUNITIDNAME$(pubCardSetUNIT) + ".csv"
        'AZUMA 追加 START (VER647)
        downDialog.Filter = "CSVファイル(*.csv)|*.csv"         'ファイルの種類 ※拡張子無しでファイル名設定された時に対応
        'AZUMA 追加 END (VER647)
        downDialog.CancelError = True 'キャンセルを起こしたときはエラーにする
        downDialog.ShowSave  'ﾌｧｲﾙをｾｰﾌﾞする
        'AZUMA 追加 START (VER963)
        ' フォルダ (ディレクトリ) が存在しているかどうか確認する
        If CheckDir(downDialog.FileName) = False Then
            Call MsgBox("フォルダが存在しませんでした", vbCritical + vbOKOnly)
            Exit Sub
        End If
        'AZUMA 追加 END (VER963)
        Open downDialog.FileName For Output As #1

        For Y = 0 To M_NUMBEROFTRANSACTION
            If Y <> 0 And DOWNLOAD.Check1.Value = 1 And _
                Format(Date, "YYYYMMDD") <> Format(grdLoad.TextMatrix(Y, 1), "YYYYMMDD") Then '本日のみｾｰﾌﾞのcheck1がされているとき
                GoTo LCMD_SAVE1
            End If

            'AZUMA 修正 START (VER637)
            'For X = 1 To 11
            '   If X = 11 Then
            For X = 1 To 12
                If X = 12 Then
            'AZUMA 修正 END (VER637)
                    Print #1, Chr$(&H22) + grdLoad.TextMatrix(Y, X) + Chr$(&H22)
                Else  'X=11のELSE
                    If SOPTION.Check4.Value = 1 Then
                        If X = 1 Then '時刻の桁の時
                            If Y <> 0 Then '見出し以外のとき
                                Print #1, Chr$(&H22) + Left$(grdLoad.TextMatrix(Y, X), 10) + Chr$(&H22) + ","; '月日の桁
                                Print #1, Chr$(&H22) + Right$(grdLoad.TextMatrix(Y, X), 5) + Chr$(&H22) + ","; '時刻の桁
                            Else
                                Print #1, Chr$(&H22) + "月日" + Chr$(&H22) + ","; '月日の桁
                                Print #1, Chr$(&H22) + "時刻" + Chr$(&H22) + ","; '時刻の桁
                            End If
                        Else '時刻の桁以外の時
                            Print #1, Chr$(&H22) + grdLoad.TextMatrix(Y, X) + Chr$(&H22) + ",";
                        End If
                    Else '通常の書き込みの場合　SOPTION.check4のELSE
                        Print #1, Chr$(&H22) + grdLoad.TextMatrix(Y, X) + Chr$(&H22) + ",";
                    End If 'SOPTION.check4のENDIF
                End If  'X=11のENDIF
            Next X
    
LCMD_SAVE1:
        Next Y
        Close #1
        Call MsgBox("データが保存されました", vbInformation + vbOKOnly)    'AZUMA 追加 (VER647)
    Else
        response = MsgBox("データが読み込まれていません。", vbCritical)
    End If
    GoTo LSAVEEND

LSAVEERR:
    response = MsgBox("データをセーブできませんでした", vbCritical + vbOKOnly)
LSAVEEND:

End Sub

'AZUMA 追加 START (VER963)
Private Function CheckDir(ByVal FileName As String) As Boolean
    ' FileSystemObject (FSO) の新しいインスタンスを生成する
    Dim cFso As FileSystemObject
    Set cFso = New FileSystemObject
    Dim blnFlag As Boolean
    Dim iFind As Integer
    Dim sFind As String
   
    ' 末尾から '\' を検索し、見つかった位置を取得する
    iFind = InStrRev(FileName, "\")
    sFind = Left(FileName, iFind)

    ' フォルダ (ディレクトリ) が存在しているかどうか確認する
    If cFso.FolderExists(sFind) Then
        blnFlag = True
    Else
        blnFlag = False
    End If

    ' 不要になった時点で参照を解放する (Terminate イベントを早めに起こす)
    Set cFso = Nothing
    
    CheckDir = blnFlag
    
End Function
'AZUMA 追加 END (VER963)

Private Sub CMD_PRINT_Click()

    '---------- 印刷の設定ダイアログを表示---------
    'CommonDialog1.Flags = 0
    downDialog.CancelError = True
    On Error GoTo LEND_CMD_print
    
    Printer.Orientation = 2 'ランドスケープ
    Printer.TrackDefault = True
    downDialog.Flags = cdlPDNoSelection + cdlPDUseDevModeCopies + cdlPDHidePrintToFile + cdlPDReturnIC '選択したプリンタの名前を返す
    downDialog.ShowPrinter 'プリンタ設定ダイアログを開く
    
    a = Printer.DeviceName

    NumCopies = downDialog.Copies
    For pagenumber = 1 To NumCopies

        Screen.MousePointer = vbHourglass

        If GridWidthRate = 0 Then
            grdwidthX = 0
            For X = 0 To 13
              grdwidthX = grdwidthX + grdLoad.ColWidth(X)
            Next
            GridWidthRate = Printer.ScaleWidth / grdwidthX - 0.01 '0.01は右側ラインのため
        End If
        
        If GridWidthRate > 1 Then GridWidthRate = 1 '　サイズ最大１を超えさせない

        With Printer.Font
            .Name = "ＭＳ Ｐゴシック"
            .Size = 8 * GridWidthRate
            .Bold = False
        End With

        Printer.Orientation = 2 'ランドスケープ

        '---------- 表のプリント -----------
        MAXX = (Printer.ScaleWidth)
        MAXY = (Printer.ScaleHeight)
        Y = 0
        DYSTART = 1000
        DY = DYSTART
        '------------ タイトル、時間を表示 --------
        For Y = 0 To M_NUMBEROFTRANSACTION
            DX = 1000
            If DY = DYSTART Then
            '---- タイトルを書く ----------
                Printer.CurrentX = DX
                Printer.CurrentY = DY
                Printer.Print "通行情報", Now
                DY = DY + 400
            End If
            '---- 表を書く ----------
            DX = 1000
            For X = 0 To 13
                Printer.Line (DX, DY)-(DX + grdLoad.ColWidth(X) * GridWidthRate, DY + grdLoad.RowHeight(Y) * GridWidthRate), vbWhite, BF
                Printer.Line (DX, DY)-(DX + grdLoad.ColWidth(X) * GridWidthRate, DY + grdLoad.RowHeight(Y) * GridWidthRate), , B
                Printer.CurrentX = DX + 10
                Printer.CurrentY = DY + 5
                
                grdLoad.Col = X
                grdLoad.Row = Y
                
                Printer.Print grdLoad.Text
        
                DX = DX + grdLoad.ColWidth(X) * GridWidthRate
            Next
            DY = DY + grdLoad.RowHeight(0) * GridWidthRate

            If DY > (MAXY - 1000) Then
                DY = DYSTART
                Printer.EndDoc

                With Printer.Font
                    .Name = "ＭＳ Ｐゴシック"
                    .Size = 8 * GridWidthRate
                    .Bold = False
                End With

                Printer.Orientation = 2 'ランドスケープ
            End If
        Next Y
        Printer.EndDoc
    Next pagenumber ' 印刷部数のNEXT

LEND_CMD_print:

    Screen.MousePointer = vbDefault


End Sub

Private Sub CMD_RET_Click()
    
    Screen.MousePointer = vbDefault     'AZUMA 追加 (VER624)

    DOWNLOAD.Visible = False

End Sub

'AZUMA 修正 START (VER625)
'Private Sub grdLoad_Click()
Private Sub grdLoad_DblClick()
    
    If grdLoad.MouseRow = 0 And grdLoad.MouseCol > 0 Then
        'ソート
        grdLoad.Col = grdLoad.MouseCol
        If SORTORDERDOWNLOAD = 0 Then
            '昇順ソートを行う
            grdLoad.Sort = 7
            SORTORDERDOWNLOAD = 1   '次の回は降順
        Else
            '降順ソートを行う
            grdLoad.Sort = 8
            SORTORDERDOWNLOAD = 0   '次の回は昇順
        End If
        'Noの書き換え
        For Y = 1 To grdLoad.Rows - 1
            grdLoad.TextMatrix(Y, 0) = Y
        Next
    End If
'AZUMA 修正 END (VER625)

    'AZUMA 削除 START (VER625)
    'If DOWNLOADmouse_row = 0 Then 'ソート行をﾀﾞﾌﾞﾙｸﾘｯｸしたとき
    '    Screen.MousePointer = vbHourglass
    '
    '    'AZUMA 修正 START (VER625)
    '    'If DOWNLOADmouse_col > 1 Then '番号とユニットの行はソートしない
    '    If DOWNLOADmouse_col > 0 Then '番号の行はソートしない
    '    'AZUMA 修正 START (VER625)
    '        grdLoad.Col = DOWNLOADmouse_col
    '
    '        '--- 時刻を次の項に設定 ----
    '        If DOWNLOADmouse_col >= 3 And DOWNLOADmouse_col <= 12 Or DOWNLOADmouse_col = 1 Then
    '            grdLoad.ColPosition(2) = DOWNLOADmouse_col '時刻を次の行に設定
    '            grdLoad.ColSel = DOWNLOADmouse_col
    '            DOWNLOADmouse_col = DOWNLOADmouse_col - 1
    '            grdLoad.Col = DOWNLOADmouse_col
    '            grdLoad.ColSel = DOWNLOADmouse_col + 1
    '            FLAGSORT = 1 'ソートを行ったときのフラグ
    '
    '        Else
    '            grdLoad.ColSel = DOWNLOADmouse_col
    '            FLAGSORT = 0
    '        End If
    '
    '
    '        If SORTORDERDOWNLOAD = 0 Then '昇順のとき
    '
    '            grdLoad.Sort = 7   '昇順ソートを行う
    '            SORTORDERDOWNLOAD = 1 '次の回は降順
    '
    '        Else
    '
    '            grdLoad.Sort = 8   '降順ソートを行う
    '            SORTORDERDOWNLOAD = 0 '次の回は昇順
    '
    '        End If
    '
    '        '--- 時刻を次の項に設定 ----
    '         If FLAGSORT = 1 Then
    '           grdLoad.ColPosition(DOWNLOADmouse_col + 1) = 2 '時刻を次の行に設定
    '         End If
    '
    '
    '        grdLoad.TextMatrix(0, 0) = "ｿｰﾄ→"
    '
    '
    '        For Y = 1 To grdLoad.Rows - 1
    '
    '            grdLoad.TextMatrix(Y, 0) = Y
    '        Next
    '
    '    End If 'DOWNLOADmouse_col の end
    '
    'End If 'DOWNLOADmouse_rowのend
    'Screen.MousePointer = vbDefault
    'AZUMA 削除 END (VER625)
End Sub


Private Sub Form_Activate()
    pubF_SendDownloadCommand = 0
    
    grdLoad.TextMatrix(0, 1) = "  月日　時刻"
    grdLoad.TextMatrix(0, 2) = "ﾕﾆｯﾄ"
    grdLoad.TextMatrix(0, 3) = "状況"
    
    For X = 4 To 13
        grdLoad.TextMatrix(0, X) = DTgrdCARD(X - 3, 0)
    Next
    'AZUMA 追加 START (VER637)
    grdLoad.TextMatrix(0, 12) = "メモリ番号"    '強制的に「メモリ番号」に変更する(VER636までは「暗証番号」)
    'AZUMA 追加 END (VER637)
    grdLoad.Cols = 14
    
    
    For X = 1 To 10     '列の幅の設定
        grdLoad.ColWidth(X + 3) = MAIN.grdCard.ColWidth(X)
    Next
    grdLoad.ColWidth(0) = 600      'Noの項の長さ
    grdLoad.ColWidth(1) = 1500     '時刻の項の長さ
    grdLoad.ColWidth(2) = 1200    'ﾕﾆｯﾄの項の長さ
    grdLoad.ColWidth(3) = 1700    '状況の項の長さ
    grdLoad.ColWidth(6) = 1500    '電話番号     ’AZUMA 追加 (VER624)
    
    
    grdLoad.Col = 0       '列の名前の表示
    grdLoad.Row = 0
    
    'AZUMA 削除 START (VER625)
    'If grdLoad.Rows < 21 Then   '列が２０以下の場合 99.8.18
    '    grdLoad.Rows = 21
    'End If
    '
    'For Y = 1 To 20
    '    grdLoad.TextMatrix(Y, 0) = Y
    'Next
    'AZUMA 削除 END (VER625)
    
    '----- 設定可能なユニットを追加------
    CmbReadunit.Clear
    CmbEraseunit.Clear
                
    IX = 0
    For i = 1 To 16
        If pubUNITREVISION$(i) <> "" Then
            CmbReadunit.AddItem pubUNITIDNAME$(i)
            CmbEraseunit.AddItem pubUNITIDNAME$(i)
            pubCmbUNITReverse(IX) = i
            IX = IX + 1
        End If
    Next
    'AZUMA 追加 START (VER647)
    If CmbReadunit.ListCount > 0 Then
        CmbReadunit.ListIndex = 0 '表示を先頭のユニットに設定
    End If
    'AZUMA 追加 END (VER647)
    
    pubNumDownloadY = 0 'ダウンロードナンバーセット

End Sub


Private Sub Form_Deactivate()
    ZOrder
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
'---- Ctrl+Fを押したとき -----------

    If Shift = vbCtrlMask And (KeyCode = Asc("F") Or KeyCode = Asc("f")) Then
        DOWNLOADSEARCHTEXT = InputBox("検索文字列を入力してください")
        TEXTSEARCH '文字列を検索する
        KeyCode = 0
    End If
    
'---- F3 を押したとき -----------
    
    If KeyCode = vbKeyF3 Then
        TEXTSEARCH '文字列を検索する
        KeyCode = 0
    End If
 
End Sub
Private Sub TEXTSEARCH()
        
    If DOWNLOADSEARCHTEXT <> "" Then
        If DOWNLOAD.grdLoad.RowSel <> 0 Then
            '現在のカソールがゼロでない場合
            DOWNLOADSEARCHY = DOWNLOAD.grdLoad.RowSel
            DOWNLOADSEARCHX = DOWNLOAD.grdLoad.ColSel
        Else
            DOWNLOADSEARCHY = 1 '１に強制的に変更
            DOWNLOADSEARCHX = 0 '0に強制的に変更 （ルーチン上で+1され x=1､y=1から検索される)
        End If
        
        IY = DOWNLOADSEARCHY
        Screen.MousePointer = vbHourglass 'マウスに砂時計を表示
        IXSTART = (DOWNLOADSEARCHX + 1)
        If IXSTART = DOWNLOAD.grdLoad.Cols Then
            IXSTART = 1
            IY = IY + 1
            If IY = DOWNLOAD.grdLoad.Rows Then
                IY = 1
            End If
                
        End If

        Do
            dummy = DoEvents() '割り込みルーチンを処理
            For IX = IXSTART To (grdLoad.Cols - 1)
            
                TEMP = Val(InStr(1, grdLoad.TextMatrix(IY, IX), DOWNLOADSEARCHTEXT))
                If TEMP <> 0 Then  '見つかった場合
                    ' 停止したところが最初と同じだった場合
                    If IX = DOWNLOADSEARCHX And IY = DOWNLOADSEARCHY Then
                        MsgBox ("検索が終了しました")
                        GoTo L_TEXTSERCHEND
                    Else
                        grdLoad.Col = IX
                        If IX = grdLoad.Cols - 1 Then
                            grdLoad.ColSel = IX
                        Else
                            grdLoad.ColSel = IX + 1
                        End If
             
                        grdLoad.Row = IY - 1
                        grdLoad.RowSel = IY
             
                        If grdLoad.ColIsVisible(IX) = False Then
                            grdLoad.LeftCol = IX
                        End If
             
                        If grdLoad.RowIsVisible(IY) = False Then
                            grdLoad.TopRow = IY
                        End If
             
                        Exit Do '*** 一致による検出終了
                    End If
                End If
            
                ' 最初と同じところに至った場合
                If IX = DOWNLOADSEARCHX And IY = DOWNLOADSEARCHY Then
                    MsgBox ("検索が終了しました")
                    GoTo L_TEXTSERCHEND
                End If

            Next IX
            
            IXSTART = 1
            
            If IY = grdLoad.Rows - 1 Then
                IY = 1
            Else
                IY = IY + 1
            End If
        
        Loop While Not (IY = DOWNLOADSEARCHY And IX = DOWNLOADSEARCHX)
     
    End If
L_TEXTSERCHEND:
    Screen.MousePointer = vbDefault
End Sub


Private Sub Form_Load()
    grdLoad.TextMatrix(0, 1) = "ﾕﾆｯﾄ"
    grdLoad.TextMatrix(0, 2) = "時刻"
    grdLoad.TextMatrix(0, 3) = "状況"
    
    For X = 4 To 13
        grdLoad.TextMatrix(0, X) = DTgrdCARD(X - 3, 0)
    Next
    
    For X = 1 To 10     '列の幅の設定
        grdLoad.ColWidth(X + 3) = MAIN.grdCard.ColWidth(X)
    Next
    grdLoad.ColWidth(1) = 1000     'ﾕﾆｯﾄの項の長さ
    grdLoad.ColWidth(2) = 1200    '時刻の項の長さ
    grdLoad.ColWidth(3) = 2000    '状況の項の長さ
    
    grdLoad.Col = 0
    grdLoad.Row = 0
    
    For Y = 1 To 20
        grdLoad.Row = Y
        grdLoad.TextMatrix(Y, 0) = (Y)
    Next
    
    '----- 設定可能なユニットを追加------
    CmbReadunit.Clear
    CmbEraseunit.Clear
                
    IX = 0
    For i = 1 To 16
        If pubUNITREVISION$(i) <> "" Then
            CmbReadunit.AddItem pubUNITIDNAME$(i)
            CmbEraseunit.AddItem pubUNITIDNAME$(i)
            pubCmbUNITReverse(IX) = i
            IX = IX + 1
        End If
            
    Next
    
    pubNumDownloadY = 0 'ダウンロードナンバーリセット
    
    DOWNLOAD.Check1.Value = Val(GetSetting("JACKIN", "DOWNLOAD", "Check1")) '本日分のみセーブするのチェック記憶

End Sub

Private Sub Form_Resize()
    If ScaleWidth > 150 Then
        grdLoad.Width = ScaleWidth - 150
    Else
        grdLoad.Width = 0
    End If
    
    If Height > 1400 Then
        'AZUAMA 修正 START (VER624)
        'grdLoad.Height = Height - 1400
        grdLoad.Height = Me.Height - grdLoad.Top - 600
        'AZUAMA 修正 END (VER624)
    Else
        grdLoad.Height = 0
    End If

End Sub


