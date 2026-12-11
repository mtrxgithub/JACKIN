VERSION 5.00
Begin VB.Form SETTAGTOUNIT 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "ｶｰﾄﾞ登録ファイルをユニットに設定"
   ClientHeight    =   3825
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6195
   Icon            =   "SETTAGTOUNIT.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3825
   ScaleWidth      =   6195
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '画面の中央
   Begin VB.OptionButton OPT_TYPE 
      Caption         =   "メモリ番号指定  ( 1 - 3039 )  ※VER931まで：2000　VER932以降：2047"
      Height          =   375
      Index           =   1
      Left            =   240
      TabIndex        =   2
      Top             =   1200
      Width           =   6015
   End
   Begin VB.OptionButton OPT_TYPE 
      Caption         =   "全データ"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   840
      Value           =   -1  'True
      Width           =   1695
   End
   Begin VB.TextBox TXT_END 
      Alignment       =   1  '右揃え
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1041
         SubFormatType   =   1
      EndProperty
      Enabled         =   0   'False
      Height          =   270
      IMEMode         =   2  'ｵﾌ
      Left            =   1560
      MaxLength       =   4
      TabIndex        =   4
      Top             =   1680
      Width           =   735
   End
   Begin VB.TextBox TXT_START 
      Alignment       =   1  '右揃え
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1041
         SubFormatType   =   1
      EndProperty
      Enabled         =   0   'False
      Height          =   270
      IMEMode         =   2  'ｵﾌ
      Left            =   480
      MaxLength       =   4
      TabIndex        =   3
      Top             =   1680
      Width           =   735
   End
   Begin VB.CommandButton CMD_CANCEL 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4560
      TabIndex        =   6
      Top             =   3240
      Width           =   975
   End
   Begin VB.CommandButton CMD_OK 
      Caption         =   "OK"
      Height          =   375
      Left            =   3360
      TabIndex        =   5
      Top             =   3240
      Width           =   975
   End
   Begin VB.ComboBox CMB_SETUNIT 
      Height          =   300
      IMEMode         =   3  'ｵﾌ固定
      Left            =   240
      Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
      TabIndex        =   0
      Top             =   360
      Width           =   1935
   End
   Begin VB.Label LBL_SHITEI 
      Caption         =   "※指定範囲外のユニットのカード番号は残ります"
      Enabled         =   0   'False
      Height          =   255
      Index           =   0
      Left            =   600
      TabIndex        =   10
      Top             =   2160
      Width           =   3855
   End
   Begin VB.Label LBL_SHITEI 
      Caption         =   "－"
      Enabled         =   0   'False
      Height          =   255
      Index           =   1
      Left            =   1320
      TabIndex        =   9
      Top             =   1730
      Width           =   135
   End
   Begin VB.Label Label2 
      Caption         =   "ユニットに設定されているカードデータを消去して上書きします。よろしいですか？"
      ForeColor       =   &H000000FF&
      Height          =   495
      Left            =   840
      TabIndex        =   8
      Top             =   2640
      Width           =   4815
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   240
      Picture         =   "SETTAGTOUNIT.frx":030A
      Top             =   2520
      Width           =   480
   End
   Begin VB.Label Label1 
      Caption         =   "に設定を行ないます"
      Height          =   255
      Left            =   2280
      TabIndex        =   7
      Top             =   480
      Width           =   2295
   End
End
Attribute VB_Name = "SETTAGTOUNIT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CMD_CANCEL_Click()


    SETTAGTOUNIT.Visible = False
    
    'usrREALTIMESTART  'リアルタイム調査を再開する。            'AZUMA 修正  (VER638)


End Sub

'AZUMA 追加 START (VER638)
Private Sub CMD_OK_Click()
    Dim intTemp As Integer
    Dim intStart As Integer
    Dim intEnd  As Integer
    
    If OPT_TYPE(0).Value = True Then
        '全データ
        intStart = 1
        intEnd = pubCARDMaxY
    Else
        'メモリ番号指定
        If (Val(TXT_START.Text) <= 0) Or (Val(TXT_START.Text) > K_CARDMAXNUM) Then
            response = MsgBox("開始番号エラー", vbOKOnly + vbExclamation)
            Exit Sub
        End If
        If (Val(TXT_END.Text) <= 0) Or (Val(TXT_END.Text) > K_CARDMAXNUM) Then
            response = MsgBox("終了番号エラー", vbOKOnly + vbExclamation)
            Exit Sub
        End If
        If Val(TXT_START.Text) > Val(TXT_END.Text) Then
            response = MsgBox("番号指定エラー", vbOKOnly + vbExclamation)
            Exit Sub
        End If
        intStart = Val(TXT_START.Text)
        If Val(TXT_END.Text) > pubCARDMaxY Then
            intEnd = pubCARDMaxY
        Else
            intEnd = Val(TXT_END.Text)
        End If
    End If

    Screen.MousePointer = vbHourglass 'マウスに砂時計を表示
    
    '------ カードデーターのチェックを行なう -------
    If pubCARDMaxY = 0 Then ' 何も設定するものが無い場合
        response = MsgBox("何も設定するものがありません", vbOKOnly + vbExclamation)
        GoTo L_SETTAGEND
    End If

    For Y = 1 To K_CARDMAXNUM
        '----CARD TAG VALUE ﾁｪｯｸ-----
        On Error GoTo L_VALUEERR
        TEMP = Val(DTgrdCARD(8, Y))
    
        '----PASSWORD ﾁｪｯｸ-----
        On Error GoTo L_PASSWORDERR
        TEMP = Val(DTgrdCARD(9, Y))
        
        '----CARD STATUS ﾁｪｯｸ-----
        On Error GoTo L_STATUSERR
        dum$ = DTgrdCARD(11, Y)
    
        Select Case dum$
            Case "未使用"
            Case "通常"
            Case "ﾏｽﾀｰ"
            Case "中断"
            Case "ｾﾙﾌ"
            Case ""
            Case Else
                GoTo L_STATUSERR
            End Select
    
        '----室番号 ﾁｪｯｸ-----
        On Error GoTo L_ROOMERR
        intTemp = Val(DTgrdCARD(1, Y))
        If intTemp > 9999 Then
            GoTo L_ROOMERR
        End If
    Next Y

    On Error GoTo 0
    GoTo L_SETTAGOUTPUT

'--------ERROR MESSAGE---------------------
L_VALUEERR:
    response = MsgBox(Str(Y) + "行の固有番号にｴﾗｰがあります", vbExclamation)
    GoTo L_SETTAGEND

L_PASSWORDERR:
    response = MsgBox(Str(Y) + "行の暗証番号にｴﾗｰがあります", vbExclamation)
    GoTo L_SETTAGEND

L_STATUSERR:
    response = MsgBox(Str(Y) + "行のｶｰﾄﾞ種類にｴﾗｰがあります", vbExclamation)
    GoTo L_SETTAGEND

L_ROOMERR:
    response = MsgBox(Str(Y) + "行の室番号にｴﾗｰがあります", vbExclamation)
    GoTo L_SETTAGEND

'------------------------------------------
L_SETTAGOUTPUT:

'--------------------- JACKIN用 ｶｰﾄﾞ情報設定ルーチン---------------
    If (CMB_SETUNIT.ListIndex) <= 0 Then
        '------- 選択されていないとき（すべて選択） -------
        IDSTART = 1
        IDEND = 16
    Else
        '------- 選択されているとき（1個を選択） -------
        IDSTART = pubCmbUNITReverse(CMB_SETUNIT.ListIndex - 1)
        IDEND = pubCmbUNITReverse(CMB_SETUNIT.ListIndex - 1)
    End If
    
    '6byteを受信したら返るようにする
    FGETACCESSRECORD = 6
    
    For ID = IDSTART To IDEND
        If pubUNITREVISION$(ID) <> "" Then
            '---- ユニットに対して個別設定を試みる -----
            If OPT_TYPE(0).Value = True Then
                
                'コマンド送信前に10ms待つ
                Wait10ms (1)

                '全データの時はユニットに設定されている全データ削除する
                MAIN.MSComm.Output = "@" + Chr$(ID) + C_CLEARTAGDATABASE$

                usrRECDATA
    
                If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合
                    GoTo L_MNUSETTAGUNITERROR
                End If
            End If
            'AZUMA 修正 START (VER645)
            'ReDim SENDDATA(8) As Byte
            Dim strVer As String
            'バージョン取得
            strVer = Mid(pubUNITREVISION$(pubRCVUNITID), 2, 4)
            'AZUMA 修正 END (VER645)
            
            MESSAGE.ProgressBar1.Min = 0
            MESSAGE.ProgressBar1.Max = intEnd
            SETTAGTOUNIT.Visible = False
            MESSAGE.Visible = True
            
            MESSAGE.Label1 = pubUNITIDNAME$(ID) + "にカード情報を設定しています"
                
            For Y = intStart To intEnd '各Y番号毎に設定を行う
            
                MESSAGE.Label2 = "個別設定モード" + Str(Y) + "/" + Str(intEnd)
                MESSAGE.ProgressBar1.Value = Y
                
                '------ 各項目のデーターを設定 ------
                'AZUMA 修正 START (VER645)
                'ReDim SENDDATA(8) As Byte
                If Val(strVer) >= 1000 Then
                    'VER1000以降
                    ReDim SENDDATA(10) As Byte
                Else
                    'VER1000未満
                    ReDim SENDDATA(8) As Byte
                End If
                'AZUMA 修正 END (VER645)
                '---TAG VALUE SET ---
                AMOD = Val(DTgrdCARD(8, Y))
                For i = 0 To 3
                    SYO = Int(AMOD / (256 ^ (3 - i))) 'AMOD \ (256 ^ (3 - i))
                    AMOD = AMOD - (SYO * (256 ^ (3 - i))) 'AMOD Mod (256 ^ (3 - i))
                    SENDDATA(3 - i) = SYO
                Next i

                '--- TAG STATUS ---
                If DTgrdCARD(11 + ID, Y) = "-" Or DTgrdCARD(11 + ID, Y) = "－" Then
                    'アクセス可能ユニットが対象外の場合は中断に設定する
                    SENDDATA(4) = 3
                Else
                    Select Case DTgrdCARD(11, Y)
                    
                    Case "通常"
                        SENDDATA(4) = 2
                    Case "ﾏｽﾀｰ"     '旧バージョン対応（ﾏｽﾀｰも通常にする）
                        SENDDATA(4) = 2
                    Case "中断"
                        SENDDATA(4) = 3
                    Case "ｾﾙﾌ"      'ICｶｰﾄﾞｾﾙﾌ登録
                        SENDDATA(4) = 1
                    Case ""
                        SENDDATA(4) = 0
                    Case Else
                        SENDDATA(4) = 0
                    End Select
                End If
                
                '--- tag position set ----
                SENDDATA(5) = Y Mod 256
                SENDDATA(6) = Y \ 256

                '--- TAG PIN ---
                SENDDATA(7) = Val(DTgrdCARD(9, Y)) Mod 256 '9項目めを設定
                SENDDATA(8) = Val(DTgrdCARD(9, Y)) \ 256   '10項目めを設定
    
                'AZUMA 修正 START (VER645)
'                '---- ADD A TAG OUTPUT ---
'                If (Val(DTgrdCARD(8, Y)) <> 0) Or (Val(DTgrdCARD(9, Y)) <> 0) Then
'
'                    'コマンド送信前に10ms待つ
'                    Wait10ms (1)
'
'                    'ｶｰﾄﾞ固有番号 or 暗証番号がある時だけ送信
'                    MAIN.MSComm.Output = "@" + Chr$(ID) + C_ADDATAG$
'                    MAIN.MSComm.Output = SENDDATA
'
'                    usrRECDATA
'
'                    If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合
'                       GoTo L_MNUSETTAGUNITERROR
'                    End If
'                End If 'TAG VALUE が０のときはパスのEND IF                         'AZUMA 削除 (VER607)
                If Val(strVer) >= 1000 Then
                    'VER1000以降
                    '---- ADD A TAG OUTPUT ---
                    
                    '--- 室番号 ---
                    SENDDATA(9) = Val(DTgrdCARD(1, Y)) Mod 256
                    SENDDATA(10) = Val(DTgrdCARD(1, Y)) \ 256
                    If (Val(DTgrdCARD(8, Y)) <> 0) Or (Val(DTgrdCARD(9, Y)) <> 0) Or (Val(DTgrdCARD(1, Y)) <> 0) Then
                    
                        'コマンド送信前に10ms待つ
                        Wait10ms (1)
                    
                        'ｶｰﾄﾞ固有番号 or 暗証番号 or 室番号がある時だけ送信
                        MAIN.MSComm.Output = "@" + Chr$(ID) + C_ADDTAGROOM$
                        MAIN.MSComm.Output = SENDDATA
                       
                        usrRECDATA
                    
                        If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合
                           GoTo L_MNUSETTAGUNITERROR
                        End If
                    End If 'TAG VALUE が０のときはパスのEND IF
                Else
                    'VER1000未満
                    '---- ADD A TAG OUTPUT ---
                    If (Val(DTgrdCARD(8, Y)) <> 0) Or (Val(DTgrdCARD(9, Y)) <> 0) Then
                    
                        'コマンド送信前に10ms待つ
                        Wait10ms (1)
                    
                        'ｶｰﾄﾞ固有番号 or 暗証番号がある時だけ送信
                        MAIN.MSComm.Output = "@" + Chr$(ID) + C_ADDATAG$
                        MAIN.MSComm.Output = SENDDATA
                       
                        usrRECDATA
                    
                        If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合
                           GoTo L_MNUSETTAGUNITERROR
                        End If
                    End If 'TAG VALUE が０のときはパスのEND IF
                End If
                'AZUMA 修正 END (VER645)
                
                'AZUMA 削除 START (VER645)
                'Dim strVer As String
                ''バージョン取得
                'strVer = Mid(pubUNITREVISION$(pubRCVUNITID), 2, 4)
                'AZUMA 削除 END (VER645)
                
                'AZUMA 修正 START (VER645)
                'If Val(strVer) >= 807 Then
                    'ユニットのバージョンが807以降のみ送信
                If Val(strVer) >= 807 & Val(strVer) < 1000 Then
                    'ユニットのバージョンが807以降1000未満のみ送信
                'AZUMA 修正 END (VER645)
                    ReDim SENDDATA(3) As Byte
                    '------ 室番号のデーターを設定 ------
                    '--- メモリ番号 ----
                    SENDDATA(0) = Y Mod 256
                    SENDDATA(1) = Y \ 256

                    '--- 室番号 ---
                    SENDDATA(2) = Val(DTgrdCARD(1, Y)) Mod 256 '9項目めを設定
                    SENDDATA(3) = Val(DTgrdCARD(1, Y)) \ 256   '10項目めを設定

                    '---- ADD A TAG OUTPUT ---
                    If (Val(DTgrdCARD(1, Y)) <> 0) Then
                        '室番号がある時だけ送信
                        
                        'コマンド送信前に10ms待つ
                        Wait10ms (1)
                        
                        'コマンド送信
                        MAIN.MSComm.Output = "@" + Chr$(ID) + C_SETCARDROOM$
                        MAIN.MSComm.Output = SENDDATA
                                               
                        'データ受信
                        usrRECDATA
                    
                        If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then '応答が異常の場合
                           GoTo L_MNUSETTAGUNITERROR
                        End If
                    End If
                End If
            Next Y

            '---------最後にセーブを書ける
            If (Left$(pubUNITREVISION$(ID), 1) = "T") Then
                pubTimer1s = 0
                Do While pubTimer1s < 2
                    DoEvents
                Loop
                
                'AZUMA 修正 START (VER645)
                'MAIN.MSComm.Output = "@" + Chr$(ID) + Chr$(100)     '100はｾｰﾌﾞALLのためのｶｽﾀﾏｲｽﾞｺﾏﾝﾄﾞ
                MAIN.MSComm.Output = "@" + Chr$(ID) + C_SAVE$       '100はｾｰﾌﾞALLのためのｶｽﾀﾏｲｽﾞｺﾏﾝﾄﾞ
                'AZUMA 修正 END (VER645)
                usrRECDATA
                'AZUMA 削除 START (VER652)
'                pubTimer1s = 0
'                Do While pubTimer1s < 4
'                    DoEvents
'                Loop
'                usrRECDATA
                'AZUMA 削除 END (VER652)
            End If

            GoTo L_MNUSETTAGUNITNEXT
    
L_MNUSETTAGUNITERROR:
            'AZUMA 修正 START (VER648)
            'response = MsgBox(pubUNITIDNAME$(ID) + "にカードデータを設定できませんでした" + vbcr + "続行しますか", vbExclamation + vbYesNo)
            'If response = vbNo Then
            '    Exit For
            'End If
            Call MsgBox(pubUNITIDNAME$(ID) + "にカードデータを設定できませんでした" & vbCrLf & "オプション画面の「応答時間」を追加して再度実行して下さい｡", vbCritical)
            response = vbNo
            Exit For
            'AZUMA 修正 END (VER648)
L_MNUSETTAGUNITNEXT:

        End If ' pubUNITREVISION$(ID)<>"" のENDIF
    
        pubTimer1s = 0
    
        Do While pubTimer1s < 7
            DoEvents
        Loop
  
    Next ID
    
    FGETACCESSRECORD = 0  '元に戻す
    
    '---- 結果によってメッセージを変える -----
    If response = 0 Then
        response = MsgBox("すべてのユニットにカードデータを設定しました", vbInformation)
    End If
    
    GoTo L_SETTAGEND
    
L_SETTAGEND:

    MESSAGE.Visible = False
    SETTAGTOUNIT.Visible = False
    Screen.MousePointer = vbDefault 'マウスに矢印を表示

End Sub
'AZUMA 追加 END (VER638)

'AZUMA 削除 START (VER638)
'Private Sub CMD_OK_Click()
'    'AZUMA 追加 START (VER608)
'    Dim intTemp As Integer
'    'AZUMA 追加 END (VER608)
'    'AZUMA 追加 START (VER622)
'    Dim intStart As Integer
'    Dim intEnd  As Integer
'
'    If OPT_TYPE(0).Value = True Then
'        '全データ
'        intStart = 1
'        intEnd = pubCARDMaxY
'    Else
'        'メモリ番号指定
'        If (Val(TXT_START.Text) <= 0) Or (Val(TXT_START.Text) > 2000) Then
'            response = MsgBox("開始番号エラー", vbOKOnly + vbExclamation)
'            Exit Sub
'        End If
'        If (Val(TXT_END.Text) <= 0) Or (Val(TXT_END.Text) > 2000) Then
'            response = MsgBox("終了番号エラー", vbOKOnly + vbExclamation)
'            Exit Sub
'        End If
'        If Val(TXT_START.Text) > Val(TXT_END.Text) Then
'            response = MsgBox("番号指定エラー", vbOKOnly + vbExclamation)
'            Exit Sub
'        End If
'        intStart = Val(TXT_START.Text)
'        If Val(TXT_END.Text) > pubCARDMaxY Then
'            intEnd = pubCARDMaxY
'        Else
'            intEnd = Val(TXT_END.Text)
'        End If
'    End If
'    'AZUMA 追加 END (VER622)
'
'    Screen.MousePointer = vbHourglass 'マウスに砂時計を表示
'
'    '--- 設定データーを送信----
'
'    '------ カードデーターのチェックを行なう -------
'
'    If pubCARDMaxY = 0 Then ' 何も設定するものが無い場合
'        response = MsgBox("何も設定するものがありません", vbOKOnly + vbExclamation)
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
'            Case "未使用"
'            Case "通常"
'            Case "ﾏｽﾀｰ"
'            Case "中断"
'            Case "ｾﾙﾌ" 'AZUMA 追加 (VER607)
'            Case ""
'
'            Case Else
'                GoTo L_STATUSERR
'            End Select
'
'        'AZUMA 追加 START (VER608)
'        '----室番号 ﾁｪｯｸ-----
'        On Error GoTo L_ROOMERR
'        intTemp = Val(DTgrdCARD(1, Y))
'        If intTemp > 9999 Then
'            GoTo L_ROOMERR
'        End If
'        'AZUMA 追加 END (VER608)
'    Next Y
'
'    On Error GoTo 0
'    GoTo L_SETTAGOUTPUT
'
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
'
''AZUMA 追加 START (VER608)
'L_ROOMERR:
'    response = MsgBox(Str(Y) + "行の室番号にｴﾗｰがあります", vbExclamation)
'    GoTo L_SETTAGEND
'
''AZUMA 追加 END (VER608)
''------------------------------------------
'L_SETTAGOUTPUT:
'
''AZUMA 削除 START (VER608)
''※使ってないのでコメントアウト
''    If Left$(pubUNITREVISION$(1), 2) = "HT" Then
''        GoTo L_SETTAG_HANDYTERMINAL
''    End If
''AZUMA 削除 END (VER608)
'
''--------------------- JACKIN用 ｶｰﾄﾞ情報設定ルーチン---------------
'    If (CMB_SETUNIT.ListIndex) <= 0 Then
'        '------- 選択されていないとき（すべて選択） -------
'        IDSTART = 1
'        IDEND = 16
'    Else
'        '------- 選択されているとき（1個を選択） -------
'        'AZUMA 修正 START (VER633)
'        'IDSTART = pubCmbUNITReverse(CMB_SETUNIT.ListIndex)
'        'IDEND = pubCmbUNITReverse(CMB_SETUNIT.ListIndex)
'        IDSTART = pubCmbUNITReverse(CMB_SETUNIT.ListIndex - 1)
'        IDEND = pubCmbUNITReverse(CMB_SETUNIT.ListIndex - 1)
'        'AZUMA 修正 END (VER633)
'    End If
'
'    For ID = IDSTART To IDEND
'        If pubUNITREVISION$(ID) <> "" Then
'            'AZUMA 削除 START (VER608)
'            '※個別設定しかできないのでコメントアウト
'
'            '-------------- カード情報を個別設定モードで設定時 ジャンプ -------
'            'If SOPTION.Check5.Value = 1 Or Left$(pubUNITREVISION$(ID), 1) = "T" Then GoTo L_MNUSETTAGKOBETU 'チェック時ジャンプ
'            '
'            ''----- 100mS WAIT ------
'            'usrCLEARTIMER
'            'Do While pubTimer10ms < 10
'            '    dummy = DoEvents() '割り込みルーチンを処理
'            'Loop
'            'ASUML = 0
'            'ASUMH = 0
'            '
'            ''---- MESSAGE WINDOW SET ----
'            'MESSAGE.ProgressBar1.Min = 0
'            'MESSAGE.ProgressBar1.Max = 2000
'            'SETTAGTOUNIT.Visible = False
'            'MESSAGE.Visible = True
'            '
'            'MESSAGE.Label1 = pubUNITIDNAME$(ID) + "にカード情報を設定しています"
'            'MESSAGE.Label2 = "一括設定モード"
'            '
'            ''--- 送信バッファが空になるまで待つ -----
'            'Do While MAIN.MSComm.OutBufferCount <> 0
'            '    dummy = DoEvents() '割り込みルーチンを処理
'            'Loop
'            'MAIN.MSComm.Output = "@" + Chr$(ID) + C_DOWNLOADTAGDATABASE$
'            '
'            'For Y = 1 To 2000
'            '    MESSAGE.ProgressBar1.Value = Y
'            '    dummy = DoEvents() '割り込みを許す
'            '    ReDim SENDDATA(6) As Byte
'            '
'            '    '---TAG VALUE SET ---
'            '    AMOD = Val(DTgrdCARD(8, Y))
'            '    For i = 0 To 3
'            '        SYO = AMOD \ (256 ^ (3 - i))
'            '        AMOD = AMOD Mod (256 ^ (3 - i))
'            '        SENDDATA(3 - i) = SYO
'            '    Next i
'            '
'            '    '--- TAG STATUS ---
'            '    If DTgrdCARD(11 + ID, Y) = "-" Or DTgrdCARD(11 + ID, Y) = "－" Then
'            '        SENDDATA(4) = 1
'            '    Else
'            '        Select Case DTgrdCARD(11, Y)
'            '
'            '        Case "通常"
'            '            SENDDATA(4) = 2
'            '        'AZUMA 修正 START (VER607)
'            '        'Case "ﾏｽﾀｰ"
'            '        '    SENDDATA(4) = 3
'            '        'Case "中断"
'            '        '    SENDDATA(4) = 1
'            '        Case "ﾏｽﾀｰ"     '旧バージョン対応（ﾏｽﾀｰも通常にする）
'            '            SENDDATA(4) = 2
'            '        Case "中断"
'            '            SENDDATA(4) = 3
'            '        Case "ｾﾙﾌ"      'ICｶｰﾄﾞｾﾙﾌ登録
'            '            SENDDATA(4) = 1
'            '        'AZUMA 修正 END (VER607)
'            '        Case ""
'            '            SENDDATA(4) = 0
'            '        Case Else
'            '            SENDDATA(4) = 0
'            '        End Select
'            '    End If
'            '
'            '    '--- TAG PIN ---
'            '    SENDDATA(5) = Val(DTgrdCARD(9, Y)) Mod 256 '9項目めを設定
'            '    SENDDATA(6) = Val(DTgrdCARD(9, Y)) \ 256   '10項目めを設定
'            '
'            '    '--- CHECK SUM ---
'            '    ASUML = ASUML Xor SENDDATA(2) Xor SENDDATA(0) Xor SENDDATA(4) Xor CByte(Y Mod 256) Xor SENDDATA(5)
'            '    '------
'            '    ASUMH = ASUMH Xor SENDDATA(3) Xor SENDDATA(1) Xor 0 Xor CByte(Y \ 256) Xor SENDDATA(6)
'            '
'            '    MAIN.MSComm.Output = SENDDATA
'            'Next Y
'            '
'            'ReDim SENDDATA(1) As Byte
'            'SENDDATA(0) = ASUML
'            'SENDDATA(1) = ASUMH
'            'MAIN.MSComm.Output = SENDDATA
'            '
'            ''--- Check download status ---
'            '
'            ''------- 100mS WAIT
'            'usrCLEARTIMER
'            '
'            'RESPONSEWAITTIME = SOPTION.Text6
'            '
'            'Do While pubTimer10ms < (RESPONSEWAITTIME / 10)
'            '
'            '    dummy = DoEvents() '割り込みルーチンを処理
'            'Loop
'            '
'            'MAIN.MSComm.Output = "@" + Chr$(ID) + C_GETDOWNLOADSTATUS$
'            '
'            'usrRECDATA
'            '
'            'If pubRCVCMD <> 115 Or pubRCVDATA(0) <> CCMD_OK Then '問い合わせコマンドに応答が異常の場合
'
''L_MNUSETTAGKOBETU:
'            'AZUMA 削除 END (VER608)
'                'AZUMA 修正 START (VER622)
'                ''---- ユニットに対して個別設定を試みる -----
'                'MAIN.MSComm.Output = "@" + Chr$(ID) + C_CLEARTAGDATABASE$
'                '
'                'usrRECDATA
'                '
'                'If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合
'                '    GoTo L_MNUSETTAGUNITERROR
'                'End If
'                '
'                'ReDim SENDDATA(8) As Byte
'
'                '---- ユニットに対して個別設定を試みる -----
'                If OPT_TYPE(0).Value = True Then
'                    '全データの時はユニットに設定されている全データ削除する
'                    MAIN.MSComm.Output = "@" + Chr$(ID) + C_CLEARTAGDATABASE$
'
'                    usrRECDATA
'
'                    If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合
'                        GoTo L_MNUSETTAGUNITERROR
'                    End If
'                End If
'                ReDim SENDDATA(8) As Byte
'                'MESSAGE.ProgressBar1.Min = 0
'                'MESSAGE.ProgressBar1.Max = pubCARDMaxY
'                MESSAGE.ProgressBar1.Min = 0
'                MESSAGE.ProgressBar1.Max = intEnd
'                'AZUMA 修正 END (VER622)
'                SETTAGTOUNIT.Visible = False
'                MESSAGE.Visible = True
'
'                MESSAGE.Label1 = pubUNITIDNAME$(ID) + "にカード情報を設定しています"
'
'                FGETACCESSRECORD = 6 'OK6byteを受信したら返るようにする
'
'                'AZUMA 追加 START (VER622)
'                'For Y = 1 To pubCARDMaxY '各Y番号毎に設定を行う
'                '    MESSAGE.Label2 = "個別設定モード" + Str(Y) + "/" + Str(pubCARDMaxY)
'                For Y = intStart To intEnd '各Y番号毎に設定を行う
'                    MESSAGE.Label2 = "個別設定モード" + Str(Y) + "/" + Str(intEnd)
'                'AZUMA 追加 END (VER622)
'                    MESSAGE.ProgressBar1.Value = Y
'
'                    '------ 各項目のデーターを設定 ------
'                    ReDim SENDDATA(8) As Byte       'AZUMA 追加 (VER608)
'                    '---TAG VALUE SET ---
'                    AMOD = Val(DTgrdCARD(8, Y))
'                    For i = 0 To 3
'                        SYO = Int(AMOD / (256 ^ (3 - i))) 'AMOD \ (256 ^ (3 - i))
'                        AMOD = AMOD - (SYO * (256 ^ (3 - i))) 'AMOD Mod (256 ^ (3 - i))
'                        SENDDATA(3 - i) = SYO
'                    Next i
'
'                    '--- TAG STATUS ---
'
'                    If DTgrdCARD(11 + ID, Y) = "-" Or DTgrdCARD(11 + ID, Y) = "－" Then
'                        'AZUMA 修正 START (VER636)
'                        'SENDDATA(4) = 1
'                        'アクセス可能ユニットが対象外の場合は中断に設定する
'                        SENDDATA(4) = 3
'                        'AZUMA 修正 END (VER636)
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
'
'                    '---- ADD A TAG OUTPUT ---
'                    'AZUMA 修正 START (VER607)
'                    'If Val(DTgrdCARD(8, Y)) <> 0 Then 'TAG VALUE が０のときはパス
'                    If (Val(DTgrdCARD(8, Y)) <> 0) Or (Val(DTgrdCARD(9, Y)) <> 0) Then
'                        'ｶｰﾄﾞ固有番号 or 暗証番号がある時だけ送信
'                        'AZUMA 修正 END (VER607)
'
'                        MAIN.MSComm.Output = "@" + Chr$(ID) + C_ADDATAG$
'                        MAIN.MSComm.Output = SENDDATA
'
'                        usrRECDATA
'
'                        If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合
'                           GoTo L_MNUSETTAGUNITERROR
'                        End If
'                    End If 'TAG VALUE が０のときはパスのEND IF                         'AZUMA 削除 (VER607)
'
'                    'AZUMA 追加 START (VER608)
'                    Dim strVer As String
'                    'バージョン取得
'                    strVer = Mid(pubUNITREVISION$(pubRCVUNITID), 2, 4)
'
'                    If Val(strVer) >= 807 Then
'                        'ユニットのバージョンが807以降のみ送信
'                        ReDim SENDDATA(3) As Byte
'                        '------ 室番号のデーターを設定 ------
'                        '--- メモリ番号 ----
'                        SENDDATA(0) = Y Mod 256
'                        SENDDATA(1) = Y \ 256
'
'                        '--- 室番号 ---
'                        SENDDATA(2) = Val(DTgrdCARD(1, Y)) Mod 256 '9項目めを設定
'                        SENDDATA(3) = Val(DTgrdCARD(1, Y)) \ 256   '10項目めを設定
'
'                        '---- ADD A TAG OUTPUT ---
'                        If (Val(DTgrdCARD(1, Y)) <> 0) Then
'                            '室番号がある時だけ送信
'                            MAIN.MSComm.Output = "@" + Chr$(ID) + C_SETCARDROOM$
'                            MAIN.MSComm.Output = SENDDATA
'
'                            usrRECDATA
'
'                            If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then '応答が異常の場合
'                               GoTo L_MNUSETTAGUNITERROR
'                            End If
'                        End If
'                    End If
'                    'AZUMA 追加 END (VER608)
'                Next Y
'
'                '---------最後にセーブを書ける
'                If (Left$(pubUNITREVISION$(ID), 1) = "T") Then
'                    pubTimer1s = 0
'                    Do While pubTimer1s < 2
'                        DoEvents
'                    Loop
'
'                    MAIN.MSComm.Output = "@" + Chr$(ID) + Chr$(100)     '100はｾｰﾌﾞALLのためのｶｽﾀﾏｲｽﾞｺﾏﾝﾄﾞ
'                    usrRECDATA
'
'                    pubTimer1s = 0
'                    Do While pubTimer1s < 4
'                        DoEvents
'                    Loop
'                    usrRECDATA
'                End If
'
'                FGETACCESSRECORD = 0  '元に戻す
'                'AZUMA 修正 START (VER624)
'                ''----------------------------------------------------------------------------
'                'MESSAGE.Label1 = pubUNITIDNAME$(ID) + "に電話番号を設定しています"
'                'dummy = DoEvents() '割り込みルーチンを処理
'                '
'                ''------------電話番号を設定する----------------------
'                'If (Left$(pubUNITREVISION$(ID), 1) = "T") Then
'
'                '------------電話番号を設定する----------------------
'                If (Left$(pubUNITREVISION$(ID), 1) = "T") And pubAcType = 1 Then
'                    '電話番号の設定あり＆管理者モードは電話番号の設定が可能
'                    '----------------------------------------------------------------------------
'                    MESSAGE.Label1 = pubUNITIDNAME$(ID) + "に電話番号を設定しています"
'                    dummy = DoEvents() '割り込みルーチンを処理
'                'AZUMA 修正 END (VER624)
'                    MESSAGE.Visible = False
'
'                    pubResponse = MsgBox("電話番号データも設定しますか？", vbYesNo + vbExclamation)
'
'                    If pubResponse = vbYes Then
'                        MSGUNITLOAD.Label1.Caption = "電話番号データを設定しています"
'                        TELNUM.TELDOWNLOAD_Click
'                    End If
'                End If
'                GoTo L_MNUSETTAGUNITNEXT
'
'L_MNUSETTAGUNITERROR:
'                response = MsgBox(pubUNITIDNAME$(ID) + "にカードデータを設定できませんでした" + vbcr + "続行しますか", vbExclamation + vbYesNo)
'                If response = vbNo Then
'                    Exit For
'                End If
'            'End If   '問い合わせコマンドに応答が異常の場合     'AZUMA 削除  (VER608)
'L_MNUSETTAGUNITNEXT:
'
'        End If ' pubUNITREVISION$(ID)<>"" のENDIF
'
'        pubTimer1s = 0
'
'        Do While pubTimer1s < 7
'            DoEvents
'        Loop
'
'    Next ID
'
'    '---- 結果によってメッセージを変える -----
'    If response = 0 Then
'        response = MsgBox("すべてのユニットにカードデータを設定しました", vbInformation)
'    End If
'
'    GoTo L_SETTAGEND
'
''AZUMA 削除 START (VER608)
''※使ってないのでコメントアウト
''
'''------------ JACKINｶｰﾄﾞ設定ルーチン終了-------------
''
''
'''------------ JACKIN TERMINAL ｶｰﾄﾞ設定ルーチン-------------
''';     （h）ｶｰﾄﾞ情報の設定 (ADD A TAG)
''';      Ｐ→Ｃ： 「@ UNITID 83
''';           <TAG VALUE>      4BYTE
''';                   ; 10000-387420489 1610612736-1879048191
''';           <TAG STATUS>     1BYTE  (0-3)
''';           <TAG POSITION>   2BYTE  (0-2000)
''';           <TAG PIN>    2BYTE  (0-65535)
''';      Ｃ→Ｐ： 「！ UNITID 100 RESPONSECODE
''
''
''L_SETTAG_HANDYTERMINAL:
''
''    ID = 1
''    '---- MESSAGE WINDOW SET ----
''
''    MESSAGE.ProgressBar1.Min = 0
''    MESSAGE.ProgressBar1.Max = pubCARDMaxY
''    SETTAGTOUNIT.Visible = False
''    MESSAGE.Visible = True
''
''    For Y = 1 To pubCARDMaxY    ' 設定ｶｰﾄﾞのＦＯＲ
''        MESSAGE.ProgressBar1.Value = Y
''        MESSAGE.Label1 = pubUNITIDNAME$(ID) + "にｶｰﾄﾞ情報を設定しています"
''        MESSAGE.Label2 = ""
''
''
''        ReDim SENDDATA(8) As Byte
''
''    '---TAG VALUE SET ---
''        AMOD = Val(DTgrdCARD(8, Y))
''        For i = 0 To 3
''            SYO = AMOD \ (256 ^ (3 - i))
''            AMOD = AMOD Mod (256 ^ (3 - i))
''            SENDDATA(3 - i) = SYO
''        Next i
''
''        '--- TAG STATUS ---
''        If DTgrdCARD(11 + ID, Y) = "-" Or DTgrdCARD(11 + ID, Y) = "－" Then
''            SENDDATA(4) = 1
''        Else
''            Select Case DTgrdCARD(11, Y)
''            Case "通常"
''                SENDDATA(4) = 2
''            'AZUMA 修正 START (VER607)
''            'Case "ﾏｽﾀｰ"
''            '    SENDDATA(4) = 3
''            'Case "中断"
''            '    SENDDATA(4) = 1
''            Case "ﾏｽﾀｰ"     '旧バージョン対応（ﾏｽﾀｰも通常にする）
''                SENDDATA(4) = 2
''            Case "中断"
''                SENDDATA(4) = 3
''            Case "ｾﾙﾌ"      'ICｶｰﾄﾞｾﾙﾌ登録
''                SENDDATA(4) = 1
''            'AZUMA 修正 END (VER607)
''            Case ""
''                SENDDATA(4) = 0
''            Case Else
''                SENDDATA(4) = 0
''            End Select
''        End If
''
''        '--- TAG POSITION -------
''        SENDDATA(5) = Y Mod 256
''        SENDDATA(6) = Y \ 256
''
''        PINCODE = Val(DTgrdCARD(9, Y))
''
''        If PINCODE < 0 Then
''            PINCODE = PINCODE + 65536
''        End If
''
''        '--- TAG PIN ---
''        SENDDATA(7) = (PINCODE) Mod 256 '9項目め MOD 256 を設定
''        SENDDATA(8) = (PINCODE) \ 256   '9項目め \   256 を設定
''
''        MAIN.MSComm.Output = "@" + Chr$(ID) + C_ADDATAG$
''
''        MAIN.MSComm.Output = SENDDATA
''
''        '--- CMD OK の受信 -----
''        For II = 1 To 5
''            FGETACCESSRECORD = 6 ' OKを受信する
''            usrRECDATA
''            If pubRCVCMD = 100 Then
''                GoTo L_SETTAG9
''            End If
''        Next
''
''L_SETTAG9:
''    Next Y
''
''    FGETACCESSRECORD = 0 ' 元に戻す
''AZUMA 削除 END (VER608)
'L_SETTAGEND:
'
'    MESSAGE.Visible = False
'    SETTAGTOUNIT.Visible = False
'
'    Screen.MousePointer = vbDefault 'マウスに矢印を表示
'
'    usrREALTIMESTART  'リアルタイム調査を再開する。
'
'    '-------- 有効期限機能がONになっている場合は再設定を行う---------
'    If pubVALID_TERM <> 0 Then
'        pubVALIDDATEtoday = "" '設定日付をクリア
'        pubVALIDDATEminute = "" '設定分をクリア
'        usrREALTIMESTOP
'    End If
'
'End Sub
'AZUMA 削除 END (VER638)

Private Sub Form_Activate()

    'usrREALTIMESTOP  'リアルタイム調査を中止する。      'AZUMA 削除  (VER638)

    '----- 設定可能なユニットを追加------
    CMB_SETUNIT.Clear
          
    CMB_SETUNIT.AddItem "全てのユニット"
            
    'IX = 1         'AZUMA 削除 (VER633)
    IX = 0         'AZUMA 追加 (VER633)
    For i = 1 To 16
        If pubUNITREVISION$(i) <> "" Then
            CMB_SETUNIT.AddItem pubUNITIDNAME$(i)
            pubCmbUNITReverse(IX) = i
            IX = IX + 1
        End If
    Next

    CMB_SETUNIT.ListIndex = 0 '表示を全てのユニットに設定
    

End Sub

'AZUMA 追加 START (VER622)
Private Sub OPT_TYPE_Click(Index As Integer)
    If OPT_TYPE(0).Value = True Then
        TXT_START.Enabled = False
        TXT_END.Enabled = False
        LBL_SHITEI(0).Enabled = False
        LBL_SHITEI(1).Enabled = False
    End If
    If OPT_TYPE(1).Value = True Then
        TXT_START.Enabled = True
        TXT_END.Enabled = True
        LBL_SHITEI(0).Enabled = True
        LBL_SHITEI(1).Enabled = True
    End If
End Sub
'AZUMA 追加 END (VER622)

