VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.1#0"; "COMDLG32.OCX"
Object = "{A8B3B723-0B5A-101B-B22E-00AA0037B2FC}#1.0#0"; "GRID32.OCX"
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Begin VB.Form MAIN 
   Caption         =   "FLEXI-SCAN95"
   ClientHeight    =   4320
   ClientLeft      =   1050
   ClientTop       =   2565
   ClientWidth     =   7920
   Icon            =   "FLEXSCAN.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'ｿｰｽ
   LinkTopic       =   "Form1"
   PaletteMode     =   1  'Z ｵｰﾀﾞｰ
   ScaleHeight     =   4320
   ScaleWidth      =   7920
   Begin VB.Timer Timer1 
      Interval        =   10
      Left            =   1440
      Top             =   3720
   End
   Begin MSCommLib.MSComm MSComm 
      Left            =   840
      Top             =   3720
      _ExtentX        =   688
      _ExtentY        =   688
      _Version        =   327680
      DTREnable       =   -1  'True
      InputMode       =   1
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   120
      Top             =   3720
      _ExtentX        =   688
      _ExtentY        =   688
      _Version        =   327680
   End
   Begin MSGrid.Grid Grid1 
      Height          =   3375
      Left            =   960
      TabIndex        =   0
      Top             =   360
      Width           =   6855
      _Version        =   65536
      _ExtentX        =   12091
      _ExtentY        =   5953
      _StockProps     =   77
      BackColor       =   16777215
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Rows            =   2001
      Cols            =   25
   End
   Begin VB.Menu ファイル 
      Caption         =   "ﾌｧｲﾙ(&F)"
      Begin VB.Menu OPEN 
         Caption         =   "ｶｰﾄﾞ登録ﾌｧｲﾙを開く(&O)"
      End
      Begin VB.Menu SAVE 
         Caption         =   "ｶｰﾄﾞ登録ﾌｧｲﾙを保存(&S)"
      End
      Begin VB.Menu DLOAD_REG 
         Caption         =   "FLEXI-SCAN登録を読み込む(&D)"
      End
      Begin VB.Menu UPLOAD_REG 
         Caption         =   "FLEXI-SCANへ登録(&W)"
      End
      Begin VB.Menu TABLEPRINT 
         Caption         =   "印刷(&P)"
      End
      Begin VB.Menu MANEND 
         Caption         =   "FLEXI-SCAN95の終了(&E)"
      End
   End
   Begin VB.Menu EDIT 
      Caption         =   "編集(&E)"
   End
   Begin VB.Menu TERMINALCOM 
      Caption         =   "通行(&C)"
      Begin VB.Menu TERMREAD 
         Caption         =   "通行記憶の読み込み(&R)"
      End
      Begin VB.Menu TERMDELETE 
         Caption         =   "通行記憶の削除(&D)"
      End
      Begin VB.Menu COM_REALTIME 
         Caption         =   "ﾘｱﾙﾀｲﾑ表示(&S)"
      End
   End
   Begin VB.Menu SETTING 
      Caption         =   "設定(&S)"
      Begin VB.Menu SET_COM 
         Caption         =   "通信ポートの設定(&C)"
      End
      Begin VB.Menu SET_TERMINAL 
         Caption         =   "端末の設定(&T)"
      End
      Begin VB.Menu item 
         Caption         =   "項目の設定(&I)"
      End
      Begin VB.Menu UNIT_NAME 
         Caption         =   "ユニット名設定(&U)"
      End
   End
   Begin VB.Menu REMOTE_SET 
      Caption         =   "ﾘﾓｰﾄ(&R)"
   End
   Begin VB.Menu MAINHELP 
      Caption         =   "ﾍﾙﾌﾟ(&H)"
      Begin VB.Menu HELPFILE 
         Caption         =   "ﾍﾙﾌﾟﾌｧｲﾙ"
      End
      Begin VB.Menu CUSTOMIZE 
         Caption         =   "ｶｽﾀﾏｲｽﾞ"
      End
      Begin VB.Menu VERSION 
         Caption         =   "ﾊﾞｰｼﾞｮﾝ"
      End
   End
End
Attribute VB_Name = "MAIN"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False







Private Sub CUSTOMIZE_Click()
MsgBox ("ｶｽﾀﾏｲｽﾞのご用命は下記へご相談ください。" + Chr$(13) + "販売元：ﾊｽｺｰﾎﾟﾚｰｼｮﾝ TEL:03-321-1205" + Chr$(13) + "製作元：ＫＳＣ     TEL:092-931-3235")
End Sub

Private Sub EDIT_Click()
SETCARD.Visible = True

End Sub

Private Sub Form_Activate()
Grid1.Col = 0   '項目を再表示
Grid1.Row = 0
For x = 1 To 10
Grid1.Col = x
Grid1.Text = db(x, Y)
Next

End Sub



Private Sub Form_Load()


 C_GETUNITID$ = Chr$(87)
 C_GETREVISION$ = Chr$(101)
 C_GETSWITCHBLOCK$ = Chr$(75)
 C_SETBUZZER$ = Chr$(68)
 C_SETLED$ = Chr$(66)
 C_SETMODE$ = Chr$(65)
 TESTMODE$ = Chr$(5)
 ACCESSMODE$ = Chr$(1)
 TAGCOMMSMODE$ = Chr$(7)
 C_SETRELAY$ = Chr$(67)
 LATCHRELAY$ = Chr$(32)
 SETON$ = Chr$(1)
 SETOFF$ = Chr$(48)
 LEDDENY$ = Chr$(4)
 C_GETTAG$ = Chr$(80)

db(1, 0) = "ｶｰﾄﾞ番号"   '目次の設定
For x = 2 To 7
db(x, 0) = "項目" + Str(x)
Next

db(8, 0) = "ﾀｸﾞ種類"

For x = 9 To 24
db(x, 0) = Str(x - 9)
Next





For x = 1 To 8      '列の幅の設定
Grid1.ColWidth(x) = 1000
Next

For x = 9 To 24     'アクセス可能ドア表示列の幅の設定
Grid1.ColWidth(x) = 300
Next



Grid1.Col = 0       '列の名前の表示
Grid1.Row = 0
For x = 1 To 24
Grid1.Col = x
Grid1.Text = db(x, Y)
Next

For Y = 1 To 2000   ' 行番号の設定
db(0, Y) = Y
Next

Grid1.Col = 0
Grid1.Row = 0

For Y = 1 To 2000
Grid1.Row = Y
Grid1.Text = db(0, Y)
Next

'----------- 設定ファイルを読み取る ---------------

        FILEDIRCONFIG$ = Dir("FLEXSCAN.CFG")
        If FILEDIRCONFIG$ = "" Then ' FILEが見つからないとき
L_loadini:
            Close #1
            SAVECFGINI      'デフォルト初期ファイルを書き込む
            GoTo L_loadini2
            
        End If
        On Error GoTo L_loadini
        
        Open "FLEXSCAN.CFG" For Input As #1
        Input #1, DUM$    'dummy read
        Input #1, DUM$    '通信ポート番号を読み込み
        
        If DUM$ = "1" Or DUM$ = "2" Then
        Else
        GoTo L_loadini  ' 1または２でないとき初期化
        End If
        
        MAIN.MSComm.CommPort = Val(DUM$)
        
        
        
        Input #1, DUM$    '通信ボーレートを読み込み
        
        If DUM$ = "1200" Or DUM$ = "2400" Or DUM$ = "4800" Or DUM$ = "9600" Then
        Else
        GoTo L_loadini '
        End If
        
        MAIN.MSComm.Settings = Val(DUM$)

        FLAG$ = ""
       For I = 0 To 15
             
            Input #1, UNITIDNAME(I), DUM$
            If UNITIDNAME(I) <> "" Then
            FLAG$ = "1"
            End If
            
       Next

            If FLAG$ = "" Then GoTo L_loadini 'すべてのファイルネームが””なら初期化
            
            

        Close #1
        
'--------------------------
L_loadini2:


MAIN.MSComm.PortOpen = True


' --------------- 端末のＮo.を表示 ------------
UNITID$ = Chr$(0) + Chr$(0) + Chr$(0)


 ' ****************** 端末からのUNIT ID データー受信 **********
MAIN.MSComm.Output = "@*" + C_GETUNITID$

        F_GETUNITID = 1
        RECDATA
        F_GETUNITID = 0

        
        If RCVCMD = 99 Then
         GoTo L_load_main1
        End If
        
        
'unit id を受信できなかったとき

        MsgBox ("FLEXI-SCANと通信できませんでした。" + Chr$(13) + "接続を確認してください。")
        GoTo L_load_mainend
        
        
L_load_main1:


'******************** Revisionの受信 ****************

MAIN.MSComm.Output = "@*" + C_GETREVISION$

        RECDATA

        
        If RCVCMD = 102 Then
        
        REVLEN = RCVDATA(0)
        
          UNITREVISION$(RCVUNITID) = ""
        For I = 1 To REVLEN
        UNITREVISION$(RCVUNITID) = UNITREVISION$(RCVUNITID) + Chr$(RCVDATA(I))
        Next
        
        End If
        

'******************** Switch Block の受信 ****************

MAIN.MSComm.Output = "@*" + C_GETSWITCHBLOCK$

        RECDATA

        
        If RCVCMD = 93 Then
        
        M_SWITCH = RCVDATA(0)
        End If
     
     
     MSG$ = "ＵＮＩＴ ＩＤ=" + Str$(RCVUNITID) + " Firmware V" + UNITREVISION$(RCVUNITID)
     
     MsgBox (MSG$) 'UNIT ID 番号 VER を表示


L_load_mainend:


End Sub

Private Sub Form_Resize()
Grid1.Width = ScaleWidth
Grid1.Height = Height - 900
End Sub

Private Sub Form_Terminate()
'----- 条件ファイルをセーブする ------

        SAVEINIFILE

End Sub

Private Sub Form_Unload(Cancel As Integer)

'----- 条件ファイルをセーブする ------

        SAVEINIFILE

End Sub

Private Sub Grid1_DblClick()


SETCARD.Visible = True

End Sub

Private Sub item_Click()
SETTERM.Visible = True

End Sub



Private Sub MANEND_Click()
'----- 条件ファイルをセーブする ------

        SAVEINIFILE


End         'プログラムの終了
End Sub

Private Sub OPEN_Click()
CommonDialog1.filename = "*.crd"
CommonDialog1.ShowOpen  'ﾌｧｲﾙをｵｰﾌﾟﾝする

If CommonDialog1.filename <> "" Then 'もしFILENAMEが""でないとき

Open CommonDialog1.filename For Input As #1
Dim w(10)

Input #1, w(1), w(2), w(3), w(4), w(5), w(6), w(7), w(8), w(9), w(10)

For x = 1 To 10
Grid1.ColWidth(x) = Val(w(x)) '各行の幅をSET
Next

 '--------------------------

  Y = 0
Do While Not EOF(1)
Input #1, db(1, Y), db(2, Y), db(3, Y), db(4, Y), db(5, Y), db(6, Y), db(7, Y), db(8, Y), db(9, Y), db(10, Y)
Y = Y + 1
Loop
DBYLEN = Y - 1
Close #1
 '--------- 再表示を行う--------
For Y = 0 To DBYLEN
Grid1.Row = Y
For x = 1 To 10
Grid1.Col = x
Grid1.Text = db(x, Y)
Next
Next

End If

End Sub

Private Sub REMOTE_Click()

End Sub

Private Sub REMOTE_SET_Click()

REMOTE.Visible = True

End Sub

Private Sub SAVE_Click()
CommonDialog1.filename = "*.crd"
CommonDialog1.ShowSave  'ﾌｧｲﾙをｾｰﾌﾞする

Open CommonDialog1.filename For Output As #1

A = ""
For x = 1 To 10      '列の幅の設定
If x = 10 Then
A = A + Str(Grid1.ColWidth(x))
Else
A = A + Str(Grid1.ColWidth(x)) + ","
End If

Next

Print #1, A     '各行の幅をＳＡＶＥ
 '--------------------------

  
For Y = 0 To DBYLEN
A = ""
For x = 1 To 10

If x = 10 Then
A = A + db(x, Y)
Else
A = A + db(x, Y) + ","
End If

Next x
Print #1, A

Next Y

Close #1

End Sub

Private Sub SET_COM_Click()
SETCOM.Visible = True '通信ポート設定ﾀﾞｲｱﾛｸﾞﾎﾞｯｸｽ表示
End Sub


Private Sub SET_TERMINAL_Click()
SETTERMINAL.Visible = True

End Sub

Private Sub TERMREAD_Click()
DOWNLOAD.Visible = True
End Sub


Private Sub Timer1_Timer()
'---- 10mS毎に割り込み -----
timer10ms = timer10ms + 1

If timer10ms = 100 Then
timer10ms = 0
timer1s = timer1s + 1
End If

End Sub

Private Sub UNIT_NAME_Click()

UNITNAME.Visible = True

End Sub

Private Sub VERSION_Click()
MsgBox ("FLEXI-SCAN VER.1.0" + Chr$(13) + "Copy right HAS CORPORATION" + Chr$(13) + "1997.12.21")
End Sub

'------------- デフォルトの初期化ファイルを読み込む
Private Sub SAVECFGINI()
            
            Open "FLEXSCAN.CFG" For Output As #1
            Print #1, "FLEXI-SCAN95 V 1.0"
            Print #1, "1"  '通信ポート書き込み
            Print #1, "9600" '通信ボーレート書き込み
            
            For I = 0 To 15
            Print #1, "unit id" + Str(I) + " , unit id=" + Str(I)
            Next
          
            Close #1

End Sub
