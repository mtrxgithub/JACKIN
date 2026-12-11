VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form REALTIME 
   Caption         =   "リアルタイム表示"
   ClientHeight    =   5175
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8415
   Icon            =   "REALTIME.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5175
   ScaleWidth      =   8415
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows の既定値
   Begin VB.ComboBox cmbREALTIME 
      Height          =   300
      Left            =   3600
      TabIndex        =   7
      Text            =   "100%"
      Top             =   120
      Width           =   735
   End
   Begin VB.CheckBox Check1 
      Caption         =   "写真を表示しない"
      Height          =   255
      Left            =   720
      TabIndex        =   4
      Top             =   240
      Width           =   1935
   End
   Begin VB.ListBox List2 
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1980
      Left            =   3840
      TabIndex        =   3
      Top             =   840
      Width           =   4455
   End
   Begin MSFlexGridLib.MSFlexGrid grdReal 
      Height          =   2055
      Left            =   120
      TabIndex        =   2
      Top             =   3000
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   3625
      _Version        =   393216
      Rows            =   1
      Cols            =   13
      BackColorFixed  =   16761024
      SelectionMode   =   1
      AllowUserResizing=   1
   End
   Begin VB.Timer tmrREALTIME 
      Enabled         =   0   'False
      Interval        =   20
      Left            =   6240
      Top             =   120
   End
   Begin VB.ListBox List1 
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1980
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   3615
   End
   Begin VB.CommandButton CMD_RET 
      Caption         =   "戻る"
      DownPicture     =   "REALTIME.frx":030A
      Height          =   735
      Left            =   7080
      Picture         =   "REALTIME.frx":074C
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   0
      Top             =   0
      Width           =   1212
   End
   Begin VB.Label Label1 
      Caption         =   "写真倍率"
      Height          =   255
      Left            =   2760
      TabIndex        =   6
      Top             =   240
      Width           =   735
   End
   Begin VB.Label LISTERR 
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9.75
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   375
      Left            =   240
      TabIndex        =   5
      Top             =   480
      Width           =   6615
   End
End
Attribute VB_Name = "REALTIME"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


'*************************************************************
'*
'*
'*  ACTION:写真を表示しない クリックに従いリアルタイムウインドウの不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************


Private Sub Check1_Click()

    If Check1.Value = 0 Then
        REALPICTURE.Visible = True
        
    Else
        REALPICTURE.Visible = False
        
    End If
    
    REALTIME.Visible = True
    F_REALPICTURE = 1
End Sub

'*************************************************************
'*
'*      戻るコマンド時の処理
'*  ACTION: リアルタイムウインドウの不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub CMD_RET_Click()
'   tmrREALTIME.Enabled = False
    REALTIME.Visible = False
    REALPICTURE.Visible = False
    F_REALTERMINATE = 0
End Sub

'*************************************************************
'*
'*      リアルタイムウインドウがアクテイブになったときの処理
'*  ACTION: ウインドウの初期設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub Form_Activate()

'************** SET_LIST1
tmrREALTIME.Enabled = True

MAIN.tmrMAIN.Enabled = True
F_REALTERMINATE = 1

'---------- 表を設定 -------------------
grdReal.TextMatrix(0, 1) = "時刻"
grdReal.TextMatrix(0, 2) = "ﾕﾆｯﾄ"
grdReal.TextMatrix(0, 3) = "状況"
grdReal.TextMatrix(0, 11) = "固有番号"
grdReal.TextMatrix(0, 12) = "設定番号"

For X = 4 To 10
grdReal.TextMatrix(0, X) = DTgrdCARD(X - 3, 0)
Next



For X = 1 To 7     '列の幅の設定
grdReal.ColWidth(X + 3) = MAIN.grdCard.ColWidth(X)
Next
grdReal.ColWidth(0) = 600      'Noの項の長さ
grdReal.ColWidth(1) = 1900    '時刻の項の長さ
grdReal.ColWidth(2) = 1000     'ﾕﾆｯﾄの項の長さ
grdReal.ColWidth(3) = 2000    '状況の項の長さ
grdReal.ColWidth(11) = 1000    '状況の項の長さ


         '列の名前の表示

For X = 1 To 7

grdReal.TextMatrix(0, 3 + X) = MAIN.grdCard.TextMatrix(0, X)
Next

'********************* grdReal.Rows = 1

End Sub

'*************************************************************
'*
'*      リアルタイムウインドウが非アクテイブになったときの処理
'*  ACTION: 非アクテイブにしない（戻るコマンドでのみ非アクテイブ）
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Deactivate()
        
ZOrder
    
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
    
    REALTIMESEARCHTEXT = InputBox("検索文字列を入力してください")
    
  
              TEXTSEARCH
              REALTIME.Visible = True
              KeyCode = 0
    End If
    
    
'---- F3 を押したとき -----------
    
    If KeyCode = vbKeyF3 Then
        
        
              TEXTSEARCH
              REALTIME.Visible = True
              KeyCode = 0
    End If
    
 
End Sub

'*************************************************************
'*
'*      ACTION: 検索文字列を検索しアクテイブにする
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub TEXTSEARCH()
        
    If REALTIMESEARCHTEXT <> "" And REALTIME.grdReal.Rows <> 1 Then
     If REALTIME.grdReal.RowSel <> 0 Then
    
        REALTIMESEARCHY = REALTIME.grdReal.RowSel
        REALTIMESEARCHX = REALTIME.grdReal.ColSel
     
     Else
     
        REALTIMESEARCHY = 1 '１に強制的に変更
        REALTIMESEARCHX = 0 '0に強制的に変更 （ルーチン上で+1され x=1､y=1から検索される)
     
     End If
     
     
         IY = REALTIMESEARCHY
         Screen.MousePointer = vbHourglass 'マウスに砂時計を表示
    
        IXSTART = (REALTIMESEARCHX + 1)
            If IXSTART = REALTIME.grdReal.Cols Then
                IXSTART = 1
                IY = IY + 1
                    If IY = REALTIME.grdReal.Rows Then
                    IY = 1
                    End If
                    
            End If
        Do
              dummy = DoEvents() '割り込みルーチンを処理
              For IX = IXSTART To (grdReal.Cols - 1)
            
            TEMP = Val(InStr(1, grdReal.TextMatrix(IY, IX), REALTIMESEARCHTEXT))
            If TEMP <> 0 Then  '見つかった場合
             
             ' 停止したところが最初と同じだった場合
             If IX = REALTIMESEARCHX And IY = REALTIMESEARCHY Then
               MsgBox ("検索が終了しました")
             GoTo L_TEXTSERCHEND

             Else
             
             grdReal.Col = IX
             
             If IX = grdReal.Cols - 1 Then
             grdReal.ColSel = IX
             Else
             grdReal.ColSel = IX + 1
             End If
             
             
             grdReal.Row = IY - 1
             grdReal.RowSel = IY
             
             
             If grdReal.ColIsVisible(IX) = False Then
              grdReal.LeftCol = IX
             End If
             
             If grdReal.RowIsVisible(IY) = False Then
              grdReal.TopRow = IY
             End If
             
             Exit Do '*** 一致による検出終了
             
             End If
             
            End If
            
              ' 最初と同じところに至った場合
             If IX = REALTIMESEARCHX And IY = REALTIMESEARCHY Then
               MsgBox ("検索が終了しました")
               GoTo L_TEXTSERCHEND
             End If

            Next
            IXSTART = 1
            
            If IY = grdReal.Rows - 1 Then
                IY = 1
            Else
                IY = IY + 1
            End If
        
        Loop While Not (IY = REALTIMESEARCHY And IX = REALTIMESEARCHX)
     
    End If
L_TEXTSERCHEND:
    Screen.MousePointer = vbDefault

End Sub


'*************************************************************
'*
'*
'*  ACTION:リアルタイム写真ウインドウの倍率を選択
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub Form_Load()


        cmbREALTIME.Clear
        cmbREALTIME.AddItem " 25%"  'ここに書いた値で倍率を選択
        cmbREALTIME.AddItem " 33%"
        cmbREALTIME.AddItem " 50%"
        cmbREALTIME.AddItem " 67%"
        cmbREALTIME.AddItem " 75%"
        cmbREALTIME.AddItem "100%"
        cmbREALTIME.AddItem "133%"
        cmbREALTIME.AddItem "167%"
        cmbREALTIME.AddItem "200%"
        cmbREALTIME.AddItem "400%"
        cmbREALTIME.AddItem "800%"


        cmbREALTIME.ListIndex = 5 ' 5番目の100%を表示

End Sub

'*************************************************************
'*
'*      画面サイズを変更したとき
'*  ACTION:グリッドのサイズ変更
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Resize()
If ScaleWidth > 200 Then
    grdReal.Width = ScaleWidth - 200
Else
    grdReal.Width = 0
End If

If Height > 3500 Then
    grdReal.Height = Height - 3500
Else
    grdReal.Height = 0
End If

'------- 写真の幅を変更 ----------------

If ScaleWidth > 8412 Then
   REALPICTURE.imgREALPICT.Width = ScaleWidth - 8412 + 3492
End If


End Sub

'*************************************************************
'*
'*      リアルタイム画面を終了したとき
'*  ACTION:ウインドウ不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub Form_Terminate()
    
   tmrREALTIME.Enabled = False
    REALTIME.Visible = False
    REALPICTURE.Visible = False
    F_REALTERMINATE = 0

End Sub

'*************************************************************
'*
'*      リアルタイム画面を終了したとき
'*  ACTION:ウインドウ不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Unload(Cancel As Integer)

    Cancel = True

 '  tmrREALTIME.Enabled = False　　'2001.12.16
    REALTIME.Visible = False
    REALPICTURE.Visible = False
    F_REALTERMINATE = 0

End Sub

'*************************************************************
'*
'*      リアルタイム画面のグリッドをクリックしたとき
'*  ACTION:項目→ソート その他→その行の情報表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub grdReal_Click()

 If REALTIMEmouse_row = 0 Then 'ソート行をﾀﾞﾌﾞﾙｸﾘｯｸしたとき
    Screen.MousePointer = vbHourglass

    If REALTIMEmouse_col <> 0 And grdReal.Rows > 1 Then
    grdReal.Col = REALTIMEmouse_col
    
    '--- 時刻を次の項に設定 ----
      If REALTIMEmouse_col >= 3 And REALTIMEmouse_col <= 12 Or REALTIMEmouse_col = 1 Then
        grdReal.ColPosition(1) = REALTIMEmouse_col '時刻を次の行に設定
        grdReal.ColSel = REALTIMEmouse_col
        REALTIMEmouse_col = REALTIMEmouse_col - 1
        grdReal.Col = REALTIMEmouse_col
        grdReal.ColSel = REALTIMEmouse_col + 1
        FLAGSORT = 1

      Else
        grdReal.ColSel = REALTIMEmouse_col
        FLAGSORT = 0
      End If
    
    
    If SORTORDERREALTIME = 0 Then '昇順のとき
    
     grdReal.Sort = 7   '昇順ソートを行う
     SORTORDERREALTIME = 1 '次の回は降順
    
    Else
    
     grdReal.Sort = 8   '降順ソートを行う
     SORTORDERREALTIME = 0 '次の回は昇順
 
    End If
    
     '--- 時刻を次の項に設定 ----
      If FLAGSORT = 1 Then
        grdReal.ColPosition(REALTIMEmouse_col + 1) = 1 '時刻を次の行に設定
      End If
   
    
    grdReal.TextMatrix(0, 0) = "ｿｰﾄ→"


    For Y = 1 To grdReal.Rows - 1
    
     grdReal.TextMatrix(Y, 0) = Y
    Next

    End If 'REALTIMEmouse_col の end

Else 'REALTIMEmouse_rowのelse



    grdReal.Row = REALTIMEmouse_row
    grdReal.RowSel = REALTIMEmouse_row

    grdReal.Col = 0
    grdReal.ColSel = grdReal.Cols - 1


    If grdReal.Rows = 1 Then
         GoTo L_REALGRIDCLICKEND
    End If
  
'------- REAL TIME 画面を表示 ------
  F_REALTIMEGRIDCLICK = 1

List1.Clear
List2.Clear
'-------------------------
MSG$ = "時刻" + vbht + ":" + grdReal.TextMatrix(REALTIMEmouse_row, 1)
List1.AddItem MSG$
'-------------------------
MSG$ = "ユニット" + vbht + ":" + grdReal.TextMatrix(REALTIMEmouse_row, 2)
List1.AddItem MSG$
'-------------------------
        
        
MSG$ = "状況" + vbht + ":" + grdReal.TextMatrix(REALTIMEmouse_row, 3)
List1.AddItem MSG$

MSG$ = "－－－－－－－－－－－－－－－－"
List1.AddItem MSG$

'---- 設定番号 -----------
MSG$ = "設定番号" + vbht + ":" + grdReal.TextMatrix(REALTIMEmouse_row, 12)
List1.AddItem MSG$
'---- 設定番号 -----------
MSG$ = "固有番号" + vbht + ":" + grdReal.TextMatrix(REALTIMEmouse_row, 11)
List1.AddItem MSG$
'---- 設定番号 -----------
MSG$ = ""
List1.AddItem MSG$
'----------
REALTAGPOS = Val(grdReal.TextMatrix(REALTIMEmouse_row, 12))


For X = 1 To 7     '項目名を表示
     
MSG$ = DTgrdCARD(X, 0) + vbht + ":"
    
    If grdReal.TextMatrix(REALTIMEmouse_row, 11) <> "" And REALTAGPOS <> 0 Then
        If Val(grdReal.TextMatrix(REALTIMEmouse_row, 11)) = Val(DTgrdCARD(8, REALTAGPOS)) Then
            MSG$ = MSG$ + DTgrdCARD(X, REALTAGPOS)
       End If
    End If

List2.AddItem MSG$
Next



'----- 写真を表示 --------------
    On Error GoTo L_REALGRIDCLICKERR   '写真がない場合はパス

    dum$ = Right$(DTgrdCARD(10, REALTAGPOS), 4)
    If dum$ = ".JPG" Or dum$ = ".jpg" Then
         
      PICTUREFILE = DTgrdCARD(10, REALTAGPOS)
      If Dir(PICTUREFILE, vbNormal) = "" Then
      PICTUREFILE = DTgrdCARD(10, REALTAGPOS)
      End If
      
        REALPICTURE.imgREALPICT.Stretch = False
        REALPICTURE.imgREALPICT.Picture = LoadPicture(PICTUREFILE)
        REALPICTURE.imgREALPICT.Stretch = True
        
        magnify = Val(Left$(cmbREALTIME.Text, 3)) / 100
        
REALPICTURE.imgREALPICT.Width = REALPICTURE.imgREALPICT.Width * magnify
REALPICTURE.imgREALPICT.Height = REALPICTURE.imgREALPICT.Height * magnify
        
        
        REALPICTURE.Top = 100
        REALPICTURE.Left = 100
        REALPICTURE.Width = REALPICTURE.imgREALPICT.Width + 100
        REALPICTURE.Height = REALPICTURE.imgREALPICT.Height + 100
        
        
       
       
        F_REALPICTURE = 1
         If Check1.Value = 0 Then
         REALPICTURE.Visible = True
         Else
         REALPICTURE.Visible = False
         End If
    Else
        REALPICTURE.Visible = False
    End If
        REALTIME.Visible = True
  
    GoTo L_REALGRIDCLICKEND
'***********************************
'***********************************
L_REALGRIDCLICKERR:

    REALPICTURE.Visible = False
    
L_REALGRIDCLICKEND:

  F_REALTIMEGRIDCLICK = 0
  
End If 'REALTIMEmouse_rowのend


Screen.MousePointer = vbDefault

End Sub



'*************************************************************
'*
'*      リアルタイム画面のタイマ
'*  ACTION:ユニットの情報収集
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub tmrREALTIME_Timer()



    If pubDEBUG = vbYes Then
        On Error GoTo 0
    Else
        On Error GoTo L_TIMEREND
    End If

'-------------- 時刻を表示する　-----

    ABSENT.Caption = "出退社表示　　" + Format(Now, "hh:nn.ss") '出退社表示フォームに時刻表示
    ROOM.Caption = "在室表示　　" + Format(Now, "hh:nn.ss") '在室表示フォームに時刻表示

'-------------- 0:00 のときに出退社表示および在室表示をリセットする
    If pubLASTACCESSDATE = "" Then
        pubLASTACCESSDATE = Now
    End If
    
    If Format(pubLASTACCESSDATE, "yyyy/mm/dd") <> Format(Now, "yyyy/mm/dd") Then
        
 '---ABSENTをリセットする----
        For IY = 0 To ABSENT.ABSENTGRID.Rows - 1
            ABSENT.ABSENTGRID.Row = IY
            For IX = 0 To ABSENT.ABSENTGRID.Cols - 1
            ABSENT.ABSENTGRID.Col = IX
            ABSENT.ABSENTGRID.CellBackColor = vbWhite
            If (ABSENT.ABSENTGRID.Row Mod 2) = 0 Then
            ABSENT.ABSENTGRID.Text = ""
            End If
            Next IX
       Next IY
            
'---ROOMをリセットする----
        For IY = 1 To ROOM.ROOMGRID.Rows - 1
            ROOM.ROOMGRID.Row = IY
            For IX = 1 To ROOM.ROOMGRID.Cols - 1
            ROOM.ROOMGRID.Col = IX
            ROOM.ROOMGRID.CellBackColor = vbWhite
            ROOM.ROOMGRID.Text = ""
            Next IX
       Next IY
            
       pubLASTACCESSDATE = Now
    End If

'--------------
    F_REALPICTURE = 0
    Do While pubUNITREVISION$(pubUNITIDREALTIME) = ""
    
      pubUNITIDREALTIME = pubUNITIDREALTIME + 1
        If pubUNITIDREALTIME > 16 Then
        pubUNITIDREALTIME = 1
        GoTo L_TIMEREND
        End If
    Loop
  '  ABSENT.Caption = ABSENT.Caption + "                        " + Str(pubUNITIDREALTIME)

    MAIN.MSComm.Output = "@" + Chr$(pubUNITIDREALTIME) + C_GETTRANSACTIONRANGE$

    usrRECDATA
    
    If pubRCVCMD = 117 Then
    
     PSTARTPOSITION = CSng(CSng(pubRCVDATA(0)) + 256 * CSng(pubRCVDATA(1)))
            If pubRealSTARTPOSITION(pubUNITIDREALTIME) = "" Then
            pubRealSTARTPOSITION(pubUNITIDREALTIME) = GetSetting("JACKIN", "REALTIME", _
                    "pubRealSTARTPOSITION" + Str(pubUNITIDREALTIME), Str(PSTARTPOSITION))
            End If
            
        If PSTARTPOSITION <> Val(pubRealSTARTPOSITION(pubUNITIDREALTIME)) Then
    
'----
            If pubREALLASTACCESSDATE(pubUNITIDREALTIME) = "" Then
                pubREALLASTACCESSDATE(pubUNITIDREALTIME) = GetSetting("JACKIN", "REALTIME", _
                    "pubREALLASTACCESSDATE" + Str(pubUNITIDREALTIME), Now)
            End If

    

            pubRealSTARTPOSITION(pubUNITIDREALTIME) = (pubRealSTARTPOSITION(pubUNITIDREALTIME) + 1) Mod 1250
        '----- GET TRANSACTION RECORD or GET ACESS RECORD
 
    
    MAIN.MSComm.Output = "@" + Chr$(ID) + C_GETTELTRANSACTIONRECORD$   ' for TELLOCKS SCAN
    
    
        ReDim SENDDATA(1) As Byte
            SENDDATA(0) = pubRealSTARTPOSITION(pubUNITIDREALTIME) Mod 256
            SENDDATA(1) = pubRealSTARTPOSITION(pubUNITIDREALTIME) \ 256
            MAIN.MSComm.Output = SENDDATA
    
            usrRECDATA
     
        '---- TELLOCKS SCAN ------
        If pubRCVCMD = 103 Then
        
            TRANSTAGPOS = pubRCVDATA(0) + pubRCVDATA(1) * 256
            TRANSTIME = pubRCVDATA(2) + pubRCVDATA(3) * 256
            TRANSEVENTCOUNT = pubRCVDATA(4) + pubRCVDATA(5) * 256
            TRANSTAGVALUE = 0
            For i = 0 To 3
            TRANSTAGVALUE = TRANSTAGVALUE + pubRCVDATA(6 + i) * 256 ^ i
            Next
            TRANSTYPE = pubRCVDATA(10)
            
            ASUML = pubRCVDATA(0) Xor pubRCVDATA(2) Xor pubRCVDATA(4) Xor pubRCVDATA(6) Xor pubRCVDATA(8) Xor pubRCVDATA(10)
            ASUMH = pubRCVDATA(1) Xor pubRCVDATA(3) Xor pubRCVDATA(5) Xor pubRCVDATA(7) Xor pubRCVDATA(9)
        
            If pubRCVDATA(11) <> ASUML Or pubRCVDATA(12) <> ASUMH Then
            dummy = MsgBox("通信エラーを検出しました", vbExclamation)
            GoTo L_TIMEREND
            End If
        
        '  ***** 情報を表示する *************************
        
   
        
            pubTRANSTAGPOS = TRANSTAGPOS
            pubUnitNo = pubUNITIDREALTIME
            
            If Val(pubRealSTARTPOSITION(pubUNITIDREALTIME)) = PSTARTPOSITION And _
                                                F_RealNowOrDATA(pubUNITIDREALTIME) = vbYes Then
                pubNOWDATE$ = Now
            Else
                pubNOWDATE$ = DateAdd("n", TRANSTIME, pubREALLASTACCESSDATE(pubUNITIDREALTIME))
                Screen.MousePointer = vbHourglass 'マウスに砂時計を表示
            
            End If
            pubREALLASTACCESSDATE(pubUNITIDREALTIME) = pubNOWDATE$ '　最後の時刻を再設定する
                        
            SET_LIST1                     'リアルタイムの表を作成する
            ABSENT.pubSETABSENTGRIDCELL   'リアルタイムで各カードを出退社、在室表示にセット
            ABSENT.pubREPORT              'レポートを作成する
            
            SaveSetting "JACKIN", "REALTIME", "pubRealSTARTPOSITION" + Str(pubUNITIDREALTIME), pubRealSTARTPOSITION(pubUNITIDREALTIME) '最後のアクセスﾃｰﾌﾞﾙポインタを記録する
            SaveSetting "JACKIN", "REALTIME", "pubREALLASTACCESSDATE" + Str(pubUNITIDREALTIME), pubREALLASTACCESSDATE(pubUNITIDREALTIME) '最後のアクセス時刻を記録する
              
              
        End If ' pubRCVCMD=103
        
        Else
        
            F_RealNowOrDATA(pubUNITIDREALTIME) = vbYes '次の時刻をNOWにする
            Screen.MousePointer = vbDefault 'マウスを通常表示

   End If  'PSTARTPOSITION <> Val(pubRealSTARTPOSITION(pubUNITIDREALTIME))の　ENDIF
 
 Else
                    F_RealNowOrDATA(pubUNITIDREALTIME) = 0 '次の時刻をデータベースにする
 End If 'pubRCVCMD = 117
    
REALTIMER1LABEL:
    
          If PSTARTPOSITION = Val(pubRealSTARTPOSITION(pubUNITIDREALTIME)) Then '2002.3.4
  
            pubUNITIDREALTIME = (pubUNITIDREALTIME + 1) Mod (16 + 1)
          End If
            
'---------------------------
    If F_REALTERMINATE = 1 Then
    
        REALTIME.Visible = True
        
    Else
    
      ' tmrREALTIME.Enabled = False    '2001.12.16
        REALTIME.Visible = False
        REALPICTURE.Visible = False
    End If
L_TIMEREND:

End Sub


'*************************************************************
'*
'*      ユニットから新たなアクセス情報を得たとき
'*  ACTION:情報の表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub SET_LIST1()

' If REALTIME.Visible = True Then   2002.1.27

List1.Clear
List2.Clear
REALPICTURE.Visible = False

LISTERR.Caption = ""
LISTERR.Enabled = False
 

'------ 表のTRANSTAGPOS に値がセットされているかチェック ----

       If TRANSTAGVALUE <> Val(DTgrdCARD(8, TRANSTAGPOS)) And TRANSTAGPOS <> 0 Then

        
            For IY = 1 To pubCARDMaxY '一致する値を表から探し出す。
                If TRANSTAGVALUE = Val(DTgrdCARD(8, IY)) Then
                TRANSTAGPOS = IY
                GoTo L_SET_LIST1ERR
                End If
            Next IY
            
L_SET_LIST1ERR:
            
            '---- 設定番号 -----------
            LISTERR.Caption = "警告：カード登録ファイルの設定番号とユニットの設定が一致していません"
            LISTERR.Enabled = True
       End If

'-------------------------
MSG$ = "時刻" + vbht + ":" + Format(pubNOWDATE$, "yyyy/mm/dd/ hh:nn.ss")
List1.AddItem MSG$
'-------------------------
MSG$ = "  No." + vbht + Str(PSTARTPOSITION)
List1.AddItem MSG$
'-------------------------
MSG$ = "ユニット" + vbht + ":" + pubUNITIDNAME$(pubUNITIDREALTIME)
List1.AddItem MSG$
'-------------------------
        
usrMSGTRANSACTIONTYPE
        
MSG$ = "状況" + vbht + ":" + TYPEMSG$
List1.AddItem MSG$

MSG$ = "－－－－－－－－－－－－－－－－"
List1.AddItem MSG$

'---- 設定番号 -----------
MSG$ = "設定番号" + vbht + ":" + Str(TRANSTAGPOS)
List1.AddItem MSG$
'---- 設定番号 -----------
MSG$ = "固有番号" + vbht + ":" + Str(TRANSTAGVALUE)
List1.AddItem MSG$
'---- 設定番号 -----------
MSG$ = ""
List1.AddItem MSG$
'----------

For X = 1 To 7     '項目名を表示
     
MSG$ = DTgrdCARD(X, 0) + vbht + ":"
    
    If TRANSTAGPOS <> 0 Then
        If TRANSTAGVALUE = Val(DTgrdCARD(8, TRANSTAGPOS)) Then
            MSG$ = MSG$ + DTgrdCARD(X, TRANSTAGPOS)
        
        Else 'TRANSTAGPOSの場所にTRANSTAGVALUEが違う値がある場合
        
        End If
    End If

List2.AddItem MSG$
Next

        SETREALGRID '表を設定


'----- 写真を表示 --------------
 If pubDEBUG <> vbYes Then
    On Error GoTo SETLIST1END   '写真がない場合はパス
 Else
     On Error GoTo 0
 End If
 
    dum$ = Right$(DTgrdCARD(10, TRANSTAGPOS), 4)
    If dum$ = ".JPG" Or dum$ = ".jpg" Then
         
         
      PICTUREFILE = DTgrdCARD(10, TRANSTAGPOS)
        If Dir(PICTUREFILE) = "" Then GoTo SETLIST1END ' ﾌｧｲﾙが無い場合はパスする
            
        
        REALPICTURE.imgREALPICT.Stretch = False
        REALPICTURE.imgREALPICT.Picture = LoadPicture(PICTUREFILE)
        REALPICTURE.imgREALPICT.Stretch = True
        
        magnify = Val(Left$(cmbREALTIME.Text, 3)) / 100
        
        REALPICTURE.imgREALPICT.Width = REALPICTURE.imgREALPICT.Width * magnify
        REALPICTURE.imgREALPICT.Height = REALPICTURE.imgREALPICT.Height * magnify
        
        
        REALPICTURE.Top = 100
        REALPICTURE.Left = 100
        REALPICTURE.Width = REALPICTURE.imgREALPICT.Width + 100
        REALPICTURE.Height = REALPICTURE.imgREALPICT.Height + 100
        
         
        
        
       
        F_REALPICTURE = 1
        
        If Check1.Value = 0 And REALTIME.Visible = True Then
               '--- REALTIME WINDOWが隠れたとき横にずらす -----
        
        If REALPICTURE.Left + REALPICTURE.Width > REALTIME.Left Then
           REALTIME.Left = REALPICTURE.Left + REALPICTURE.Width
           
           If REALTIME.Left > Screen.Width * 0.75 Then 'screen の0.75倍以上のとき
            REALTIME.Left = Screen.Width * 0.75 '写真が大きすぎるときは小さくする
           End If
           
        End If

         REALPICTURE.Visible = True
        Else
         REALPICTURE.Visible = False
        End If
    Else
        REALPICTURE.Visible = False
    End If
SETLIST1END:


'End If ' REALTIME visible の Endif 2002.1.27

End Sub

'*************************************************************
'*
'*      ユニットから新たなアクセス情報を得たとき
'*  ACTION:情報の表への追加
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub SETREALGRID()

grdReal.Rows = grdReal.Rows + 1

grdReal.Row = grdReal.Rows - 1

grdReal.TextMatrix(grdReal.Rows - 1, 0) = (grdReal.Rows - 1)

grdReal.TextMatrix(grdReal.Rows - 1, 1) = Format(pubNOWDATE$, "yyyy/mm/dd/ hh:nn.ss")


'--------- エラー時 色の設定を行なう --------
    grdReal.Row = grdReal.Rows - 1  '行のフォーカスを設定
If TYPEMSGCOLOR = 1 Then
    For i = 1 To grdReal.Cols - 1
        grdReal.Col = i
        grdReal.CellForeColor = TYPEMSGCOLOR          '色を設定
    Next

'-------- 現在の表の行を非選択状態に設定 ------
    grdReal.Row = 0
    grdReal.RowSel = 0

    grdReal.Col = 0
    grdReal.ColSel = 0


Else
    For i = 1 To grdReal.Cols - 1
        grdReal.Col = i
        grdReal.CellForeColor = TYPEMSGCOLOR    '色を設定
    Next

'-------- 現在の表の行を選択状態に設定 ------
    grdReal.Row = grdReal.Rows - 1
    grdReal.RowSel = grdReal.Rows - 1

    grdReal.Col = 0
    grdReal.ColSel = grdReal.Cols - 1


End If

grdReal.TextMatrix(grdReal.Rows - 1, 2) = pubUNITIDNAME$(pubUNITIDREALTIME)
grdReal.TextMatrix(grdReal.Rows - 1, 3) = TYPEMSG$
grdReal.TextMatrix(grdReal.Rows - 1, 11) = TRANSTAGVALUE
grdReal.TextMatrix(grdReal.Rows - 1, 12) = TRANSTAGPOS

For X = 1 To 7     '項目名を表示
     
        If TRANSTAGPOS <> 0 Then
        If TRANSTAGVALUE = Val(DTgrdCARD(8, TRANSTAGPOS)) Then
            grdReal.TextMatrix(grdReal.Rows - 1, X + 3) = DTgrdCARD(X, TRANSTAGPOS)
            grdReal.LeftCol = 1
        End If
    End If

Next

        If grdReal.RowIsVisible(grdReal.Rows - 1) = False Then
               grdReal.TopRow = grdReal.Rows - 1 '最新の行を表示範囲に入れる
        End If


'------- リアルタイムアクセスレポートを作成する -----
    
If SOPTION.Check2.Value = 1 Then 'レポートを作成するがチェックされている場合
    dum$ = SOPTION.Text4.Text + "\" + "R" + Format(pubNOWDATE$, "yyyymm") + ".CSV"
    
    
    '---- ファイルが他で使用されているときエラー表示 ----
    
    On Error GoTo L_SETREALGRIDERROR
    
    
    '--- ファイルが存在していないとき 項目を書き込む -----
    
    If Dir(dum$) = "" Then
        Open dum$ For Append As #1
        For X = 1 To 12
        Print #1, Chr$(&H22) + grdReal.TextMatrix(0, X) + Chr$(&H22);
            If X <> 12 Then
                Print #1, ",";
            End If
        Next
        Print #1, ""
        Close #1
    End If
    
    Open dum$ For Append As #1
    For X = 1 To 12
    Print #1, Chr$(&H22) + grdReal.TextMatrix(grdReal.Rows - 1, X) + Chr$(&H22);
            If X <> 12 Then
                Print #1, ",";
            End If
    Next
    Print #1, ""
    Close #1
End If
    
    GoTo L_SETREALGRIDEND
    
L_SETREALGRIDERROR:
    
    pubResponse = MsgBox("アクセスレポートファイルが書き込めないか他で使用されています。使える状態にしてください", vbExclamation)
    Resume

L_SETREALGRIDEND:
    
End Sub
