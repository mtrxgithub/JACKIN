VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFlxGrd.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form SETVALIDDATE 
   Caption         =   "有効期限設定"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6345
   Icon            =   "SETVALIDDATE.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7215
   ScaleWidth      =   6345
   StartUpPosition =   2  '画面の中央
   Begin VB.CommandButton CmdSET 
      Caption         =   "設定"
      Height          =   735
      Left            =   240
      Picture         =   "SETVALIDDATE.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   28
      Top             =   6360
      Width           =   1215
   End
   Begin VB.CommandButton CmdDELETE 
      Caption         =   "削除"
      Height          =   735
      Left            =   1680
      Picture         =   "SETVALIDDATE.frx":074C
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   27
      Top             =   6360
      Width           =   1215
   End
   Begin VB.CommandButton CmdCANCEL 
      Caption         =   "キャンセル"
      Height          =   735
      Left            =   3120
      Picture         =   "SETVALIDDATE.frx":0B8E
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   26
      Top             =   6360
      Width           =   1335
   End
   Begin MSFlexGridLib.MSFlexGrid grdVALIDDATE 
      Height          =   2600
      Left            =   1080
      TabIndex        =   25
      Top             =   120
      Width           =   3900
      _ExtentX        =   6879
      _ExtentY        =   4577
      _Version        =   393216
      Rows            =   11
      Cols            =   3
      FillStyle       =   1
   End
   Begin VB.TextBox TEMinute 
      Height          =   270
      IMEMode         =   8  '半角英数
      Left            =   5880
      MaxLength       =   2
      TabIndex        =   24
      Text            =   "00"
      Top             =   3480
      Width           =   255
   End
   Begin VB.TextBox TEHour 
      Height          =   270
      IMEMode         =   8  '半角英数
      Left            =   5280
      MaxLength       =   2
      TabIndex        =   23
      Text            =   "19"
      Top             =   3480
      Width           =   255
   End
   Begin VB.TextBox TEDay 
      Height          =   270
      IMEMode         =   8  '半角英数
      Left            =   4680
      MaxLength       =   2
      TabIndex        =   22
      Text            =   "01"
      Top             =   3480
      Width           =   255
   End
   Begin VB.TextBox TEMonth 
      Height          =   270
      IMEMode         =   8  '半角英数
      Left            =   4200
      MaxLength       =   2
      TabIndex        =   21
      Text            =   "05"
      Top             =   3480
      Width           =   255
   End
   Begin VB.TextBox TEYear 
      Height          =   270
      IMEMode         =   8  '半角英数
      Left            =   3480
      MaxLength       =   4
      TabIndex        =   20
      Text            =   "2002"
      Top             =   3480
      Width           =   495
   End
   Begin VB.TextBox TSMinute 
      Height          =   270
      IMEMode         =   8  '半角英数
      Left            =   2640
      MaxLength       =   2
      TabIndex        =   19
      Text            =   "00"
      Top             =   3480
      Width           =   255
   End
   Begin VB.TextBox TSHour 
      Height          =   270
      IMEMode         =   8  '半角英数
      Left            =   2040
      MaxLength       =   2
      TabIndex        =   18
      Text            =   "09"
      Top             =   3480
      Width           =   255
   End
   Begin VB.TextBox TSDay 
      Height          =   270
      IMEMode         =   8  '半角英数
      Left            =   1440
      MaxLength       =   2
      TabIndex        =   17
      Text            =   "01"
      Top             =   3480
      Width           =   255
   End
   Begin VB.TextBox TSYear 
      Height          =   270
      IMEMode         =   8  '半角英数
      Left            =   240
      MaxLength       =   4
      TabIndex        =   16
      Text            =   "2002"
      Top             =   3480
      Width           =   495
   End
   Begin VB.TextBox TSMonth 
      Height          =   270
      IMEMode         =   8  '半角英数
      Left            =   960
      MaxLength       =   2
      TabIndex        =   15
      Text            =   "05"
      Top             =   3480
      Width           =   255
   End
   Begin VB.CommandButton CMD_RET 
      Caption         =   "戻る"
      Height          =   732
      Left            =   4800
      Picture         =   "SETVALIDDATE.frx":0FD0
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   14
      Top             =   6360
      Width           =   1215
   End
   Begin MSComCtl2.MonthView MonthView2 
      Height          =   2220
      Left            =   3600
      TabIndex        =   1
      Top             =   3960
      Width           =   2385
      _ExtentX        =   4207
      _ExtentY        =   3916
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   66584577
      TitleBackColor  =   255
      CurrentDate     =   37408
      MaxDate         =   73050
      MinDate         =   37408
   End
   Begin MSComCtl2.MonthView MonthView1 
      Height          =   2220
      Left            =   360
      TabIndex        =   0
      Top             =   3960
      Width           =   2385
      _ExtentX        =   4207
      _ExtentY        =   3916
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      MultiSelect     =   -1  'True
      StartOfWeek     =   66584577
      TitleBackColor  =   255
      CurrentDate     =   37408
      MaxDate         =   73050
      MinDate         =   37408
   End
   Begin VB.Line Line1 
      X1              =   3240
      X2              =   3240
      Y1              =   2880
      Y2              =   6240
   End
   Begin VB.Label Label2 
      Caption         =   "終了期日"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   14.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   4200
      TabIndex        =   13
      Top             =   2880
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "開始期日"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   14.25
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   960
      TabIndex        =   12
      Top             =   2880
      Width           =   1575
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      Caption         =   "時"
      Height          =   255
      Index           =   9
      Left            =   5520
      TabIndex        =   11
      Top             =   3600
      Width           =   255
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      Caption         =   "分"
      Height          =   255
      Index           =   8
      Left            =   6120
      TabIndex        =   10
      Top             =   3600
      Width           =   255
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      Caption         =   "日"
      Height          =   255
      Index           =   7
      Left            =   4920
      TabIndex        =   9
      Top             =   3600
      Width           =   255
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      Caption         =   "月"
      Height          =   255
      Index           =   6
      Left            =   4440
      TabIndex        =   8
      Top             =   3600
      Width           =   255
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      Caption         =   "年"
      Height          =   255
      Index           =   5
      Left            =   3960
      TabIndex        =   7
      Top             =   3600
      Width           =   255
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      Caption         =   "時"
      Height          =   255
      Index           =   4
      Left            =   2280
      TabIndex        =   6
      Top             =   3600
      Width           =   255
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      Caption         =   "分"
      Height          =   255
      Index           =   3
      Left            =   2880
      TabIndex        =   5
      Top             =   3600
      Width           =   255
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      Caption         =   "日"
      Height          =   255
      Index           =   2
      Left            =   1680
      TabIndex        =   4
      Top             =   3600
      Width           =   255
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      Caption         =   "月"
      Height          =   255
      Index           =   1
      Left            =   1200
      TabIndex        =   3
      Top             =   3600
      Width           =   255
   End
   Begin VB.Label Label1 
      Alignment       =   2  '中央揃え
      Caption         =   "年"
      Height          =   255
      Index           =   0
      Left            =   720
      TabIndex        =   2
      Top             =   3600
      Width           =   255
   End
End
Attribute VB_Name = "SETVALIDDATE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CMD_RET_Click()

MAIN.tmrVALIDDATE.Enabled = False
    pubVALIDDATEtoday = "" '設定日付をクリア
    pubVALIDDATEminute = "" '設定分をクリア

F_EDITCARDFILE = 1 'カードを編集したことにする

'On Error GoTo CMD_RETERR
grdVALIDDATE.Col = 1 ' ソートを開始時刻で行う
grdVALIDDATE.Sort = 5 '表を文字列上り順でソート

DoEvents

VALIDDATETEXT = ""
For Y = 1 To 10
                    '空白でない行をVALIDDATETEXTに追加していく
 If grdVALIDDATE.TextMatrix(Y, 1) <> "" And grdVALIDDATE.TextMatrix(Y, 2) <> "" Then
    VALIDDATETEXT = VALIDDATETEXT + " " + Format(grdVALIDDATE.TextMatrix(Y, 1), "yyyy/mm/dd hh:nn") _
                + "-" + Format(grdVALIDDATE.TextMatrix(Y, 2), "yyyy/mm/dd hh:nn") + " "
 End If
Next Y

'--------- 設定期間が複数の場合はそれに合わせて高さを調整する

MAIN.grdCard.WordWrap = True
TEMP = Len(VALIDDATETEXT) \ 35
If TEMP <> 0 And TEMP <= 10 Then
 MAIN.grdCard.RowHeight(pubVALIDDATEmouserow) = (200 * TEMP) + 25
End If

MAIN.grdCard.ColWidth(pubVALIDDATEmousecol) = 3210

'------------ 設定する行の背景色を白に戻す---------------

    MAIN.grdCard.Col = pubVALIDDATEmousecol
    MAIN.grdCard.Row = pubVALIDDATEmouserow
    MAIN.grdCard.CellBackColor = vbWhite
   
    For Y = 12 To 27
      MAIN.grdCard.Col = Y
      MAIN.grdCard.CellBackColor = vbWhite
    Next Y

'------ 空白行の場合は背景色を白に戻し、ユニットにアクセス禁止を設定-------
If MAIN.grdCard.TextMatrix(pubVALIDDATEmouserow, pubVALIDDATEmousecol) <> "" And VALIDDATETEXT = "" Then
    
  For NumVALIDUNITID = 1 To 16
  
  
   
  
               pubVALIDTIMEY = pubVALIDDATEmouserow  '番号を設定
           If pubUNITREVISION$(NumVALIDUNITID) <> "" And _
               MAIN.grdCard.TextMatrix(pubVALIDTIMEY, 11 + NumVALIDUNITID) = "○" Then 'ユニットがある場合
                
                pubVALIDTIMEsuspend = vbYes '無効設定する
                pubVALIDUNITID = NumVALIDUNITID
                pubADDATAG  'タグ無効を設定する
        
                  MAIN.grdCard.Col = 11 + NumVALIDUNITID
                  MAIN.grdCard.Row = pubVALIDTIMEY
                If pubRCVDATA(0) <> CCMD_OK Then    '受信コマンドがCMD_OKでないとき
                  MAIN.grdCard.CellBackColor = vbMagenta   '正常でないため項目を赤表示
                  pubVALIDTIMEColor = vbMagenta       'エラーを設定
                 
                Else '受信コマンドがOKの時
                  MAIN.grdCard.CellBackColor = vbWhite   '正常項目を白表示
                End If
            End If
  Next NumVALIDUNITID

End If
'--------------------------
MAIN.grdCard.TextMatrix(pubVALIDDATEmouserow, pubVALIDDATEmousecol) = VALIDDATETEXT
DTgrdCARD(pubVALIDDATEmousecol, pubVALIDDATEmouserow) = VALIDDATETEXT




SETVALIDDATE.Visible = False
GoTo CMD_RETEND

CMD_RETERR:
    dummy = MsgBox("設定する内容にエラーがあります", vbExclamation + vbOKOnly)

CMD_RETEND:

  pubFILEBACKUP   ' ｶｰﾄﾞ登録ﾌｧｲﾙをセーブする
MAIN.tmrVALIDDATE.Enabled = True

End Sub



Private Sub cmdCANCEL_Click()

SETVALIDDATE.Visible = False

End Sub

Private Sub CmdDelete_Click()

grdVALIDDATE.TextMatrix(pubVALIDDATEY, 1) = ""
grdVALIDDATE.TextMatrix(pubVALIDDATEY, 2) = ""


End Sub

Private Sub CmdSET_Click()



On Error GoTo L_SETERROR

'-------- テキストボックスとmonthviewの日付が食い違っていないかチェックする------

If Format(MonthView1.Value, "yyyy/mm/dd") <> Format(TSYear.Text + "/" + TSMonth.Text + "/" + TSDay.Text, "yyyy/mm/dd") Or _
   Format(MonthView2.Value, "yyyy/mm/dd") <> Format(TEYear.Text + "/" + TEMonth.Text + "/" + TEDay.Text, "yyyy/mm/dd") _
   Then
  
  dummy = MsgBox("テキストボックスの日付とカレンダーの日付が食い違っています。" + Chr$(13) + _
          "テキストボックスをカレンダーの日付に合わせます｡ " + Chr$(13) + _
          "設定はキャンセルされます", vbOKOnly + vbExclamation)
          
    TSYear.Text = Format(pubVALIDDATEstart, "yyyy")
    TEYear.Text = Format(pubVALIDDATEend, "yyyy")

    TSMonth.Text = Format(pubVALIDDATEstart, "mm")
    TEMonth.Text = Format(pubVALIDDATEend, "mm")

    TSDay.Text = Format(pubVALIDDATEstart, "dd")
    TEDay.Text = Format(pubVALIDDATEend, "dd")
    GoTo L_SETEND
End If

If Format(pubVALIDDATEstart, "yyyy/mm/dd hh:nn") > Format(pubVALIDDATEend, "yyyy/mm/dd hh:nn") Then
    dummy = MsgBox("開始期日より終了期日のほうが先になっています", vbExclamation + vbOKOnly)
    GoTo L_SETEND
End If

grdVALIDDATE.TextMatrix(pubVALIDDATEY, 1) = Format(pubVALIDDATEstart, "yyyy/mm/dd hh:nn")
grdVALIDDATE.TextMatrix(pubVALIDDATEY, 2) = Format(pubVALIDDATEend, "yyyy/mm/dd hh:nn")

If pubVALIDDATEY <> 10 Then
    '---バックカラーを白に戻す-----
    grdVALIDDATE.Row = pubVALIDDATEY
    grdVALIDDATE.Col = 1
    grdVALIDDATE.CellBackColor = vbWhite
    grdVALIDDATE.Col = 2
    grdVALIDDATE.CellBackColor = vbWhite

    pubVALIDDATEY = pubVALIDDATEY + 1
    
    '---バックカラーを緑に戻す-----
    grdVALIDDATE.Row = pubVALIDDATEY
    grdVALIDDATE.Col = 1
    grdVALIDDATE.CellBackColor = vbGreen
    grdVALIDDATE.Col = 2
    grdVALIDDATE.CellBackColor = vbGreen

End If
GoTo L_SETEND

L_SETERROR:
    dummy = MsgBox("設定内容にエラーがあります", vbExclamation + vbOKOnly)
L_SETEND:

End Sub

Public Sub FORMVALIDDATESET()
'------------番号を設定------------
 grdVALIDDATE.Clear '表をクリア
 grdVALIDDATE.TextMatrix(0, 0) = "番号"

For Y = 1 To 10
 grdVALIDDATE.TextMatrix(Y, 0) = Y
Next

 grdVALIDDATE.TextMatrix(0, 1) = "    開始期日"
 grdVALIDDATE.TextMatrix(0, 2) = "    終了期日"

  grdVALIDDATE.ColWidth(0) = 400 '番号
  grdVALIDDATE.ColWidth(1) = 1700 '開始期日
  grdVALIDDATE.ColWidth(2) = 1700 '終了期日

'-------------MonthViewの最低期日を設定----------------

'MonthView1.MinDate = Now     最低期日を削除　2002.9.14
'MonthView2.MinDate = Now　　 最低期日を削除　2002.9.14

'---------- 有効期日を読み込む　---(YYYY/MM/DD HH:NN-YYYY/MM/DD HH:NN__) 35文字
  On Error GoTo Form_LoadEND
  TXTVALIDDATE = DTgrdCARD(pubVALIDDATEmousecol, pubVALIDDATEmouserow)
  pubMAXNUM_TXTVALIDDATE = Len(TXTVALIDDATE) \ 35 ' 設定している項目数を読み込む
  If pubMAXNUM_TXTVALIDDATE > 10 Or pubMAXNUM_TXTVALIDDATE = 0 Then GoTo Form_LoadEND '異常な場合は終了

  For i = 0 To pubMAXNUM_TXTVALIDDATE - 1
  
    grdVALIDDATE.TextMatrix(i + 1, 1) = Mid$(TXTVALIDDATE, 2 + (35 * i), 16)
    grdVALIDDATE.TextMatrix(i + 1, 2) = Mid$(TXTVALIDDATE, 2 + (35 * i) + 17, 16)
  
  Next i
Form_LoadEND:
'-------------デフォルトの期日、時刻を設定----------------
If grdVALIDDATE.TextMatrix(1, 1) <> "" Then
    defaultstart = grdVALIDDATE.TextMatrix(1, 1)
Else
    defaultstart = CDate(Format(DateAdd("d", 1, Now), "yyyy/mm/dd"))
End If
'------------------
If grdVALIDDATE.TextMatrix(1, 2) <> "" Then
    defaultend = grdVALIDDATE.TextMatrix(1, 2)
Else
    defaultend = CDate(Format(DateAdd("d", 1, Now), "yyyy/mm/dd"))
End If

'---------------------

TSYear.Text = Format(defaultstart, "yyyy")
TEYear.Text = Format(defaultend, "yyyy")

TSMonth.Text = Format(defaultstart, "mm")
TEMonth.Text = Format(defaultend, "mm")

TSDay.Text = Format(defaultstart, "dd")
TEDay.Text = Format(defaultend, "dd")

pubVALIDDATEFLAG = vbNo 'チェックをはずす
TSHour.Text = GetSetting("JACKIN", "VALIDDATE", "StartHour", "08")
TEHour.Text = GetSetting("JACKIN", "VALIDDATE", "EndHour", "20")
TSMinute.Text = GetSetting("JACKIN", "VALIDDATE", "StartMinute", "00")
TEMinute.Text = GetSetting("JACKIN", "VALIDDATE", "EndMinute", "00")
pubVALIDDATEFLAG = 0 'チェックをする

pubVALIDDATEstart = CDate(Format(defaultstart, "yyyy/mm/dd")) + CDate(TSHour.Text + ":" + TSMinute.Text + ":00")
pubVALIDDATEend = CDate(Format(defaultend, "yyyy/mm/dd")) + CDate(TEHour.Text + ":" + TEMinute.Text + ":00")



MonthView1.Value = defaultstart
MonthView2.Value = defaultend


'---------------------------------------------------------
'If pubMAXNUM_TXTVALIDDATE = 0 Then
 pubVALIDDATEY = 1
'Else
' pubVALIDDATEY = pubMAXNUM_TXTVALIDDATE
'End If

grdVALIDDATE.Row = pubVALIDDATEY
For X = 1 To 2
grdVALIDDATE.Col = X
grdVALIDDATE.CellBackColor = vbGreen
Next

End Sub

Private Sub Form_Activate()

CmdSET.SetFocus     '設定ボタンにフォーカスを合わせる


End Sub

Private Sub Form_Load()

'-----------ALIGNMENTを中央に設定--------------------

For Y = 0 To 11
 For X = 0 To 2
  grdVALIDDATE.CellAlignment = flexAlignRightTop
 Next X
Next Y

    pubVALIDDATEY = 0       ' 最初の選択された部分は０にする


    End Sub

Private Sub grdVALIDDATE_Click()
    
If grdVALIDDATE.MouseRow <> 0 Then

  If pubVALIDDATEY <> 0 Then

    '---バックカラーを白に戻す-----
    grdVALIDDATE.Row = pubVALIDDATEY
    grdVALIDDATE.Col = 1
    grdVALIDDATE.CellBackColor = vbWhite
    grdVALIDDATE.Col = 2
    grdVALIDDATE.CellBackColor = vbWhite


    pubVALIDDATEY = grdVALIDDATE.MouseRow 'マウスのポインタを設定する
    If pubVALIDDATEY = 0 Then
        pubVALIDDATEY = 1
    End If

   '---バックカラーを緑にする-----
    grdVALIDDATE.Row = pubVALIDDATEY
    grdVALIDDATE.Col = 1
    grdVALIDDATE.CellBackColor = vbGreen
    grdVALIDDATE.Col = 2
    grdVALIDDATE.CellBackColor = vbGreen

    On Error GoTo grdVALIDDATE_ClickEND
    
    If grdVALIDDATE.TextMatrix(pubVALIDDATEY, 0) <> "" And _
    grdVALIDDATE.TextMatrix(pubVALIDDATEY, 1) <> "" Then
    
     pubVALIDDATEstart = CDate(grdVALIDDATE.TextMatrix(pubVALIDDATEY, 1) + ":00")
     pubVALIDDATEend = CDate(grdVALIDDATE.TextMatrix(pubVALIDDATEY, 2) + ":00")
     SETTEXTBOX
    
    End If
  Else      'pubVALIDDATEYのELSE
    pubVALIDDATEY = grdVALIDDATE.MouseRow 'マウスのポインタを設定する
  End If

End If

grdVALIDDATE_ClickEND:
End Sub
'------ pubVALIDDATEstart pubVALIDDATEendに従いテキストボックスとmonthviewセット
Public Sub SETTEXTBOX()
    On Error GoTo SETTEXTBOXERROR
     MonthView1.Value = pubVALIDDATEstart
     MonthView2.Value = pubVALIDDATEend

    pubVALIDDATEFLAG = vbNo

    TSYear.Text = Format(pubVALIDDATEstart, "yyyy")
    TSMonth.Text = Format(pubVALIDDATEstart, "mm")
    TSDay.Text = Format(pubVALIDDATEstart, "dd")
    TSHour.Text = Format(pubVALIDDATEstart, "hh")
    TSMinute.Text = Format(pubVALIDDATEstart, "nn")

    TEYear.Text = Format(pubVALIDDATEend, "yyyy")
    TEMonth.Text = Format(pubVALIDDATEend, "mm")
    TEDay.Text = Format(pubVALIDDATEend, "dd")
    TEHour.Text = Format(pubVALIDDATEend, "hh")
    TEMinute.Text = Format(pubVALIDDATEend, "nn")
    
    pubVALIDDATEFLAG = 0
    
    GoTo SETTEXTBOXEND

SETTEXTBOXERROR:
    dummy = MsgBox("フォーマットにエラーがあります", vbExclamation + vbOKOnly)
SETTEXTBOXEND:
End Sub

Private Sub MonthView1_DateClick(ByVal DateClicked As Date)
TSYear.Text = Format(MonthView1.Value, "yyyy")
TSMonth.Text = Format(MonthView1.Value, "mm")
TSDay.Text = Format(MonthView1.Value, "dd")

pubVALIDDATEstart = CDate(Format(MonthView1.Value, "yyyy/mm/dd ") + Format(TSHour.Text + ":" + TSMinute.Text + ":00", "hh:nn:00"))

STARTtoENDcheck

End Sub
'期日終了が期日開始より前の場合、期日終了を変更
Public Sub STARTtoENDcheck()
If Format(pubVALIDDATEend, "yyyymmdd") < Format(pubVALIDDATEstart, "yyyymmdd") Then
    pubVALIDDATEend = CDate(Format(MonthView1.Value, "yyyy/mm/dd ") + Format(TEHour.Text + ":" + TEMinute.Text + ":00", "hh:nn:00"))
    MonthView2.Value = MonthView1.Value
    TEYear.Text = Format(pubVALIDDATEend, "yyyy")
    TEMonth.Text = Format(pubVALIDDATEend, "mm")
    TEDay.Text = Format(pubVALIDDATEend, "dd")
End If

End Sub


Private Sub MonthView2_DateClick(ByVal DateClicked As Date)
TEYear.Text = Format(MonthView2.Value, "yyyy")
TEMonth.Text = Format(MonthView2.Value, "mm")
TEDay.Text = Format(MonthView2.Value, "dd")

pubVALIDDATEend = CDate(Format(MonthView2.Value, "yyyy/mm/dd ") + Format(TEHour.Text + ":" + TEMinute.Text + ":00", "hh:nn:00"))

ENDtoSTARTcheck

End Sub

'期日開始が期日終了より後の場合、期日開始を変更

Public Sub ENDtoSTARTcheck()
If Format(pubVALIDDATEstart, "yyyymmdd") > Format(pubVALIDDATEend, "yyyymmdd") Then
    pubVALIDDATEstart = CDate(Format(MonthView2.Value, "yyyy/mm/dd ") + Format(TSHour.Text + ":" + TSMinute.Text + ":00", "hh:nn:00"))
    MonthView1.Value = MonthView2.Value
    TSYear.Text = Format(pubVALIDDATEstart, "yyyy")
    TSMonth.Text = Format(pubVALIDDATEstart, "mm")
    TSDay.Text = Format(pubVALIDDATEstart, "dd")
End If

End Sub

Public Sub TEDATECHECK()
On Error GoTo TEDATECHECKEND
If pubVALIDDATEFLAG = vbNo Then GoTo TEDATECHECKEND

TEMP = Format(TEYear.Text + "/" + TEMonth.Text + "/" + TEDay.Text, "yyyy/mm/dd")
If TEMP > Format(Now, "yyyy/mm/dd") And TEMP < "2100/01/01" Then
pubVALIDDATEend = CDate(Format(TEMP + " " + TEHour.Text + ":" + TEMinute.Text + ":00", "yyyy/mm/dd hh:nn:00"))
MonthView2.Value = pubVALIDDATEend
ENDtoSTARTcheck

End If
TEDATECHECKEND:
End Sub


Private Sub TEDay_Change()
TEDATECHECK
End Sub

Private Sub TEMonth_Change()
TEDATECHECK
End Sub

Private Sub TEYear_Change()
TEDATECHECK
End Sub

'********************************************************************************
Private Sub TSDay_Change()
TSDATECHECK
End Sub


Private Sub TSMonth_Change()
TSDATECHECK
End Sub

Private Sub TSYear_Change()
TSDATECHECK
End Sub

Public Sub TSDATECHECK()
On Error GoTo TSDATECHECKEND
If pubVALIDDATEFLAG = vbNo Then GoTo TSDATECHECKEND

If Val(TSYear.Text) < 2002 Then GoTo TSDATECHECKEND
TEMP = Format(TSYear.Text + "/" + TSMonth.Text + "/" + TSDay.Text, "yyyy/mm/dd")
If TEMP > Format(Now, "yyyy/mm/dd") And TEMP < "2100/01/01" Then
pubVALIDDATEstart = CDate(Format(TEMP + " " + TSHour.Text + ":" + TSMinute.Text + ":00", "yyyy/mm/dd hh:nn:00"))
MonthView1.Value = pubVALIDDATEstart
STARTtoENDcheck

End If
TSDATECHECKEND:
End Sub
'-------------- 時間テキストボックスに対して---------

Private Sub TSHour_Change()
 SETSTARTTIME
End Sub
Private Sub TSminute_Change()
 SETSTARTTIME
End Sub
Private Sub TEHour_Change()
 SETENDTIME
End Sub
Private Sub TEminute_Change()
 SETENDTIME
End Sub

'---- スタート時刻の書式をチェック---------
Public Sub SETSTARTTIME()
On Error GoTo SETSTARTTIMEEND
If pubVALIDDATEFLAG = vbNo Then GoTo SETSTARTTIMEEND


If Val(TSHour.Text) >= 24 Then
    TSHour.Text = GetSetting("JACKIN", "VALIDDATE", "StartHour", "08")
End If

If Val(TSMinute.Text) >= 60 Then
    TSMinute.Text = GetSetting("JACKIN", "VALIDDATE", "StartMinute", "00")
End If

pubVALIDDATEstart = CDate(Format(pubVALIDDATEstart, "yyyy/mm/dd") + " " + Format(TSHour.Text + ":" + TSMinute.Text + ":00", "hh:nn:00"))

SaveSetting "JACKIN", "VALIDDATE", "StartHour", TSHour.Text '開始時刻をセーブ
SaveSetting "JACKIN", "VALIDDATE", "StartMinute", TSMinute.Text '開始時刻をセーブ

SETSTARTTIMEEND:
End Sub

'---- 終了時刻の書式をチェック---------
Public Sub SETENDTIME()
On Error GoTo SETENDTIMEEND
If pubVALIDDATEFLAG = vbNo Then GoTo SETENDTIMEEND

If Val(TEHour.Text) >= 24 Then
    TEHour.Text = GetSetting("JACKIN", "VALIDDATE", "EndHour", "20")
End If

If Val(TEMinute.Text) >= 60 Then
    TEMinute.Text = GetSetting("JACKIN", "VALIDDATE", "EndMinute", "00")
End If

pubVALIDDATEend = CDate(Format(pubVALIDDATEend, "yyyy/mm/dd") + " " + Format(TEHour.Text + ":" + TEMinute.Text + ":00", "hh:nn:00"))

SaveSetting "JACKIN", "VALIDDATE", "EndHour", TEHour.Text '終了時刻をセーブ
SaveSetting "JACKIN", "VALIDDATE", "EndMinute", TEMinute.Text '終了時刻をセーブ


SETENDTIMEEND:
End Sub

