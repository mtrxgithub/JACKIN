VERSION 5.00
Begin VB.Form SETABSENT 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "出退社表示変更"
   ClientHeight    =   2190
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4365
   Icon            =   "SETABSENT.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2190
   ScaleWidth      =   4365
   StartUpPosition =   2  '画面の中央
   Begin VB.ComboBox Combo1 
      Height          =   300
      Left            =   1560
      TabIndex        =   7
      Text            =   "Combo1"
      Top             =   360
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "戻る"
      Height          =   855
      Left            =   3000
      Picture         =   "SETABSENT.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   6
      Top             =   600
      Width           =   1095
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Left            =   1560
      TabIndex        =   5
      Text            =   "8:00"
      Top             =   1080
      Width           =   855
   End
   Begin VB.OptionButton Option3 
      BackColor       =   &H00FFFFFF&
      Caption         =   "未出社"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   1080
      Value           =   -1  'True
      Width           =   975
   End
   Begin VB.OptionButton Option2 
      BackColor       =   &H000000FF&
      Caption         =   "退社"
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   600
      Width           =   975
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H0000FF00&
      Caption         =   "出社"
      Height          =   375
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   975
   End
   Begin VB.Label Label3 
      Caption         =   "この表示変更では通行記録レポートファイルは変更されません"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   12
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   615
      Left            =   240
      TabIndex        =   8
      Top             =   1560
      Width           =   3615
   End
   Begin VB.Label Label2 
      Caption         =   "時刻"
      Height          =   255
      Left            =   1560
      TabIndex        =   4
      Top             =   840
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "ユニット"
      Height          =   255
      Left            =   1560
      TabIndex        =   3
      Top             =   120
      Width           =   855
   End
End
Attribute VB_Name = "SETABSENT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Command1_Click()

If Combo1.ListIndex = -1 Then GoTo L_SETABSENTEND 'COMBO BOXが選択されていないとき
ABSENT.ABSENTGRID.Text = Combo1.Text + " " + Text1.Text

If Option1.Value = True Then
 ABSENT.ABSENTGRID.CellBackColor = vbGreen
End If

If Option2.Value = True Then
 ABSENT.ABSENTGRID.CellBackColor = vbRed
End If

If Option3.Value = True Then
 ABSENT.ABSENTGRID.CellBackColor = vbWhite
End If

tempcolor = ABSENT.ABSENTGRID.CellBackColor
 If ABSENT.ABSENTGRID.Row >= 1 Then
  ABSENT.ABSENTGRID.Row = ABSENT.ABSENTGRID.Row - 1
 Else
  ABSENT.ABSENTGRID.Row = 0
 End If
 
 ABSENT.ABSENTGRID.CellBackColor = tempcolor

'------------ 時刻をチェック -----
On Error GoTo L_TEXTABNORMAL


temptime = Format(Text1.Text, "hh:nn")
Text1.Text = temptime
If pubABSENTDATE$(pubTRANSTAGPOS) = "" Then '時刻が設定されていないとき
  pubABSENTDATE$(pubTRANSTAGPOS) = Now 'とりあえず現在時刻を設定
End If

pubABSENTDATE$(pubTRANSTAGPOS) = Left$(pubABSENTDATE$(pubTRANSTAGPOS), Len(pubABSENTDATE$(pubTRANSTAGPOS)) - 5) + temptime

If Option3.Value = True Then '未出社がチェックされているとき
        pubABSENTUNIT(pubTRANSTAGPOS) = 0
Else
    For i = 1 To 16
     If Combo1.ListIndex + 1 = pubROOMGRIDCOLCHANGE(i) Then
        pubABSENTUNIT(pubTRANSTAGPOS) = i
     End If
    Next
End If

GoTo L_textchangeend


L_TEXTABNORMAL:
    a = MsgBox("時刻の設定が異常です", vbExclamation)
    Text1.SelStart = 0
L_textchangeend:

        pubTRANSTAGPOS = pubTRANSTAGPOS
        pubNOWDATE$ = Format(Now, "yyyy/mm/dd ") + temptime '(アクセス時刻）
        pubUnitNo = pubABSENTUNIT(pubTRANSTAGPOS)
        F_temporaly_pubSETABSENTGRIDCELL = vbYes    '時刻記憶を一時キャンセルする。
        If pubUnitNo > 0 Then
            ABSENT.pubSETABSENTGRIDCELL  'CELLを設定する
        End If
'    On Error GoTo 0
'------------- 在室表示を変更
'If ABSENT.ABSENTGRID.Row >= 1 Then
'TAGPOSITION = (ABSENT.ABSENTGRID.Row - 1) / 2 * Val(SOPTION.Text_ABSENTGRID_COLS.Text) + ABSENT.ABSENTGRID.Col + 1
 '--- 在室表示の現在の表示を消す ----
' ROOM.ROOMGRID.Row = TAGPOSITION
' For i = 1 To ROOM.ROOMGRID.Cols - 1
'   ROOM.ROOMGRID.Col = i
'   If pubROOMGRIDCOLCHANGE(i) = pubABSENTUNIT(pubTRANSTAGPOS) Then
'     ROOM.ROOMGRID.Text = temptime
'     ROOM.ROOMGRID.CellBackColor = vbGreen
'   Else
'     ROOM.ROOMGRID.Text = ""
'     ROOM.ROOMGRID.CellBackColor = vbWhite
'   End If
' Next i
'End If
 
L_SETABSENTEND:
 
Unload Me
End Sub




