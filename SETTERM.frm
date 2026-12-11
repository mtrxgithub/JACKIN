VERSION 5.00
Begin VB.Form SETTERM 
   BorderStyle     =   3  '固定ﾀﾞｲｱﾛｸﾞ
   Caption         =   "項目名の設定"
   ClientHeight    =   5295
   ClientLeft      =   1830
   ClientTop       =   2040
   ClientWidth     =   2970
   Icon            =   "SETTERM.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'Z ｵｰﾀﾞｰ
   ScaleHeight     =   5295
   ScaleWidth      =   2970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '画面の中央
   Begin VB.CommandButton CMD_RET 
      Caption         =   "戻る"
      Height          =   732
      Left            =   840
      Picture         =   "SETTERM.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   18
      Top             =   4440
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Index           =   8
      Left            =   840
      TabIndex        =   17
      Text            =   "Text1"
      Top             =   3960
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Index           =   7
      Left            =   840
      TabIndex        =   15
      Text            =   "Text1"
      Top             =   3480
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Index           =   6
      Left            =   840
      TabIndex        =   13
      Text            =   "Text1"
      Top             =   3000
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Index           =   5
      Left            =   840
      TabIndex        =   11
      Text            =   "Text1"
      Top             =   2520
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Index           =   4
      Left            =   840
      TabIndex        =   9
      Text            =   "Text1"
      Top             =   2040
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Index           =   3
      Left            =   840
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   1560
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Index           =   2
      Left            =   840
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   1080
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Index           =   1
      Left            =   840
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   600
      Width           =   1695
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Index           =   0
      Left            =   840
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   120
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "項目9"
      Height          =   255
      Index           =   8
      Left            =   120
      TabIndex        =   16
      Top             =   4080
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "項目8"
      Height          =   255
      Index           =   7
      Left            =   120
      TabIndex        =   14
      Top             =   3600
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "項目7"
      Height          =   255
      Index           =   6
      Left            =   120
      TabIndex        =   12
      Top             =   3120
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "項目6"
      Height          =   255
      Index           =   5
      Left            =   120
      TabIndex        =   10
      Top             =   2640
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "項目5"
      Height          =   255
      Index           =   4
      Left            =   120
      TabIndex        =   8
      Top             =   2160
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "項目4"
      Height          =   255
      Index           =   3
      Left            =   120
      TabIndex        =   6
      Top             =   1680
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "項目3"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   4
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "項目2"
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "項目１"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "SETTERM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


'*************************************************************
'*
'*      戻るボタンを押したとき
'*  ACTION:データーをメインウインドウに設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Private Sub CMD_RET_Click()
    'AZUMA 修正 START (VER624)
    'For X = 1 To 10
    For X = 1 To 9
    'AZUMA 修正 END (VER624)
        DTgrdCARD(X, 0) = Text1(X - 1).Text
    Next
    SETTERM.Visible = False

End Sub


'*************************************************************
'*
'*      ウインドウがアクテイブになったとき
'*  ACTION:テキストウインドウを設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Activate()
    Y = 0
    
    'AZUMA 修正 START (VER624)
    'For X = 1 To 10
    For X = 1 To 9
    'AZUMA 修正 END (VER624)
        SETTERM.Text1(X - 1).Text = DTgrdCARD(X, Y)
    Next


'------------ 有効期間の項目名は変更不可------
    For i = 1 To 7
        If i = pubVALID_TERM Then
         Text1(i - 1).Enabled = False
         Text1(i - 1).Text = "有効期間"
        Else
         Text1(i).Enabled = True
        End If
    Next


End Sub


'*************************************************************
'*
'*      ウインドウが非アクテイブになったとき
'*  ACTION:非アクテイブにしない
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Deactivate()

ZOrder '最前面にする

End Sub


'*************************************************************
'*
'*      テキストボックスでENTERを押したとき
'*  ACTION:次のテキストボックスに移る
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Text1_KeyPress(Index As Integer, KeyAscii As Integer)

    If KeyAscii = 13 Then 'Enterを押したとき
        'AZUMA 修正 START (VER625)
        'If Index < 9 Then   '最終の項目でないとき
        If Index < 8 Then   '最終の項目でないとき
        'AZUMA 修正 END (VER625)
            Text1(Index + 1).SetFocus
            Text1(Index + 1).SelStart = 0
            Text1(Index + 1).SelLength = Len(Text1(Index + 1).Text)

            KeyAscii = 0
        End If
    End If

End Sub
