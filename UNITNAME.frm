VERSION 5.00
Begin VB.Form UNITNAME 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "ユニット名設定"
   ClientHeight    =   4290
   ClientLeft      =   2220
   ClientTop       =   330
   ClientWidth     =   5100
   Icon            =   "UNITNAME.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'Z ｵｰﾀﾞｰ
   ScaleHeight     =   4290
   ScaleWidth      =   5100
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '画面の中央
   Visible         =   0   'False
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   16
      Left            =   3360
      TabIndex        =   34
      Text            =   "Text1"
      Top             =   3000
      Width           =   1215
   End
   Begin VB.CommandButton CMD_RET 
      Caption         =   "戻る"
      Height          =   732
      Left            =   3480
      Picture         =   "UNITNAME.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   33
      Top             =   3480
      Width           =   1095
   End
   Begin VB.CommandButton CMD_CAN 
      Caption         =   "キャンセル"
      Height          =   732
      Left            =   1440
      Picture         =   "UNITNAME.frx":074C
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   32
      Top             =   3480
      Width           =   1095
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   15
      Left            =   3360
      TabIndex        =   31
      Text            =   "Text1"
      Top             =   2640
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   14
      Left            =   3360
      TabIndex        =   30
      Text            =   "Text1"
      Top             =   2280
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   13
      Left            =   3360
      TabIndex        =   29
      Text            =   "Text1"
      Top             =   1920
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   12
      Left            =   3360
      TabIndex        =   28
      Text            =   "Text1"
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   11
      Left            =   3360
      TabIndex        =   27
      Text            =   "Text1"
      Top             =   1200
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   10
      Left            =   3360
      TabIndex        =   26
      Text            =   "Text1"
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   9
      Left            =   3360
      TabIndex        =   25
      Text            =   "Text1"
      Top             =   480
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   8
      Left            =   1320
      TabIndex        =   24
      Text            =   "Text1"
      Top             =   3000
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   7
      Left            =   1320
      TabIndex        =   23
      Text            =   "Text1"
      Top             =   2640
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   6
      Left            =   1320
      TabIndex        =   22
      Text            =   "Text1"
      Top             =   2280
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   5
      Left            =   1320
      TabIndex        =   21
      Text            =   "Text1"
      Top             =   1920
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   4
      Left            =   1320
      TabIndex        =   20
      Text            =   "Text1"
      Top             =   1560
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   3
      Left            =   1320
      TabIndex        =   19
      Text            =   "Text1"
      Top             =   1200
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   2
      Left            =   1320
      TabIndex        =   18
      Text            =   "Text1"
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Height          =   270
      Index           =   1
      Left            =   1320
      TabIndex        =   17
      Text            =   "Text1"
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label Label2 
      Caption         =   "１６："
      Height          =   255
      Index           =   15
      Left            =   3000
      TabIndex        =   16
      Top             =   3000
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "１５："
      Height          =   255
      Index           =   14
      Left            =   3000
      TabIndex        =   15
      Top             =   2640
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "１４："
      Height          =   255
      Index           =   13
      Left            =   3000
      TabIndex        =   14
      Top             =   2280
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "１３："
      Height          =   255
      Index           =   12
      Left            =   3000
      TabIndex        =   13
      Top             =   1920
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "１２："
      Height          =   255
      Index           =   11
      Left            =   3000
      TabIndex        =   12
      Top             =   1560
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "１１："
      Height          =   255
      Index           =   10
      Left            =   3000
      TabIndex        =   11
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "１０："
      Height          =   255
      Index           =   9
      Left            =   3000
      TabIndex        =   10
      Top             =   840
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   "  ９："
      Height          =   255
      Index           =   8
      Left            =   3000
      TabIndex        =   9
      Top             =   480
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   " ８："
      Height          =   255
      Index           =   7
      Left            =   960
      TabIndex        =   8
      Top             =   3000
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   " ７："
      Height          =   255
      Index           =   6
      Left            =   960
      TabIndex        =   7
      Top             =   2640
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   " ６："
      Height          =   255
      Index           =   5
      Left            =   960
      TabIndex        =   6
      Top             =   2280
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   " ５："
      Height          =   255
      Index           =   4
      Left            =   960
      TabIndex        =   5
      Top             =   1920
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   " ４："
      Height          =   255
      Index           =   3
      Left            =   960
      TabIndex        =   4
      Top             =   1560
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   " ３："
      Height          =   255
      Index           =   2
      Left            =   960
      TabIndex        =   3
      Top             =   1200
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   " ２："
      Height          =   255
      Index           =   1
      Left            =   960
      TabIndex        =   2
      Top             =   840
      Width           =   495
   End
   Begin VB.Label Label2 
      Caption         =   " １："
      Height          =   255
      Index           =   0
      Left            =   960
      TabIndex        =   1
      Top             =   480
      Width           =   495
   End
   Begin VB.Label Label1 
      Caption         =   "ユニット番号"
      Height          =   252
      Index           =   0
      Left            =   600
      TabIndex        =   0
      Top             =   240
      Width           =   1092
   End
End
Attribute VB_Name = "UNITNAME"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'*************************************************************
'*
'*      キャンセルボタンを押したとき
'*  ACTION:ウインドウを不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CMD_CAN_Click()

UNITNAME.Visible = False

End Sub


'*************************************************************
'*
'*      戻るボタンを押したとき
'*  ACTION:ウインドウを不表示 ユニット名を設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CMD_RET_Click()


    For i = 1 To 16
        pubUNITIDNAME$(i) = Text1(i).Text
    Next
    usrSAVEINIFILE

UNITNAME.Visible = False

End Sub


'*************************************************************
'*
'*      ウインドウがアクテイブになったとき
'*  ACTION:初期設定を実行
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Activate()

    For i = 1 To 16
        Text1(i).Text = pubUNITIDNAME$(i)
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
 If Index < 16 Then   '最終の項目でないとき
    Text1(Index + 1).SetFocus
    Text1(Index + 1).SelStart = 0
    Text1(Index + 1).SelLength = Len(Text1(Index + 1).Text)

KeyAscii = 0
 End If
End If


End Sub
