VERSION 5.00
Begin VB.Form SPASSWORD 
   Caption         =   "TELLOCKS"
   ClientHeight    =   1305
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4005
   Icon            =   "SPASSWORD.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   1305
   ScaleWidth      =   4005
   StartUpPosition =   2  '画面の中央
   Begin VB.TextBox Text1 
      Height          =   270
      IMEMode         =   3  'ｵﾌ固定
      Left            =   120
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   840
      Width           =   2535
   End
   Begin VB.CommandButton Command1 
      Caption         =   "OK"
      Height          =   495
      Left            =   2880
      TabIndex        =   1
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "＊＊＊パスワードが違います！！！"
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   120
      Visible         =   0   'False
      Width           =   2775
   End
   Begin VB.Label Label1 
      Caption         =   "パスワードを入力してください"
      Height          =   375
      Left            =   240
      TabIndex        =   2
      Top             =   480
      Width           =   2535
   End
End
Attribute VB_Name = "SPASSWORD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

SPASSWORD.Visible = False

End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then            'ENTER KEYが押されたら次へいく
  SPASSWORD.Visible = False
 End If
 
End Sub
