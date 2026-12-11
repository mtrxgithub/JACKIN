VERSION 5.00
Begin VB.Form FORMCOMMAND 
   Caption         =   "コマンド"
   ClientHeight    =   5880
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5745
   Icon            =   "FORMCOMMAND.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5880
   ScaleWidth      =   5745
   StartUpPosition =   3  'Windows の既定値
   Begin VB.CommandButton Command2 
      Caption         =   "戻る"
      Height          =   735
      Left            =   4440
      Picture         =   "FORMCOMMAND.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   5
      Top             =   4920
      Width           =   975
   End
   Begin VB.CommandButton Command1 
      Caption         =   "送信"
      Height          =   735
      Left            =   3000
      Picture         =   "FORMCOMMAND.frx":074C
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   4
      Top             =   4920
      Width           =   975
   End
   Begin VB.TextBox Text2 
      Height          =   3615
      Left            =   1200
      MultiLine       =   -1  'True
      ScrollBars      =   2  '垂直
      TabIndex        =   2
      Top             =   960
      Width           =   4215
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   1200
      TabIndex        =   0
      Top             =   240
      Width           =   4215
   End
   Begin VB.Label Label1 
      Caption         =   "受信データ"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   3
      Top             =   1080
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "送信コマンド"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   360
      Width           =   975
   End
End
Attribute VB_Name = "FORMCOMMAND"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
    Text2.Text = ""
   MAIN.MSComm.Output = Text1.Text + Chr$(&HD) + Chr$(&HA)
    pubTimer10ms = 0
    MAIN.MSComm.InputMode = comInputModeText
    Do While FORMCOMMAND.Visible = True
        Text2.Text = Text2.Text + MAIN.MSComm.Input
        dummy = DoEvents() '割り込みルーチンを処理

    Loop


    MAIN.MSComm.InputMode = comInputModeBinary


End Sub

Private Sub Command2_Click()

        FORMCOMMAND.Visible = False
        dummy = DoEvents() '割り込みルーチンを処理
        MAIN.MSComm.InputMode = comInputModeBinary

End Sub
