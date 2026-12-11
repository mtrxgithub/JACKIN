VERSION 5.00
Begin VB.Form REALPICT 
   AutoRedraw      =   -1  'True
   Caption         =   "リアルタイム 写真"
   ClientHeight    =   3990
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4770
   Icon            =   "REALPICT.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3990
   ScaleWidth      =   4770
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows の既定値
   Begin VB.Timer REALPICTURETIMER 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   240
      Top             =   3360
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   3255
      Left            =   0
      ScaleHeight     =   3195
      ScaleWidth      =   4635
      TabIndex        =   0
      Top             =   0
      Width           =   4695
   End
End
Attribute VB_Name = "REALPICT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************
'*
'*
'*  ACTION:リアルタイム写真ウインドウを表示するかの決定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Activate()

'-----オプション設定で指定時間後に消えるようにする -----

If SOPTION.Check3.Value = 1 Then
   REALPICTURETIMER.Enabled = False
   REALPICTURETIMER.Interval = SOPTION.Text5 * 1000
   REALPICTURETIMER.Enabled = True

End If

End Sub

'*************************************************************
'*
'*
'*  ACTION:指定時間後の写真の消去
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub REALPICTURETIMER_Timer()

'------ 指定時間後にリアルタイム写真を消す

REALPICTURE.Visible = False
REALPICTURETIMER.Enabled = False
End Sub
