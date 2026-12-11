VERSION 5.00
Begin VB.Form REALPICTURE 
   AutoRedraw      =   -1  'True
   Caption         =   "リアルタイム 写真"
   ClientHeight    =   4005
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6000
   Icon            =   "REALPICTURE.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4005
   ScaleWidth      =   6000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows の既定値
   Begin VB.Timer tmrREALPICT 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   360
      Top             =   3480
   End
   Begin VB.Image imgREALPICT 
      BorderStyle     =   1  '実線
      Height          =   3375
      Left            =   0
      Stretch         =   -1  'True
      Top             =   0
      Width           =   6015
   End
   Begin VB.Image Image1 
      Height          =   495
      Left            =   1800
      Top             =   5040
      Width           =   1215
   End
End
Attribute VB_Name = "REALPICTURE"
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
   tmrREALPICT.Enabled = False
   tmrREALPICT.Interval = SOPTION.Text5 * 1000
   tmrREALPICT.Enabled = True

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
Private Sub tmrREALPICT_Timer()

'------ 指定時間後にリアルタイム写真を消す

REALPICTURE.Visible = False
tmrREALPICT.Enabled = False
End Sub
