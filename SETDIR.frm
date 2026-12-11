VERSION 5.00
Begin VB.Form SETDIR 
   BorderStyle     =   3  '固定ﾀﾞｲｱﾛｸﾞ
   Caption         =   "ﾃﾞｨﾚｸﾄﾘの設定"
   ClientHeight    =   4155
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4890
   Icon            =   "SETDIR.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4155
   ScaleWidth      =   4890
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '画面の中央
   Begin VB.TextBox Text1 
      Height          =   270
      Left            =   240
      TabIndex        =   3
      Top             =   2745
      Width           =   4215
   End
   Begin VB.CommandButton CmdReturn 
      Caption         =   "戻る"
      Height          =   732
      Left            =   3480
      Picture         =   "SETDIR.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   2
      Top             =   3240
      Width           =   975
   End
   Begin VB.DirListBox Dir1 
      Height          =   1770
      Left            =   240
      TabIndex        =   1
      Top             =   720
      Width           =   4215
   End
   Begin VB.DriveListBox Drive1 
      Height          =   300
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1815
   End
End
Attribute VB_Name = "SETDIR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************
'*
'*      戻るボタンを押したとき
'*  ACTION:オプションウインドウのテキストボックスを設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CmdReturn_Click()


Select Case OPTIONTERMNO

    Case 1
    
    SOPTION.Text2.Text = Dir1.List(ListIndex - 1)
    
    Case 2
    
    SOPTION.Text3.Text = Dir1.List(ListIndex - 1)

    End Select
    
SETDIR.Visible = False


End Sub

'*************************************************************
'*
'*      デイレクトリを変更したとき
'*  ACTION:テキストボックスを変更
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************


Private Sub Dir1_Change()
    
    Text1.Text = Dir1.List(ListIndex - 1)

End Sub

'*************************************************************
'*
'*      ドライブを変更したとき
'*  ACTION:ドライブパスを変更
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Drive1_Change()
Dir1.Path = Drive1.Drive

End Sub

'*************************************************************
'*
'*      ウインドウがアクテイブになったとき
'*  ACTION:テキストボックスを設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Activate()

'    Text1.Text = Dir1.List(ListIndex - 1)  99.09.02
    
    On Error Resume Next    '※未登録フォルダ設定時に落ちるバグ修正   'AZUMA 追加 (VER624)

    If Text1.Text <> "" Then
        Dir1.Path = Text1.Text
        Drive1.Drive = Text1.Text
    End If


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

ZOrder

End Sub

'*************************************************************
'*
'*      ウインドウが非アクテイブになったとき
'*  ACTION:非アクテイブにしない
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_LostFocus()

ZOrder

End Sub
