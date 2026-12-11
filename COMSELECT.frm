VERSION 5.00
Begin VB.Form COMSELECT 
   BorderStyle     =   3  '固定ﾀﾞｲｱﾛｸﾞ
   Caption         =   "接続先選択"
   ClientHeight    =   1845
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4725
   Icon            =   "COMSELECT.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1845
   ScaleWidth      =   4725
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '画面の中央
   Begin VB.CommandButton Command3 
      Caption         =   "VPN経由"
      Height          =   855
      Left            =   3360
      Picture         =   "COMSELECT.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   3
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      Caption         =   "モデム経由"
      Height          =   855
      Left            =   1920
      Picture         =   "COMSELECT.frx":06A9
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   2
      Top             =   720
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "ﾛｰｶﾙﾎﾟｰﾄ"
      Height          =   855
      Left            =   360
      Picture         =   "COMSELECT.frx":0AEB
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   0
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "接続先を選択してください"
      Height          =   255
      Left            =   1440
      TabIndex        =   1
      Top             =   240
      Width           =   2175
   End
End
Attribute VB_Name = "COMSELECT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub Command1_Click()

    pubCOMSELECT = "LOCAL" 'ﾛｰｶﾙﾎﾟｰﾄ経由
    COMSELECT.Visible = False

End Sub

Private Sub Command2_Click()

    pubCOMSELECT = "MODEM" 'ﾓﾃﾞﾑ経由
    COMSELECT.Visible = False


End Sub



'AZUMA 削除 START (VER638)
''AZUMA 追加 START (VER612)
'Private Sub Command3_Click()
'    pubCOMSELECT = "PIAFS" 'PIAFS経由
'    COMSELECT.Visible = False
'End Sub
''AZUMA 追加 END (VER612)
'AZUMA 削除 END (VER638)

'AZUMA 追加 START (VER620)
'AZUMA 修正 START (VER638)
Private Sub Command3_Click()
'AZUMA 修正 END (VER638)
    pubCOMSELECT = "VPN" 'VPN経由
    COMSELECT.Visible = False
End Sub
'AZUMA 追加 END (VER620)

'AZUMA 追加 START (VER624)
Private Sub Form_Load()
    'AZUMA 追加 START (VER638)
    
    '接続先名を設定
    '----　接続先名1
    pubComName1 = GetSetting("JACKIN", "SOPTION", "COMNAME1", "ﾛｰｶﾙﾎﾟｰﾄ")
    SOPTION.TextCom1.Text = pubComName1
    '----　接続先名2
    pubComName2 = GetSetting("JACKIN", "SOPTION", "COMNAME2", "モデム経由")
    SOPTION.TextCom2.Text = pubComName2
    '----　接続先名3
    pubComName3 = GetSetting("JACKIN", "SOPTION", "COMNAME3", "VPN経由")
    SOPTION.TextCom3.Text = pubComName3
    
    Command1.Caption = pubComName1
    Command2.Caption = pubComName2
    Command3.Caption = pubComName3
    'AZUMA 追加 END (VER638)
    
    'アカウント種類を取得
    pubAcType = Val(GetSetting("JACKIN", "SOPTION", "ACTYPE")) 'アカウント種類
    
    If pubAcType = 0 Then
        'ユーザーモード（機能制限あり）の時は、PHS経由とVPN経由は非表示とする
        
        'AZUMA 修正 START (VER638)
'        'PHS経由を非表示
'        Command3.Visible = fale
'        'VPN経由を非表示
'        Command4.Visible = fale
        'VPN経由を非表示
        Command3.Visible = fale
        'AZUMA 修正 END (VER638)
        '「接続先を選択してください」の位置を移動
        Label1.Left = Command1.Left
        '画面サイズの変更
        Me.Width = 3500
    End If
End Sub
'AZUMA 追加 END (VER624)

Private Sub Form_Unload(Cancel As Integer)

' X印を押したとき
    'AZUMA 修正 START (VER604)
    'End
    'pubCOMSELECT = "LOCAL"
    
    pubCOMSELECT = "" '未選択
    COMSELECT.Visible = False
    'AZUMA 修正 END (VER604)


End Sub

