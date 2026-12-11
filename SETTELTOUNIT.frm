VERSION 5.00
Begin VB.Form SETTELTOUNIT 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "電話番号をユニットに設定"
   ClientHeight    =   2400
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5790
   Icon            =   "SETTELTOUNIT.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2400
   ScaleWidth      =   5790
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '画面の中央
   Begin VB.CommandButton CMD_CANCEL 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4560
      TabIndex        =   2
      Top             =   1680
      Width           =   975
   End
   Begin VB.CommandButton CMD_OK 
      Caption         =   "OK"
      Height          =   375
      Left            =   3360
      TabIndex        =   1
      Top             =   1680
      Width           =   975
   End
   Begin VB.ComboBox CMB_SETUNIT 
      Height          =   300
      IMEMode         =   3  'ｵﾌ固定
      Left            =   240
      Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
      TabIndex        =   0
      Top             =   360
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "ユニットに設定されているカードデータを消去して上書きします。よろしいですか？"
      ForeColor       =   &H000000FF&
      Height          =   495
      Left            =   840
      TabIndex        =   4
      Top             =   1080
      Width           =   4815
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   240
      Picture         =   "SETTELTOUNIT.frx":030A
      Top             =   960
      Width           =   480
   End
   Begin VB.Label Label1 
      Caption         =   "に設定を行ないます"
      Height          =   255
      Left            =   2280
      TabIndex        =   3
      Top             =   480
      Width           =   2295
   End
End
Attribute VB_Name = "SETTELTOUNIT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'AZUMA 追加 START (VER647)
Option Explicit
Public ID As Integer

Private Sub CMD_CANCEL_Click()
    ID = 0
    Me.Hide
End Sub

Private Sub CMD_OK_Click()
    ID = pubCmbUNITReverse(CMB_SETUNIT.ListIndex)
    Me.Hide
End Sub


Private Sub Form_Load()
    Dim IX As Integer
    Dim i As Integer

    '----- 設定可能なユニットを追加------
    CMB_SETUNIT.Clear
            
    IX = 0
    For i = 1 To 16
        If pubUNITREVISION$(i) <> "" Then
            CMB_SETUNIT.AddItem pubUNITIDNAME$(i)
            pubCmbUNITReverse(IX) = i
            IX = IX + 1
        End If
    Next
    If CMB_SETUNIT.ListCount > 0 Then
        CMB_SETUNIT.ListIndex = 0 '表示を先頭のユニットに設定
    End If
    
End Sub
'AZUMA 追加 END (VER647)

