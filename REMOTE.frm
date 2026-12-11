VERSION 5.00
Begin VB.Form REMOTE 
   BorderStyle     =   1  '固定(実線)
   Caption         =   "リモート"
   ClientHeight    =   6000
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6360
   Icon            =   "REMOTE.frx":0000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6000
   ScaleWidth      =   6360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  '画面の中央
   Visible         =   0   'False
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   16
      Left            =   4680
      MaskColor       =   &H0000FFFF&
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   36
      TabStop         =   0   'False
      Top             =   4515
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton CMD_RET 
      Caption         =   "戻る"
      Height          =   852
      Left            =   4200
      Picture         =   "REMOTE.frx":030A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   32
      Top             =   5040
      Width           =   1215
   End
   Begin VB.CommandButton CMD_CLOSE 
      Caption         =   "全施錠（通常ﾓｰﾄﾞ)"
      Height          =   852
      Left            =   2280
      Picture         =   "REMOTE.frx":074C
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   31
      Top             =   5040
      Width           =   1695
   End
   Begin VB.CommandButton CMD_OPEN 
      Caption         =   "全解錠"
      Height          =   852
      Left            =   240
      Picture         =   "REMOTE.frx":0B8E
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   30
      Top             =   5040
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   15
      Left            =   4680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   29
      TabStop         =   0   'False
      Top             =   4035
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   14
      Left            =   4680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   28
      TabStop         =   0   'False
      Top             =   3555
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   13
      Left            =   4680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   27
      TabStop         =   0   'False
      Top             =   3075
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   12
      Left            =   4680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   26
      TabStop         =   0   'False
      Top             =   2595
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   11
      Left            =   4680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   2115
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   10
      Left            =   4680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   1635
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   9
      Left            =   4680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   1155
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   8
      Left            =   1680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   4515
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   7
      Left            =   1680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   4035
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   6
      Left            =   1680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   3555
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   5
      Left            =   1680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   3075
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   4
      Left            =   1680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   2595
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   3
      Left            =   1680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   2115
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   2
      Left            =   1680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   1635
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0C0C0&
      Caption         =   "施錠中"
      BeginProperty Font 
         Name            =   "ＭＳ ゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   1680
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   1155
      UseMaskColor    =   -1  'True
      Width           =   1095
   End
   Begin VB.Label Label5 
      Caption         =   "ユニットがトグルモードの場合、このウインドウを閉じるとき施錠されます。"
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   38
      Top             =   720
      Width           =   5535
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 16"
      Height          =   255
      Index           =   16
      Left            =   3360
      TabIndex        =   37
      Top             =   4560
      Width           =   1095
   End
   Begin VB.Label Label5 
      Caption         =   "ユニットが正常に動作できなくなる事があります。"
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   35
      Top             =   360
      Width           =   4455
   End
   Begin VB.Label Label4 
      Caption         =   "Label4"
      Height          =   135
      Left            =   720
      TabIndex        =   34
      Top             =   120
      Width           =   15
   End
   Begin VB.Label Label2 
      Caption         =   "このウインドウが表示されている状態でﾌﾟﾛｸﾞﾗﾑを中断すると"
      ForeColor       =   &H000000FF&
      Height          =   255
      Left            =   360
      TabIndex        =   33
      Top             =   120
      Width           =   5535
   End
   Begin VB.Line Line2 
      Index           =   8
      X1              =   120
      X2              =   6120
      Y1              =   4920
      Y2              =   4920
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   7
      X1              =   120
      X2              =   6120
      Y1              =   4440
      Y2              =   4440
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   6
      X1              =   120
      X2              =   6120
      Y1              =   3960
      Y2              =   3960
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   5
      X1              =   120
      X2              =   6120
      Y1              =   3480
      Y2              =   3480
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   4
      X1              =   120
      X2              =   6120
      Y1              =   3000
      Y2              =   3000
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   3
      X1              =   120
      X2              =   6120
      Y1              =   2520
      Y2              =   2520
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   2
      X1              =   120
      X2              =   6120
      Y1              =   2040
      Y2              =   2040
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00808080&
      Index           =   1
      X1              =   120
      X2              =   6120
      Y1              =   1560
      Y2              =   1560
   End
   Begin VB.Line Line2 
      Index           =   0
      X1              =   120
      X2              =   6120
      Y1              =   1080
      Y2              =   1080
   End
   Begin VB.Line Line1 
      Index           =   2
      X1              =   6120
      X2              =   6120
      Y1              =   1080
      Y2              =   4920
   End
   Begin VB.Line Line1 
      Index           =   1
      X1              =   3120
      X2              =   3120
      Y1              =   1080
      Y2              =   4920
   End
   Begin VB.Line Line1 
      Index           =   0
      X1              =   120
      X2              =   120
      Y1              =   1080
      Y2              =   4920
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 15"
      Height          =   255
      Index           =   15
      Left            =   3360
      TabIndex        =   14
      Top             =   4080
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 14"
      Height          =   255
      Index           =   14
      Left            =   3360
      TabIndex        =   13
      Top             =   3600
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 13"
      Height          =   255
      Index           =   13
      Left            =   3360
      TabIndex        =   12
      Top             =   3120
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 12"
      Height          =   255
      Index           =   12
      Left            =   3360
      TabIndex        =   11
      Top             =   2640
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 11"
      Height          =   255
      Index           =   11
      Left            =   3360
      TabIndex        =   10
      Top             =   2160
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 10"
      Height          =   255
      Index           =   10
      Left            =   3360
      TabIndex        =   9
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 9"
      Height          =   255
      Index           =   9
      Left            =   3360
      TabIndex        =   8
      Top             =   1200
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 8"
      Height          =   255
      Index           =   8
      Left            =   360
      TabIndex        =   7
      Top             =   4560
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 7"
      Height          =   255
      Index           =   7
      Left            =   360
      TabIndex        =   6
      Top             =   4080
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 6"
      Height          =   255
      Index           =   6
      Left            =   360
      TabIndex        =   5
      Top             =   3600
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 5"
      Height          =   255
      Index           =   5
      Left            =   360
      TabIndex        =   4
      Top             =   3120
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 4"
      Height          =   255
      Index           =   4
      Left            =   360
      TabIndex        =   3
      Top             =   2640
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 3"
      Height          =   255
      Index           =   3
      Left            =   360
      TabIndex        =   2
      Top             =   2160
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 2"
      Height          =   255
      Index           =   2
      Left            =   360
      TabIndex        =   1
      Top             =   1680
      Width           =   1095
   End
   Begin VB.Label Label1 
      Caption         =   "Unit  name 1"
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   0
      Top             =   1200
      Width           =   1095
   End
End
Attribute VB_Name = "REMOTE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************
'*
'*      制御開始ボタンを押したとき
'*  ACTION:ユニットの制御
'*
'*   OUT:none    IN:Index
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Command1_Click(Index As Integer)
    
    
    
    
    If Command1(Index).Caption = "施錠中" Then
                        '端末をテストモードにセット
        MAIN.MSComm.Output = "@" + Chr$(Index) + C_SETMODE$ + CM_TESTMODE$
                        
                         REMOTE_RECDATA ' RETURN COMMAND
                        
                        
                         '端末のＤＥＮＹ ＬＥＤを点灯
        MAIN.MSComm.Output = "@" + Chr$(Index) + C_SETLED$ + CD_LEDDENY$ + CC_SETON$
    
                          REMOTE_RECDATA ' RETURN COMMAND
                                               
                        '端末のブザーをオン
        MAIN.MSComm.Output = "@" + Chr$(Index) + C_SETBUZZER$
    
                         REMOTE_RECDATA ' RETURN COMMAND
                        
                        '端末のリレーをオン
        MAIN.MSComm.Output = "@" + Chr$(Index) + C_SETRELAY$ + CD_LATCHRELAY$ + CC_SETON$
    
                         REMOTE_RECDATA ' RETURN COMMAND

        Command1(Index).Caption = "解錠中"
        Command1(Index).BackColor = &HFF&
        
     
    Else
                          '端末をテストモードにセット
        MAIN.MSComm.Output = "@" + Chr$(Index) + C_SETMODE$ + CM_TESTMODE$
   
                         REMOTE_RECDATA ' RETURN COMMAND
                         
                                                
                         '端末のＤＥＮＹ ＬＥＤを点灯
        MAIN.MSComm.Output = "@" + Chr$(Index) + C_SETLED$ + CD_LEDDENY$ + CC_SETON$
    
                          REMOTE_RECDATA ' RETURN COMMAND
                                               
                        '端末のブザーをオン
        MAIN.MSComm.Output = "@" + Chr$(Index) + C_SETBUZZER$
    
                         REMOTE_RECDATA ' RETURN COMMAND
                         
                         '端末のリレーをオフ
        MAIN.MSComm.Output = "@" + Chr$(Index) + C_SETRELAY$ + CD_LATCHRELAY$ + CC_SETOFF$
        
                         REMOTE_RECDATA ' RETURN COMMAND
                                                
          
          Command1(Index).Caption = "施錠中"
        Command1(Index).BackColor = &HC0C0C0
  
    
    End If
    
    
    
    
End Sub

'*************************************************************
'*
'*      全端末解錠ボタンを押したとき
'*  ACTION:ユニットの制御
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CMD_OPEN_Click()



';----------- 全端末解錠 ---------

For i = 1 To 16
    If pubUNITREVISION$(i) <> "" Then

                        '端末をテストモードにセット
        MAIN.MSComm.Output = "@" + Chr$(i) + C_SETMODE$ + CM_TESTMODE$
                        
                         usrRECDATA ' RETURN COMMAND
                        
                        
                         '端末のＤＥＮＹ ＬＥＤを点灯
        MAIN.MSComm.Output = "@" + Chr$(i) + C_SETLED$ + CD_LEDDENY$ + CC_SETON$
    
                          usrRECDATA ' RETURN COMMAND
                                               
                        '端末のブザーをオン
        MAIN.MSComm.Output = "@" + Chr$(i) + C_SETBUZZER$
    
                         usrRECDATA ' RETURN COMMAND
                        
                        '端末のリレーをオン
        MAIN.MSComm.Output = "@" + Chr$(i) + C_SETRELAY$ + CD_LATCHRELAY$ + CC_SETON$
    
                         usrRECDATA ' RETURN COMMAND


        Command1(i).Caption = "解錠中"
        Command1(i).BackColor = &HFF&

    End If
Next


End Sub

'*************************************************************
'*
'*      全端末閉錠ボタンを押したとき
'*  ACTION:ユニットの制御
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CMD_CLOSE_Click()


For i = 1 To 16
    If pubUNITREVISION$(i) <> "" Then
                        
                        '端末をテストモードにセット
        MAIN.MSComm.Output = "@" + Chr$(i) + C_SETMODE$ + CM_TESTMODE$
                        
                         usrRECDATA ' RETURN COMMAND
                        
                        
                         '端末のＤＥＮＹ ＬＥＤを点灯
        MAIN.MSComm.Output = "@" + Chr$(i) + C_SETLED$ + CD_LEDDENY$ + CC_SETON$
    
                          usrRECDATA ' RETURN COMMAND
                                               
                        '端末のブザーをオン
        MAIN.MSComm.Output = "@" + Chr$(i) + C_SETBUZZER$
    
                         usrRECDATA ' RETURN COMMAND
                        

                        '端末のリレーをオフ
        MAIN.MSComm.Output = "@" + Chr$(i) + C_SETRELAY$ + CD_LATCHRELAY$ + CC_SETOFF$
        
                         usrRECDATA ' RETURN COMMAND
                                                
                        '端末をアクセスモードにセット
        MAIN.MSComm.Output = "@" + Chr$(i) + C_SETMODE$ + CM_ACCESSMODE$
    
                         usrRECDATA ' RETURN COMMAND
          
        Command1(i).Caption = "制御開始"
        Command1(i).BackColor = &HC0C0C0
     End If
 Next
        
        
End Sub

'*************************************************************
'*
'*      戻るボタンを押したとき
'*  ACTION:ユニットをノーマルへ戻し、ウインドウを不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CMD_RET_Click()

                 F_KAIJYOUTYU = 0 '解錠中フラグリセット
       
    For i = 1 To 16
            If pubUNITREVISION$(i) <> "" Then
              If Command1(i).Caption = "解錠中" Then
                
                F_KAIJYOUTYU = 1 '解錠中フラグセット
              
              End If
          End If
    Next

'******

    If F_KAIJYOUTYU = 1 Then

        pubResponse = MsgBox("他の機能で動作しなくなるものがありますが、解錠のまま終了しますか？", vbYesNo + vbQuestion)
        
    Else
        For i = 1 To 16
            If pubUNITREVISION$(i) <> "" Then
              If Command1(i).Caption = "施錠中" Then
                
                MAIN.MSComm.Output = "@" + Chr$(i) + C_SETMODE$ + CM_ACCESSMODE$ '端末ｱｸｾｽﾓｰﾄﾞ
                 
                 
                 REMOTE_RECDATA ' RETURN COMMAND
               
              End If
          End If
        Next

        
        GoTo L_CMD_RETEND
    End If


'----- 900mS WAIT ------
    usrCLEARTIMER
    Do While pubTimer10ms < 90
dummy = DoEvents() '割り込みルーチンを処理
    Loop



If pubResponse = vbYes Then
    For i = 1 To 16
        If pubUNITREVISION$(i) <> "" Then
          If Command1(i).Caption = "解錠中" Then
            '端末をスリープモードにセット
            MAIN.MSComm.Output = "@" + Chr$(i) + C_SETMODE$ + CM_SLEEPMODE$
            REMOTE_RECDATA ' RETURN COMMAND
            pubREALTIMEENABLE = vbFalse ' リアルタイム調査を禁止する
          Else
            If Command1(i).Caption = "施錠中" Then
             '端末をアクセスモードにセット
            MAIN.MSComm.Output = "@" + Chr$(i) + C_SETMODE$ + CM_ACCESSMODE$
            REMOTE_RECDATA ' RETURN COMMAND
            'AZUMA 削除 START (VER638)
            'pubREALTIMEENABLE = vbTrue ' リアルタイム調査をOKにする
            'usrREALTIMESTART  'リアルタイム調査を開始する。
            'AZUMA 削除 END (VER638)
        
            End If
          
          End If
        
        End If
          
    Next

Else '解錠のまま終了しない場合
    For i = 1 To 16
        If pubUNITREVISION$(i) <> "" Then

                MAIN.MSComm.Output = "@" + Chr$(i) + C_SETMODE$ + CM_ACCESSMODE$
                REMOTE_RECDATA ' RETURN COMMAND
                'AZUMA 削除 START (VER638)
                'pubREALTIMEENABLE = vbTrue ' リアルタイム調査をOKにする
                'usrREALTIMESTART  'リアルタイム調査を開始する。
                'AZUMA 削除 END (VER638)
        End If
    Next


End If

L_CMD_RETEND:
        REMOTE.Visible = False

End Sub
'*************************************************************
'*
'*      REMOTE時のコマンド受信ルーチン
'*
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub REMOTE_RECDATA()

    'AZUMA 修正 START (VER645)
    'RECWAITTIME = 300 'RETURN コマンドに時間がかかるため待ち時間を５００ｍSに設定
    'usrRECDATA
    'RECWAITTIME = 10
    'AZUMA 削除 START (VER652)
'    If RECWAITTIME < 300 Then
'        RECWAITTIME = 300 'RETURN コマンドに時間がかかるため待ち時間を3000ｍSに設定
'    End If
'    usrRECDATA
    'AZUMA 削除 END (VER652)
    'AZUMA 修正 END (VER645)
End Sub
'*************************************************************
'*
'*      ウインドウアクテイブ時
'*  ACTION:初期化実行 コマンドボタンを非アクテイブ化
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Activate()

    'usrREALTIMESTOP  'リアルタイム調査をストップする。      'AZUMA 削除  (VER638)

    '---- UNIT 名の設定 -----
    
    For i = 1 To 16
        Label1(i) = pubUNITIDNAME$(i)
    Next
    
    '---- 全ユニット状況調査 ----
    For i = 1 To 16
    
        If pubUNITREVISION$(i) = "" Then GoTo L_REMOTEACTIVE1
        
        MAIN.MSComm.Output = "@" + Chr$(i) + C_GETINPUTSSTATUS$
        'AZUMA 削除 START (VER652)
'        'AZUMA 修正 START (VER645)
'        'RECWAITTIME = 300
'        If RECWAITTIME < 300 Then
'            RECWAITTIME = 300
'        End If
'        'AZUMA 修正 END (VER645)
        'AZUMA 削除 END (VER652)
        REMOTE_RECDATA     ' TELLOCKSからの受信待ち
        
        If pubRCVCMD <> 92 Then
            GoTo L_REMOTEACTIVE1
        End If
        
        Command1(i).Enabled = True
    
        Command1(i).Caption = "制御開始"
        Command1(i).BackColor = &HC0C0C0

        Label1(i).Enabled = True
        GoTo L_REMOTEACTIVE2
        
L_REMOTEACTIVE1:
        Label1(i).Enabled = False
        Command1(i).Caption = ""
        Command1(i).Enabled = False
        
L_REMOTEACTIVE2:
    Next
    
L_REMOTEACTIVEEND:
    
End Sub

'*************************************************************
'*
'*      プログラム非アクテイブ時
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
'*      プログラム立ち上がり時
'*  ACTION:受信待ち時間を100ｍSに設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Load()
'AZUMA 削除 START (VER652)
''AZUMA 修正 START (VER645)
''RECWAITTIME = 10 '100mS
'    If RECWAITTIME < 10 Then
'        RECWAITTIME = 10 '100mS
'    End If
''AZUMA 修正 END (VER645)
'AZUMA 削除 END (VER652)
End Sub

'*************************************************************
'*
'*      ウインドウ終了時
'*  ACTION:全端末をアクセスモードにセット ウインドウ不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Terminate()

    
    CMD_RET_Click

End Sub


'*************************************************************
'*
'*      ウインドウ終了時
'*  ACTION:全端末をアクセスモードにセット ウインドウ不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Unload(Cancel As Integer)
           '全端末をアクセスモードにセット
    CMD_RET_Click

End Sub


