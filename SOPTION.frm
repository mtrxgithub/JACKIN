VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form SOPTION 
   Caption         =   "ｵﾌﾟｼｮﾝ設定"
   ClientHeight    =   5325
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5730
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "ＭＳ Ｐゴシック"
      Size            =   9.75
      Charset         =   128
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "SOPTION.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5325
   ScaleWidth      =   5730
   StartUpPosition =   2  '画面の中央
   Begin VB.Frame Frame1 
      Caption         =   "接続先名"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   240
      TabIndex        =   87
      Top             =   3360
      Width           =   5295
      Begin VB.TextBox TextCom3 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   3960
         MaxLength       =   10
         TabIndex        =   92
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox TextCom2 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   2280
         MaxLength       =   10
         TabIndex        =   90
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox TextCom1 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   480
         MaxLength       =   10
         TabIndex        =   88
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label Label14 
         Caption         =   "(モデム用)"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   5
         Left            =   2400
         TabIndex        =   94
         Top             =   820
         Width           =   1095
      End
      Begin VB.Label Label14 
         Caption         =   "3："
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   3720
         TabIndex        =   93
         Top             =   450
         Width           =   255
      End
      Begin VB.Label Label14 
         Caption         =   "2："
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   2040
         TabIndex        =   91
         Top             =   450
         Width           =   255
      End
      Begin VB.Label Label14 
         Caption         =   "1："
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   89
         Top             =   450
         Width           =   255
      End
   End
   Begin VB.ComboBox cmbAcType 
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      ItemData        =   "SOPTION.frx":030A
      Left            =   1800
      List            =   "SOPTION.frx":0314
      Style           =   2  'ﾄﾞﾛｯﾌﾟﾀﾞｳﾝ ﾘｽﾄ
      TabIndex        =   86
      Top             =   4800
      Width           =   3735
   End
   Begin VB.TextBox txtResponsetime 
      Alignment       =   1  '右揃え
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1041
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      IMEMode         =   2  'ｵﾌ
      Left            =   8520
      MaxLength       =   3
      TabIndex        =   83
      Top             =   3960
      Width           =   1095
   End
   Begin VB.CheckBox Check9 
      Caption         =   "スピードカード設定機能"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6600
      TabIndex        =   82
      Top             =   4800
      Width           =   2295
   End
   Begin VB.TextBox TextUNITMAX 
      Alignment       =   2  '中央揃え
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      IMEMode         =   8  '半角英数
      Left            =   1560
      MaxLength       =   2
      TabIndex        =   81
      Text            =   "16"
      Top             =   2880
      Width           =   375
   End
   Begin VB.CommandButton CMD_SEL1 
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   4
      Left            =   5040
      Picture         =   "SOPTION.frx":0355
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   78
      Top             =   2280
      Width           =   495
   End
   Begin VB.TextBox Text8 
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   77
      Top             =   2280
      Width           =   4695
   End
   Begin VB.CheckBox Check8 
      Caption         =   "ｶｰﾄﾞ登録ﾌｧｲﾙ変更時ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙを保存する"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   76
      Top             =   1920
      Width           =   3975
   End
   Begin VB.CommandButton CMD_SEL1 
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   5040
      Picture         =   "SOPTION.frx":0457
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   75
      Top             =   1320
      Width           =   495
   End
   Begin VB.CheckBox Check1 
      Caption         =   "起動時にｶｰﾄﾞ登録ﾌｧｲﾙを自動読み込みする"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   74
      Top             =   840
      Width           =   3855
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   73
      Top             =   1320
      Width           =   4695
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   240
      Top             =   240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3495
      Left            =   6480
      TabIndex        =   1
      Top             =   240
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   6165
      _Version        =   393216
      Tabs            =   8
      Tab             =   4
      TabsPerRow      =   4
      TabHeight       =   520
      BackColor       =   -2147483638
      ForeColor       =   4210752
      TabCaption(0)   =   "ｶｰﾄﾞ登録ﾌｧｲﾙ"
      TabPicture(0)   =   "SOPTION.frx":0559
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Line9"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "ﾘｱﾙﾀｲﾑ"
      TabPicture(1)   =   "SOPTION.frx":0575
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label3"
      Tab(1).Control(1)=   "Line3(0)"
      Tab(1).Control(2)=   "Label8"
      Tab(1).Control(3)=   "Text2"
      Tab(1).Control(4)=   "CMD_SEL1(1)"
      Tab(1).Control(5)=   "Check3"
      Tab(1).Control(6)=   "Text5"
      Tab(1).Control(7)=   "Text4"
      Tab(1).Control(8)=   "CMD_SEL1(3)"
      Tab(1).Control(9)=   "Check2"
      Tab(1).ControlCount=   10
      TabCaption(2)   =   "通行記録"
      TabPicture(2)   =   "SOPTION.frx":0591
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Label9(0)"
      Tab(2).Control(1)=   "Line1"
      Tab(2).Control(2)=   "Line2"
      Tab(2).Control(3)=   "Line4"
      Tab(2).Control(4)=   "Line5"
      Tab(2).Control(5)=   "Line6"
      Tab(2).Control(6)=   "Label15"
      Tab(2).Control(7)=   "Label16"
      Tab(2).Control(8)=   "Text3"
      Tab(2).Control(9)=   "CMD_SEL1(2)"
      Tab(2).Control(10)=   "CheckRECORDTIME"
      Tab(2).Control(11)=   "TextPERIODMONTH"
      Tab(2).Control(12)=   "Check4"
      Tab(2).ControlCount=   13
      TabCaption(3)   =   "その他"
      TabPicture(3)   =   "SOPTION.frx":05AD
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Label1"
      Tab(3).Control(1)=   "Line3(1)"
      Tab(3).Control(2)=   "Label2"
      Tab(3).Control(3)=   "Label4"
      Tab(3).Control(4)=   "Label10"
      Tab(3).Control(5)=   "Label12"
      Tab(3).Control(6)=   "Label17"
      Tab(3).Control(7)=   "Line7"
      Tab(3).Control(8)=   "Line8"
      Tab(3).Control(9)=   "Label11"
      Tab(3).Control(10)=   "Check5"
      Tab(3).Control(11)=   "Text6"
      Tab(3).Control(12)=   "Option1"
      Tab(3).Control(13)=   "Option2"
      Tab(3).Control(14)=   "Option3"
      Tab(3).Control(15)=   "Option4"
      Tab(3).Control(16)=   "TextPASSWORD"
      Tab(3).Control(17)=   "TextPASSWORD2"
      Tab(3).Control(18)=   "cmbVALID_TERM"
      Tab(3).Control(19)=   "Check7"
      Tab(3).ControlCount=   20
      TabCaption(4)   =   "ﾓﾃﾞﾑ"
      TabPicture(4)   =   "SOPTION.frx":05C9
      Tab(4).ControlEnabled=   -1  'True
      Tab(4).Control(0)=   "Label5"
      Tab(4).Control(0).Enabled=   0   'False
      Tab(4).Control(1)=   "Text7"
      Tab(4).Control(1).Enabled=   0   'False
      Tab(4).ControlCount=   2
      TabCaption(5)   =   "出退社表示"
      TabPicture(5)   =   "SOPTION.frx":05E5
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "Label6"
      Tab(5).Control(1)=   "Label13"
      Tab(5).Control(2)=   "Text_ABSENTGRID_COLS"
      Tab(5).Control(3)=   "CMD_ABSENT_FONT"
      Tab(5).Control(4)=   "ABSENTUNITGRID"
      Tab(5).Control(5)=   "Check6"
      Tab(5).ControlCount=   6
      TabCaption(6)   =   "在室表示"
      TabPicture(6)   =   "SOPTION.frx":0601
      Tab(6).ControlEnabled=   0   'False
      Tab(6).Control(0)=   "Command2"
      Tab(6).ControlCount=   1
      TabCaption(7)   =   "印刷"
      TabPicture(7)   =   "SOPTION.frx":061D
      Tab(7).ControlEnabled=   0   'False
      Tab(7).Control(0)=   "Label7"
      Tab(7).Control(1)=   "CheckItem(0)"
      Tab(7).Control(2)=   "CheckItem(1)"
      Tab(7).Control(3)=   "CheckItem(2)"
      Tab(7).Control(4)=   "CheckItem(3)"
      Tab(7).Control(5)=   "CheckItem(4)"
      Tab(7).Control(6)=   "CheckItem(5)"
      Tab(7).Control(7)=   "CheckItem(6)"
      Tab(7).Control(8)=   "CheckItem(7)"
      Tab(7).Control(9)=   "CheckItem(8)"
      Tab(7).Control(10)=   "CheckItem(9)"
      Tab(7).Control(11)=   "CheckItem(10)"
      Tab(7).Control(12)=   "CheckItem(11)"
      Tab(7).Control(13)=   "CheckItem(12)"
      Tab(7).Control(14)=   "CheckItem(13)"
      Tab(7).Control(15)=   "CheckItem(14)"
      Tab(7).Control(16)=   "CheckItem(15)"
      Tab(7).Control(17)=   "CheckItem(16)"
      Tab(7).Control(18)=   "CheckItem(17)"
      Tab(7).Control(19)=   "CheckItem(18)"
      Tab(7).Control(20)=   "CheckItem(19)"
      Tab(7).Control(21)=   "CheckItem(20)"
      Tab(7).Control(22)=   "CheckItem(21)"
      Tab(7).Control(23)=   "CheckItem(22)"
      Tab(7).Control(24)=   "CheckItem(23)"
      Tab(7).Control(25)=   "CheckItem(24)"
      Tab(7).Control(26)=   "CheckItem(25)"
      Tab(7).Control(27)=   "CheckItem(26)"
      Tab(7).ControlCount=   28
      Begin VB.CheckBox Check7 
         Caption         =   "有効期限機能を有効にする"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -71280
         TabIndex        =   72
         Top             =   2160
         Width           =   2415
      End
      Begin VB.ComboBox cmbVALID_TERM 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   -71280
         TabIndex        =   71
         Text            =   "無効"
         Top             =   2760
         Width           =   2415
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "16"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   26
         Left            =   -69720
         TabIndex        =   69
         Top             =   2760
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "15"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   25
         Left            =   -69720
         TabIndex        =   68
         Top             =   2520
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "14"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   24
         Left            =   -69720
         TabIndex        =   67
         Top             =   2280
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "13"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   23
         Left            =   -69720
         TabIndex        =   66
         Top             =   2040
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "12"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   22
         Left            =   -69720
         TabIndex        =   65
         Top             =   1800
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "11"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   21
         Left            =   -69720
         TabIndex        =   64
         Top             =   1560
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "10"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   20
         Left            =   -69720
         TabIndex        =   63
         Top             =   1320
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "9"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   19
         Left            =   -69720
         TabIndex        =   62
         Top             =   1080
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "8"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   18
         Left            =   -70320
         TabIndex        =   61
         Top             =   2760
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "7"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   17
         Left            =   -70320
         TabIndex        =   60
         Top             =   2520
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "6"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   16
         Left            =   -70320
         TabIndex        =   59
         Top             =   2280
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "5"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   15
         Left            =   -70320
         TabIndex        =   58
         Top             =   2040
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   14
         Left            =   -70320
         TabIndex        =   57
         Top             =   1800
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   13
         Left            =   -70320
         TabIndex        =   56
         Top             =   1560
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "2"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   12
         Left            =   -70320
         TabIndex        =   55
         Top             =   1320
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   11
         Left            =   -70320
         TabIndex        =   54
         Top             =   1080
         Width           =   495
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "項目１をコピー＊＊＊＊"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   10
         Left            =   -72600
         TabIndex        =   53
         Top             =   2400
         Width           =   2175
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "項目１をコピー＊＊＊＊"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   9
         Left            =   -72600
         TabIndex        =   52
         Top             =   2040
         Width           =   2175
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "項目１をコピー＊＊＊＊"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   8
         Left            =   -72600
         TabIndex        =   51
         Top             =   1680
         Width           =   2175
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "項目１をコピー＊＊＊＊"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   7
         Left            =   -72600
         TabIndex        =   50
         Top             =   1320
         Width           =   2175
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "項目１をコピー＊＊＊＊"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   6
         Left            =   -72600
         TabIndex        =   49
         Top             =   960
         Width           =   2175
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "項目１をコピー＊＊＊＊"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   5
         Left            =   -74880
         TabIndex        =   48
         Top             =   2760
         Width           =   2415
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "項目１をコピー＊＊＊＊"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   4
         Left            =   -74880
         TabIndex        =   47
         Top             =   2400
         Width           =   2415
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "項目１をコピー＊＊＊＊"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   3
         Left            =   -74880
         TabIndex        =   46
         Top             =   2040
         Width           =   2415
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "項目１をコピー＊＊＊＊"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   -74880
         TabIndex        =   45
         Top             =   1680
         Width           =   2415
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "項目１をコピー＊＊＊＊"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   -74880
         TabIndex        =   44
         Top             =   1320
         Width           =   2415
      End
      Begin VB.CheckBox CheckItem 
         Caption         =   "項目１をコピー＊＊＊＊"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   -74880
         TabIndex        =   43
         Top             =   960
         Width           =   2415
      End
      Begin VB.CheckBox Check6 
         Caption         =   "アクセス時刻表示"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74520
         TabIndex        =   41
         Top             =   2640
         Width           =   1815
      End
      Begin VB.CheckBox Check4 
         Caption         =   "通行記録、月報ﾚﾎﾟｰﾄ作成時に月日と時刻を別桁にする"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74640
         TabIndex        =   40
         Top             =   1440
         Width           =   4815
      End
      Begin VB.TextBox TextPASSWORD2 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         IMEMode         =   3  'ｵﾌ固定
         Left            =   -71400
         PasswordChar    =   "*"
         TabIndex        =   39
         Top             =   1560
         Width           =   1455
      End
      Begin VB.TextBox TextPERIODMONTH 
         Alignment       =   1  '右揃え
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   12
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -72240
         TabIndex        =   36
         Text            =   "1"
         Top             =   2280
         Width           =   375
      End
      Begin MSFlexGridLib.MSFlexGrid ABSENTUNITGRID 
         Height          =   1935
         Left            =   -72480
         TabIndex        =   33
         Top             =   1080
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   3413
         _Version        =   393216
         Rows            =   16
         Cols            =   3
         FixedRows       =   0
         ScrollBars      =   2
      End
      Begin VB.TextBox TextPASSWORD 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         IMEMode         =   3  'ｵﾌ固定
         Left            =   -71400
         MaxLength       =   16
         PasswordChar    =   "*"
         TabIndex        =   32
         Top             =   960
         Width           =   1455
      End
      Begin VB.CommandButton Command2 
         Caption         =   "表示フォント"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -73800
         TabIndex        =   30
         Top             =   1800
         Width           =   1095
      End
      Begin VB.CommandButton CMD_ABSENT_FONT 
         Caption         =   "表示フォント"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74520
         TabIndex        =   29
         Top             =   1920
         Width           =   1215
      End
      Begin VB.OptionButton Option4 
         Caption         =   "在室表示"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -73680
         TabIndex        =   28
         Top             =   1560
         Width           =   1575
      End
      Begin VB.OptionButton Option3 
         Caption         =   "出退社表示"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -73680
         TabIndex        =   27
         Top             =   1320
         Width           =   1575
      End
      Begin VB.OptionButton Option2 
         Caption         =   "リアルタイム表示"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -73680
         TabIndex        =   26
         Top             =   1080
         Width           =   1695
      End
      Begin VB.OptionButton Option1 
         Caption         =   "通常"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -73680
         TabIndex        =   25
         Top             =   840
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.CheckBox CheckRECORDTIME 
         Caption         =   "月報レポートを作成する"
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74520
         TabIndex        =   24
         Top             =   1920
         Value           =   1  'ﾁｪｯｸ
         Width           =   2175
      End
      Begin VB.TextBox Text_ABSENTGRID_COLS 
         Alignment       =   1  '右揃え
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   -74520
         MaxLength       =   2
         TabIndex        =   23
         Text            =   "4"
         Top             =   1200
         Width           =   375
      End
      Begin VB.CheckBox Check2 
         Caption         =   "ﾘｱﾙﾀｲﾑｱｸｾｽﾚﾎﾟｰﾄを作成する"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -74640
         TabIndex        =   21
         Top             =   2160
         Width           =   3495
      End
      Begin VB.TextBox Text7 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   360
         TabIndex        =   20
         Top             =   1200
         Width           =   3255
      End
      Begin VB.TextBox Text6 
         Alignment       =   1  '右揃え
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   -72840
         TabIndex        =   17
         Text            =   "100"
         Top             =   2760
         Width           =   495
      End
      Begin VB.CheckBox Check5 
         Caption         =   "個別設定ﾓｰﾄﾞでｶｰﾄﾞ情報をﾕﾆｯﾄに設定"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -74880
         TabIndex        =   15
         Top             =   2400
         Width           =   3375
      End
      Begin VB.CommandButton CMD_SEL1 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   2
         Left            =   -71280
         Picture         =   "SOPTION.frx":0639
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   12
         Top             =   960
         Width           =   495
      End
      Begin VB.TextBox Text3 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74640
         TabIndex        =   11
         Top             =   960
         Width           =   3255
      End
      Begin VB.CommandButton CMD_SEL1 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   3
         Left            =   -71280
         Picture         =   "SOPTION.frx":073B
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   9
         Top             =   2760
         Width           =   495
      End
      Begin VB.TextBox Text4 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74640
         TabIndex        =   8
         Top             =   2760
         Width           =   3255
      End
      Begin VB.TextBox Text5 
         Alignment       =   1  '右揃え
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   -72600
         TabIndex        =   6
         Text            =   "10"
         Top             =   1200
         Width           =   375
      End
      Begin VB.CheckBox Check3 
         Caption         =   "ﾘｱﾙﾀｲﾑ画像を        秒後に消す"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74040
         TabIndex        =   5
         Top             =   1200
         Width           =   3135
      End
      Begin VB.CommandButton CMD_SEL1 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   1
         Left            =   -71400
         Picture         =   "SOPTION.frx":083D
         Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
         TabIndex        =   4
         Top             =   720
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.TextBox Text2 
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -72960
         TabIndex        =   2
         Top             =   720
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Line Line9 
         X1              =   -75000
         X2              =   -68760
         Y1              =   1800
         Y2              =   1800
      End
      Begin VB.Label Label11 
         Caption         =   "有効期限機能設定する項目"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -71280
         TabIndex        =   70
         Top             =   2520
         Width           =   2295
      End
      Begin VB.Line Line8 
         BorderColor     =   &H8000000C&
         X1              =   -71400
         X2              =   -71400
         Y1              =   3240
         Y2              =   1920
      End
      Begin VB.Label Label7 
         Caption         =   "印刷項目"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -74880
         TabIndex        =   42
         Top             =   720
         Width           =   975
      End
      Begin VB.Line Line7 
         BorderColor     =   &H8000000C&
         X1              =   -71760
         X2              =   -71760
         Y1              =   1920
         Y2              =   600
      End
      Begin VB.Label Label17 
         Caption         =   "もう一度パスワード入力"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -71400
         TabIndex        =   38
         Top             =   1320
         Width           =   1935
      End
      Begin VB.Label Label16 
         Caption         =   "日にする。"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -71880
         TabIndex        =   37
         Top             =   2400
         Width           =   735
      End
      Begin VB.Label Label15 
         Caption         =   "月報レポートの開始日を毎月"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -74520
         TabIndex        =   35
         Top             =   2400
         Width           =   2415
      End
      Begin VB.Line Line6 
         X1              =   -69600
         X2              =   -69600
         Y1              =   2160
         Y2              =   3000
      End
      Begin VB.Line Line5 
         X1              =   -72360
         X2              =   -69600
         Y1              =   2160
         Y2              =   2160
      End
      Begin VB.Line Line4 
         X1              =   -74760
         X2              =   -74520
         Y1              =   2160
         Y2              =   2160
      End
      Begin VB.Line Line2 
         X1              =   -74760
         X2              =   -74760
         Y1              =   3000
         Y2              =   2160
      End
      Begin VB.Line Line1 
         X1              =   -74760
         X2              =   -69600
         Y1              =   3000
         Y2              =   3000
      End
      Begin VB.Label Label13 
         Caption         =   "出退社ユニット　(クリック設定）"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -72480
         TabIndex        =   34
         Top             =   840
         Width           =   2415
      End
      Begin VB.Label Label12 
         Caption         =   "編集時パスワード"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -71400
         TabIndex        =   31
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label6 
         Caption         =   "表示列数"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -68160
         TabIndex        =   22
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label5 
         Caption         =   "ﾓﾃﾞﾑ初期化ﾃﾞｰﾀｰ"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   360
         TabIndex        =   19
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label Label10 
         Caption         =   "mS"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -72360
         TabIndex        =   18
         Top             =   2760
         Width           =   495
      End
      Begin VB.Label Label4 
         Caption         =   "ﾀｸﾞ設定確認送出ﾀｲﾐﾝｸﾞ"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -74760
         TabIndex        =   16
         Top             =   2760
         Width           =   1935
      End
      Begin VB.Label Label2 
         Caption         =   "ﾕﾆｯﾄへのｶｰﾄﾞ情報設定"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -74880
         TabIndex        =   14
         Top             =   2040
         Width           =   2055
      End
      Begin VB.Line Line3 
         BorderColor     =   &H8000000C&
         Index           =   1
         X1              =   -75000
         X2              =   -69480
         Y1              =   1920
         Y2              =   1920
      End
      Begin VB.Label Label1 
         Caption         =   "起動時画面"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74760
         TabIndex        =   13
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label9 
         Caption         =   "通行記録ﾚﾎﾟｰﾄｾｰﾌﾞﾃﾞｲﾚｸﾄﾘ"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   -74640
         TabIndex        =   10
         Top             =   720
         Width           =   2655
      End
      Begin VB.Label Label8 
         Caption         =   "ﾘｱﾙﾀｲﾑｱｸｾｽﾚﾎﾟｰﾄ収納ﾃﾞｲﾚｸﾄﾘ"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -74640
         TabIndex        =   7
         Top             =   2520
         Width           =   2655
      End
      Begin VB.Line Line3 
         BorderColor     =   &H8000000C&
         Index           =   0
         X1              =   -75000
         X2              =   -69480
         Y1              =   1800
         Y2              =   1800
      End
      Begin VB.Label Label3 
         Caption         =   "ﾘｱﾙﾀｲﾑ画像ﾃﾞｨﾚｸﾄﾘ"
         BeginProperty Font 
            Name            =   "ＭＳ Ｐゴシック"
            Size            =   9
            Charset         =   128
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -74640
         TabIndex        =   3
         Top             =   840
         Visible         =   0   'False
         Width           =   1935
      End
   End
   Begin VB.CommandButton CMD_RET 
      Caption         =   "戻る"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   732
      Left            =   4440
      Picture         =   "SOPTION.frx":093F
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   0
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label Label20 
      Caption         =   "※ファミリー表示の読込が遅くなるので注意"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   9720
      TabIndex        =   96
      Top             =   4200
      Width           =   3375
   End
   Begin VB.Label Label20 
      Caption         =   "検出した応答時間に待ち時間を追加"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   9720
      TabIndex        =   95
      Top             =   3960
      Width           =   3135
   End
   Begin VB.Label Label19 
      Caption         =   "アカウントの種類"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   85
      Top             =   4800
      Width           =   1455
   End
   Begin VB.Label Label18 
      Caption         =   "応答時間（10ms単位）"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6600
      TabIndex        =   84
      Top             =   3960
      Width           =   1815
   End
   Begin VB.Label Label14 
      Caption         =   "まで検出する"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   2040
      TabIndex        =   80
      Top             =   2920
      Width           =   1215
   End
   Begin VB.Label Label14 
      Caption         =   "起動時ユニット"
      BeginProperty Font 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   79
      Top             =   2920
      Width           =   1215
   End
End
Attribute VB_Name = "SOPTION"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False




Private Sub ABSENTUNITGRID_DblClick()
        
        ABSENTUNITGRID.Row = ABSENTUNITGRID.MouseRow

If ABSENTUNITGRID.MouseCol <= 1 Then

    TEMP$ = ABSENTUNITGRID.TextMatrix(ABSENTUNITGRID.MouseRow, 1)
        ABSENTUNITGRID.Col = 1

    If TEMP$ = "－" Then
        ABSENTUNITGRID.TextMatrix(ABSENTUNITGRID.MouseRow, 1) = "出社"
        ABSENTUNITGRID.Col = 1
        ABSENTUNITGRID.CellBackColor = vbGreen '文字色をｾｯﾄ
        ABSENTUNITGRID.Col = 2
        ABSENTUNITGRID.CellBackColor = vbGreen '文字色をｾｯﾄ
    
    End If

    If TEMP$ = "出社" Then
        ABSENTUNITGRID.TextMatrix(ABSENTUNITGRID.MouseRow, 1) = "退社"
        ABSENTUNITGRID.Col = 1
        ABSENTUNITGRID.CellBackColor = vbRed '文字色をｾｯﾄ
        ABSENTUNITGRID.Col = 2
        ABSENTUNITGRID.CellBackColor = vbRed '文字色をｾｯﾄ
    End If

    If TEMP$ = "退社" Then
        ABSENTUNITGRID.TextMatrix(ABSENTUNITGRID.MouseRow, 1) = "－"
        ABSENTUNITGRID.Col = 1
        ABSENTUNITGRID.CellBackColor = vbWhite '文字色をｾｯﾄ
        ABSENTUNITGRID.Col = 2
        ABSENTUNITGRID.CellBackColor = vbWhite '文字色をｾｯﾄ
    End If

Else 'コラムのELSE

    If ABSENTUNITGRID.TextMatrix(ABSENTUNITGRID.Row, 1) <> "－" Then  '"－の時は設定しない"

        ' [色の設定] ダイアログ ボックスを表示します。
        CommonDialog1.ShowColor
        ' グリッドの背景色を選択された色にします。
        ABSENTUNITGRID.Col = 1
        ABSENTUNITGRID.CellBackColor = CommonDialog1.Color '文字色をｾｯﾄ
        ABSENTUNITGRID.Col = 2
        ABSENTUNITGRID.CellBackColor = CommonDialog1.Color '文字色をｾｯﾄ
    End If

End If
    
End Sub

'*************************************************************
'*
'*      リアルタイムアクセスレポートを作成するをﾁｪｯｸしたとき
'*  ACTION:非ﾁｪｯｸ時ｱｸｾｽﾚﾎﾟｰﾄﾃﾞｲﾚｸﾄﾘﾃｷｽﾄﾎﾞｯｸｽを非アクテイブ
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Check2_Click()

If Check2.Value = 1 Then
    Text4.Enabled = True
Else
    Text4.Enabled = False
End If


End Sub

'*************************************************************
'*
'*      リアルタイム画像をｘｘ秒後に消すをﾁｪｯｸしたとき
'*  ACTION:非ﾁｪｯｸ時、秒のﾃｷｽﾄﾎﾞｯｸｽを非アクテイブ
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Check3_Click()

'------- チェック時 秒のテキストボックスをENABLEにする -----

    If Check3.Value = 1 Then
        Text5.Enabled = True
    Else
        Text5.Enabled = False
    End If


End Sub



Private Sub Check7_Click()

If Check7.Value = 0 Then 'チェックがはずされたとき
    cmbVALID_TERM.Enabled = False   'コンボボックスを無効にする
    cmbVALID_TERM.ListIndex = 0
    pubVALID_TERM = 0
    MAIN.mnuSettag2.Enabled = True '「カード登録情報をユニットに設定する」を有効にする
Else
    cmbVALID_TERM.Enabled = True   'コンボボックスを有効にする
    MAIN.mnuSettag2.Enabled = False '「カード登録情報をユニットに設定する」を無効にする
    
End If

End Sub

Private Sub cmbVALID_TERM_Click()
If cmbVALID_TERM.ListIndex >= 1 And (cmbVALID_TERM.ListIndex <> pubVALID_TERM) Then

    dummy = MsgBox("選択された項目名は「開始期間　終了期間」に書き換えられます。よろしいですか？", vbExclamation + vbYesNo)
    If dummy <> vbYes Then cmbVALID_TERM.ListIndex = 0
Else

End If


End Sub

Private Sub CMD_ABSENT_FONT_Click()
   ' CancelError に真 (True) を設定します。
   CommonDialog1.CancelError = True
   On Error GoTo ErrHandler
   ' Flags プロパティを設定します。
   CommonDialog1.Flags = cdlCFBoth Or cdlCFEffects
   
   CommonDialog1.FontName = ABSENT.ABSENTGRID.Font.Name
   CommonDialog1.FontSize = ABSENT.ABSENTGRID.Font.Size
   CommonDialog1.FontBold = ABSENT.ABSENTGRID.Font.Bold
   CommonDialog1.FontItalic = ABSENT.ABSENTGRID.Font.Italic
   CommonDialog1.Color = ABSENT.ABSENTGRID.ForeColor

   ' [フォントの指定] ダイアログ ボックスを表示します。
   CommonDialog1.ShowFont
   ' ユーザーの選択に従い、テキストのプロパティを
   ' 設定します。
   ABSENT.ABSENTGRID.Font.Name = CommonDialog1.FontName
   ABSENT.ABSENTGRID.Font.Size = CommonDialog1.FontSize
   ABSENT.ABSENTGRID.Font.Bold = CommonDialog1.FontBold
   ABSENT.ABSENTGRID.Font.Italic = CommonDialog1.FontItalic
   ABSENT.ABSENTGRID.ForeColor = CommonDialog1.Color
   Exit Sub
ErrHandler:
   ' ユーザーが [キャンセル] ボタンをクリックしました。
   Exit Sub


End Sub

'*************************************************************
'*
'*      ファイル選択コマンドをクリックしたとき
'*  ACTION:ファイルを選択
'*
'*   OUT:none    IN:Index
'*   著者：KSC  作成：99.5.14   変更：99.9.2
'*************************************************************
Private Sub CMD_SEL1_Click(Index As Integer)
    
    OPTIONTERMNO = Index
    
Select Case Index

Case 0
    On Error GoTo L1CMD_SEL1
    GoTo L1CMD_SEL2
    
L1CMD_SEL1:
    dummy = MsgBox("ファイル名に異常があります。消去します。", vbExclamation)
    Text1.Text = ""
L1CMD_SEL2:
    MAIN.CommonDialog1.FileName = Text1.Text
    MAIN.CommonDialog1.Filter = "カード登録ファイル(*.crd)|*.crd"
    MAIN.CommonDialog1.FilterIndex = 1

    MAIN.CommonDialog1.ShowOpen  'ﾌｧｲﾙをｵｰﾌﾟﾝする
    If MAIN.CommonDialog1.FileName <> "" Then
        Text1.Text = MAIN.CommonDialog1.FileName
    End If
Case 1
    MAIN.CommonDialog1.FilterIndex = 0

    SETDIR.Text1.Text = Text2.Text
    SETDIR.Show vbModal
    If SETDIR.Dir1.Path <> "" Then
        Text2.Text = SETDIR.Dir1.Path
    End If

Case 2
    MAIN.CommonDialog1.FilterIndex = 0

    SETDIR.Text1.Text = Text3.Text
    SETDIR.Show vbModal
    If SETDIR.Dir1.Path <> "" Then
        Text3.Text = SETDIR.Dir1.Path
    End If

Case 3
    MAIN.CommonDialog1.FilterIndex = 0

    SETDIR.Text1.Text = Text4.Text
    SETDIR.Show vbModal
    If SETDIR.Dir1.Path <> "" Then
        Text4.Text = SETDIR.Dir1.Path
    End If

Case 4
    MAIN.CommonDialog1.FilterIndex = 0

    SETDIR.Text1.Text = Text8.Text
    SETDIR.Show vbModal
    If SETDIR.Dir1.Path <> "" Then
        Text8.Text = SETDIR.Dir1.Path
    End If
    

End Select



End Sub


'*************************************************************
'*
'*      戻るボタンを押したとき
'*  ACTION:初期化条件ファイルをセーブ ウインドウを不表示
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub CMD_RET_Click()

    If TextPASSWORD.Text <> TextPASSWORD2.Text Then
       a = MsgBox("編集パスワードが「もう一度」の入力と一致していません", vbExclamation)
       GoTo LABEL_CMD_RET
    End If
    
    If Val(Text_ABSENTGRID_COLS.Text) = 0 Or Val(Text_ABSENTGRID_COLS.Text) > 99 Then
       a = MsgBox("出退社の表示列数が異常です", vbExclamation)
       GoTo LABEL_CMD_RET
    End If
    
    usrSAVEINIFILE
    
    SOPTION.Visible = False

LABEL_CMD_RET:

End Sub


Private Sub Command2_Click()
   ' CancelError に真 (True) を設定します。
   CommonDialog1.CancelError = True
   On Error GoTo ErrHandler
   ' Flags プロパティを設定します。
   CommonDialog1.Flags = cdlCFBoth Or cdlCFEffects
   
   CommonDialog1.FontName = ROOM.ROOMGRID.Font.Name
   CommonDialog1.FontSize = ROOM.ROOMGRID.Font.Size
   CommonDialog1.FontBold = ROOM.ROOMGRID.Font.Bold
   CommonDialog1.FontItalic = ROOM.ROOMGRID.Font.Italic
   CommonDialog1.Color = ROOM.ROOMGRID.ForeColor

   ' [フォントの指定] ダイアログ ボックスを表示します。
   CommonDialog1.ShowFont
   ' ユーザーの選択に従い、テキストのプロパティを
   ' 設定します。
   ROOM.ROOMGRID.Font.Name = CommonDialog1.FontName
   ROOM.ROOMGRID.Font.Size = CommonDialog1.FontSize
   ROOM.ROOMGRID.Font.Bold = CommonDialog1.FontBold
   ROOM.ROOMGRID.Font.Italic = CommonDialog1.FontItalic
   ROOM.ROOMGRID.ForeColor = CommonDialog1.Color
   Exit Sub
ErrHandler:
   ' ユーザーが [キャンセル] ボタンをクリックしました。
   Exit Sub
End Sub

Private Sub Form_Activate()
    For i = 0 To 15
     ABSENTUNITGRID.Row = i
     ABSENTUNITGRID.Col = 0
     '検出されていないユニットは灰色
     If pubUNITREVISION$(i + 1) = "" Then
     ABSENTUNITGRID.CellForeColor = &HC0C0C0
     Else
     ABSENTUNITGRID.CellForeColor = vbBlack
     End If
     
     ABSENTUNITGRID.TextMatrix(i, 0) = pubUNITIDNAME$(i + 1)
    
    Next
    
 '--------- 印刷の項目チェックを設定　--------------
 
   For X = 0 To 10
    CheckItem(X).Caption = MAIN.grdCard.TextMatrix(0, X + 1)
   Next X
    
 '--------- 有効期限設定項目を登録　--------------
    
        cmbVALID_TERM.Clear
        cmbVALID_TERM.AddItem "項目選択して下さい"  'これを選択したときは有効期限機能はOFF
   
        For X = 1 To 7
        cmbVALID_TERM.AddItem MAIN.grdCard.TextMatrix(0, X)
        Next X
'--------- 有効期限設定項目を設定　-------

    SOPTION.cmbVALID_TERM.ListIndex = pubVALID_TERM  '設定項目を設定
    If pubVALID_TERM = 0 Then
        Check7.Value = 0
        cmbVALID_TERM.Enabled = False
    Else
        Check7.Value = 1
        cmbVALID_TERM.Enabled = True
    End If

End Sub

'*************************************************************
'*
'*      ウインドウ非アクテイブのとき
'*  ACTION:非アクテイブにしない
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Private Sub Form_Deactivate()

    ZOrder '最前面にする

End Sub

Private Sub Form_Load()


    For i = 0 To 15
        ABSENTUNITGRID.TextMatrix(i, 1) = "－"
    Next


End Sub

