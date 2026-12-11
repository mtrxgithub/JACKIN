VERSION 5.00
Begin VB.Form MIDASHI 
   BackColor       =   &H00C0FFC0&
   BorderStyle     =   3  'å≈íË¿ﬁ≤±€∏ﬁ
   ClientHeight    =   2580
   ClientLeft      =   255
   ClientTop       =   1410
   ClientWidth     =   5235
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "MIDASHI.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2580
   ScaleWidth      =   5235
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'âÊñ ÇÃíÜâõ
   Begin VB.Frame MIDASHI 
      BackColor       =   &H00C0FFC0&
      Height          =   2370
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5040
      Begin VB.Label Label2 
         BackColor       =   &H00C0FFC0&
         Caption         =   "JACKIN"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   36
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   855
         Index           =   1
         Left            =   1200
         TabIndex        =   4
         Top             =   480
         Width           =   2640
      End
      Begin VB.Label lblDate 
         BackColor       =   &H00C0FFC0&
         Caption         =   "bf1106"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   1560
         Width           =   2295
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFC0&
         BeginProperty Font 
            Name            =   "ÇlÇr ÇoÉSÉVÉbÉN"
            Size            =   15.75
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   375
         Left            =   240
         TabIndex        =   2
         Top             =   1800
         Width           =   4575
      End
      Begin VB.Label lblVersion 
         Alignment       =   1  'âEëµÇ¶
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFC0&
         Caption         =   "Ver0.0.0"
         BeginProperty Font 
            Name            =   "ÇlÇr ÇoÉSÉVÉbÉN"
            Size            =   12
            Charset         =   128
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   3240
         TabIndex        =   1
         Top             =   1440
         Width           =   1530
      End
   End
End
Attribute VB_Name = "MIDASHI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_KeyPress(KeyAscii As Integer)
    Unload Me
End Sub


Private Sub Frame1_Click()
    Unload Me
End Sub
'AZUMA í«â¡ START (VER624)
Private Sub Form_Load()
    'çXêVì˙ït
    lblDate.Caption = pubVerDate
    'ÉoÅ[ÉWÉáÉì
    lblVersion.Caption = "Ver" & App.Major & "." & App.Minor & "." & App.Revision
End Sub
'AZUMA í«â¡ END (VER624)

