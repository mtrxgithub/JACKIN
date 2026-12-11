VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form ROOM 
   Caption         =   "在室表示"
   ClientHeight    =   4920
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7215
   Icon            =   "ROOM.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4920
   ScaleWidth      =   7215
   StartUpPosition =   3  'Windows の既定値
   Begin MSFlexGridLib.MSFlexGrid ROOMGRID 
      Height          =   4935
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   7215
      _ExtentX        =   12726
      _ExtentY        =   8705
      _Version        =   393216
      AllowUserResizing=   1
   End
End
Attribute VB_Name = "ROOM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public Sub Form_Load()

'------ 表の行、列数を設定する　----


      i = 1
     ROOMGRID.Cols = 1
For IX = 1 To 16

  If pubUNITREVISION$(IX) <> "" Then
     pubROOMGRIDCOLCHANGE(IX) = i
     i = i + 1
     ROOMGRID.Cols = ROOMGRID.Cols + 1
     ROOMGRID.TextMatrix(0, pubROOMGRIDCOLCHANGE(IX)) = pubUNITIDNAME$(IX)
     
     
     
     
     
  End If
Next

ROOM.ROOMGRID.Rows = pubCARDMaxY + 2

For Y = 1 To pubCARDMaxY
 
 ROOMGRID.TextMatrix(Y, 0) = DTgrdCARD(2, Y)



Next Y

 ROOMGRID.TextMatrix(Y, 0) = "在室人員"

'-------------- 各列の幅を設定
    On Error GoTo LROOMFORMLOADEND
    
    For i = 0 To (ROOM.ROOMGRID.Cols - 1)
       TEMP = Val(GetSetting("JACKIN", "ROOM", "ROOMGRIDCOLWIDTH" + Str(i)))
       If TEMP <> 0 Then
       ROOM.ROOMGRID.ColWidth(i) = TEMP
       End If
       
    Next

LROOMFORMLOADEND:

End Sub

Private Sub Form_Resize()
    If ScaleWidth > 100 Then
        ROOMGRID.Width = ScaleWidth - 50
    Else
        ROOMGRID.Width = 0
    End If
    
'---------
    If Height > 1000 Then
        ROOMGRID.Height = Height - 550
    Else
        ROOMGRID.Height = 0
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)

 '------------ 列の幅を記憶する　------------
    For i = 0 To (ROOM.ROOMGRID.Cols - 1)
       SaveSetting "JACKIN", "ROOM", "ROOMGRIDCOLWIDTH" + Str(i), Str(ROOM.ROOMGRID.ColWidth(i))
    Next

Cancel = 1 '画面を消さない
ROOM.Visible = False
End Sub
