VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form PRINTERSET 
   Caption         =   "印刷"
   ClientHeight    =   1920
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   Icon            =   "PRINTERSET.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   1920
   ScaleWidth      =   4680
   StartUpPosition =   2  '画面の中央
   Begin VB.CommandButton Command4 
      Caption         =   "フォント"
      Height          =   375
      Left            =   3600
      TabIndex        =   4
      Top             =   840
      Width           =   855
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   3840
      Top             =   1440
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton Command3 
      Caption         =   "設定"
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton Command2 
      Caption         =   "キャンセル"
      Height          =   495
      Left            =   2040
      TabIndex        =   2
      Top             =   1320
      Width           =   1335
   End
   Begin VB.CommandButton Command1 
      Caption         =   "印刷"
      Height          =   495
      Left            =   240
      TabIndex        =   1
      Top             =   1320
      Width           =   1335
   End
   Begin VB.ComboBox ComboPrinter 
      Height          =   300
      Left            =   240
      TabIndex        =   0
      Text            =   "Combo1"
      Top             =   240
      Width           =   3255
   End
End
Attribute VB_Name = "PRINTERSET"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub ComboPrinter_Change()

Set Printer.DeviceName = ComboPrinter.Name

End Sub

Private Sub Command1_Click()


'---------- 印刷の設定ダイアログを表示---------

CommonDialog1.Flags = &H100 '選択したプリンタの名前を返す
CommonDialog1.ShowPrinter 'プリンタ設定ダイアログを開く

a = CommonDialog1.hDC

Screen.MousePointer = vbHourglass

With Printer.Font

    .Name = "ＭＳ Ｐゴシック"
    .Size = 8
    .Bold = False
End With

Printer.Orientation = 2 'ランドスケープ


'---------- 表のプリント -----------

MAXX = (Printer.ScaleWidth)
MAXY = (Printer.ScaleHeight)
Y = 0
DYSTART = 1000
DY = DYSTART
'------------ タイトル、時間を表示 --------
For Y = 1 To pubCARDMaxY
DX = 0
If DY = DYSTART Then
'---- タイトルを書く ----------
    Printer.CurrentX = DX
    Printer.CurrentY = DY
    Printer.Print "FLEXI-SCAN カード登録情報", Now
    DY = DY + 400

    For X = 0 To 27
        Printer.Line (DX, DY)-(DX + grdCard.ColWidth(X), DY + grdCard.RowHeight(0)), vbWhite, BF
        Printer.Line (DX, DY)-(DX + grdCard.ColWidth(X), DY + grdCard.RowHeight(0)), , B
        Printer.CurrentX = DX + 10
        Printer.CurrentY = DY + 10
        Printer.Print DTgrdCARD(X, 0)
        DX = DX + grdCard.ColWidth(X)
    Next
        DY = DY + grdCard.RowHeight(0)
        
End If
'---- 表を書く ----------
        DX = 0
    For X = 0 To 27
        Printer.Line (DX, DY)-(DX + grdCard.ColWidth(X), DY + grdCard.RowHeight(Y)), , B
        Printer.CurrentX = DX + 10
        Printer.CurrentY = DY + 5
        Printer.Print DTgrdCARD(X, Y)
        DX = DX + grdCard.ColWidth(X)
    Next
        DY = DY + grdCard.RowHeight(0)

    If DY > (MAXY - 1000) Then
    DY = DYSTART
    Printer.EndDoc

 With Printer.Font

    .Name = "ＭＳ Ｐゴシック"
 '   .Size = 8
    .Bold = False
End With

Printer.Orientation = 2 'ランドスケープ

    
    End If
    
Next Y

Printer.EndDoc

Screen.MousePointer = vbDefault


End Sub

Private Sub Command2_Click()

PRINTERSET.Visible = False

End Sub

Private Sub Command3_Click()

CommonDialog1.ShowPrinter


End Sub

Private Sub Command4_Click()

CommonDialog1.Flags = cdlCFBoth
CommonDialog1.ShowFont

Printer.Font.Size = CommonDialog1.FontName

End Sub

Private Sub Form_Load()

For i = 0 To Printers.Count - 1
    ComboPrinter.AddItem Printers(i).DeviceName
    If Printers(i).DeviceName = Printer.DeviceName Then defaultindex = i
    

Next
    
    ComboPrinter.ListIndex = defaultindex


End Sub
