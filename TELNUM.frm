VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form TELNUM 
   Caption         =   "電話リスト"
   ClientHeight    =   7890
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   13260
   ControlBox      =   0   'False
   Icon            =   "TELNUM.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7890
   ScaleWidth      =   13260
   StartUpPosition =   2  '画面の中央
   Begin VB.CommandButton Command_TEL 
      Caption         =   "編集"
      Height          =   735
      Left            =   3120
      Picture         =   "TELNUM.frx":E1F8
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   7
      Top             =   120
      Width           =   975
   End
   Begin VB.CommandButton Command_LOAD 
      Caption         =   "開く"
      Height          =   735
      Left            =   120
      Picture         =   "TELNUM.frx":1C3F0
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   6
      Top             =   120
      Width           =   975
   End
   Begin VB.CommandButton Command_save 
      Caption         =   "保存"
      Height          =   735
      Left            =   1200
      Picture         =   "TELNUM.frx":1C832
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   5
      Top             =   120
      Width           =   975
   End
   Begin VB.CommandButton TELDOWNLOAD 
      Caption         =   "電話番号送信"
      Height          =   735
      Left            =   4200
      Picture         =   "TELNUM.frx":1CC74
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   4
      Top             =   120
      Width           =   1215
   End
   Begin MSComDlg.CommonDialog TELdialog 
      Left            =   7560
      Top             =   5160
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton CMDTEL_RET 
      Caption         =   "戻る"
      Height          =   735
      Left            =   6240
      Picture         =   "TELNUM.frx":1D1FE
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   1
      Top             =   120
      Width           =   1095
   End
   Begin VB.CommandButton CMDTEL_PRINT 
      Caption         =   "印刷"
      DisabledPicture =   "TELNUM.frx":1D640
      Height          =   735
      Left            =   120
      Picture         =   "TELNUM.frx":1D94A
      Style           =   1  'ｸﾞﾗﾌｨｯｸｽ
      TabIndex        =   0
      Top             =   5280
      Visible         =   0   'False
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grdTEL 
      Height          =   3735
      Left            =   120
      TabIndex        =   2
      Top             =   1200
      Width           =   8775
      _ExtentX        =   15478
      _ExtentY        =   6588
      _Version        =   393216
      Rows            =   513
      Cols            =   8
      BackColor       =   12648447
      BackColorFixed  =   16761024
      SelectionMode   =   1
      AllowUserResizing=   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   9
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label LABEL1 
      Caption         =   "「電話番号送信」を実行する時に、室番号の順番に並び替えて送信します"
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   960
      Width           =   6855
   End
End
Attribute VB_Name = "TELNUM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub CMDTEL_PRINT_Click()


    '---------- 印刷の設定ダイアログを表示---------
    'CommonDialog1.Flags = 0
    TELdialog.CancelError = True
    On Error GoTo LEND_CMD_print
    
    Printer.Orientation = 2 'ランドスケープ
    Printer.TrackDefault = True
    TELdialog.Flags = cdlPDNoSelection + cdlPDUseDevModeCopies + cdlPDHidePrintToFile + cdlPDReturnIC '選択したプリンタの名前を返す
    TELdialog.ShowPrinter 'プリンタ設定ダイアログを開く
    
    a = Printer.DeviceName

    NumCopies = TELdialog.Copies
    For pagenumber = 1 To NumCopies


    Screen.MousePointer = vbHourglass


    If GridWidthRate = 0 Then
        grdwidthX = 0
        For X = 0 To 7
            grdwidthX = grdwidthX + grdTEL.ColWidth(X)
        Next
        GridWidthRate = Printer.ScaleWidth / grdwidthX - 0.01 '0.01は右側ラインのため
    End If
    If GridWidthRate > 1 Then GridWidthRate = 1 '　サイズ最大１を超えさせない


    With Printer.Font
    
        .Name = "ＭＳ Ｐゴシック"
        .Size = 8 * GridWidthRate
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
    For Y = 0 To pubTELMaxY
        DX = 1000
        If DY = DYSTART Then
        '---- タイトルを書く ----------
            Printer.CurrentX = DX
            Printer.CurrentY = DY
            Printer.Print "JACKIN 電話設定リスト", Now
            DY = DY + 400
        
                
        End If
        '---- 表を書く ----------
        DX = 1000
        For X = 0 To 7
            Printer.Line (DX, DY)-(DX + grdTEL.ColWidth(X) * GridWidthRate, DY + grdTEL.RowHeight(Y) * GridWidthRate), vbWhite, BF
            Printer.Line (DX, DY)-(DX + grdTEL.ColWidth(X) * GridWidthRate, DY + grdTEL.RowHeight(Y) * GridWidthRate), , B
            Printer.CurrentX = DX + 10
            Printer.CurrentY = DY + 5
            
            grdTEL.Col = X
            grdTEL.Row = Y
            
            
            Printer.Print grdTEL.Text
            
            DoEvents
    
            DX = DX + grdTEL.ColWidth(X) * GridWidthRate
        Next
        DY = DY + grdTEL.RowHeight(0) * GridWidthRate

        If DY > (MAXY - 1000) Then
            DY = DYSTART
            Printer.EndDoc

            With Printer.Font
            
               .Name = "ＭＳ Ｐゴシック"
               .Size = 8 * GridWidthRate
               .Bold = False
            End With

            Printer.Orientation = 2 'ランドスケープ

    
        End If
    
    Next Y

    Printer.EndDoc

    Next pagenumber ' 印刷部数のNEXT


LEND_CMD_print:

    Screen.MousePointer = vbDefault


End Sub

Private Sub CMDTEL_RET_Click()
    
    'AZUMA 追加 START (VER625)
    '列幅をGColWidthに設定
    Call SetGColWidth
    
    '各行の幅をｶｰﾄﾞﾘｽﾄ画面の表に設定
    Call SetCardColWidth(MAIN.grdCard)
    'AZUMA 追加 END (VER625)

    TELNUM.Visible = False

End Sub

'AZUMA 追加 START (VER625)
Private Sub SetGColWidth()
    
    '列幅をGColWidthに設定
    For X = GCroom To GCtellist      '列の幅の設定
        If grdTEL.ColWidth(X) > 0 Then
            '幅が0以外は設定する※ユーザーモードの時に強制的に0にされている場合がある為
            GColWidth(X) = grdTEL.ColWidth(X)
        End If
    Next

End Sub
'AZUMA 追加 END (VER625)


Private Sub Command1_Click()

End Sub

'AZUMA 追加 START (VER624)
Private Sub Command_TEL_Click()
    
    'AZUMA 修正 START (VER625)
    'If TELNUMmouse_row = 0 Then
    '    TELNUMmouse_row = 1
    'End If
    'grdTEL_DblClick
    
    'usrREALTIMESTOP      'AZUMA 削除 (VER638)

    
    SETTEL.Show vbModal
    'AZUMA 修正 END (VER625)
End Sub
'AZUMA 追加 END (VER624)

Private Sub Command_LOAD_Click()
    'AZUMA 修正 START (VER624)
    'response = MsgBox("非接触カードの情報と一緒に読み込みます。よろしいですか？", vbYesNo + vbExclamation)
    'AZUMA 修正 END (VER624)

    MAIN.mnuOpen_Click
    
    'AZUMA 修正 START (VER625)
    'AZUMA 追加 START (VER606)
    '
    ''項目名をコピーする
    'For X = 1 To 7
    '    grdTEL.TextMatrix(0, X) = MAIN.grdCard.TextMatrix(0, X)
    '    DTgrdTEL(X, 0) = MAIN.grdCard.TextMatrix(0, X) '内容をコピーする
    '
    '    'grdTEL.ColWidth(X) = MAIN.grdCard.ColWidth(X)      ’※アカウント種類によって幅は変わるので変更しない    'AZUMA 削除 (VER624)
    'Next
    ''AZUMA 追加 END (VER606)
    Form_Activate
    'AZUMA 修正 END (VER625)

COMMAND_LOAD_END:

End Sub

Private Sub Command_SAVE_Click()
    'AZUMA 修正 START (VER624)
    'response = MsgBox("非接触カードの情報と一緒にセーブします。よろしいですか？", vbYesNo + vbExclamation)
    'If response = vbNo Then
    '   GoTo COMMAND_SAVE_END
    'End If
    'AZUMA 修正 END (VER624)
    
    'AZUMA 追加 START (VER625)
    '列幅をGColWidthに設定
    Call SetGColWidth
    
    '各行の幅をｶｰﾄﾞﾘｽﾄ画面の表に設定
    Call SetCardColWidth(MAIN.grdCard)
    'AZUMA 追加 END (VER625)

    MAIN.mnuSave_Click

COMMAND_SAVE_END:

End Sub

Private Sub Command2_Click()

End Sub

Public Sub Form_Activate()

    'AZUMA 削除 START (VER625)
    ''AZUMA 追加 START (VER606)
    'grdTEL.ColWidth(0) = MAIN.grdCard.ColWidth(0)
    ''AZUMA 追加 END (VER606)
    'AZUMA 削除 END (VER625)
    
    '項目名をコピーする
    For X = 1 To 7
        grdTEL.TextMatrix(0, X) = MAIN.grdCard.TextMatrix(0, X)
        DTgrdTEL(X, 0) = MAIN.grdCard.TextMatrix(0, X) '内容をコピーする
        
        'grdTEL.ColWidth(X) = MAIN.grdCard.ColWidth(X)      'AZUMA 削除 (VER624)
        'AZUMA 削除 START (VER604)
'        If SOPTION.Check9.Value = 1 Then
'            grdTEL.ColWidth(3) = 1500 '電話番号の列は表示する
'            grdTEL.ColWidth(6) = 800 '呼出番号の列は表示する
'        End If
        'AZUMA 削除 END (VER604)
    Next
    'AZUMA 削除 START (VER625)
    ''AZUMA 追加 START (VER624)
    ''列幅の設定
    'grdTEL.ColWidth(0) = 500       '番号列の幅
    'grdTEL.ColWidth(1) = 700       '室番号の幅
    'grdTEL.ColWidth(2) = 1000      '氏名の幅
    'grdTEL.ColWidth(3) = 1200      '電話番号の幅
    'grdTEL.ColWidth(4) = 2000      'ﾌｧﾐﾘｰ表示の幅
    'grdTEL.ColWidth(5) = 800       '備考の幅
    'grdTEL.ColWidth(6) = 1000      '呼出番号の幅
    'grdTEL.ColWidth(7) = 1000      '電話ﾘｽﾄの幅
    ''AZUMA 追加 END (VER624)
    '
    ''番号をセットする
    'For Y = 1 To 500
    '    grdTEL.TextMatrix(Y, 0) = Y  '番号をセットする
    '    DTgrdTEL(0, Y) = Y
    'Next Y
    'AZUMA 削除 END (VER625)
    
    '内容をコピーする
    'AZUMA 修正 START (VER638)
    'For Y = 1 To 2000
    For Y = 1 To K_CARDMAXNUM
    'AZUMA 修正 END (VER638)
        'AZUMA 修正 START (VER611)
        'If ((MAIN.grdCard.TextMatrix(Y, 7)) <> "") And (pubTELMaxY <= 500) Then
        'AZUMA 修正 START (VER638)
        'If ((MAIN.grdCard.TextMatrix(Y, 7)) <> "") And (pubTELMaxY < 500) Then
        If ((MAIN.grdCard.TextMatrix(Y, 7)) <> "") And (pubTELMaxY < K_TELMAXNUM) Then
        'AZUMA 修正 END (VER638)
        'AZUMA 修正 END (VER611)
    
            '-----------　最大数を超えている場合---------
            ' If pubTELMaxY = 500 Then
            '      temp = MsgBox("電話番号ﾘｽﾄに載せられる最大数を超えています", vbOKCancel + vbExclamation)
            '    Exit For
            '  End If
    
            TELY = pubTELMaxY + 1
            'AZUMA 修正 START (VER638)
            'For tempY = 1 To 500
            For tempY = 1 To K_TELMAXNUM
            'AZUMA 修正 END (VER638)
                If DTgrdTEL(1, tempY) = MAIN.grdCard.TextMatrix(Y, 1) Then
                    TELY = tempY
                    GoTo L_TELNUMACTIVE1
                End If
            Next tempY
      
L_TELNUMACTIVE1:

            For X = 1 To 7
                grdTEL.TextMatrix(TELY, X) = MAIN.grdCard.TextMatrix(Y, X) '内容をコピーする
                DTgrdTEL(X, TELY) = MAIN.grdCard.TextMatrix(Y, X)  '内容をコピーする
            Next X
        
            If (TELY = pubTELMaxY + 1) Then
              pubTELMaxY = pubTELMaxY + 1
            End If
        End If


    Next Y

    'AZUMA 削除 START (VER625)
    ''---------------- mainのウインドウにファイル名を追加する--------------
    ''MAIN.Caption = "JACKIN " + pubDestination + pubCARDFilename 'ファイル名を表示              'AZUMA 削除 (VER624)
    'MAIN.Caption = "JACKIN カードリスト" + pubDestination + pubCARDFilename 'ファイル名を表示   'AZUMA 追加 (VER624)
    'TELNUM.Caption = "電話リスト " + pubDestination + pubCARDFilename 'ファイル名を表示
    'AZUMA 削除 END (VER625)

End Sub



'AZUMA 追加 START (VER625)
Private Sub Form_Load()
        
    '電話ﾘｽﾄ画面の各列の幅をSET
    Call SetTelColWidth(grdTEL)
    
    '番号をセットする
    'AZUMA 修正 START (VER638)
    'For Y = 1 To 500
    For Y = 1 To K_TELMAXNUM
    'AZUMA 修正 END (VER638)
        grdTEL.TextMatrix(Y, 0) = Y  '番号をセットする
        DTgrdTEL(0, Y) = Y
    Next Y

End Sub
'AZUMA 追加 END (VER625)


Private Sub Form_Resize()

    If ScaleWidth > 150 Then
        grdTEL.Width = ScaleWidth - 150
    Else
        grdTEL.Width = 0
    End If
    
    If Height > 1400 Then
        'AZUMA 修正 START (VER624)
        'grdTEL.Height = Height - 1400
        grdTEL.Height = Height - grdTEL.Top - 600
        'AZUMA 修正 END (VER624)
    Else
        grdTEL.Height = 0
    End If


End Sub
'AZUMA 追加 START (VER625)
Private Sub Form_Unload(Cancel As Integer)
    CMDTEL_RET_Click
End Sub
'AZUMA 追加 END (VER625)

Private Sub grdTEL_DblClick()
    'AZUMA 追加 START (VER625)
    Dim TELNUMmouse_row As Integer
    Dim TELNUMmouse_col As Integer
    
    TELNUMmouse_row = TELNUM.grdTEL.MouseRow
    TELNUMmouse_col = TELNUM.grdTEL.MouseCol
    'AZUMA 追加 END (VER625)

    If TELNUMmouse_row = 0 Then 'ソート行をﾀﾞﾌﾞﾙｸﾘｯｸしたとき
        Screen.MousePointer = vbHourglass
    
        'sort_mouse_col = TELNUMmouse_col  'コラムの値が狂わないよう別の変数に確保      'AZUMA 削除 (VER625)
        
        'AZUMA 修正 START (VER624)
        'TEMP = MsgBox("この操作を行うとユニットの記憶と食い違いが生じエラーを発生することがあります" + Chr$(13) _
        '            + "ソートを行った場合は" + Chr$(13) _
        '            + "1. 変更したカード登録ファイルを必ずセーブ" + Chr$(13) _
        '            + "2. ソート後に、「設定」→「カード登録情報をユニットに設定」を実行" + Chr$(13) _
        '            + "3. 現在のJACKINユニット内の通行記憶は無効となります" + Chr$(13) _
        '            + "それでもよろしいですか？", vbOKCancel + vbExclamation)
        TEMP = MsgBox("ソートしますか？", vbOKCancel + vbExclamation)   '送信時に室番号で並び替えてから送信するので確認不要
        'AZUMA 修正 END (VER624)
        If TEMP = vbOK Then
    
            'AZUMA 修正 START (VER625)
            'If sort_mouse_col <> 0 Then
            '    grdTEL.Col = sort_mouse_col
            If TELNUMmouse_col <> 0 Then
                grdTEL.Col = TELNUMmouse_col
            'AZUMA 修正 END (VER625)
        
                grdTEL.RowSel = pubTELMaxY
                grdTEL.Row = 1
       
                grdTEL.Rows = pubTELMaxY + 1
         
                '-------------
                If SORTORDERTEL = 0 Then '昇順のとき
        
    
                    grdTEL.Sort = 1   '昇順ソートを行う
                    'AZUMA 修正 START (VER638)
                    'grdTEL.Rows = 501
                    grdTEL.Rows = K_TELMAXNUM + 1
                    'AZUMA 修正 END (VER638)
                    SORTORDERTEL = 1 '次の回は降順
        
                Else
        
                    grdTEL.Sort = 2   '降順ソートを行う
         
                    For Y = 1 To (grdTEL.Rows - 1)
                       If grdTEL.TextMatrix(Y, 1) <> "" Then '部屋番号が設定されている場合
                           pubTELMaxY = Y
                       End If
                    Next Y
         
                    'AZUMA 修正 START (VER638)
                    'grdTEL.Rows = 501
                    grdTEL.Rows = K_TELMAXNUM + 1
                    'AZUMA 修正 END (VER638)
                    SORTORDERTEL = 0 '次の回は昇順
     
                End If
        
        
        
                 grdTEL.Col = 0
                 grdTEL.Row = 0
                 grdTEL.RowSel = 1
                 grdTEL.Row = pubTELMaxY
                ' grdTEL.Text = "ｿｰﾄ→"
    
                'AZUMA 修正 START (VER638)
                'For Y = 1 To 500
                For Y = 1 To K_TELMAXNUM
                'AZUMA 修正 END (VER638)
                    grdTEL.TextMatrix(Y, 0) = Y
                    
                    For X = 1 To grdTEL.Cols - 1 - 1 '時刻情報の行はコピーしない
                        DTgrdTEL(X, Y) = grdTEL.TextMatrix(Y, X)
                    Next
                
                Next
    
            End If
        End If ' MSGBOX OK の　END　IF
    
    Else
    
        'usrREALTIMESTOP     'AZUMA 削除  (VER638)
        SETTEL.Show vbModal
             
    End If
    
    GoTo TELDBLCLICK_END

TELDBLCLICK_ERROR:

    dummy = MsgBox("エラー" + Str(Err.Number) + Error$(Err.Number), vbOKOnly + vbExclamation)
    SETTEL.Visible = True
    SETTEL.Visible = False

TELDBLCLICK_END:
    Screen.MousePointer = vbDefault

End Sub

Public Sub SORTHEYABANGOU()


    grdTEL.Col = 1
    
    grdTEL.RowSel = pubTELMaxY
    grdTEL.Row = 1
   
    grdTEL.Rows = pubTELMaxY + 1
     
'-------------降順ソートを行う
    grdTEL.Sort = 2   '降順ソートを行う
     
    For Y = 1 To (grdTEL.Rows - 1)
        If grdTEL.TextMatrix(Y, 1) <> "" Then '部屋番号が設定されている場合
            pubTELMaxY = Y
        End If
    Next Y
'-------------'昇順のとき
    grdTEL.Rows = pubTELMaxY + 1

    grdTEL.Sort = 1   '昇順ソートを行う
    'AZUMA 修正 START (VER624)
    'grdTEL.Rows = 502
    'AZUMA 修正 START (VER638)
    'grdTEL.Rows = 501
    grdTEL.Rows = K_TELMAXNUM + 1
    'AZUMA 修正 END (VER638)
    'AZUMA 修正 END (VER624)
    
    grdTEL.Col = 0
    grdTEL.Row = 0
    grdTEL.RowSel = 1
    grdTEL.Row = pubTELMaxY
   ' grdTEL.Text = "ｿｰﾄ→"
    
    'AZUMA 修正 START (VER624)
    'grdTEL.Rows = 502
    'AZUMA 修正 END (VER624)
    
    'AZUMA 修正 START (VER638)
    'For Y = 1 To 500
    For Y = 1 To K_TELMAXNUM
    'AZUMA 修正 END (VER638)
        grdTEL.TextMatrix(Y, 0) = Y
        For X = 1 To grdTEL.Cols - 1 - 1 '時刻情報の行はコピーしない
            DTgrdTEL(X, Y) = grdTEL.TextMatrix(Y, X)
        Next
    Next

End Sub


Public Sub TELDOWNLOAD_Click()
    'AZUMA 追加 START　(VER606)
    Dim blnFamily As Boolean
    'AZUMA 追加 START　(VER606)
     'AZUMA 追加 START　(VER647)
    Dim ID As Integer
    'AZUMA 追加 START　(VER647)
   
    'AZUMA 追加 START (VER625)
    If pubCOMSELECT = "" Then
        '未選択
        Call MsgBox("ユニットと接続されていません", vbCritical)
        Exit Sub
    End If
    'AZUMA 追加 START (VER625)
    'AZUMA 修正 START (VER647)
'    'AZUMA 追加 START (VER633)
'    If pubUNITREVISION$(1) = "" Then
'        'ユニット1と接続されていない
'        Call MsgBox("電話番号送信対象のユニット「1」と接続されていません", vbCritical)
'        Exit Sub
'    End If
'    'AZUMA 追加 START (VER633)

    'ユニットが複数ある場合、選択画面を表示する
    SETTELTOUNIT.Show vbModal
    'ユニットIDを取得する
    ID = SETTELTOUNIT.ID
    If ID = 0 Then
        Exit Sub
    End If
    'AZUMA 修正 END (VER647)
    
    If pubTELMaxY = 0 Then ' 何も設定するものが無い場合
        response = MsgBox("何も設定するものがありません", vbOKOnly + vbExclamation)
        
        GoTo L_MNUSETTELUNITEND
    End If
    
    TELNUM.SORTHEYABANGOU  '部屋番号順に並べ替える

    MSGUNITLOAD.Visible = True

    '-------- メッセージの行にメッセージがあるか調べる-------------------
    For Y = 1 To pubTELMaxY
        If DTgrdTEL(4, Y) <> "" Then GoTo L_SETFAMILYMESSAGE:
        
    Next Y
    GoTo L_SETFAMILYMESSAGEEND 'VER603

L_SETFAMILYMESSAGE:
    'AZUMA 修正 START (VER624)
    'pubResponse = MsgBox("メッセージの項目に設定された文字があります。ファミリー表示を設定しますか？", vbYesNo + vbExclamation)
    If pubAcType = 1 Then
        '管理者モードの場合は確認画面を表示する
        pubResponse = MsgBox("メッセージの項目に設定された文字があります。ファミリー表示を設定しますか？", vbYesNo + vbExclamation)
    Else
        'ユーザーモードの場合は無条件でファミリー表示を送信する
        pubResponse = vbYes
    End If
    'AZUMA 修正 END (VER624)
    'AZUMA 修正 START　(VER606)
    'If pubResponse = vbNo Then GoTo L_SETFAMILYMESSAGEEND:
    If pubResponse = vbYes Then
        'ファミリー表示を送る
        blnFamily = True
    Else
        'ファミリー表示を送らない
        blnFamily = False
        GoTo L_SETFAMILYMESSAGEEND:
    End If
    'AZUMA 修正 END　(VER606)

'----------メッセージを最初に調べ、データに追加する---------------
    MESSAGEADR = 2 ' 設定するデータの長さをしらべて電話番号の欄に書き込む
    For Y = 1 To pubTELMaxY
        If DTgrdTEL(4, Y) = "" Then
            pubMESSAGE(Y) = ""  ' メッセージがないときは何も設定しない
            pubMESSAGENUM(Y) = 0
        
        Else
            pubMESSAGE(Y) = DTgrdTEL(4, Y) ' 加工できるように転写する
            '含まれている文字を制御コードに変更する
            '  Public C_FUZAIJIWA$   '"不在時は"            %F
            '　Public C_HEDENWA$     ' "へ電話して下さい"   %T
            '　Public C_GOUSITU$     ' "号室を呼出して下さい" %R
            '　Public C_BANGOUSENTAKU$      '"番号で選択"  %N
             '　Public C_JITAKUKEITAI$      '"自宅携帯"  %J
            MESSAGESYURUI = ""
            If InStr(pubMESSAGE(Y), C_FUZAIJIWA$) = 1 Then  '不在時は□へ電話して下さい　または　不在時は□号室を呼び出して下さい。の場合
                '---------不在時は□へ電話して下さい
                If InStr(pubMESSAGE(Y), C_HEDENWA$) <> 0 Then
                    MESSAGESYURUI = C_HEDENWA$
                    pubMESSAGE(Y) = "%F" + Mid(pubMESSAGE(Y), Len(C_FUZAIJIWA$) + 1, Len(pubMESSAGE(Y)) - Len(C_FUZAIJIWA$) - Len(C_HEDENWA$)) + "%T"
                End If
            
                '---------不在時は□号室を呼び出して下さい
                If InStr(pubMESSAGE(Y), C_GOUSITU$) <> 0 Then
                    MESSAGESYURUI = C_GOUSITU$
                    pubMESSAGE(Y) = "%F" + Mid(pubMESSAGE(Y), Len(C_FUZAIJIWA$) + 1, Len(pubMESSAGE(Y)) - Len(C_FUZAIJIWA$) - Len(C_GOUSITU$)) + "%R"
                End If
            End If
            
            If InStr(pubMESSAGE(Y), C_BANGOUSENTAKU$) = 1 Then  '番号で選択の場合
                '--------番号で選択
                    MESSAGESYURUI = C_BANGOUSENTAKU$
                    pubMESSAGE(Y) = "%N" + Mid(pubMESSAGE(Y), Len(C_BANGOUSENTAKU$) + 1, Len(pubMESSAGE(Y)) - Len(C_BANGOUSENTAKU$))
                      
            End If
            
            'AZUMA 追加 START (VER605)
            If InStr(pubMESSAGE(Y), C_JITAKUKEITAI$) = 1 Then  '自宅携帯の場合
                '--------自宅携帯
                    MESSAGESYURUI = C_JITAKUKEITAI$
                    pubMESSAGE(Y) = "%J" + Mid(pubMESSAGE(Y), Len(C_JITAKUKEITAI$) + 1, Len(pubMESSAGE(Y)) - Len(C_JITAKUKEITAI$))
                      
            End If
            'AZUMA 追加 END (VER605)
            
            If (Len(pubMESSAGE(Y)) Mod 2) = 1 Then '奇数の場合はCHECKSUM計算のために偶数にしてメッセージ最後にスペースをつける
                    pubMESSAGE(Y) = pubMESSAGE(Y) + " "
            End If


            
            
          '  DTgrdTEL(5, Y) = pubMESSAGE(Y)
          '  grdTEL.TextMatrix(Y, 5) = pubMESSAGE(Y)
          '  DTgrdTEL(7, Y) = MESSAGEADR   デバッグ目的
          '  grdTEL.TextMatrix(Y, 7) = MESSAGEADR デバッグ目的
            dummy = DoEvents() '割り込みルーチンを処理
            pubMESSAGENUM(Y) = MESSAGEADR
            MESSAGEADR = MESSAGEADR + Len(pubMESSAGE(Y)) + 4 '　最初の、長さ2バイト、行番号2バイト(1-512)のために4バイト追加
            'AZUMA 追加 START (VER627)
            If MESSAGEADR >= 16384 Then
                Call MsgBox("ファミリー表示に設定可能なデータ容量（最大16384ﾊﾞｲﾄ)を超えている為、ユニットに送信できません(" & Str(Y) & "番)", vbCritical)
                GoTo L_MNUSETTELUNITEND
            End If
            'AZUMA 追加 END (VER627)
            pubMESSAGEMAXY = Y
            
        End If
    Next Y
    pubMESSAGENUM(Y) = MESSAGEADR  '最終マーク書き込み用にアドレスを設定しておく


L_SETFAMILYMESSAGEEND:

    '------電話番号を設定する----------------------------------------------------------------------------------------------------------
    'AZUMA 修正 START (VER624)
    'pubResponse = MsgBox("このコマンドを実行すると、装置の電話番号設定を全て書き換えてしまいます。 それでもよろしいですか？", vbYesNo + vbExclamation)
    pubResponse = MsgBox("ユニットに設定されている電話番号データを消去して上書きします。よろしいですか？", vbYesNo + vbExclamation)
    'AZUMA 修正 END (VER624)
    If pubResponse = vbNo Then GoTo L_MNUSETTELUNITEND
        
    MSGUNITLOAD.Label1.Caption = "電話番号を設定しています"

    '------電話番号を設定する
    'ID = 1     'AZUMA 削除 (VER647)
    If Left$(pubUNITREVISION$(ID), 1) = "T" Then  '電話番号を設定する。最後にセーブを書ける
        
        '電話番号を設定する。
        '部屋番号に数字以外が含まれていないか調べる
        On Error GoTo L_HEYABANGOUERROR
        'AZUMA 修正 START (VER638)
        'For Y = 1 To 500
        For Y = 1 To K_TELMAXNUM
        'AZUMA 修正 END (VER638)
           dummy = Val(DTgrdTEL(1, Y)) 'エラーを起こさないか調べる
        Next Y
        GoTo L_HEYABANGOUEND
         
L_HEYABANGOUERROR:
        MsgBox (Str(Y) + "番の部屋番号が異常です")
        GoTo L_MNUSETTELUNITEND
L_HEYABANGOUEND:
        '------------------------------------------------------------
        '呼び出し番号に数字以外が含まれていないか調べる
        On Error GoTo L_YOBIDASHIBANGOUERROR
        'AZUMA 修正 START (VER638)
        'For Y = 1 To 500
        For Y = 1 To K_TELMAXNUM
        'AZUMA 修正 END (VER638)
           temp2 = Val(DTgrdTEL(6, Y)) 'エラーを起こさないか調べる
        Next Y
        GoTo L_YOBIDASHIBANGOUEND
         
L_YOBIDASHIBANGOUERROR:
        MsgBox (Str(Y) + "番の呼び出し番号が異常です")
        GoTo L_MNUSETTELUNITEND
L_YOBIDASHIBANGOUEND:
        '------------------------------------------------------------
        '  電話番号を設定する前にソートを行い　部屋番号順に並べ替える
        On Error GoTo 0
        TELNUM.Form_Activate
        
        TELNUM.SORTHEYABANGOU  '部屋番号で電話ﾘｽﾄを並べ替える
        
        
        '電話番号に数字以外が含まれていないか調べる
        On Error GoTo 0
        On Error GoTo L_DENWABANGOUERROR
        'AZUMA 修正 START (VER638)
        'For Y = 1 To 500
        For Y = 1 To K_TELMAXNUM
        'AZUMA 修正 END (VER638)
            For j = 1 To Len(DTgrdTEL(3, Y))
                TEMP = Mid(DTgrdTEL(3, Y), j, 1)
                If ((TEMP = "-") Or (TEMP = " ") Or _
                    ((Asc(TEMP) >= Asc("0")) And (Asc(TEMP) <= Asc("9")))) Then 'エラーを起こさないか調べる
                Else
                    GoTo L_DENWABANGOUERROR
                End If
            Next j
        Next Y
        GoTo L_DENWABANGOUEND
         
L_DENWABANGOUERROR:
        MsgBox (Str(Y) + "番の電話番号が異常です")
        GoTo L_MNUSETTELUNITEND
L_DENWABANGOUEND:
        
       '---------電話番号のダウンロードを開始する
       '     case 0x62:      //98  ADD A TEL NO.
       '                     /*    '    ;      Ｐ→Ｃ： 「@ UNITID 98  ; 3BYTE
       '                                     //  記憶番号 　２バイト   番号が0000の場合は電話番号メモリをALLクリア
       '                                     //　00　B7-B4　設定番号　1000の位　　B3-B0　設定番号　100の位
       '                                     //　01　B7-B4　設定番号　  10の位　　B3-B0　設定番号　  1の位
       '                                     //　02　B7-B4　呼出番号　1000の位　　B3-B0　呼出番号　100の位
       '                                     //　03　B7-B4　呼出番号　  10の位　　B3-B0　呼出番号　  1の位
       '                                     //　04-11　電話番号　B7-B4、B3-B0の順に格納　最後にF
       '                                     //　12-13　メッセージを記憶しているアドレス　0x0000-0x3fff 上位下位の順
       '                                     //　14-15　予備              TOTAL　16バイト
                                ';           <check sum>                2BYTE  00-15のチェックサム
                                ';          Ｃ→Ｐ： 「！ UNITID 49      OK
    
    
 
        ReDim SENDDATA(6) As Byte
        On Error GoTo 0
    
        '---電話番号記憶を消す
        'AZUMA 修正 START (VER645)
        'MAIN.MSComm.Output = "@" + Chr$(ID) + Chr$(98) + Chr$(&HFF) + Chr$(&HFF) + _
            Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + _
            Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + _
            Chr$(&HFF) + Chr$(&HFF)                                    '記憶番号2バイト＋内容16バイト＋CHECK　SUM
        MAIN.MSComm.Output = "@" + Chr$(ID) + C_SETTEL$ + Chr$(&HFF) + Chr$(&HFF) + _
            Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + _
            Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + Chr$(0) + _
            Chr$(&HFF) + Chr$(&HFF)                                    '記憶番号2バイト＋内容16バイト＋CHECK　SUM
        'AZUMA 修正 END (VER645)

        usrRECDATA
    
        If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合
        
            GoTo L_MNUSETTELUNITERROR
        End If
 
        ReDim SENDDATA(19) As Byte
        For i = 0 To 19
            SENDDATA(i) = 0
        Next i
        'AZUMA 修正 START (VER647)
        'TEMP = 10 * Val(Left$(Right$(pubUNITREVISION$(1), 4), 2))
        TEMP = 10 * Val(Left$(Right$(pubUNITREVISION$(ID), 4), 2))
        'AZUMA 修正 END (VER647)
        If pubTELMaxY > M_TELTOUROKUMAX(ID) Then
             response = MsgBox("この装置に設定できる電話番号の最大数は" + Str(M_TELTOUROKUMAX(ID)) + "です。契約をご確認ください。", vbInformation + vbYes)
             GoTo L_MNUSETTELUNITERROR
        End If
        
        Dim checksum As Integer
        MSGUNITLOAD.ProgressBar1.Value = 0
        MSGUNITLOAD.ProgressBar1.Min = 0
        If pubTELMaxY <> 0 Then
           MSGUNITLOAD.ProgressBar1.Max = pubTELMaxY
        Else
           MSGUNITLOAD.ProgressBar1.Max = 1
        End If
        FGETACCESSRECORD = 6 'OKを受信したらすぐに返るようにする
        For Y = 1 To pubTELMaxY
            
            '------------------ PROGRESS BAR に状況を表示
               
            MSGUNITLOAD.ProgressBar1.Value = Y

            
            If ((DTgrdTEL(1, Y) <> "") And (DTgrdTEL(3, Y) <> "")) Then
                '-----記憶番号------------
                'AZUMA 修正 START　(VER606)
                'SENDDATA(0) = Int((Y - 1) / 256) '//  記憶番号 　２バイト   番号が0000の場合は電話番号メモリをALLクリア
                SENDDATA(0) = Int((Y - 1) \ 256) '//  記憶番号 　２バイト   番号が0000の場合は電話番号メモリをALLクリア
                'AZUMA 修正 END　(VER606)
                SENDDATA(1) = Int((Y - 1) Mod 256)
                '-----部屋番号------------
                TEMP = Val(DTgrdTEL(1, Y)) '部屋番号をセット
                SENDDATA(2) = Int(TEMP / 1000) * 16 + Int((TEMP Mod 1000) / 100) '//　00　B7-B4　設定番号　1000の位　　B3-B0　設定番号　100の位
                TEMP = TEMP Mod 100
                SENDDATA(3) = Int(TEMP / 10) * 16 + Int(TEMP Mod 10) '//　00　B7-B4　設定番号　1000の位　　B3-B0　設定番号　100の位
                '-----呼出番号------------
                TEMP = Val(DTgrdTEL(6, Y)) '呼出番号をセット
                If TEMP <> 0 Then
                    SENDDATA(4) = Int(TEMP / 1000) * 16 + Int((TEMP Mod 1000) / 100) '//　00　B7-B4　設定番号　1000の位　　B3-B0　設定番号　100の位
                    TEMP = TEMP Mod 100
                    SENDDATA(5) = Int(TEMP / 10) * 16 + Int(TEMP Mod 10) '//　00　B7-B4　設定番号　1000の位　　B3-B0　設定番号　100の位
                Else
                    SENDDATA(4) = SENDDATA(2)
                    SENDDATA(5) = SENDDATA(3)
                End If
                '-----電話番号------------
                For i = 6 To 13
                    SENDDATA(i) = &HFF  '終わりのマークをつける
                Next i
                
                i = 0
                For j = 1 To Len(DTgrdTEL(3, Y))
                    TEMP = Asc(Mid(DTgrdTEL(3, Y), j, 1))
                    If TEMP <> Asc("-") Then
                        If (TEMP >= Asc("0")) And (TEMP <= Asc("9")) Then
                            TEMP = TEMP Mod 16
                    
                            If (i Mod 2) = 0 Then
                                SENDDATA(6 + Int(i / 2)) = TEMP * 16 + SENDDATA(6 + Int(i / 2)) Mod 16
                            Else
                                SENDDATA(6 + Int(i / 2)) = TEMP + (SENDDATA(6 + Int(i / 2)) \ 16) * 16
                            End If
                        End If
                        i = i + 1
                    End If
                Next j
                If pubMESSAGENUM(Y) = "" Then  'VER603
                    SENDDATA(14) = 0
                    SENDDATA(15) = 0
                Else
                    SENDDATA(14) = pubMESSAGENUM(Y) \ 256 'メッセージが入っているアドレスをセット　上位
                    SENDDATA(15) = pubMESSAGENUM(Y) Mod 256   'メッセージが入っているアドレスをセット　下位
                End If
                SENDDATA(16) = 0  'オプションはゼロにする
                SENDDATA(17) = 1  'リレーを設定する
                checksumMSB = 0
                checksumLSB = 0
                For i = 0 To 17 Step 2
                    checksumMSB = checksumMSB Xor SENDDATA(i)
                    checksumLSB = checksumLSB Xor SENDDATA(i + 1)
    
                Next i
                SENDDATA(18) = checksumMSB     'check sum 設定
                SENDDATA(19) = checksumLSB     'check sum 設定
                    
                'AZUMA 追加 START (VER638)
                'コマンド送信前に10ms待つ
                Wait10ms (1)
                'AZUMA 追加 END (VER638)
                
                'AZUMA 修正 START (VER645)
                'MAIN.MSComm.Output = "@" + Chr$(ID) + Chr$(98)
                MAIN.MSComm.Output = "@" + Chr$(ID) + C_SETTEL$
                'AZUMA 修正 END (VER645)
                MAIN.MSComm.Output = SENDDATA

                usrRECDATA
    
                If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合

                    GoTo L_MNUSETTELUNITERROR
                End If
            End If
        Next Y
        FGETACCESSRECORD = 0
        '---------最後にセーブを書ける
        'AZUMA 修正 START (VER645)
        'MAIN.MSComm.Output = "@" + Chr$(ID) + Chr$(100)     '100はｾｰﾌﾞALLのためのｶｽﾀﾏｲｽﾞｺﾏﾝﾄﾞ
        MAIN.MSComm.Output = "@" + Chr$(ID) + C_SAVE$     '100はｾｰﾌﾞALLのためのｶｽﾀﾏｲｽﾞｺﾏﾝﾄﾞ
        'AZUMA 修正 END (VER645)
        usrRECDATA
        'AZUMA 修正 START　(VER624)
        'response = MsgBox(pubUNITIDNAME$(ID) + "に正常に電話番号情報を設定しました", vbInformation + vbYes)
        If pubAcType = 1 Then
            '管理者モードは常にメッセージを表示する
            response = MsgBox(pubUNITIDNAME$(ID) + "に電話番号データを設定しました", vbInformation + vbYes)
        Else
            'ユーザーモード
            If blnFamily = False Then
                'ユーザーモードは電話番号とファミリー表示の確認メッセージを1回だけ表示する為、ファミリー表示がない時はここで表示する
                response = MsgBox(pubUNITIDNAME$(ID) + "に電話番号データを設定しました", vbInformation + vbYes)
            End If
        End If
        'AZUMA 修正 END　(VER624)
    End If
        
    GoTo L_MNUSETTELUNITEND
         
    '---------------------------------------------

L_MNUSETTELUNITERROR:
    'AZUMA 修正 START (VER648)
'    response = MsgBox(pubUNITIDNAME$(ID) + "に電話番号データを設定できませんでした" + vbcr + "続行しますか？", vbExclamation + vbYesNo)
'    If response = vbNo Then
'        MSGUNITLOAD.Visible = False
'        FGETACCESSRECORD = 0
'
'        GoTo L_TELDOWNLOADEND
'    End If
    response = MsgBox(pubUNITIDNAME$(ID) + "に電話番号データを設定できませんでした" & vbCrLf & "オプション画面の「応答時間」を追加して再度実行して下さい｡", vbCritical)
    response = vbNo
    MSGUNITLOAD.Visible = False
    FGETACCESSRECORD = 0
       
    GoTo L_TELDOWNLOADEND
    'AZUMA 修正 END (VER648)

L_MNUSETTELUNITEND:

    MSGUNITLOAD.Visible = False
    FGETACCESSRECORD = 0
    'AZUMA 追加 START　(VER606)
    If Val(pubTELMaxY) = 0 Then
        '何も設定されていない時
        GoTo L_TELDOWNLOADEND
    End If
    If blnFamily = False Then
        'ファミリー表示は設定しない時
        GoTo L_TELDOWNLOADEND
    End If
    'AZUMA 追加 END　(VER606)
    
    '---------------------------------------------
'       //99  ADD FAMILY NAME
'                              /*    '    ;      Ｐ→Ｃ： 「@ UNITID 99 ff ; 4BYTE
'                                              //1  ﾒﾓﾘｱﾄﾞﾚｽ 　２バイト   0ｘ0000-0ｘ3FFF
'                                              //2  ﾃﾞｰﾀ長　 　2バイト   0ｘ00-0ｘ100   必ず偶数 最初に部屋番号2バイト　最後にCR+LF2バイト
'                                              //3  部屋番号　　　2バイト
'                                              //4　ﾃﾞｰﾀ　　　 長さはデータ長に従う   必ず偶数の数
'                                  ';           <check sum>                2BYTE  1-3のチェックサム
'
'
'                                  ';          Ｃ→Ｐ： 「！ UNITID 49      OK

    On Error GoTo L_MNUSETMESSAGEERROR
    
    MSGUNITLOAD.ProgressBar1.Value = 0
    MSGUNITLOAD.ProgressBar1.Min = 0
    If pubTELMaxY <> 0 Then
       MSGUNITLOAD.ProgressBar1.Max = pubTELMaxY
    Else
       MSGUNITLOAD.ProgressBar1.Max = 1
    End If
    FGETACCESSRECORD = 6 'OKを受信したらすぐに返るようにする
    For Y = 1 To pubTELMaxY
        If pubMESSAGE(Y) <> "" Then
            MESSAGELENGTH = Len(pubMESSAGE(Y)) + 2  '最初に部屋番号2バイト
            
            '-----末尾にはFFFFをつけて終了にする------------
            If Y = pubMESSAGEMAXY Then
                ReDim SENDDATA(5 + MESSAGELENGTH + 2) As Byte
            Else
                ReDim SENDDATA(5 + MESSAGELENGTH) As Byte
            
            End If
            '------------------ PROGRESS BAR に状況を表示
            MSGUNITLOAD.Visible = True
            MSGUNITLOAD.Label1.Caption = "ファミリー表示を設定しています"

            MSGUNITLOAD.ProgressBar1.Value = Y
                
            If ((DTgrdTEL(1, Y) <> "") And (DTgrdTEL(3, Y) <> "")) Then
                '-----メモリアドレス------------
                SENDDATA(0) = pubMESSAGENUM(Y) \ 256    '//  メッセージメモリアドレス 　２バイト
                SENDDATA(1) = pubMESSAGENUM(Y) Mod 256
                '-----データー長------------
                If Y = pubMESSAGEMAXY Then
                    'AZUMA 修正 START　(VER606)
                    'SENDDATA(2) = (MESSAGELENGTH + 2) / 256 '//  データ長さ　0-0x100
                    SENDDATA(2) = (MESSAGELENGTH + 2) \ 256 '//  データ長さ　0-0x100
                    'AZUMA 修正 END　(VER606)
                    SENDDATA(3) = (MESSAGELENGTH + 2) Mod 256
                Else
                    'AZUMA 修正 START　(VER606)
                    'SENDDATA(2) = (MESSAGELENGTH) / 256 '//  データ長さ　0-0x100
                    SENDDATA(2) = (MESSAGELENGTH) \ 256 '//  データ長さ　0-0x100
                    'AZUMA 修正 END　(VER606)
                    SENDDATA(3) = (MESSAGELENGTH) Mod 256
                End If
                '-----部屋番号------------
                'AZUMA 修正 START　(VER606)
                'SENDDATA(4) = Int(Val(DTgrdTEL(1, Y)) / 256) '//　00　B7-B4　設定番号　1000の位　　B3-B0　設定番号　100の位
                SENDDATA(4) = Int(Val(DTgrdTEL(1, Y)) \ 256) '//　00　B7-B4　設定番号　1000の位　　B3-B0　設定番号　100の位
                'AZUMA 修正 END　(VER606)
                SENDDATA(5) = Int(Val(DTgrdTEL(1, Y)) Mod 256) '//　00　B7-B4　設定番号　1000の位　　B3-B0　設定番号　100の位
                '-----メッセージ------------
                For i = 1 To MESSAGELENGTH - 2
                    SENDDATA(5 + i) = Asc(Mid(pubMESSAGE(Y), i, 1))
                Next
                '-----末尾にはFFFFをつけて終了にする------------
                If Y = pubMESSAGEMAXY Then
                
                     SENDDATA(5 + i) = &HFF
                     SENDDATA(5 + i + 1) = &HFF
                        
                End If
                '----------- CHECKSUM 設定
                checksumMSB = 0
                checksumLSB = 0
                '-----末尾にはFFFFをつけて終了にするためチェックサムも＋２------------
                If Y = pubMESSAGEMAXY Then
                    For i = 0 To (4 + MESSAGELENGTH - 2 + 2) Step 2    '終了マークの場合は＋２
                        checksumMSB = checksumMSB Xor SENDDATA(i)
                        checksumLSB = checksumLSB Xor SENDDATA(i + 1)
    
                    Next i
                        SENDDATA(MESSAGELENGTH + 4 + 2) = checksumMSB   'check sum 設定
                        SENDDATA(MESSAGELENGTH + 5 + 2) = checksumLSB   'check sum 設定
                Else
                    For i = 0 To (4 + MESSAGELENGTH - 2) Step 2
                        checksumMSB = checksumMSB Xor SENDDATA(i)
                        checksumLSB = checksumLSB Xor SENDDATA(i + 1)
    
                    Next i
                    SENDDATA(MESSAGELENGTH + 4) = checksumMSB     'check sum 設定
                    SENDDATA(MESSAGELENGTH + 5) = checksumLSB     'check sum 設定
                End If
                    
                'AZUMA 追加 START (VER638)
                'コマンド送信前に10ms待つ
                Wait10ms (1)
                'AZUMA 追加 END (VER638)
                
                'AZUMA 修正 START (VER645)
                'MAIN.MSComm.Output = "@" + Chr$(ID) + Chr$(99) + Chr$(&HFF)
                MAIN.MSComm.Output = "@" + Chr$(ID) + C_SETFAMILY$ + Chr$(&HFF)
                'AZUMA 修正 END (VER645)
                MAIN.MSComm.Output = SENDDATA
                
                '受信待ち
                usrRECDATA
        
                If pubRCVCMD <> 100 Or pubRCVDATA(0) <> CCMD_OK Then 'C_CLEARTAGDATABASEに応答が異常の場合
    
                    GoTo L_MNUSETMESSAGEERROR
                End If
             End If
        End If
    Next Y
    '------------------------------------------------
    
    'AZUMA 修正 START　(VER624)
    'response = MsgBox(pubUNITIDNAME$(ID) + "に正常にファミリー表示メッセージを設定しました", vbInformation + vbYes)
    If pubAcType = 1 Then
        '管理者モードの時
        response = MsgBox(pubUNITIDNAME$(ID) + "に正常にファミリー表示メッセージを設定しました", vbInformation + vbYes)
    Else
        'ユーザーモードは電話番号とファミリー表示を分けて送信しない為、メッセージは「電話番号を設定しました」の1回のみ表示
        response = MsgBox(pubUNITIDNAME$(ID) + "に正常に電話番号データを設定しました", vbInformation + vbYes)
    End If
    'AZUMA 修正 END　(VER624)
    
    GoTo L_MNUSETMESSAGEEND
     
    '---------------------------------------------

L_MNUSETMESSAGEERROR:
    'AZUMA 修正 START　(VER624)
    'response = MsgBox(pubUNITIDNAME$(ID) + "にファミリー表示メッセージを設定できませんでした", vbExclamation + vbOKOnly)
    If pubAcType = 1 Then
        '管理者モードの時
        response = MsgBox(pubUNITIDNAME$(ID) + "にファミリー表示メッセージを設定できませんでした", vbExclamation + vbOKOnly)
    End If
    'AZUMA 修正 END　(VER624)

L_MNUSETMESSAGEEND:

    MSGUNITLOAD.Visible = False
    FGETACCESSRECORD = 0




L_TELDOWNLOADEND:


End Sub
