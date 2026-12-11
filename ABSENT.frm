VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Begin VB.Form ABSENT 
   Caption         =   "出退社表示"
   ClientHeight    =   4965
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8340
   Icon            =   "ABSENT.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4965
   ScaleWidth      =   8340
   ShowInTaskbar   =   0   'False
   Begin MSFlexGridLib.MSFlexGrid ABSENTGRID 
      Height          =   4935
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8295
      _ExtentX        =   14631
      _ExtentY        =   8705
      _Version        =   393216
      Rows            =   4
      Cols            =   4
      FixedCols       =   0
      WordWrap        =   -1  'True
      ScrollTrack     =   -1  'True
      FocusRect       =   2
      GridLines       =   3
      GridLinesFixed  =   3
      AllowUserResizing=   3
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "ＭＳ Ｐゴシック"
         Size            =   36
         Charset         =   128
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
End
Attribute VB_Name = "ABSENT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'*************************************************************
'*
'*      出退社画面をダブルクリックしたとき
'*  ACTION:表示を変更できる画面（SETABSENT）を表示する
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：2001.12.28   変更：
'*************************************************************



Private Sub ABSENTGRID_DblClick()

If ABSENTGRID.MouseRow = 0 Then GoTo L_ABSENTGRIDEND '最上の位置でのクリックはキャンセル

 pubTRANSTAGPOS = Int((ABSENTGRID.MouseRow - 1) / 2) * ABSENTGRID.Cols + ABSENTGRID.MouseCol + 1

If pubTRANSTAGPOS > pubCARDMaxY Then GoTo L_ABSENTGRIDEND '登録カード最大数より大きいところをクリックしたときはキャンセル

'----- 設定可能なユニットを追加------
            SETABSENT.Combo1.Clear
            
        COMBOINDEX = 0
        For i = 1 To 16
          If pubUNITREVISION$(i) <> "" Then
             SETABSENT.Combo1.AddItem pubUNITIDNAME$(i)
             COMBOINDEX = COMBOINDEX + 1
          End If
        Next

ABSENTGRID.Col = ABSENTGRID.MouseCol
ABSENTGRID.Row = 2 * Int((ABSENTGRID.MouseRow + 1) / 2)
tempcolor = ABSENT.ABSENTGRID.CellBackColor

' If tempcolor = vbGreen Then '出社の場合
'  SETABSENT.Option1.Value = True
' End If
' If tempcolor = vbRed Then '退社の場合
'  SETABSENT.Option2.Value = True
' End If
' If tempcolor = vbWhite Then '未出社の場合
'  SETABSENT.Option3.Value = True
' End If


tempchr$ = ABSENTGRID.Text
If Len(tempchr$) > 5 Then
'  SETABSENT.Text1 = Format(pubABSENTDATE$(pubTRANSTAGPOS), "hh:nn")
  SETABSENT.Text1 = Right$(tempchr$, 5)
  If pubABSENTUNIT(pubTRANSTAGPOS) >= 0 Then
  SETABSENT.Combo1.ListIndex = pubABSENTUNIT(pubTRANSTAGPOS) - 1
  End If
Else
  SETABSENT.Text1 = ""

End If

SETABSENT.Show vbModal '出退社設定を表示する


L_ABSENTGRIDEND:

End Sub
'*************************************************************
'*
'*      出退社画面を読みこんだとき
'*  ACTION:画面の設定
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：2001.12.28   変更：
'*************************************************************
Public Sub Form_Load()


'GRIDの列数を設定する
TEMP = Val(SOPTION.Text_ABSENTGRID_COLS.Text)

If TEMP > 99 Or TEMP = 0 Then TEMP = 4   'デフォルトの値を設定する
 
 ABSENTGRID.Cols = TEMP  ' 出退社表示システムの列数設定
 
ABSENTGRID.Rows = 2 * Int(pubCARDMaxY / ABSENTGRID.Cols) + 3

    For i = 0 To (ABSENTGRID.Cols - 1)
       ABSENT.ABSENTGRID.ColWidth(i) = Val(GetSetting("JACKIN", "ABSENT", "ABSENTGRIDCOLWIDTH" + Str(i), 3060))
    Next

'******** 時刻　ユニットの行を12ポイントに設定　*****

For IY = 0 To ABSENTGRID.Rows Step 2
    ABSENTGRID.Row = IY
    For IX = 0 To ABSENTGRID.Cols - 1
     ABSENTGRID.Col = IX
     ABSENTGRID.CellFontSize = 12  '時刻のセルの表示サイズを１２ポイントにする
    Next IX
    ABSENTGRID.RowHeight(IY) = 300
Next IY


For Y = 1 To pubCARDMaxY

 IY = 1 + 2 * Int((Y - 1) / ABSENTGRID.Cols)
 IX = ((Y - 1) Mod ABSENTGRID.Cols)

 ABSENTGRID.TextMatrix(IY, IX) = DTgrdCARD(2, Y)  '名前の部分を書き写す
 
Next Y

Screen.MousePointer = vbDefault 'マウスを通常表示にもどす


End Sub

'*************************************************************
'*
'*      出退社画面サイズを変更したとき
'*  ACTION:グリッドのサイズ変更
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：2001.12.28   変更：
'*************************************************************

Private Sub Form_Resize()

    If ScaleWidth > 100 Then
        ABSENTGRID.Width = ScaleWidth - 50
    Else
        ABSENTGRID.Width = 0
    End If
    
'---------
    If Height > 1000 Then
        ABSENTGRID.Height = Height - 550
    Else
        ABSENTGRID.Height = 0
    End If

End Sub

'*************************************************************
'*
'*      出退社画面を消そうとしたとき
'*  ACTION:グリッドのコラムサイズを記憶する
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：2001.12.28   変更：
'*************************************************************

Private Sub Form_Unload(Cancel As Integer)


'------------------ 出退社表示の記憶---------------
SaveSetting "JACKIN", "SOPTION", "Text_ABSENTGRID_COLS", SOPTION.Text_ABSENTGRID_COLS.Text  '出退社表示表示列数を書き込む

    
    ABSENT.ABSENTGRID.Cols = Val(SOPTION.Text_ABSENTGRID_COLS.Text) ' 出退社表示システムの列数設定
    For i = 0 To (ABSENT.ABSENTGRID.Cols - 1)
       SaveSetting "JACKIN", "ABSENT", "ABSENTGRIDCOLWIDTH" + Str(i), ABSENT.ABSENTGRID.ColWidth(i)
    Next i
 
 Cancel = 1 '画面を消さない
 
 ABSENT.Visible = False
 response = MsgBox("完全にJACKINを終了しますか？", vbYesNo + vbExclamation)

 If response = vbYes Then End
 
End Sub


'*************************************************************
'*
'*      出退社画面の表示を設定する
'*  ACTION:UNITからデーターベースを読みこむ
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：2001.12.28   変更：
'*************************************************************
Public Sub pubSETABSENTGRID()

    For Y = 1 To pubCARDMaxY '全てのカードの通行記憶を再設定する
    
    
    pubNOWDATE$ = GetSetting("JACKIN", "ABSENT", "pubABSENTDATE" + Str(Y), "")
    pubUnitNo = Val(GetSetting("JACKIN", "ABSENT", "pubUNITNo" + Str(Y), ""))
    
        If Format(pubNOWDATE$, "yyyy/mm/dd") = Format(Now, "yyyy/mm/dd") Then
            pubTRANSTAGPOS = Y
            pubSETABSENTGRIDCELL  '出退社表示　在室表示を書き換える

        End If '日付
    Next Y

End Sub

'**************************************************************
'
'   各セルの設定を行う
'
'　　IN:pubTRANSTAGPOS（カード登録ファイルにおける位置番号　上から1,2,3）
'       pubNOWDATE$    (アクセス時刻）
'　　　 pubUnitNo      (ユニットの番号　１から１６）
'*   著者：KSC  作成：2001.12.28   変更：
'**************************************************************

Public Sub pubSETABSENTGRIDCELL()
 If pubUnitNo > 0 And pubUnitNo <= 16 Then ' pubUnitNo が１から１６であること
  If pubTRANSTAGPOS <> 0 And Format(pubNOWDATE$, "yyyy/mm/dd") = Format(Now, "yyyy/mm/dd") _
        And Format(pubNOWDATE$, "hh:nn:ss") > Format(pubABSENTDATE$(pubTRANSTAGPOS), "hh:nn:ss") Then
                                        '日にちと有効なカードでありﾀｸﾞの前のｱｸｾｽより新しいとき

     If pubTRANSTAGPOS <= pubCARDMaxY Then 'タグの番号が範囲内であること
        
        pubABSENTDATE$(pubTRANSTAGPOS) = pubNOWDATE$
        pubABSENTUNIT(pubTRANSTAGPOS) = pubUnitNo
        
    If F_temporaly_pubSETABSENTGRIDCELL <> vbYes Then
        SaveSetting "JACKIN", "ABSENT", "pubABSENTDATE" + Str(pubTRANSTAGPOS), pubNOWDATE$
        SaveSetting "JACKIN", "ABSENT", "pubUNITNo" + Str(pubTRANSTAGPOS), Str(pubUnitNo)
    End If
       F_temporaly_pubSETABSENTGRIDCELL = 0
       
        '----- 在室表示を書き換える-----
            ROOM.ROOMGRID.Row = pubTRANSTAGPOS
            For IX = 1 To ROOM.ROOMGRID.Cols - 1
             ROOM.ROOMGRID.Col = IX
             ROOM.ROOMGRID.Text = ""
             ROOM.ROOMGRID.CellBackColor = vbWhite
            Next IX
            
             ROOM.ROOMGRID.Col = pubROOMGRIDCOLCHANGE(pubUnitNo)
             ROOM.ROOMGRID.CellAlignment = flexAlignCenterCenter '表示を中央の中央にする
             ROOM.ROOMGRID.CellBackColor = vbGreen
             ROOM.ROOMGRID.Text = Format(pubNOWDATE$, "hh:nn")
             
             '-------- 在室人員を計算する-----
           For tempx = 1 To ROOM.ROOMGRID.Cols - 1
             TEMP = 0
             For tempY = 1 To ROOM.ROOMGRID.Rows - 2
                If ROOM.ROOMGRID.TextMatrix(tempY, tempx) <> "" Then '何か文字があるとき
                 TEMP = TEMP + 1
                End If
             Next tempY
               ROOM.ROOMGRID.Col = tempx
               ROOM.ROOMGRID.Row = ROOM.ROOMGRID.Rows - 1
               ROOM.ROOMGRID.CellBackColor = &H8000000F
               ROOM.ROOMGRID.CellAlignment = flexAlignCenterCenter '表示を中央の中央にする
               ROOM.ROOMGRID.Text = Str(TEMP)
           Next tempx
        '----- 出退社表示を書き換える-----
  
 
            ABSENT.ABSENTGRID.Row = 2 * Int((pubTRANSTAGPOS - 1) / ABSENT.ABSENTGRID.Cols) + 1
            ABSENT.ABSENTGRID.Col = (pubTRANSTAGPOS - 1) Mod ABSENT.ABSENTGRID.Cols

            SOPTION.ABSENTUNITGRID.Col = 2 '色をゲット
            SOPTION.ABSENTUNITGRID.Row = Abs(pubUnitNo - 1) '色をゲット
            TEMP = SOPTION.ABSENTUNITGRID.CellBackColor

             If SOPTION.ABSENTUNITGRID.TextMatrix(pubUnitNo - 1, 1) = "－" Then
              ABSENT.ABSENTGRID.CellBackColor = vbWhite
               ABSENT.ABSENTGRID.Row = ABSENT.ABSENTGRID.Row + 1
              ABSENT.ABSENTGRID.CellBackColor = vbWhite
            End If
  
             If SOPTION.ABSENTUNITGRID.TextMatrix(pubUnitNo - 1, 1) = "出社" Then
              ABSENT.ABSENTGRID.CellBackColor = TEMP
               ABSENT.ABSENTGRID.Row = ABSENT.ABSENTGRID.Row + 1
              ABSENT.ABSENTGRID.CellBackColor = TEMP
             End If
              
             If SOPTION.ABSENTUNITGRID.TextMatrix(pubUnitNo - 1, 1) = "退社" Then
              ABSENT.ABSENTGRID.CellBackColor = TEMP
               ABSENT.ABSENTGRID.Row = ABSENT.ABSENTGRID.Row + 1
              ABSENT.ABSENTGRID.CellBackColor = TEMP
             End If
              
             If SOPTION.Check6.Value = 0 Then
              ABSENT.ABSENTGRID.Text = pubUNITIDNAME$(pubUnitNo) + "  "
             Else
              ABSENT.ABSENTGRID.Text = pubUNITIDNAME$(pubUnitNo) + "  " + Format(pubNOWDATE$, "hh:nn")
             End If
      
      End If
    End If '日付のEND
  End If   ' Unit NoのEND
End Sub

'**************************************************************
'
'   日報および月報の作成を行う
'
'　　IN:pubTRANSTAGPOS
'       pubNOWDATE$ = Now　(アクセス時刻）
'       pubUnitNo = pubUNITIDREALTIME　(ユニットの番号　１から１６）
'       pubNOWDATE$
'
'*   OUT:日報および月報を作成
'*   著者：KSC  作成：2001.12.28   変更：
'**************************************************************
Public Sub pubREPORT()

        If pubDEBUG = vbYes Then
          SaveSetting "JACKIN", "ABSENT", "LASTREPORTDATE", ""  'デバッグ時、最後にレポートを作成した日付をクリア
        End If


    If SOPTION.CheckRECORDTIME.Value <> 1 Then GoTo LpubREPORTEND '月間レポートを作成するをチェックしていない場合は作らない
        If pubDEBUG <> vbYes Then
            On Error GoTo LpubREPORTMKDIRERR
        End If

       
       '------- 日報のデイレクトリが見つからない場合は作成する -----
       If Dir(SOPTION.Text3.Text + "\日報", vbDirectory) = "" Then
        TEMP = SOPTION.Text3.Text + "\日報"
        For i = 1 To Len(TEMP)
         If Mid$(TEMP, i, 1) = "\" Then
          If Dir(Left$(TEMP, i - 1), vbDirectory) = "" Then
            MkDir Left$(TEMP, i - 1)
          End If
         End If
        Next i
        MkDir TEMP
    End If
       
'------
    Y = REALTIME.grdReal.Rows - 1
      '----------- 月報開始日対応 -------------------
       If Val(Format(pubNOWDATE$, "dd")) >= Val(SOPTION.TextPERIODMONTH.Text) Then
        'ｄａｙが月報開始日以降のとき
        tempmonth = SOPTION.Text3.Text + "\月報" + Format(pubNOWDATE$, "yy年mm月度") + ".csv"
       Else
        'ｄａｙが月報開始日より前のとき
        tempmonth = SOPTION.Text3.Text + "\月報" + Format(DateAdd("m", -1, pubNOWDATE$), "yy年mm月度") + ".csv"
       End If
            
         If Dir(tempmonth) = "" Then '
            Open tempmonth For Output As #1
         Else
            Open tempmonth For Append As #1
         End If
       
       
       
       tempday = SOPTION.Text3.Text + "\日報\" + Format(pubNOWDATE$, "yyyymmdd") + pubUNITIDNAME$(pubUnitNo) + ".csv"
                                       
         If Dir(tempday) = "" Then '
            Open tempday For Output As #2
         Else 'すでに日報ファイルがある場合は次へいく
            Open tempday For Append As #2
         End If
          
        For X = 1 To 12
            If X = 12 Then
            Print #1, Chr$(&H22) + REALTIME.grdReal.TextMatrix(Y, X) + Chr$(&H22)
            Print #2, Chr$(&H22) + REALTIME.grdReal.TextMatrix(Y, X) + Chr$(&H22)
            Else
              If X = 1 Then '時刻のとき
                If SOPTION.Check4.Value = 1 Then '月日と時刻を分離する時
                    Print #1, Chr$(&H22) + Format(pubNOWDATE$, "yy/mm/dd") + Chr$(&H22) + ","; '月日を書き込む
                    Print #1, Chr$(&H22) + Format(pubNOWDATE$, "hh:nn") + Chr$(&H22) + ","; '時刻を書き込む
                    Print #2, Chr$(&H22) + Format(pubNOWDATE$, "yy/mm/dd") + Chr$(&H22) + ","; '月日を書き込む
                    Print #2, Chr$(&H22) + Format(pubNOWDATE$, "hh:nn") + Chr$(&H22) + ","; '時刻を書き込む
                Else
                    Print #1, Chr$(&H22) + Format(pubNOWDATE$, "yy/mm/dd hh:nn") + Chr$(&H22) + ",";
                    Print #2, Chr$(&H22) + Format(pubNOWDATE$, "yy/mm/dd hh:nn") + Chr$(&H22) + ",";
                End If
              Else
                Print #1, Chr$(&H22) + REALTIME.grdReal.TextMatrix(Y, X) + Chr$(&H22) + ",";
                Print #2, Chr$(&H22) + REALTIME.grdReal.TextMatrix(Y, X) + Chr$(&H22) + ",";
              End If
            End If
        Next X
LpubREPORTNEXTY:
    Close #1
    Close #2
    
    GoTo LpubREPORTEND

LpubREPORTMKDIRERR:
    response = MsgBox(SOPTION.Text3.Text + "\日報または月報が作成できません" + Chr$(13) + _
        "他のソフトでファイルが使用されている可能性があります。" + Chr$(13) + _
        "このソフトを終了しますか？ ", vbExclamation + vbOKCancel)
        For i = 1 To 16
        F_RealNowOrDATA(i) = 0 '時刻をDATA　DOWNLOADにする
        Next
    If response = vbCancel Then Resume 'キャンセルを押されたときはRESUMEする
        End

LpubREPORTEND:
End Sub
