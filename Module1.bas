Attribute VB_Name = "Module1"
'2014/12/12  VER604   PIAFS通信対応
'2015/04/02  VER605   ファミリー表示に「自宅携帯」を追加
'2015/05/01  VER606   ファミリー表示データXDP800→JACKINに対応
'2015/06/21  VER607   ICｶｰﾄﾞｾﾙﾌ登録機能の追加（ｶｰﾄﾞ情報でｶｰﾄﾞ番号なく暗証番号だけでも保存可能とする）
'                     カード情報をXDP800からJACKINで読み込んだ後に､
'                     ｽﾋﾟｰﾄﾞｶｰﾄﾞ設定でICｶｰﾄﾞを読み込むと種類が「未使用」になるバグ修正
'                     ｶｰﾄﾞ種類を変更（未使用、通常、ｾﾙﾌ、中断）　旧バージョンであったﾏｽﾀｰは通常へ設定する
'                     XDP800のｶｰﾄﾞ種類とコードが違っていたバグも変更（未使用=0,ｾﾙﾌ=1,通常=2,中断=3）
'2015/07/27  VER608   タイムｶｰﾄﾞ機能の追加
'2015/09/11  VER609   ファミリー表示の番号選択で名前がスペースでも登録可能とする
'2015/09/18  VER610   配線エラー、呼出長押エラー対応
'                     モデム999登録＆ソート対応
'2015/10/08  VER611   モデム通信、PIAFS通信時にｶｰﾄﾞが2000枚あると落ちるバグ修正
'2015/11/05  VER612   ポートにPIAFSモデムを追加する
'                     PIAFSモデムでﾊﾟｽﾜｰﾄﾞが一致せずに回線を切断しても、インターホンとつながったままになるバグ修正
'2015/12/14  VER613   モデム通信時のﾏｽﾀｰﾊﾟｽﾜｰﾄﾞ（3230044540）に対応
'2016/1/12   VER614   電話番号設定画面で×印押して画面を閉じるとデータがセーブ後に消えるバグ修正
'                     セーブルーチンでエラーが起きた時の移動先が間違っていたバグ修正
'                     インターホンと接続せずにファイルを開いてｶｰﾄﾞ情報を編集しようとすると
'                     「読み取りユニットにアクセスできません」のメッセージが出続けるバグ修正(別ソフトでCOM1使用中に表示)
'2016/1/14   VER615   ユニット画面で「パソコンの時刻に合わせる」ボタンを押すとユニットの年がおかしくなるバグ修正
'2016/2/09   VER616   モデムの使用可能かのチェックで使用不可となるバグ修正
'2016/3/18   VER617   PIAFS通信の時は終了時にFLEXIOFFを送る（CAMMAILで通信内容をモニタできなくなる為）
'                     PIAFS通信の初期化コマンド変更
'2016/11/7   VER618   通行履歴追加（MODEM接続終了・MODEM接続エラー、電話番号の先頭に0099・0098に対応）
'2017/01/23  VER619   カード履歴追加（通常解錠(着荷あり)・宅配BOX解錠、宅配BOX未登録ｶｰﾄﾞ、宅配ボックス使用停止カード、宅配ボックス返信なし）
'2017/02/7   VER620   VPN接続して通信する場合に応答時間が足りずにおちるバグがある為、応答時間の初期値をSOPTIONフォームに持つ(初期値2000ms)
'                     ユニット画面を何回か起動すると落ちるバグ修正
'                     ポートにVPNを追加する
'2017/03/7   VER621   BLUETOOTHｼﾘｱﾙでVPN接続対応
'                     プログラム終了時にデータを保存してから終了するとATZコマンドが送信されないバグ修正
'2017/03/22  VER622   カード番号指定送信対応
'2017/09/26  VER623   履歴に相手話し中を追加
'2018/01/25  VER624   オプション画面にアカウント種類を追加（ユーザー使用時に機能を制限する為）※初期値はユーザーモード
'                       ＜アカウント種類がユーザーモードの時に制限される機能＞
'                       ・接続先選択画面(COMSELECT)でPHS経由とVPN経由を非表示にする
'                       ・カード登録編集画面(SETCARD)で電話番号の登録に関連する項目を非表示にする
'                       ・[編集メニュー]－[項目]を非表示
'                       ・[設定メニュー]－[ユニット名]を非表示
'                       ・[設定メニュー]－[ダイヤルリスト]を非表示
'                       ・[設定メニュー]－[状況表示]を非表示
'                       ・[リモートメニュー]を非表示
'                       ・[設定メニュー]－[カード登録ファイルをユニットに送信]でカード情報送信後に電話番号の送信は行わない※管理者モードは送信可能
'                     履歴に電話ｾﾙﾌ登録、データ更新を追加
'                     バージョン情報をAPPから取得するように変更
'                     ファミリー表示の番号選択の名前合計文字数の制限を40文字とする
'                     印刷ボタンは使えない為非表示にする
'                     検索でデータ無し時にループするバグ修正
'                     カード登録編集画面(SETCARD)の写真は未使用の為削除する
'                     メイン画面はカード情報の管理のみ。電話ﾘｽﾄ画面(TELNUM)では電話情報の管理のみ行う。
'                  　 pubTELFilenameで電話ﾘｽﾄ画面で使用中のファイル名を管理する
'                     スピードカード設定のデフォルトは使用しないにする。スピードカード設定中を表示する
'                     ファミリー表示の番号選択で名前が空欄でも登録可能にする
'                     exeファイル作成時はpubDEBUG=vbNoに設定して作成して実行環境とデバッグ環境でエラー処理を分ける
'2018/02/23  VER625   カードファイルの列番号を変数に持つ(cRoom～GCaccess16)
'                     電話番号をEXCELから貼り付けて保存する時にエラーチェックにかからないようにする(テキストからCRLFを外す)
'                     デバッグ環境と実行環境を自動切り替えするように変更（実行ファイルで判断する）
'                     氏名と備考は50文字までとする
'                     カード編集画面で削除後にスピードカード設定するとカード番号が読み込めないバグ修正
'                  　 履歴の最後に空行があるとソートした時に先頭にきてしまう為、空行は削除
'                     履歴で日付でのソートができないバグ修正
'                     セル幅変更して再表示した時に反映させる
'                     テキストボックスでエンターキーを押された時に非表示のテキストボックスに移動しようとしておちるバグ修正
'                     電話ﾘｽﾄ画面で×ボタンで閉じて再び電話ﾘｽﾄ画面を表示するとデータが非表示になるバグを修正(UNLOADイベントの発生で表が初期化される為、ボタンを非表示にする)
'                     カード削除時に選択中のカードではなく1番目のカードが削除されるバグ修正
'2018/04/09  VER626   履歴にINTERRORを追加
'                     カード履歴の読込に時間がかかるバグ修正（XDP820のVER812以降は室番号が追加された為、1データの受信バイトが18→20バイトに変更されている。受信時にバージョンにより受信バイトを判断する）
'2018/06/25  VER627   通信エラー発生時にマウスポインターが矢印に戻らないバグ修正
'                     ファミリー表示用のデータ容量は0x4000(16384バイト)の為、それ以上のデータを送信できないようにエラーメッセージを表示する
'2018/08/02  VER628   履歴に電話番号セルフ登録(電話登録3個)を追加
'                     カード履歴も複数ユニットに対応
'2018/09/04  VER629   データ保存時にデータ内にCRLFがあれば外す
'2018/11/06  VER630   電話番号登録・削除の履歴対応
'2019/01/07  VER631   未登録カードをかざした履歴を見たときに室番号取得でオーバーフローを起こすバグ修正
'2019/01/10  VER632   スピードカード設定の読み取りユニットは「1」を固定とする
'                     未登録カードをかざした時の室番号が2001に設定されている時の履歴対応
'2019/02/04  VER633   ・電話番号送受信の対象ユニットは「1」のみの為、接続しているユニットに「1」がない場合はエラー表示する
'                     ・pubCmbUNITReverseの配列のインデックスがSETTAGTOUNIT画面だけ1から開始しているが他の画面は0から開始
'                       その為、カード番号送信後にユニット画面でカード番号読込を行うとデータがおかしくなるバグ修正
'2019/02/25  VER634   ・XDP820で下記の順番で操作するとデータが壊れるバグあり。ユニット画面で壊れたデータの電話番号読込に対応する為、室番号1-9999のみ対応に変更。
'　　　　　　　　　　　 ①シリアルで電話番号登録②シリアルで登録した室番号の呼出③シリアルで保存せずに終了
'2019/04/02  VER635   ・カードリーダー対応の為、終了時に常に「FLEXIOFF」を送る（FLEXIOFFを送らないとインターホンは再起動されるがカードリーダーは再起動されない為）
'   　              　・カード暗証番号の設定可能な数字のコメントを「1～65535」へ変更（旧バージョンのコメントは10000～65535となっていたが設定は可能だった）
'2019/06/20  VER636   ・カード送信時に、アクセス可能ユニットが送信ユニットと違う場合は中断を設定する
'2019/10/10  VER637   ・カード履歴に「カード室番号登録」を追加
'                     ・電話履歴に「解錠番号追加」を追加
'                     ・履歴の「暗証番号」の列を「メモリ番号」に変更する（暗証番号は何も設定されていない為）
'2020/01/21  VER638   ・カード登録可能枚数を2047枚に対応する
'                     ・電話登録件数を512件に対応する
'                     ・Module1ファイルには「Option Explicit」を設定する
'                     ・カードデータ送信後に電話番号の送信確認は行わない
'                     ・モデムの初期コマンドを「ATQ0E0S0=10S30=60」にする
'                     ・履歴を新しい順に表示する
'                     ・PHSは廃止
'                     ・grdLoadにテキスト設定するときにTextプロパティよりTextMatrixを使った方が早い為、変更する
'　　　　　　　　　　 ・オプション画面に接続先名を追加
'2020/04/07  VER639   ・カード登録可能枚数を3039枚に対応する
'2020/06/16  VER640   ・履歴を追加・
'                       パスワードセルフ登録
'                       パスワードセルフ削除
'                       パスワードセルフ登録エラー
'                       パスワードセルフ削除エラー
'2020/08/07  VER641   ・インターホンからデータ取り込み時に0の場合は空欄を設定する
'2020/11/30  VER642   ・履歴に「通信障害エラーを追加」
'2022/08/03  VER643   ・モデム通信時にパスワード受信前の「ECHOOFF」の返信が遅い場合にバッファがクリアされずにエラーになるバグ修正
'                     ・履歴を追加
'                       NG ERROR連続受信エラー
'                       ATZ受信による再起動
'2022/09/07  VER644   ・ボーレートに115200を追加
'2022/09/21  VER645   ・BM83ユニットに対応して待ち時間を長くする
'                     ・BM83用にカード設定時にカード番号とあわせて室番号を設定するコマンドを追加（C_ADDTAGROOM$）
'                       対象はインターホンのVER1000以降
'2022/09/07  VER646   ・ボーレートに38400を追加
'2022/12/07  VER647   ・履歴を追加（MAILBOX解錠・MAILBOX未登録ｶｰﾄﾞ・MAILBOX使用停止ｶｰﾄﾞ・通常解錠（返信無））
'                     ・電話番号の登録＆取得&履歴をユニット1以外にも対応
'                   　・履歴の読込画面に「ｶｰﾄﾞ履歴読取」ボタンを追加。「読み取りユニット」は「電話履歴読取」の対象にも対応。
'2023/02/10  VER648   ・起動時にユニットに接続できなかった場合にオプション設定画面の応答時間を変更するメッセージを表示する
'2023/04/26  VER649   ・履歴を追加（100V再起動・100V再起動エラー・100V再起動初期設定エラー・100V再起動後電話発信）
'2023/07/10  VER650   ・ファミリー表示の番号選択の1個の名前は6文字までとする（大型VFDはスクロールせず表示する為制限が必要）
'2023/10/10  VER651   ・履歴追加（BM83対応）
'2023/11/24  VER652   ・通信エラー発生に対応
'2023/12/11  VER653   ・スピードカード設定の高速化
'2023/12/14  VER654   ・履歴追加（タッチパネル接続エラー）
'2024/04/09  VER655   ・スピードカード設定中に編集ボタンを押してカード登録編集画面で前のデータに移動するとカード番号が消えるバグ修正
'                       DoEnentsをループ内で連続実行するとタイマーが動作しなくなる為発生｡
'                       スピードカード設定中のループは10000回に1回DoEventsを実行するように変更｡
'                       上記対応してもカード登録編集画面を開いた後にスピードカード設定できなくなる場合あり。
'                       タイマーイベントが発生しないバグがある為、その場合はキー押下してスピードカード設定を終了して再度
'                      スピードカード設定を開始すると回復する。
'                     ・MAIN.tmrSETCARD.Enabledは常にTrueに設定して内部でスピードカード設定中かカード登録編集画面表示中のみ動作させる
'                       ※カード削除中のみ例外でFalseに設定する
'2024/06/28  VER656   ・ユーザーモードの場合にカード登録編集画面の「削除」ボタンは非表示にする。
'                     ・ユニット16まである場合に「ユニットを検出しました」のMsgBoxに表示するテキストが長すぎて表示できないバグがあるため、「シリアルNo」は非表示にする
'2024/08/23  VER657   ・ユニット設定画面の「ユニットからカード情報読み込み」でTCP/IP通信で2000件以上のカードを読み込むと室番号読み込みでエラーになるバグ対応。
'                       待ち時間計測用のタイマーの最大値を増やして対応
'                       SIM7600用履歴追加
'2024/11/21  VER658   ・見出し、バージョン情報を「JackIn2014」から「JACKIN」へ変更
'                       日付の表示を年月はアルファベット表記に変更「2024/11/21」→「bdaa21」
'                       ファイルを開いた時にMAIN画面にファイル名が表示されないバグ修正
'2025/4/22   VER659   ・履歴追加（CARD チェックサムエラー）
'                   　　XDPSIM用の履歴も変更
'2025/7/15   VER660   ・呼び出し時の履歴の見直し
'                        K_ERR_TEL_DOOROPEN     44  訪問者解錠中呼出（タイムスイッチ設定による解錠中の室番号呼び出し）
'                        K_ERR_TEL_NOMEMO       45  未登録番号
'                        K_ERR_TEL_CANCEL       46  訪問者通話前取消（通話開始前に訪問者が消ボタン押下）
'                        K_ERR_TEL_NOANSWER     47  入居者呼出時間超過（入居者へダイヤルして60秒超過した為に切断）
'                        K_ERR_TEL_TOTYUCANCEL  48  訪問者通話中取消（通話中に訪問者が消ボタン押下）
'                        K_ERR_TEL_TIMEOUT      49  通話時間オーバー
'                        K_ERR_TEL_SETUDANON    50  切断音検出
'                        K_ERR_TEL_AITESETUDAN  51  入居者切断（通話中に入居者が電話を切断）
'                        K_OK_TEL               52  入居者解錠（＊で解錠）
'                        K_ERR_TEL_AITEWACHU    74  入居者応答なし
'                                                   ※下記の3つ可能性あり｡機種によりDISCONNECTになる時間が異なる為判断できない
'                                            　     ■話し中　■着信拒否　■呼出し中にスマホで切断ボタンをタップ
'                                           　      TELHIS[15]に検出時間を設定してTH実行時に検出時間を表示する（電話番号と間違わない為にTELHIS[14]==0xffの場合のみ設定する）
'                        K_RESET_SHIKATSUERR    200 リセット（死活エラー）　　　※死活エラー発生時は$43に設定した時間が経過するとSIM7600をリセットする
'                                                   リセット時の履歴にエラーのステータスコードを設定する
'                                                   0001:MQTT SUBSCRIBEエラー　※LINE解錠有りでMQTT接続不可の場合
'                                                   0002:HTTPSエラー ※死活確認URL実行でエラー発生の場合
'                                                   0003:SIMエラー ※SIMエラー発生中
'                        K_OK_RESTART_SIM7600   201 SIM7600再起動
'                        K_ERR_RESTART_SIM7600  202 SIM7600再起動エラー
'                        K_ERR_ONLINE           203 オンライン設定連続エラー　 ※5回連続してオンライン設定エラーが発生した場合にSIM7600再起動を実行する
'2026/3/3     VER661   ・履歴追加
'                       K_ERR_ATNOREPLY         204 // AT応答無し連続エラー 　  ※30分連続してATコマンドの返信が無かった場合はインターホンの再起動を実行する
'                       K_OK_SIM7600_CLCC       205 // SIM7600 通話モニター無効化完了       ※エラー発生後に回復した時のみ設定
'                       K_ERR_SIM7600_CLCC      206 // SIM7600 通話モニター無効化エラー
'                       K_ERR_PPDDISCONNECT     207 // SIM7600 PPPD切断検知
'                       K_OK_BUKKENINFO         208 // 物件情報取得完了
'                       K_ERR_BUKKENINFO        209 // 物件情報取得エラー
'                       K_ERR_MQTT_SESSIONEXPI  210 // MQTT SessionExpiring送信エラー
'2026/4/22     VER662   ・履歴設定バグの修正(MQTT切断検知、MQTT    SessionExpiring送信ｴﾗｰ)
'2026/9/16     VER663   ・履歴追加＆変更
'                        #define K_OK_CHAKKA            69  // 解錠（着荷信号受信）     //AZUMA 追加 (VER3109)
'                        #define K_ERR_CARDNOACK        105 // 解錠（宅配BOX返信なし） ※インターホンカードリーダーで宅配ボックスからACK無し
'                        #define K_ROOMNO_START_184     211 // 室番号呼出開始(184:画像停止)
'                        #define K_ERR_DELETE_PICT      212 // ApiDeletePict送信エラー
'                        #define K_ERR_MAILBOXREPLY     213 // MAILBOX返信なし　※MAILBOXカードリーダーでMAILBOXからACK無し //AZUMA 追加 (VER3105)
'                        #define K_ERR_CHAAKARENZOKU    214 // 解錠(着荷信号連続ONエラー)   ※着荷アナウンス無し
'                        #define K_OK_CHAKKA_COMMAND    215 // 解錠（着荷コマンド受信） ※RS422コマンド返信（STX+荷物個数3桁＋ETX） //AZUMA 追加 (VER3109)
'2026/10/26     VER664  ・履歴変更
'                       　#define K_OK_RESTART_SIM7600    201 // SIM7600ハードリセット完了　※エラー発生後に回復した時のみ設定（起動時の初回成功は設定しない）
'                         #define K_ERR_RESTART_SIM7600   202 // SIM7600ハードリセットエラー（P31でPB DONEを30秒以内に検出できず）　※初回のみ設定（3分周期の再実行では設定しない）
'2026/11/6      VER665  ・履歴追加
'                       　#define K_SWITCH_SIM7600_BAUD   216 // SIM7600 ボーレート115200→9600切替
'                       ・ユニット設定画面の「ユニットからカード情報読み込み」で受信データを検証する（件数・バイト数・メモリ番号・チェックサム）
'                         TCP/IP通信で中継機とJACKINの間のシリアルが9600bpsだと、送信待ちが溢れてデータが欠ける。
'                         欠けると以降のデータがずれて、見出し行にカード番号が表示されたり通信エラーになる為、表に書き込む前に確認する。
'                         ※中継機とJACKINの間は115200bpsに設定する（インターホン側の9600bpsは変更しない）
'                       ・カード情報の応答がない時は室番号の読み込みへ進まない
'                         ※遅れて届いたカード情報の応答を室番号の応答と取り違える為（どちらも応答コードは96）
'                       ・通信ボーレートを接続先ごとに保存する
'                         ﾛｰｶﾙﾎﾟｰﾄ：CommportBaud（従来のキー）　ﾓﾃﾞﾑ経由：CommportBaudModem　VPN経由：CommportBaudVpn
'                         ※未設定の時は9600bps
'                         通信ポートの設定画面のボーレートは、接続先ごとの選択欄に変更（従来のボーレートの枠は削除）
'2026/12/11     VER666  ・履歴追加（XDPSIM VER3128対応）　※状況表示の表はコード+1の行に登録する
'                         #define K_OK_SELF_NEWRES_TD     217 // 電話番号セルフ登録 新規入居確認「はい」（%TD送信）
'                         #define K_SELF_NEWRES_NO        218 // 電話番号セルフ登録 新規入居確認「いいえ」
'                         #define K_SELF_NEWRES_NOANS     219 // 電話番号セルフ登録 新規入居確認 無応答（20秒）
'                         #define K_APP_BEFORECALL        220 // 通話前にアプリ解錠
'                         #define K_APP_OPEN              221 // アプリ解錠
'                         #define K_APP_ALREADY           222 // アプリ既に解錠
'                         #define K_APP_TIMEOUT           223 // アプリタイムアウト
'                         #define K_APP_ANOTHER           224 // アプリ室番号不一致
Option Explicit         'AZUMA 追加 (VER638)

'*************************************************************
'*
'*      Public 宣言モジュール
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：2008.8.18
'*************************************************************
'Public Const pubVerDate As String = "2018/1/25"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER624)
'Public Const pubVerDate As String = "2018/2/26"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER625)
'Public Const pubVerDate As String = "2018/4/9"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER626)
'Public Const pubVerDate As String = "2018/6/25"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER627)
'Public Const pubVerDate As String = "2018/8/02"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER628)
'Public Const pubVerDate As String = "2018/9/04"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER629)
'Public Const pubVerDate As String = "2018/11/06"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER630)
'Public Const pubVerDate As String = "2019/01/07"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER631)
'Public Const pubVerDate As String = "2019/01/10"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER632)
'Public Const pubVerDate As String = "2019/02/04"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER633)
'Public Const pubVerDate As String = "2019/02/25"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER634)
'Public Const pubVerDate As String = "2019/05/07"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER635)
'Public Const pubVerDate As String = "2019/06/20"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER636)
'Public Const pubVerDate As String = "2019/10/10"      'プログラムの更新日付を入力する　'AZUMA 追加 (VER637)
'Public Const pubVerDate As String = "2020/1/27"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER638)
'Public Const pubVerDate As String = "2020/4/7"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER639)
'Public Const pubVerDate As String = "2020/6/16"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER640)
'Public Const pubVerDate As String = "2020/8/7"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER641)
'Public Const pubVerDate As String = "2021/12/2"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER642)
'Public Const pubVerDate As String = "2022/08/03"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER643)
'Public Const pubVerDate As String = "2022/09/07"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER644)
'Public Const pubVerDate As String = "2022/09/21"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER645)
'Public Const pubVerDate As String = "2022/10/25"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER646)
'Public Const pubVerDate As String = "2022/12/07"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER647)
'Public Const pubVerDate As String = "2023/02/10"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER648)
'Public Const pubVerDate As String = "2023/04/26"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER649)
'Public Const pubVerDate As String = "2023/07/10"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER650)
'Public Const pubVerDate As String = "2023/10/10"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER651)
'Public Const pubVerDate As String = "2023/11/24"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER652)
'Public Const pubVerDate As String = "2023/12/11"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER653)
'Public Const pubVerDate As String = "2023/12/14"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER654)
'Public Const pubVerDate As String = "2024/04/09"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER655)
'Public Const pubVerDate As String = "2024/06/28"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER656)
'Public Const pubVerDate As String = "2024/08/23"         'プログラムの更新日付を入力する　'AZUMA 追加 (VER657)
'Public Const pubVerDate As String = "bdaa21"             'プログラムの更新日付を入力する　'AZUMA 追加 (VER658)
'Public Const pubVerDate As String = "be0d22"             'プログラムの更新日付を入力する　'AZUMA 追加 (VER659)
'Public Const pubVerDate As String = "bf0c03"             'プログラムの更新日付を入力する　'AZUMA 追加 (VER660)
'Public Const pubVerDate As String = "bf0i16"              'プログラムの更新日付を入力する　'AZUMA 追加 (VER663)
'Public Const pubVerDate As String = "b00j26"              'プログラムの更新日付を入力する　'AZUMA 追加 (VER664)
'Public Const pubVerDate As String = "bfaa06"              'プログラムの更新日付を入力する　'AZUMA 追加 (VER665)
Public Const pubVerDate As String = "bfab11"              'プログラムの更新日付を入力する　'AZUMA 追加 (VER666)
'AZUMA 修正 START (VER624)
'Public pubDEBUG 'デバッグ設定時はvbyes
'AZUMA 修正 START (VER625)
'Public Const pubDEBUG = vbYes ' EXE作成時にvbNoへ変更する（デバッグ設定時はvbYes）
Public pubDEBUG As Integer  'デバッグ設定時はvbyes
'AZUMA 修正 END (VER625)
'AZUMA 修正 END (VER624)
'AZUMA 追加 START (VER625)
'表の列番号
Public Const GCno = 0        'No
Public Const GCroom = 1      '室番号
Public Const GCname = 2      '氏名
Public Const GCtel = 3       '電話番号
Public Const GCfamily = 4     'ﾌｧﾐﾘｰ表示
Public Const GCbikou = 5     '備考
Public Const GCcallno = 6    '呼出番号
Public Const GCtellist = 7   '電話ﾘｽﾄ
Public Const GCcardno = 8    'ｶｰﾄﾞ固有番号
Public Const GCpassword = 9  '暗証番号
Public Const GCphoto = 10    '写真   ※非表示に変更
Public Const GCcardtype = 11 'ｶｰﾄﾞ種類
Public Const GCaccess1 = 12  'アクセス可能ドア1
Public Const GCaccess2 = 13  'アクセス可能ドア2
Public Const GCaccess3 = 14  'アクセス可能ドア3
Public Const GCaccess4 = 15  'アクセス可能ドア4
Public Const GCaccess5 = 16  'アクセス可能ドア5
Public Const GCaccess6 = 17  'アクセス可能ドア6
Public Const GCaccess7 = 18  'アクセス可能ドア7
Public Const GCaccess8 = 19  'アクセス可能ドア8
Public Const GCaccess9 = 20  'アクセス可能ドア9
Public Const GCaccess10 = 21  'アクセス可能ドア10
Public Const GCaccess11 = 22  'アクセス可能ドア11
Public Const GCaccess12 = 23  'アクセス可能ドア12
Public Const GCaccess13 = 24  'アクセス可能ドア13
Public Const GCaccess14 = 25  'アクセス可能ドア14
Public Const GCaccess15 = 26  'アクセス可能ドア15
Public Const GCaccess16 = 27  'アクセス可能ドア16

'列幅を変数に持つ
Public GColWidth(27) As Integer
'AZUMA 追加 END (VER625)

'AZUMA 追加 START (VER638)
'Public Const K_CARDMAXNUM = 2047        'カード最大登録枚数        'AZUMA 削除 (VER639)
Public Const K_CARDMAXNUM = 3039        'カード最大登録枚数         'AZUMA 追加 (VER639)
Public Const K_TELMAXNUM = 512          '電話番号最大登録枚数
Public Const K_CARDBUF_HISMAX = 4096    'カード履歴最大登録数
Public Const K_TELBUF_HISMAX = 1024     '電話番号履歴最大登録数
'AZUMA 追加 END (VER638)

'AZUMA 修正 START (VER638)
'Public DTgrdCARD(28, 2001) As String 'カードファイルデータベース配列
'Public pubCARDMaxY       'カードファイルデータ記憶量 最大Y（０～２０００）
Public DTgrdCARD(28, K_CARDMAXNUM + 1) As String 'カードファイルデータベース配列
Public pubCARDMaxY       'カードファイルデータ記憶量 最大Y（０～２０４７）
'AZUMA 修正 END (VER638)
Public pubCARDFilename   '読み込むか書き込んだカードファイル名
Public pubTELFilename   ' 読み込むか書き込んだ電話ファイル名        'AZUMA 追加 (VER624)
Public pubCOMSELECT      'LOCAL:ローカル　MODEM:モデム  PIAFS:PIAFSモデム VPN:VPN接続  'AZUMA 修正 (VER620)

'AZUMA 修正 START (VER638)
'Public DTgrdTEL(8, 501) As String '電話ファイルデータベース配列
'Public pubTELMaxY       '電話ファイルデータ記憶量 最大Y（０～５００）
Public DTgrdTEL(8, K_TELMAXNUM + 1) As String '電話ファイルデータベース配列
Public pubTELMaxY       '電話ファイルデータ記憶量 最大Y（０～５１２）
'AZUMA 修正 END (VER638)


Public pubTimer1s      '1秒毎にインクリメントされるタイマ
Public pubTimer10ms      '10mS毎にインクリメントされるタイマ
Public pubTimer10msWait As Integer     '10mS毎にインクリメントされるタイマ  待ち時間計測用     'AZUMA 追加 (VER638)
Public pubTimer10msSTART As Double '10mS タイマを使用開始時に pubTimer10msSTART=pubTimer10ms
Public pubTimeNow As Double
Public pubWaitModem     ' モデムを待つ時間　ｘ１０ｍS

Public pubNumDownloadY        'ダウンロードしたデーターの量

Public pubUNITIDNAME$(16) '各ユニット名 （例 玄関、２F・・）
Public pubUNITREVISION$(16) 'TERMINAL REVISION   配列(1)～(16)がユニットIDに対応   例：T0925(TELLOCKS[1バイト]&バージョン[4バイト]）
Public pubUNITIDREALTIME
Public pubRealSTARTPOSITION(16) 'リアルタイム時、以前のユニット通行記憶スタートアドレス
Public pubRESPONSETIME  ' ユニットID検出時の応答までの時間
Public pubRESPONSETIMEWORSTUNIT  ' ユニットID検出時の応答までの時間
Public pubAcType                    ' アカウント種類 0:ユーザーモード（機能制限あり）   1:管理者モード（機能制限なし）　           'AZUMA 追加 (VER624)
Public pubComName1 As String        ' 接続先名1 ※ﾛｰｶﾙﾎﾟｰﾄ      'AZUMA 追加 (VER638)
Public pubComName2 As String        ' 接続先名2 ※モデム経由    'AZUMA 追加 (VER638)
Public pubComName3 As String        ' 接続先名3 ※VPN経由       'AZUMA 追加 (VER638)

Public pubCmbUNITReverse(16) ' COMBO UnitのList.index からunit番号を逆算
Public pubCardSetUNIT 'カード設定時 読み取りユニット番号


'Public pubREC_RCVCMD()    As Byte '受信コマンド        'AZUMA 削除 (VER611)
'Public pubREC_RCVUNITID() As Byte '受信ユニットＩＤ    'AZUMA 削除 (VER611)

Public pubRCVCMD                   ' 受信コマンド
Public pubRCVUNITID                ' 受信ユニットＩＤ
Public pubRCVDATA()   As Byte       '受信データー
'Public pubFMARK()       As Byte '最初の”！”読み取り用    'AZUMA 削除 (VER611)

Public FGETACCESSRECORD 'ｱｸｾｽ受信時 xxバイト受信するとタイムアウト

Public FILEDIRCONFIG As String ' CONFIG FILE DIRECTORY

Public F_AUTOLOAD      '０：ｶｰﾄﾞ登録ﾌｧｲﾙを自動的に読み込む
Public F_AUTOSAVE      '０：ｶｰﾄﾞ登録ﾌｧｲﾙを自動的にセーブする
Public F_GETUNITID
Public F_REALTIMEGRIDCLICK ' 1:リアルタイム表をクリック中
Public F_EDITCARDFILE       '1:card fileをEDITした場合
Public F_MAINENDCANCEL      '1: MAIN ENDを途中でキャンセル

Public MAINSEARCHTEXT   'MAINでの検索テキスト
Public MAINSEARCHX      'MAINでの検索テキスト X
Public MAINSEARCHY      'MAINでの検索テキスト Y

Public DOWNLOADSEARCHTEXT   'DOWNLOADでの検索テキスト
Public DOWNLOADSEARCHX      'DOWNLOADでの検索テキスト X
Public DOWNLOADSEARCHY      'DOWNLOADでの検索テキスト Y

Public REALTIMESEARCHTEXT   'REALTIMEでの検索テキスト
Public REALTIMESEARCHX      'REALTIMEでの検索テキスト X
Public REALTIMESEARCHY      'REALTIMEでの検索テキスト Y


Public TRANSTYPE  ' 通行状況
Public TRANSTAGPOS As Integer 'ｶｰﾄﾞ登録番号
Public pubTELHEYANUM As String '電話登録番号
Public TRANSTAGVALUE  'ｶｰﾄﾞID番号
Public PSTARTPOSITION  'ｱｸｾｽ登録位置
Public TRANSTIME   As Single   '通行時間
Public OPTIONTERMNO As Single 'OPTION SELECT TERM NO
Public Max_NUMBEROFTRANSACTION ' ﾀﾞｳﾝﾛｰﾄﾞ表最大Ｙ値
Public M_NUMBEROFTRANSACTION ' ﾀﾞｳﾝﾛｰﾄﾞ表現在Ｙ値

Public M_TELTOUROKUMAX(16)       '最大登録電話番号数
Public M_VERSION(16)             '端末バージョン
Public M_SERIAL(16)             'シリアル番号

Public pubKEYASCII              ' 読み取り文字データ
'Public mouse_col               'AZUMA 削除 (VER625)
'Public mouse_row               'AZUMA 削除 (VER625)
'Public DOWNLOADmouse_col       'AZUMA 削除 (VER625)
'Public DOWNLOADmouse_row       'AZUMA 削除 (VER625)
Public REALTIMEmouse_col
Public REALTIMEmouse_row
Public DIALmouse_col
Public DIALmouse_row
Public STATUSmouse_col
Public STATUSmouse_row
'Public TELNUMmouse_col         'AZUMA 削除 (VER625)
'Public TELNUMmouse_row         'AZUMA 削除 (VER625)


Public F_temporaly_pubSETABSENTGRIDCELL  ' vbyesの時SAVESETTINGで記憶しない

Public SORTORDERCARD ' card 登録ファイルソート順序 0:昇順 １：降順
Public SORTORDERDOWNLOAD ' card 登録ファイルソート順序 0:昇順 １：降順
Public SORTORDERREALTIME ' card 登録ファイルソート順序 0:昇順 １：降順
Public SORTORDERTEL ' TEL 登録ファイルソート順序 0:昇順 １：降順
'AZUMA 削除 START (VER652)
'Public RECWAITTIME   '受信待ち時間の設定
'AZUMA 削除 END (VER652)

Public F_ModemUse 'モデム使用時＝Yes
'AZUMA 追加 START(VER604)
Public F_PiafsUse 'Piafsモデム使用時＝Yes
'AZUMA 追加 END(VER604)
Public pubDestination ' 接続先名

'-------- 出退社表示用　--------------------------

Public pubPSTARTABSENTDATA(16) '各ユニットの出退社表示用ポイント
Public pubABSENTTIME(16) '各ユニットの最終アクセス時刻

Public pubTRANSTAGPOS
Public pubNOWDATE$
Public pubUnitNo
Public pubABSENTDATE$(2000) '各個人の最後のアクセス日時
Public pubABSENTUNIT(2000) '各個人の最後のアクセスユニット
'Public pubREALTIMEENABLE  'リアルタイム表示用タイマが使用OKかどうか　vbENABLE or vbDISABLE                     'AZUMA 削除  (VER638)


Public pubLASTACCESSDATE '最後にアクセスした時刻を記録する　０：００を回ったら表示リセットする

'-------- ファミリー表示用　--------------------------

'AZUMA 修正 START (VER638)
'Public pubMESSAGE(512) As String 'メッセージ設定用の記憶用配列
'Public pubMESSAGENUM(512) As String 'メッセージ設定用のアドレス記憶用配列
Public pubMESSAGE(K_TELMAXNUM + 1) As String 'メッセージ設定用の記憶用配列
Public pubMESSAGENUM(K_TELMAXNUM + 1) As String 'メッセージ設定用のアドレス記憶用配列
'AZUMA 修正 END (VER638)
Public pubMESSAGELENGTH As Integer


'**********************************************************


Public TYPEMSG$         'ｱｸｾｽ状況ﾒｯｾｰｼﾞ
Public TYPEMSGCOLOR     'ｱｸｾｽ状況ﾒｯｾｰｼﾞ 文字色

Public RCVLEN           '受信データー長



Public HTDETECT$        'Handy Terminal DETECT

Public pubResponse          ' return値


Public F_REALPICTURE 'リアルタイム画面表示の場合のフラグ
Public F_REALTERMINATE 'リアルタイム終了時 ＝１
Public F_RECBUFFERCLEAR ' RECDATA時 BUFFER　CLEARSTOP＝１
Public pubREALLASTACCESSDATE(16) 'ユニットの最後にアクセスした時刻
Public F_RealNowOrDATA(16) 'リアルタイムアクセスにおいて時刻を今にするか通行データーから割り出すか（VBYES＝NOW)

Public pubROOMGRIDCOLCHANGE(16) ' ROOM表示において列の番号への変更

Public pubFLAGABSENTGRIDSET '出退社および在室表示中はvbYES


Public pubVALID_TERM  '有効期間の項目番号
Public pubMAXNUM_TXTVALIDDATE '有効期間設定数

Public pubVALIDDATEstart  '有効期間開始期日
Public pubVALIDDATEend    '有効期間終了期日
Public pubVALIDDATEY      '有効期間項目番号
Public pubVALIDDATEFLAG   '有効期間フラグ　0=チェックあり　vbNo=チェック無し

Public pubVALIDDATEmousecol 'VALIDDATE　設定ダイアログを開いたときのマウスコラム
Public pubVALIDDATEmouserow 'VALIDDATE　設定ダイアログを開いたときのマウス行

Public pubVALIDTIME(20000, 2) '開始時間を設定　(xx,0)=固有番号　(xx,1)=開始時刻　　(xx,2)=終了時刻
Public pubVALIDTIMEUNITID(2000, 16) As Integer '（Y,UNITID)　有効設定時=vbyes　無効設定時=vbno
Public pubVALIDTIMEUNITIDNOW(2000) As Integer '（Y,UNITID)今分の設定　有効設定時=vbyes　無効設定時=vbno
Public pubVALIDUNITID       ' 設定するユニット番号
Public pubVALIDTIMEMaxNUM, pubVALIDTIMENUM      'データ最大値
Public pubVALIDTIMEsuspend  '=vbyes(サスペンド設定する)　=vbno(サスペンド設定しない）
Public pubVALIDTIMEY        'タグ設定のときの固有番号

Public pubVALIDDATEtoday  '時刻を設定済みの場合その日付をセット
Public pubVALIDDATEminute  '分が変わったときにチェック開始用minute記憶

Public pubcmdline    'ｃｒｄふぁいるを起動したときにコマンドラインの引数用

'***************** ユニットとのコマンド設定 定数 *****************

 Public C_SETMODE$
 Public C_SETLED$
 Public C_SETRELAY$
 Public C_SETBUZZER$
 Public C_SETSCANNER$
 Public C_CLEARKEY$
 Public C_CLEARTAGDATABASE$
 Public C_CLEARTRANSACTIONDATABASE$
 Public C_GETSYSTEMINFORMATION$
 Public C_GETINPUTSSTATUS$
 Public C_GETSWITCHBLOCK$
 Public C_GETSOLDERLINKS$
 Public C_GETKEY$
 Public C_GETTAGDATABASE$
 Public C_GETTRANSACTIONDATABASE$
 Public C_GETTAG$              '
 Public C_SETSYSTEMINFORMATION$             '
 Public C_SETDATEANDTIME$             '
 Public C_ADDATAG$              '
 Public C_DELETEATAG$             '
 Public C_SUSPENDATAG$             '
 Public C_ADDEVENTS$             '
 Public C_GETUNITID$
 Public C_UPDATETAG$             '
 Public C_DOWNLOADTAGDATABASE$               '
 Public C_GETTRANSACTIONRECORD$               '
 Public C_GETREVISION$
 Public C_GETTAGRECORD$              '
 Public C_REMOVEEVENTS$              '
 Public C_TESTMEMORY$               '
 Public C_SETRTS$              '
 Public C_GETBATTERYSTATE$           '
 Public C_GETDATEANDTIME$               '
 Public C_GETDOWNLOADSTATUS$              '
 Public C_GETTRANSACTIONRANGE$
 Public C_GETTAGCHECKSUM$

'-------------　独自コマンド
 Public C_GETACCESSRECORD$  'Chr$(95)
 'AZUMA 追加 START (VER645)
 Public C_ADDTAGROOM$       'Chr$(96)     'インターホンVER1000以降対象、BM83用にカード設定時にカード番号とあわせて室番号を設定するコマンド
 Public C_SETTEL$           'Chr$(98)     '電話番号登録
 Public C_SETFAMILY$        'Chr$(99)     '電話番号ﾌｧﾐﾘｰ表示登録
 Public C_SAVE$             'Chr$(100)    '保存
 'AZUMA 追加 END (VER645)
 
 
 Public C_GETTELTRANSACTIONRANGE$ ' Chr$(120)
 Public C_GETTELACCESSRECORD$ ' Chr$(122)
 Public C_GETTELDATABASE$   ' Chr$(123)
 Public C_GETFAMILYADDRESS$ ' Chr$(124)     'AZUMA 追加　(VER606)
 Public C_GETADDRESSDATA$    ' Chr$(125)    'AZUMA 追加　(VER606)
 Public C_GETCARDROOM$ ' Chr$(126)          'AZUMA 追加　(VER608)
 Public C_SETCARDROOM$    ' Chr$(127)       'AZUMA 追加　(VER608)


 Public CM_TESTMODE$
 Public CM_ACCESSMODE$
 Public CM_SLEEPMODE$
 Public CM_TAGCOMMSMODE$
 
 Public CD_LATCHRELAY$
 Public CD_LEDDENY$
 
 Public CC_SETON$
 Public CC_SETOFF$
 
 
 Public vbht   'horizontal tab
 Public vblf   ' line feed
 Public vbcr   'carridge return
 
  Public CCMD_OK       '49
  Public CTIME_OUT     '50
  Public CINVALID_DATA '51
  Public CWRONG_MODE   '53
  
  
  Public C_FUZAIJIWA$   '"不在時は"
  Public C_HEDENWA$     ' "へ電話して下さい"
  Public C_GOUSITU$     ' "号室を呼出して下さい"
  Public C_BANGOUSENTAKU$      '"番号で選択:"
  Public C_JITAKUKEITAI$      '"自宅携帯"     AZUMA 追加 (VER605)
'AZUMA 追加 START (VER625)
' 宣言
Public Declare Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameA" (ByVal hModule As Long, ByVal lpFileName As String, ByVal nSize As Long) As Long
'AZUMA 追加 END (VER624)


'*************************************************************
'*
'*      定数設定モジュール
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Public Sub usrSET_CONSTANT()


'----- ユニットとのコマンド設定--------
       C_SETMODE$ = Chr$(65)
       C_SETLED$ = Chr$(66)
       C_SETRELAY$ = Chr$(67)
       C_SETBUZZER$ = Chr$(68)
       C_SETSCANNER$ = Chr$(69)
       C_CLEARKEY$ = Chr$(70)
       C_CLEARTAGDATABASE$ = Chr$(71)
       C_CLEARTRANSACTIONDATABASE$ = Chr$(72)
       C_GETSYSTEMINFORMATION$ = Chr$(73)
       C_GETINPUTSSTATUS$ = Chr$(74)
       C_GETSWITCHBLOCK$ = Chr$(75)
       C_GETSOLDERLINKS$ = Chr$(76)
       C_GETKEY$ = Chr$(77)
       C_GETTAGDATABASE$ = Chr$(78)
       C_GETTRANSACTIONDATABASE$ = Chr$(79)
       C_GETTAG$ = Chr$(80)        '
       C_SETSYSTEMINFORMATION$ = Chr$(81)        '
       C_SETDATEANDTIME$ = Chr$(82)        '
       C_ADDATAG$ = Chr$(83)        '
       C_DELETEATAG$ = Chr$(84)        '
       C_SUSPENDATAG$ = Chr$(85)        '
       C_ADDEVENTS$ = Chr$(86)        '
       C_GETUNITID$ = Chr$(87)
       C_UPDATETAG$ = Chr$(88)        '
       C_DOWNLOADTAGDATABASE$ = Chr$(89)        '
       C_GETTRANSACTIONRECORD$ = Chr$(90)         '
       C_GETREVISION$ = Chr$(101)
       C_GETTAGRECORD$ = Chr$(104)        '
       C_REMOVEEVENTS$ = Chr$(106)        '
       C_TESTMEMORY$ = Chr$(107)        '
       C_SETRTS$ = Chr$(109)        '
       C_GETBATTERYSTATE$ = Chr$(110)        '
       C_GETDATEANDTIME$ = Chr$(112)        '
       C_GETDOWNLOADSTATUS$ = Chr$(114)        '
       C_GETTRANSACTIONRANGE$ = Chr$(116)
       C_GETTAGCHECKSUM$ = Chr$(118)

'-----　独自コマンド
       C_GETACCESSRECORD$ = Chr$(95)
       'AZUMA 追加 START (VER645)
       C_ADDTAGROOM$ = Chr$(96)     'インターホンVER1000以降対象、BM83用にカード設定時にカード番号とあわせて室番号を設定するコマンド
       C_SETTEL$ = Chr$(98)         '電話番号登録
       C_SETFAMILY$ = Chr$(99)      '電話番号ﾌｧﾐﾘｰ表示登録
       C_SAVE$ = Chr$(100)          '保存
       'AZUMA 追加 END (VER645)
       
       C_GETTELTRANSACTIONRANGE$ = Chr$(120)
       C_GETTELACCESSRECORD$ = Chr$(122)
       C_GETTELDATABASE$ = Chr$(123)
       C_GETFAMILYADDRESS$ = Chr$(124)  'AZUMA 追加 (VER606)
       C_GETADDRESSDATA$ = Chr$(125)    'AZUMA 追加 (VER606)
       C_GETCARDROOM$ = Chr$(126)       'AZUMA 追加 (VER608)
       C_SETCARDROOM$ = Chr$(127)       'AZUMA 追加 (VER608)


 CM_TESTMODE$ = Chr$(5)
 CM_SLEEPMODE$ = Chr$(4)
 CM_ACCESSMODE$ = Chr$(1)
 CM_TAGCOMMSMODE$ = Chr$(7)
 CD_LATCHRELAY$ = Chr$(32)
 CC_SETON$ = Chr$(1)
 CC_SETOFF$ = Chr$(48)
 CD_LEDDENY$ = Chr$(4)
 
 C_FUZAIJIWA$ = "不在時は"
 C_HEDENWA$ = "へ電話して下さい"
 C_GOUSITU$ = "号室を呼出して下さい"
 C_BANGOUSENTAKU$ = "番号で選択"
 C_JITAKUKEITAI$ = "自宅携帯"    'AZUMA 追加 (VER605)
 
 
 vbht = Chr$(9) 'horizontal tab
 vblf = Chr$(10) ' line feed
 vbcr = Chr$(13) 'carridge return
 
  CCMD_OK = 49
  CTIME_OUT = 50
  CINVALID_DATA = 51
  CWRONG_MODE = 53

 
 End Sub
 
'AZUMA 削除 START (VER611)
''*************************************************************
''*
''*
''*  ユニットからのコマンドの受信ルーチン
''*
''*   OUT:以下
''* pubFMARK(1)         ：受信マーク
''* pubREC_RCVCMD(1)    ：受信コマンド
''* pubREC_RCVUNITID(4) ：受信ユニット
''* pubRCVDATA          ：受信ﾃﾞｰﾀ
''*
''*   IN:受信バッファ
''*   著者：KSC  作成：99.5.14   変更：
''*************************************************************
'Public Sub usrRECDATA()
'
''If pubWaitModem <> 0 Then
'
' '           usrWAIT10MS (2)  'モデムを使用している時は受信前に待ちを入れる。　ソフトモデム用
''End If
''    Do
''         DoEvents
''     Loop Until MAIN.MSComm.OutBufferCount = 0
'
'
''AZUMA 追加 START(VER604)
'    'Piafsモデム使用時　"Yes"設定
'    If F_PiafsUse = "Yes" Then
'        usrREC_PIAFS
'        Exit Sub
'    End If
''AZUMA 追加 END(VER604)
'
'
'    DUMMY1 = Timer
'
'    If F_RECBUFFERCLEAR = 0 Then ' F_RECBUFFERCLEAR（受信バッファクリアフラグ）＝０の時
'        MAIN.MSComm.InBufferCount = 0
'    End If
'
'
'    On Error GoTo L_REC_ERR
'
'    ReDim pubFMARK(1) As Byte
'    ReDim pubREC_RCVCMD(1) As Byte
'    ReDim pubREC_RCVUNITID(4) As Byte
'    ReDim pubRCVDATA(20) As Byte
'
'
'    MAIN.MSComm.InputLen = 1 '長さ１で読み取り
'
'    usrCLEARTIMER   ' pubTimer10ms=0
'    RCVLEN = 0
'    pubRCVCMD = 0
'
'
'
''----- Unitからの応答を待つ -------
'
'    Do While pubTimer10ms < RECWAITTIME + pubWaitModem + 100
'L_REC0:
'        dummy = DoEvents() '割り込みルーチンを処理
'        '--- 時間切れの場合は抜ける
'        If pubTimer10ms > (RECWAITTIME + WaitTimeForModem) + 200 Then GoTo L_REC_ERR
'
'        If MAIN.MSComm.InBufferCount >= 1 Then
'            pubFMARK = MAIN.MSComm.Input
'            ReDim Preserve pubFMARK(1) As Byte
'            If pubFMARK(0) = 33 Then     ' "!"であるときジャンプ
'                GoTo L_REC1
'            End If
'
'        End If
'
'        If MAIN.MSComm.InBufferCount >= 1 Then
'            ReDim pubFMARK(1) As Byte
'
'            GoTo L_REC0
'        End If
'
'    Loop
'
'    GoTo L_REC_END
'
'';-----------------------
'
'
'L_REC1:
'    If pubTimer10ms > pubRESPONSETIME Then
'        pubRESPONSETIME = pubTimer10ms
'
'    End If
'    DUMMY2 = Timer
'    dummy = DoEvents() '割り込みルーチンを処理
'
'    pubTimer10msSTART = Timer
'    pubTimer10ms = 0
'    DUMMYLEN = MAIN.MSComm.InBufferCount
'
'    Do While pubTimer10ms < (20 + pubRESPONSETIME) '応答時間に応じてタイムアウト時間を変える
'        'dummy = DoEvents() '割り込みルーチンを処理
'        usrSETTIMER10MS
'
'        If DUMMYLEN <> MAIN.MSComm.InBufferCount Then
'            GoTo L_REC1
'        End If
'
'        If (FGETACCESSRECORD <> 0) And _
'            (FGETACCESSRECORD = MAIN.MSComm.InBufferCount) Then
'            Exit Do
'        End If
'    Loop
'
'L_REC2:
'    DUMMY3 = Timer
'    RCVLEN = MAIN.MSComm.InBufferCount
'
'    If RCVLEN >= 5 Then
'        If F_GETUNITID = 1 Then
'            '---
'            MAIN.MSComm.InputLen = 1
'            pubREC_RCVCMD = MAIN.MSComm.Input ' 受信コマンドを読み取る
'            '---
'            MAIN.MSComm.InputLen = 4
'            pubREC_RCVUNITID = MAIN.MSComm.Input ' UNIT IDを読み取る
'
'        Else
'            '---
'            MAIN.MSComm.InputLen = 4
'            pubREC_RCVUNITID = MAIN.MSComm.Input ' UNIT IDを読み取る
'            '---
'            MAIN.MSComm.InputLen = 1
'            pubREC_RCVCMD = MAIN.MSComm.Input ' 受信コマンドを読み取る
'            '---
'            MAIN.MSComm.InputLen = RCVLEN - 5
'            pubRCVDATA = MAIN.MSComm.Input ' データーを読み取る
'
'        End If 'F_GETUNITIDのEND
'    End If 'RCVLENのEND
'
'    RCVLEN = RCVLEN - 5
'
'
'    ReDim Preserve pubREC_RCVCMD(1) As Byte
'    ReDim Preserve pubREC_RCVUNITID(4) As Byte
'
'    If F_GETUNITID <> 1 Then
'        BOUND = UBound(pubRCVDATA)
'        ReDim Preserve pubRCVDATA(BOUND) As Byte
'    End If
'
'    pubRCVCMD = pubREC_RCVCMD(0)
'    pubRCVUNITID = pubREC_RCVUNITID(0) + pubREC_RCVUNITID(1) * 256 + pubREC_RCVUNITID(2) * 256 ^ 2 + pubREC_RCVUNITID(3) * 256 ^ 3
'
'    '--------- ユニット受信データー中の 0DH 0AH を除去 ------FLEXI SCAN 15PAGEを参考
'
'    If Left$(pubUNITREVISION$(pubRCVUNITID), 1) <> "T" Then
'        For i = 0 To BOUND - 1
'            If pubRCVDATA(i) = 13 And pubRCVDATA(i + 1) = 10 Then
'                For j = i To BOUND - 1
'                    pubRCVDATA(j) = pubRCVDATA(j + 1)
'                Next
'
'                BOUND = BOUND - 1
'
'            End If
'        Next
'        ReDim Preserve pubRCVDATA(BOUND) As Byte
'    End If ' T の ENDIF
'
'    GoTo L_REC_END
'
'L_REC_ERR:
'
'    pubRCVCMD = 0
'
'L_REC_END:
'
'    RECWAITTIME = 50 '0.5秒に設定
'DUMMY4 = Timer
'End Sub
'AZUMA 削除 END (VER611)


'*************************************************************
'*
'*      初期化条件ファイル セーブルーチン
'*  ACTION:条件ファイル（FLEXSCAN.CFG)をセーブ
'*
'*   OUT:none    IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
'------------- 設定ファイルをＳＡＶＥする -----------

Public Sub usrSAVEINIFILE()
    Dim i As Integer   'AZUMA 追加 (VER638)
    Dim X As Integer   'AZUMA 追加 (VER638)
    Dim TEMP As String 'AZUMA 追加 (VER638)

    SaveSetting "JACKIN", "Startup", "Version", "4.0.0"
    SaveSetting "JACKIN", "Startup", "Savetime", Now
    'AZUMA 修正 START (VER604)
    'For i = 0 To 3
    For i = 0 To 8
    'AZUMA 修正 END (VER604)
        If SETCOM.Optioncom(i).Value = True Then
            SaveSetting "JACKIN", "Startup", "ComLocalNo", Str(i + 1) '通信ポート書き込み
        End If
        
        If SETCOM.OptionModemCom(i).Value = True Then
            SaveSetting "JACKIN", "Startup", "ComModemNo", Str(i + 1) 'MODEM通信ポート書き込み
        End If
        'AZUMA 削除 START (VER638)
'        'AZUMA 追加 START (VER620)
'        If SETCOM.OptionPiafsCom(i).Value = True Then
'            SaveSetting "JACKIN", "Startup", "ComPiafsNo", Str(i + 1) 'PIAFS通信ポート書き込み
'        End If
        'AZUMA 削除 END (VER638)
        If SETCOM.OptionVpnCom(i).Value = True Then
            SaveSetting "JACKIN", "Startup", "ComVpnNo", Str(i + 1)   'VPN通信ポート書き込み
        End If
        'AZUMA 追加 END (VER620)
    Next
    'AZUMA 修正 START (VER644)
    'SaveSetting "JACKIN", "Startup", "CommportBaud", Str(Left(MAIN.MSComm.Settings, 4)) '通信ボーレート書き込み
    Dim iPoint As Integer
    iPoint = InStr(MAIN.MSComm.Settings, ",")
    'AZUMA 修正 START (VER665)
    'SaveSetting "JACKIN", "Startup", "CommportBaud", Mid(MAIN.MSComm.Settings, 1, iPoint - 1) '通信ボーレート書き込み
    '接続先ごとにボーレートを保存する　※接続先が未選択の時は保存しない
    If GetBaudKeyName() <> "" Then
        SaveSetting "JACKIN", "Startup", GetBaudKeyName(), Mid(MAIN.MSComm.Settings, 1, iPoint - 1) '通信ボーレート書き込み
    End If
    'AZUMA 修正 END (VER665)
    'AZUMA 修正 END (VER644)
    If pubCardSetUNIT = "" Then
        pubCardSetUNIT = "1"
    End If
    SaveSetting "JACKIN", "Startup", "CardSetUnit", pubCardSetUNIT   '設定用ユニット
    SaveSetting "JACKIN", "SOPTION", "Check1", Str(SOPTION.Check1.Value)  '立ち上げ時にｶｰﾄﾞﾌｧｲﾙを自動で読み込むチェック
    SaveSetting "JACKIN", "SOPTION", "Check2", Str(SOPTION.Check2.Value)  '1:ﾘｱﾙﾀｲﾑアクセスレポート作成
    SaveSetting "JACKIN", "SOPTION", "Check3", Str(SOPTION.Check3.Value)  'ﾘｱﾙﾀｲﾑアクセスで一定時間後に画像を消去するかどうかのチェック
    SaveSetting "JACKIN", "SOPTION", "Check4", Str(SOPTION.Check4.Value)  '通行記録、月報ﾚﾎﾟｰﾄ作成時に月日と時刻を別桁にする
    SaveSetting "JACKIN", "SOPTION", "Check6", Str(SOPTION.Check6.Value)  'アクセス時刻を表示するかどうか　0＝表示しない
    SaveSetting "JACKIN", "SOPTION", "Check8", Str(SOPTION.Check8.Value)  'カード登録ファイル変更バックアップを行うかどうか　0＝行わない
    SaveSetting "JACKIN", "SOPTION", "Check9", Str(SOPTION.Check9.Value)  'スピードカード設定機能
    
    SaveSetting "JACKIN", "SOPTION", "Option1", Str(SOPTION.Option1.Value)  'ﾌﾟﾛｸﾞﾗﾑ起動時ﾒｲﾝｳｲﾝﾄﾞｳを最初に表示するかどうかのﾁｪｯｸ
    SaveSetting "JACKIN", "SOPTION", "Option2", Str(SOPTION.Option2.Value)  'ﾌﾟﾛｸﾞﾗﾑ起動時ﾘｱﾙﾀｲﾑ表示のｳｲﾝﾄﾞｳを最初に表示するかどうかのﾁｪｯｸ
    SaveSetting "JACKIN", "SOPTION", "Option3", Str(SOPTION.Option3.Value)  'ﾌﾟﾛｸﾞﾗﾑ起動時出退社表示のｳｲﾝﾄﾞｳを最初に表示するかどうかのﾁｪｯｸ
    SaveSetting "JACKIN", "SOPTION", "Option4", Str(SOPTION.Option4.Value)  'ﾌﾟﾛｸﾞﾗﾑ起動時在室表示のｳｲﾝﾄﾞｳを最初に表示するかどうかのﾁｪｯｸ
    
    SaveSetting "JACKIN", "SOPTION", "Check5", Str(SOPTION.Check5.Value)  '１：ｶｰﾄﾞ情報をユニットに設定時 個別設定モードでする
    
    SaveSetting "JACKIN", "SOPTION", "Text1", SOPTION.Text1.Text  '立ち上げ時に読み込むｶｰﾄﾞﾌｧｲﾙ
    SaveSetting "JACKIN", "SOPTION", "Text2", SOPTION.Text2.Text  'リアルタイム表示時の画像格納デイレクトリ
    SaveSetting "JACKIN", "SOPTION", "Text3", SOPTION.Text3.Text  '記憶アクセスレポートの収納ﾃﾞｲﾚｸﾄﾘ
    SaveSetting "JACKIN", "SOPTION", "Text4", SOPTION.Text4.Text  'ﾘｱﾙﾀｲﾑアクセスレポートの収納ﾃﾞｲﾚｸﾄﾘ
    SaveSetting "JACKIN", "SOPTION", "Text5", SOPTION.Text5.Text  'ﾘｱﾙﾀｲﾑアクセスで一定時間後に画像を消去する場合の時間
    SaveSetting "JACKIN", "SOPTION", "Text7", SOPTION.Text7.Text  'ﾓﾃﾞﾑ初期化ﾃﾞｰﾀｰを書き込む
    SaveSetting "JACKIN", "SOPTION", "Text8", SOPTION.Text8.Text  'カード登録ファイル変更バックアップを行うデイレクトリ
    
    '----- UNITNAMEの記憶 -------
    For i = 1 To 16
        If pubUNITIDNAME$(i) <> "" Then
            SaveSetting "JACKIN", "UNITNAME", "UNITNAME" + Str(i), pubUNITIDNAME$(i)
        End If
    Next
    
    '------------------ 出退社表示の記憶---------------
    
    TEMP = GetSetting("JACKIN", "SOPTION", "Text_ABSENTGRID_COLS", 4)
    
    If TEMP <> SOPTION.Text_ABSENTGRID_COLS.Text Then ' 出退社表示の列が変更されたとき
        'AZUMA 修正 START (VER638)
        'a = MsgBox("出退社表示列数が変更されました。出退社、在室、ﾘｱﾙﾀｲﾑ表示は次回ソフト起動まで使用できません", vbExclamation)
        'usrREALTIMESTOP
        Call MsgBox("出退社表示列数が変更されました。出退社、在室、ﾘｱﾙﾀｲﾑ表示は次回ソフト起動まで使用できません", vbExclamation)
        'AZUMA 修正 END (VER638)
    End If
    
    SaveSetting "JACKIN", "SOPTION", "Text_ABSENTGRID_COLS", SOPTION.Text_ABSENTGRID_COLS.Text  '出退社表示表示列数を書き込む
    
    ABSENT.ABSENTGRID.Cols = Val(SOPTION.Text_ABSENTGRID_COLS.Text) ' 出退社表示システムの列数設定
    For i = 0 To (Val(SOPTION.Text_ABSENTGRID_COLS.Text) - 1)
       SaveSetting "JACKIN", "ABSENT", "ABSENTGRIDCOLWIDTH" + Str(i), ABSENT.ABSENTGRID.ColWidth(i)
    Next
    
    SaveSetting "JACKIN", "SOPTION", "ABSENTGRIDFontName", ABSENT.ABSENTGRID.Font.Name  '出退社表示フォント名を書き込む
    SaveSetting "JACKIN", "SOPTION", "ABSENTGRIDFontSize", ABSENT.ABSENTGRID.Font.Size  '出退社表示フォントサイズを書き込む
    SaveSetting "JACKIN", "SOPTION", "ABSENTGRIDFontBold", ABSENT.ABSENTGRID.Font.Bold  '出退社表示フォントボールドを書き込む
    SaveSetting "JACKIN", "SOPTION", "ABSENTGRIDFontItalic", ABSENT.ABSENTGRID.Font.Italic  '出退社表示フォントイタリックを書き込む
    SaveSetting "JACKIN", "SOPTION", "ABSENTGRIDForeColor", ABSENT.ABSENTGRID.ForeColor  '出退社表示フォント文字色を書き込む
    
    '----- 出退社ユニットの記憶 -------
    For i = 0 To 15
        '"出社","退社","-" 設定記録
        SaveSetting "JACKIN", "SOPTION", "ABSENTUNITGRID" + Str(i), SOPTION.ABSENTUNITGRID.TextMatrix(i, 1)
    
        '----- 色を記録する
        SOPTION.ABSENTUNITGRID.Col = 2
        SOPTION.ABSENTUNITGRID.Row = i
        SaveSetting "JACKIN", "SOPTION", "ABSENTUNITGRIDCOLOR" + Str(i), SOPTION.ABSENTUNITGRID.CellBackColor
      
    Next
    
    '------------------ 在室表示の記憶---------------
    SaveSetting "JACKIN", "SOPTION", "ROOMGRIDFontName", ROOM.ROOMGRID.Font.Name  '在室表示フォント名を書き込む
    SaveSetting "JACKIN", "SOPTION", "ROOMGRIDFontSize", ROOM.ROOMGRID.Font.Size  '在室表示フォントサイズを書き込む
    SaveSetting "JACKIN", "SOPTION", "ROOMGRIDFontBold", ROOM.ROOMGRID.Font.Bold  '在室表示フォントボールドを書き込む
    SaveSetting "JACKIN", "SOPTION", "ROOMGRIDFontItalic", ROOM.ROOMGRID.Font.Italic  '在室表示フォントイタリックを書き込む
    SaveSetting "JACKIN", "SOPTION", "ROOMGRIDForeColor", ROOM.ROOMGRID.ForeColor  '在室表示フォント文字色を書き込む
    
    '----　最大検出ユニットの記憶
    
    SaveSetting "JACKIN", "SOPTION", "TextUNITMAX", SOPTION.TextUNITMAX.Text  'UNITMAXを書き込む
    '----　パスワードの記憶
    If SOPTION.TextPASSWORD.Text = "" Then
        SaveSetting "JACKIN", "SOPTION", "TextPASSWORD", SOPTION.TextPASSWORD.Text  'Passwordを書き込む
    End If
    If SOPTION.TextPASSWORD2.Text = "" Then
        SaveSetting "JACKIN", "SOPTION", "TextPASSWORD2", SOPTION.TextPASSWORD2.Text  'Passwordを書き込む
    End If
    '----出退社表示の表の幅記憶 ------
    
    For i = 0 To ABSENT.ABSENTGRID.Cols - 1
     SaveSetting "JACKIN", "ABSENT", "ABSENTGRIDCOLWIDTH", ABSENT.ABSENTGRID.ColWidth(i)  'セルの幅を書き込む
    Next
     
    '--------- 自動記録の記憶　-------
    SaveSetting "JACKIN", "SOPTION", "CHECKRECORDTIME", SOPTION.CheckRECORDTIME.Value  '自動記録するかどうかのチェック
    SaveSetting "JACKIN", "SOPTION", "PERIODMONTH", SOPTION.TextPERIODMONTH.Text '月間レポートの区切り日
     
     
    '--------- 印刷項目の設定　オプション　----------------
    
            For i = 0 To 26
                SaveSetting "JACKIN", "SOPTION", "CheckItem" + Str(i), Str(SOPTION.CheckItem(i).Value)
            Next i
     
    '--------- 有効期限項目の設定　--------------
    X = SOPTION.cmbVALID_TERM.ListIndex
    If X >= 1 And X <= 7 Then
        MAIN.grdCard.TextMatrix(0, X) = "開始期日　　　　　終了期日"
        DTgrdCARD(X, 0) = "開始期日　　　　　終了期日"
        pubVALIDDATEtoday = "" '設定日付をクリア
        pubVALIDDATEminute = "" '設定分をクリア
        
        'usrREALTIMESTOP                'AZUMA 修正  (VER638)
        MAIN.tmrVALIDDATE.Enabled = True
    Else
        MAIN.tmrVALIDDATE.Enabled = False
    
    End If
    X = 0 ' 有効期限機能をオフする

    SaveSetting "JACKIN", "SOPTION", "VALIDTERM", X '有効期限の項目番号記憶
    
    'AZUMA 追加 START (VER620)
    '----　応答時間の記憶
    SaveSetting "JACKIN", "SOPTION", "RESPONSETIME", SOPTION.txtResponsetime.Text  '応答時間を書き込む
    'AZUMA 削除 START (VER651)
    'If pubRESPONSETIME < Val(SOPTION.txtResponsetime.Text) Then
    '    pubRESPONSETIME = Val(SOPTION.txtResponsetime.Text)
    'End If
    'AZUMA 削除 END (VER651)
    'AZUMA 追加 END (VER620)
    'AZUMA 追加 START (VER624)
    '----　アカウント種類の記憶
    SaveSetting "JACKIN", "SOPTION", "ACTYPE", SOPTION.cmbAcType.ListIndex      'アカウント種類を書き込む
    pubAcType = SOPTION.cmbAcType.ListIndex
    'アカウント種類の設定値により機能を制限する
    SetAcType
    'AZUMA 追加 END (VER624)
    'AZUMA 追加 START (VER638)
    '----　接続先名の記憶
    SaveSetting "JACKIN", "SOPTION", "COMNAME1", SOPTION.TextCom1.Text  '接続先名1を書き込む
    SaveSetting "JACKIN", "SOPTION", "COMNAME2", SOPTION.TextCom2.Text  '接続先名2を書き込む
    SaveSetting "JACKIN", "SOPTION", "COMNAME3", SOPTION.TextCom3.Text  '接続先名3を書き込む
    pubComName1 = Val(SOPTION.TextCom1.Text)
    pubComName2 = Val(SOPTION.TextCom2.Text)
    pubComName3 = Val(SOPTION.TextCom3.Text)
    'AZUMA 追加 END (VER638)
    
    pubVALID_TERM = X 'VALID_TERMに値を設定
 
End Sub


'*************************************************************
'*
'*      受信メッセージ変換ルーチン
'*  ACTION:TRANSTYPE にしたがい TYPEMSG$ を出力
'*
'*   OUT:TYPEMSG$   pubTYPEMsgColor IN:TRANSTYPE
'*   著者：KSC  作成：99.5.14   変更：99.7.9
'*************************************************************

Public Sub usrMSGTRANSACTIONTYPE()
    
'-------------------------
    If pubDEBUG = vbYes Then
        On Error GoTo 0
    Else
        On Error GoTo L_MSGTRANSACTIONERR
    End If

  TYPEMSG$ = SETSTATUS.grdStatus.TextMatrix(TRANSTYPE + 1, 1) 'テキストを入力
  
  SETSTATUS.grdStatus.Col = 2 '文字色を選択
  SETSTATUS.grdStatus.Row = TRANSTYPE + 1 '文字色を選択
  
  
  TYPEMSGCOLOR = SETSTATUS.grdStatus.CellBackColor
    GoTo L_MSGTRANSACTIONEND
     
        
L_MSGTRANSACTIONERR:
    'AZUMA 修正 START (VER638)
    'dummy = MsgBox("通信内容に異常が発生しました", vbCritical + vbOKOnly)
    Call MsgBox("通信内容に異常が発生しました", vbCritical + vbOKOnly)
    'AZUMA 修正 END (VER638)
    
L_MSGTRANSACTIONEND:
    
        
        
End Sub


'*************************************************************
'*
'*      タイマクリアルーチン
'*  ACTION:pubTimer10ms、pubTimer1sをクリア
'*
'*   OUT:pubTimer10msSTART pubTimer10ms pubTimer1s   IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Public Sub usrCLEARTIMER()

    pubTimer10msSTART = Timer
    pubTimer10ms = 0
    pubTimer1s = 0
    
End Sub

'*************************************************************
'*
'*      ウエイトタイマ
'*  ACTION:指定した時間待ち
'*
'*   OUT:pubTimer10msSTART pubTimer10ms pubTimer1s   IN:none
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************

Public Sub usrWAIT10MS(Index)

    usrCLEARTIMER
    Do Until pubTimer10ms > Index ' 指定時間 待ち
        'AZUMA 修正 START (VER638)
        'dummy = DoEvents() '割り込みルーチンを処理
        DoEvents    '割り込みルーチンを処理
        'AZUMA 修正 END (VER638)
        usrSETTIMER10MS
    Loop
End Sub


'*************************************************************
'*
'*      タイマ設定ルーチン
'*  ACTION:pubTimer10ms、pubTimer1sを設定
'*
'*   INPUT:pubTimer10msSTART
'*   OUTPUT: pubTimer10ms= miliSECOND (0 to 999)
'*   著者：KSC  作成：99.5.14   変更：
'*************************************************************
Public Sub usrSETTIMER10MS()

    pubTimeNow = Timer
    
    If pubTimer10msSTART > pubTimeNow Then
        pubTimer10ms = ((pubTimeNow + 86400 - pubTimer10msSTART) * 100) Mod 10000
        pubTimer1s = Int(((pubTimeNow + 86400 - pubTimer10msSTART)) Mod 1000)
    Else
        pubTimer10ms = ((pubTimeNow - pubTimer10msSTART) * 100) Mod 10000
        pubTimer1s = Int(((pubTimeNow - pubTimer10msSTART)) Mod 1000)
    End If

  End Sub


'AZUMA 削除 START (VER638)
''*************************************************************
''*
''*      リアルタイム表示ストップルーチン
''*  ACTION:　REALTIMEをストップ
''*
''*   INPUT:none
''*   OUTPUT: リアルタイマおよびリアルタイムで表示されるメニューをSTOP
''*   著者：KSC  作成：2001.12.23   変更：
''*************************************************************
'
'Public Sub usrREALTIMESTOP()
'
'    REALTIME.tmrREALTIME.Enabled = False  'リアルタイム調査をストップする。
'    ABSENT.Visible = False
'    ROOM.Visible = False
'    REALTIME.Visible = False
'    MAIN.mnuRealtime.Enabled = False 'メニューをとめる
'    MAIN.mnuABSENT.Enabled = False 'メニューをとめる
'    MAIN.mnuROOM.Enabled = False 'メニューをとめる
'
'End Sub
'AZUMA 削除 END (VER638)

'AZUMA 削除 START (VER638)
''*************************************************************
''*
''*      リアルタイム表示スタートルーチン
''*  ACTION:　REALTIMEをストップ
''*
''*   INPUT:none
''*   OUTPUT: リアルタイマおよびリアルタイムで表示されるメニューをSTOP
''*   著者：KSC  作成：2001.12.23   変更：
''*************************************************************
'
'Public Sub usrREALTIMESTART()
'
'   If pubREALTIMEENABLE = vbTrue Then
'
'    REALTIME.tmrREALTIME.Enabled = True  'リアルタイム調査をストップする。
'    MAIN.mnuRealtime.Enabled = True 'メニューを操作できるようにする
'    MAIN.mnuABSENT.Enabled = True 'メニューを操作できるようにする
'    MAIN.mnuROOM.Enabled = True 'メニューを操作できるようにする
'   End If
'
'End Sub
'AZUMA 削除 END (VER638)

'*************************************************************
'*
'*      個別タグの設定
'*
'*
'*   INPUT:　pubVALIDTIMEY(1:2000) ,pubVALIDTIMEsuspend(vbyes or vbno) vbyes=suspend
'               pubVALIDUnitID
'*   OUTPUT: ユニットへ設定
'*   著者：KSC  作成：2002.6.20   変更：
'*************************************************************
Public Sub pubADDATAG()
    ReDim SENDDATA(10) As Byte
    Dim AMOD As Integer         'AZUMA 追加 (VER638)
    Dim i As Integer            'AZUMA 追加 (VER638)
    Dim SYO As Integer          'AZUMA 追加 (VER638)
    Dim PINCODE As Integer      'AZUMA 追加 (VER638)
    Dim ASUML As Byte           'AZUMA 追加 (VER638)
    Dim ASUMH As Byte           'AZUMA 追加 (VER638)
    
'---TAG VALUE SET ---
    If pubVALIDTIMEsuspend = 0 Then  '未登録タグ設定の場合は強制的に10000にする
        AMOD = 10000
    Else
        AMOD = Val(DTgrdCARD(8, pubVALIDTIMEY))
    End If
    
    For i = 0 To 3
        SYO = AMOD \ (256 ^ (3 - i))
        AMOD = AMOD Mod (256 ^ (3 - i))
        SENDDATA(3 - i) = SYO
    Next i
    
'--- TAG STATUS ---
    
    If pubVALIDTIMEsuspend = vbYes Then
        SENDDATA(4) = 1     'サスペンド
        
'        SENDDATA(0) = 0     'カード登録番号をクリア 2003.5.12
'        SENDDATA(1) = 0     'カード登録番号をクリア 2003.5.12
'        SENDDATA(2) = 0     'カード登録番号をクリア 2003.5.12
'        SENDDATA(3) = 0     'カード登録番号をクリア 2003.5.12
        
        
    Else
        Select Case DTgrdCARD(11, pubVALIDTIMEY)
        
        Case "通常"
            SENDDATA(4) = 2
        'AZUMA 修正 START (VER607)
        'Case "ﾏｽﾀｰ"
        '    SENDDATA(4) = 3
        'Case "中断"
        '    SENDDATA(4) = 1
        Case "ﾏｽﾀｰ"     '旧バージョン対応（ﾏｽﾀｰも通常にする）
            SENDDATA(4) = 2
        Case "中断"
            SENDDATA(4) = 3
        Case "ｾﾙﾌ"      'ICｶｰﾄﾞｾﾙﾌ登録
            SENDDATA(4) = 1
        'AZUMA 修正 END (VER607)
        Case ""
            SENDDATA(4) = 0
        Case Else
            SENDDATA(4) = 0
        End Select
            If pubVALIDTIMEsuspend = 0 Then  '未登録タグ設定の場合は強制的に未登録にする
               SENDDATA(4) = 0
            End If
    
    End If
    
'--- TAG POSITION -------

    SENDDATA(5) = pubVALIDTIMEY Mod 256
    SENDDATA(6) = pubVALIDTIMEY \ 256

    PINCODE = Val(DTgrdCARD(9, pubVALIDTIMEY))

    If PINCODE < 0 Then
    PINCODE = PINCODE + 65536
    End If
        

'--- TAG PIN ---
    SENDDATA(7) = (PINCODE) Mod 256 '9項目め MOD 256 を設定
    SENDDATA(8) = (PINCODE) \ 256   '9項目め \   256 を設定

    ASUML = SENDDATA(0) Xor SENDDATA(2) Xor SENDDATA(4) Xor SENDDATA(5) Xor SENDDATA(7)
    ASUMH = SENDDATA(1) Xor SENDDATA(3) Xor SENDDATA(6) Xor SENDDATA(8)
    SENDDATA(9) = ASUML
    SENDDATA(10) = ASUMH
        
        
    MAIN.MSComm.Output = "@" + Chr$(pubVALIDUNITID) + C_UPDATETAG$      'ユニット番号は１に固定　タグを再設定

    MAIN.MSComm.Output = SENDDATA
    usrRECDATA  'リターンコマンドを読み取る


End Sub

'*************************************************************
'*
'*    カード登録ファイルのバックアップ
'*
'*
'*   INPUT:　pubCARDFilename  SOPTION.TEXT8 SOPTION.check8
'*   OUTPUT: カード登録ファイルをTEXT8のデイレクトリに
'　　　　　　ﾊﾞｯｸｱｯﾌﾟ+yyyymmddnnss+pubCARDFilename
'*   著者：KSC  作成：2002.6.20   変更：
'*************************************************************
Public Sub pubFILEBACKUP()
    Dim pubcardfilenamebackup As String           'AZUMA 追加 (VER638)

    If SOPTION.Check8.Value = 1 And pubCARDFilename <> "" Then 'オートバックアップする場合
    
        pubcardfilenamebackup = pubCARDFilename 'ファイル名をバックアップ
        F_AUTOSAVE = 1
        pubCARDFilename = SOPTION.Text8.Text + "\" + "ﾊﾞｯｸｱｯﾌﾟ" + Format(Now, "yyyy年mm月dd日hh時nn分ss秒") + Dir(pubCARDFilename, vbNormal)
        
        MAIN.mnuSave_Click         'ﾌｧｲﾙをｾｰﾌﾞ
        F_AUTOSAVE = 0
        pubCARDFilename = pubcardfilenamebackup 'ファイル名を戻す
    
    End If
End Sub

'AZUMA 削除 START(VER611)
''AZUMA 追加 START(VER604)
''*************************************************************
''*
''*  PIAFSモデム用のユニットからのコマンドの受信ルーチン
''*
''*   OUT:以下
''* pubFMARK(1)         ：受信マーク
''* pubREC_RCVCMD(1)    ：受信コマンド
''* pubREC_RCVUNITID(4) ：受信ユニット
''* pubRCVDATA          ：受信ﾃﾞｰﾀ
''*
''*************************************************************
'Public Sub usrREC_PIAFS()
'    Dim DUMMYLEN As Integer
'    Dim iCnt As Integer
'
'    '送信待ち
'    Do
'         DoEvents
'    Loop Until MAIN.MSComm.OutBufferCount = 0
'
'    'DUMMY1 = Timer     'AZUMA 削除 (VER611)
'
'    If F_RECBUFFERCLEAR = 0 Then ' F_RECBUFFERCLEAR（受信バッファクリアフラグ）＝０の時
'        MAIN.MSComm.InBufferCount = 0
'    End If
'
'    On Error GoTo L_REC_ERR
'
'    ReDim pubFMARK(1) As Byte
'    ReDim pubREC_RCVCMD(1) As Byte
'    ReDim pubREC_RCVUNITID(4) As Byte
'    ReDim pubRCVDATA(20) As Byte
'    ReDim bytData(26) As Byte
'
'    pubRCVCMD = 0
'
'    '-------- !の受信を待つ ---
'    usrCLEARTIMER 'timer をクリア
'
'    MAIN.MSComm.InputMode = comInputModeBinary '入力をバイナリモードに
'    MAIN.MSComm.InputLen = 1 '長さ１で読み取り
'    Do While pubTimer10ms < RECWAITTIME + pubWaitModem + 100
'        If MAIN.MSComm.InBufferCount > 0 Then
'            pubFMARK = MAIN.MSComm.Input
'            If pubFMARK(0) = 33 Then     ' "!"であるときジャンプ
'                '!受信
'                GoTo L_REC1
'            End If
'        End If
'        DoEvents
'    Loop
'    GoTo L_REC_ERR
'
''AZUMA 修正 START (VER608)
''L_REC1:
''    '-------- 応答時間を設定 ---
''    If pubTimer10ms > pubRESPONSETIME Then
''         pubRESPONSETIME = pubTimer10ms
''    End If
''
''    '-------- 受信を待つ ---
''    usrCLEARTIMER 'timer をクリア
''    DUMMYLEN = 0
''    Do While pubTimer10ms < (20 + pubRESPONSETIME) '応答時間に応じてタイムアウト時間を変える
''        DoEvents
''        If (MAIN.MSComm.InBufferCount > 0) And (DUMMYLEN = MAIN.MSComm.InBufferCount) Then
''            '受信待ち終了
''            GoTo L_REC2
''        End If
''        DUMMYLEN = MAIN.MSComm.InBufferCount
''        If (FGETACCESSRECORD <> 0) And _
''            (FGETACCESSRECORD = MAIN.MSComm.InBufferCount) Then
''            '受信待ち終了
''            GoTo L_REC2
''        End If
''    Loop
''    GoTo L_REC_ERR
'L_REC1:
'    '-------- 応答時間を設定 ---
'    If pubTimer10ms > pubRESPONSETIME Then
'         pubRESPONSETIME = pubTimer10ms
'    End If
'
'    'DUMMY2 = Timer          'AZUMA 削除 (VER611)
'    dummy = DoEvents() '割り込みルーチンを処理
'
'    pubTimer10msSTART = Timer
'    pubTimer10ms = 0
'    DUMMYLEN = MAIN.MSComm.InBufferCount
'
'    Do While pubTimer10ms < (20 + pubRESPONSETIME) '応答時間に応じてタイムアウト時間を変える
'        'dummy = DoEvents() '割り込みルーチンを処理
'        usrSETTIMER10MS
'        If DUMMYLEN <> MAIN.MSComm.InBufferCount Then
'            GoTo L_REC1
'        End If
'
'        If (FGETACCESSRECORD <> 0) And _
'            (FGETACCESSRECORD = MAIN.MSComm.InBufferCount) Then
'            Exit Do
'        End If
'    Loop
''AZUMA 修正 END (VER608)
'
'L_REC2:
'    '-------- データ受信 ---
'    RCVLEN = MAIN.MSComm.InBufferCount
'
'    If RCVLEN >= 5 Then
'        MAIN.MSComm.InputLen = 4
'        pubREC_RCVUNITID = MAIN.MSComm.Input ' UNIT IDを読み取る
'        '---
'        MAIN.MSComm.InputLen = 1
'        pubREC_RCVCMD = MAIN.MSComm.Input   ' 受信コマンドを読み取る
'        '---
'        MAIN.MSComm.InputLen = 0
'        pubRCVDATA = MAIN.MSComm.Input      ' データーを読み取る
'    End If 'RCVLENのEND
'
'    ReDim Preserve pubREC_RCVCMD(1) As Byte
'    ReDim Preserve pubREC_RCVUNITID(4) As Byte
'
'    BOUND = UBound(pubRCVDATA)
'    ReDim Preserve pubRCVDATA(BOUND) As Byte
'
'    pubRCVCMD = pubREC_RCVCMD(0)
'    pubRCVUNITID = pubREC_RCVUNITID(0) + pubREC_RCVUNITID(1) * 256 + pubREC_RCVUNITID(2) * 256 ^ 2 + pubREC_RCVUNITID(3) * 256 ^ 3
'
'    '--------- ユニット受信データー中の 0DH 0AH を除去 ------FLEXI SCAN 15PAGEを参考
'
'    If Left$(pubUNITREVISION$(pubRCVUNITID), 1) <> "T" Then
'
'        For i = 0 To BOUND - 1
'            If pubRCVDATA(i) = 13 And pubRCVDATA(i + 1) = 10 Then
'                For j = i To BOUND - 1
'                    pubRCVDATA(j) = pubRCVDATA(j + 1)
'                Next
'
'                BOUND = BOUND - 1
'
'            End If
'        Next
'        ReDim Preserve pubRCVDATA(BOUND) As Byte
'    End If ' T の ENDIF
'
'    GoTo L_REC_END
'
'L_REC_ERR:
'
'    pubRCVCMD = 0
'
'L_REC_END:
'
'    RECWAITTIME = 50 '0.5秒に設定
'
'End Sub
''AZUMA 追加 END(VER604)
'AZUMA 削除 END(VER611)


'AZUMA 追加 START (VER607)
'*************************************************************
'数値チェック　　0～9のみOK
'                ※CRLFは文字列から外す 'AZUMA 追加 (VER625)
'戻り値  False：ｴﾗｰ
'*************************************************************
'AZUMA 修正 START (VER624)
'Public Function IsDigit(ByVal Value As String) As Boolean
Public Function IsDigit(ByRef Value As String) As Boolean
    Dim strText As String
    Dim strMid As String
'AZUMA 修正 END (VER624)
    Dim K As Long
    'AZUMA 修正 START (VER624)
    strText = ""
    Value = Trim(Value)
    'AZUMA 修正 END (VER624)

    If Len(Value) = 0 Then
        IsDigit = False
        Exit Function
    End If

    For K = 1 To Len(Value)
        'AZUMA 修正 START (VER624)
        'If Not Mid(Value, K, 1) Like "[0-9]" Then Exit Function
        strMid = Mid(Value, K, 1)
        If (Asc(strMid) >= Asc("0")) And (Asc(strMid) <= Asc("9")) Then
            '0-9と-は設定する
            strText = strText & strMid
        ElseIf (Asc(strMid) = 13) Or (Asc(strMid) = 10) Then
            'CR、LFはエラーにせず外す
        Else
            IsDigit = False
            Exit Function
        End If
        'AZUMA 修正 END (VER624)
    Next K
    'AZUMA 修正 START (VER624)
    'CR,LFを抜いた文字を設定する
    Value = strText
    'AZUMA 修正 END (VER624)

    IsDigit = True

End Function
'AZUMA 追加 START (VER607)

'AZUMA 追加 START (VER611)
'*************************************************************
'*  ユニットの受信ルーチン
'*
'*   pubRCVUNITID   ：ユニットID
'*   pubRCVCMD      ：受信コマンド
'*   pubRCVDATA     ：受信ﾃﾞｰﾀ
'*
'*   著者：AZUMA  作成：2015.10.14   変更：
'*************************************************************
Public Sub usrRECDATA()
    Dim strFull As String
    Dim bytFull() As Byte
    'Dim i As Integer               'AZUMA 削除 (VER639)
    Dim i As Long                   'AZUMA 追加 (VER639)
    Dim bytTemp() As Byte
    Dim DUMMYLEN As Integer           'AZUMA 追加 (VER638)
    'Dim BOUND As Integer           'AZUMA 追加 (VER638)    'AZUMA 削除 (VER639)
    Dim BOUND As Long           'AZUMA 追加 (VER639)
    'Dim j As Integer            'AZUMA 追加 (VER638)       'AZUMA 削除 (VER639)
    Dim j As Long               'AZUMA 追加 (VER639)
    Dim lBuffer As Long         'AZUMA 追加 (VER652)
    
    'AZUMA 削除 START (VER652)
    'On Error GoTo L_REC_ERR
    'AZUMA 削除 END (VER652)

    '初期化
    pubRCVUNITID = 0                'ユニットID
    pubRCVCMD = 0                   '受信コマンド
    ReDim pubRCVDATA(20) As Byte    '受信ﾃﾞｰﾀ
    strFull = ""

    If F_RECBUFFERCLEAR = 0 Then ' F_RECBUFFERCLEAR（受信バッファクリアフラグ）＝０の時
        MAIN.MSComm.InBufferCount = 0
    End If

    'AZUMA 修正 START (VER652)
'    '-------- !の受信を待つ ---
'    MAIN.MSComm.InputLen = 1                    '長さ１で読み取り
'    MAIN.MSComm.InputMode = comInputModeBinary  '入力をバイナリモードに
'    usrCLEARTIMER   ' pubTimer10ms=0
'
'    Do While pubTimer10ms < RECWAITTIME + pubWaitModem + 100
'        If MAIN.MSComm.InBufferCount > 0 Then
'            bytTemp = MAIN.MSComm.Input
'            If bytTemp(0) = 33 Then     ' "!"であるときジャンプ
'                '!受信
'                GoTo L_REC1
'            End If
'        End If
'        DoEvents
'    Loop
'    GoTo L_REC_ERR
'
'L_REC1:
'    'AZUMA 追加 START (VER645)
'    'デバッグ
'    'Debug.Print ("pubTimer10ms:" & pubTimer10ms)
'    'AZUMA 追加 END (VER645)
'    If pubTimer10ms > pubRESPONSETIME Then
'        pubRESPONSETIME = pubTimer10ms
'    End If
'    DoEvents
'
'    pubTimer10msSTART = Timer
'    pubTimer10ms = 0
'    DUMMYLEN = MAIN.MSComm.InBufferCount
'
'    'AZUMA 修正 START (VER651)
'    'Do While pubTimer10ms < (20 + pubRESPONSETIME) '応答時間に応じてタイムアウト時間を変える
'    Do While pubTimer10ms < (20 + pubRESPONSETIME + SOPTION.txtResponsetime.Text) '応答時間に応じてタイムアウト時間を変える
'    'AZUMA 修正 END (VER651)
'         'タイマ設定ルーチン
'         usrSETTIMER10MS
'
'         If MAIN.MSComm.InBufferCount > 1000 Then           '1000←5000　AZUMA 修正 (VER612)
'             '受信データが1000を超えたら分割して読み取る    '1000←5000　AZUMA 修正 (VER612)
'             MAIN.MSComm.InputLen = MAIN.MSComm.InBufferCount '長さ
'             strFull = strFull & MAIN.MSComm.Input ' データーを読み取る
'             DUMMYLEN = 0
'         End If
'
'         If DUMMYLEN <> MAIN.MSComm.InBufferCount Then
'             GoTo L_REC1
'         End If
'
'         If (FGETACCESSRECORD <> 0) And _
'             (FGETACCESSRECORD = MAIN.MSComm.InBufferCount) Then
'             Exit Do
'         End If
'    Loop
'
'    'AZUMA 追加 START (VER645)
'    'デバッグ
'    'Debug.Print ("pubTimer10ms:" & pubTimer10ms)
'    'AZUMA 追加 END (VER645)
'
'    '-------- データ受信 ---
'    MAIN.MSComm.InputLen = MAIN.MSComm.InBufferCount '長さ
'    strFull = strFull & MAIN.MSComm.Input ' データーを読み取る
    '-------- !の受信を待つ ---
    MAIN.MSComm.InputLen = 1                    '長さ１で読み取り
    MAIN.MSComm.InputMode = comInputModeBinary  '入力をバイナリモードに

    'タイマー開始
    MAIN.TimerWait.Enabled = True
    pubTimer10msWait = 0
    Do
        If MAIN.MSComm.InBufferCount > 0 Then
            bytTemp = MAIN.MSComm.Input
            If bytTemp(0) = 33 Then     ' "!"であるときジャンプ
                '!受信
                'pubRESPONSETIMEに待ち時間を設定
                pubRESPONSETIME = pubTimer10msWait
                If pubRESPONSETIME = 0 Then
                    '0の時は1を設定
                    pubRESPONSETIME = 1
                End If
                'デバッグ表示
                'Debug.Print ("pubRESPONSETIME：" & pubRESPONSETIME)       'AZUMA 削除 (VER655)
                Exit Do
            End If
        End If
        If pubTimer10msWait > 300 + Val(SOPTION.txtResponsetime.Text) Then
            '3秒以内に"!"を受信できない時はでる
            'タイマを止める
            MAIN.TimerWait.Enabled = False
            'デバッグ表示
            'Debug.Print ("Timer10ms[!未受信]：" & pubTimer10msWait)    'AZUMA 削除 (VER655)
            Exit Sub
        End If
        DoEvents
    Loop
    
    'タイマクリア
    pubTimer10msWait = 0
    '受信バッファをクリア
    lBuffer = 0
    Do
        If lBuffer = MAIN.MSComm.InBufferCount Then
            '長さが変わらない時
            If pubTimer10msWait > (pubRESPONSETIME * 3 + Val(SOPTION.txtResponsetime.Text)) Then
                '「!」を受信するまでの時間×3倍+「オプション画面の応答時間」を超えたので出る
                'デバッグ表示
                'Debug.Print ("Timer10ms[TimeOut]:" & pubTimer10msWait)    'AZUMA 削除 (VER655)
                Exit Do
            End If
        Else
            '長さを保持
            lBuffer = MAIN.MSComm.InBufferCount
            
            '指定した長さになった時はでる
            If (FGETACCESSRECORD <> 0) And _
                 (FGETACCESSRECORD = lBuffer) Then
                 Exit Do
            End If
    
            '受信データが1000を超えたら分割して読み取る
            If lBuffer > 1000 Then
                MAIN.MSComm.InputLen = lBuffer '長さ
                strFull = strFull & MAIN.MSComm.Input ' データーを読み取る
                '長さクリア
                lBuffer = 0
            End If
            
            'タイマクリア
            pubTimer10msWait = 0
        End If
        DoEvents
    Loop
    'タイマを止める
    MAIN.TimerWait.Enabled = False

    '-------- データ受信 ---
    MAIN.MSComm.InputLen = MAIN.MSComm.InBufferCount '長さ
    strFull = strFull & MAIN.MSComm.Input ' データーを読み取る
    'AZUMA 修正 END (VER652)

    'string→byte変換
    bytFull = strFull
    RCVLEN = UBound(bytFull) + 1

    If RCVLEN >= 5 Then
        'ユニットＩＤ---
        pubRCVUNITID = bytFull(0) + bytFull(1) * 256 + bytFull(2) * 256 ^ 2 + bytFull(3) * 256 ^ 3
        '---
        '受信コマンド---
        pubRCVCMD = bytFull(4)
        '---
        '受信データ---
        ReDim pubRCVDATA(RCVLEN - 5)
        For i = 5 To RCVLEN - 1
            pubRCVDATA(i - 5) = bytFull(i)
        Next
    End If 'RCVLENのEND

    BOUND = UBound(pubRCVDATA)

    '--------- ユニット受信データー中の 0DH 0AH を除去 ------FLEXI SCAN 15PAGEを参考

    If Left$(pubUNITREVISION$(pubRCVUNITID), 1) <> "T" Then
        For i = 0 To BOUND - 1
            If pubRCVDATA(i) = 13 And pubRCVDATA(i + 1) = 10 Then
                For j = i To BOUND - 1
                    pubRCVDATA(j) = pubRCVDATA(j + 1)
                Next

                BOUND = BOUND - 1

            End If
        Next
        ReDim Preserve pubRCVDATA(BOUND) As Byte
    End If ' T の ENDIF

'AZUMA 削除 START (VER652)
'    GoTo L_REC_END
'
'L_REC_ERR:
'
'    pubRCVCMD = 0
'
'L_REC_END:
'    'AZUMA 修正 START (VER645)
'    'RECWAITTIME = 50 '0.5秒に設定
'    If RECWAITTIME < 50 Then
'        RECWAITTIME = 50 '0.5秒に設定
'    End If
'    'AZUMA 修正 END (VER645)
'AZUMA 削除 END (VER652)
End Sub

'AZUMA 追加 START (VER624)
'*************************************************************
'オプション画面のアカウント種類の設定値により使用可能な機能を制限する
'*************************************************************
Public Sub SetAcType()
    Dim blnSet As Boolean
    
    If pubAcType = 0 Then
        'ユーザーモード（機能制限あり）
        'AZUMA 修正 START (VER638)
        'blnSet = fale
        blnSet = False
        'AZUMA 修正 END (VER638)
    Else
        '管理者モード（機能制限なし）
        blnSet = True
    End If
    
    '[メイン画面]－[編集メニュー]－[項目]
    MAIN.mnuSetterm.Visible = blnSet
    
    '[メイン画面]－[設定メニュー]－[ユニット名]
    MAIN.mnuSetunitname.Visible = blnSet
    
    '[メイン画面]－[設定メニュー]－[ダイヤルリスト]
    MAIN.mnuDiallist.Visible = blnSet
    
    '[メイン画面]－[設定メニュー]－[状況表示]
    MAIN.mnuSetstatus.Visible = blnSet
    
    '[メイン画面]－[リモートメニュー]
    MAIN.mnuRemoteset.Visible = blnSet
    
    'AZUMA 追加 START (VER625)
    '列幅を設定(ユーザーモードの時に非表示となる列がある為)
    Call SetCardColWidth(MAIN.grdCard)
    'AZUMA 追加 END (VER625)

End Sub
'AZUMA 追加 END (VER624)


'AZUMA 追加 START (VER625)
'-----------------------------------------------------------------------
'デバッグモードか確認する
'   戻り値：デバッグモードならvbYes
'-----------------------------------------------------------------------
Public Sub ChkDebugMode()
    Dim strFileName As String
    Dim lngCount As Long
    
    'blnDebug = False               'AZUMA 削除 (VER638)

    On Error Resume Next

    strFileName = String(255, 0)
    lngCount = GetModuleFileName(App.hInstance, strFileName, 255)
    strFileName = Left(strFileName, lngCount)
    
    If UCase(Right(strFileName, 7)) = "VB6.EXE" Then
        'デバッグモード
        pubDEBUG = vbYes
    Else
        pubDEBUG = vbNo
    End If
End Sub
'AZUMA 追加 END (VER624)


'AZUMA 追加 START (VER625)
'*************************************************************
'*  ｶｰﾄﾞﾘｽﾄ画面の表の列幅を設定する
'*
'*　GColWidthの設定値を反映させる
'*  rObjCard　：　ｶｰﾄﾞﾘｽﾄ画面の表オブジェクト
'*
'*  ユーザーモード設定時に表示する列
'*  ・No
'*  ・室番号
'*  ・氏名
'*  ・備考
'*  ・カード固有番号
'*  ・暗証番号
'*  ・カード種類
'*************************************************************
Public Sub SetCardColWidth(ByRef rObjCard As Object)
    Dim i As Integer
    
    For i = GCno To GCaccess16
        If pubAcType = 0 Then
            'ユーザーモード（機能制限あり）の時は電話番号関連の項目を非表示にする
            Select Case i
            Case GCno, GCroom, GCname, GCbikou, GCcardno, GCpassword, GCcardtype
                'No、室番号、氏名、備考、ｶｰﾄﾞ固有番号、暗証番号、ｶｰﾄﾞ種類
                rObjCard.ColWidth(i) = GColWidth(i)
            Case Else
                rObjCard.ColWidth(i) = 0
            End Select
        Else
            '管理者モード（機能制限なし）
            rObjCard.ColWidth(i) = GColWidth(i)
        End If
    Next
    
End Sub
'AZUMA 追加 END (VER625)


'AZUMA 追加 START (VER625)
'*************************************************************
'*  電話ﾘｽﾄ画面の表の列幅を設定する
'*
'*　GColWidthの設定値を反映させる
'*
'*  ユーザーモード設定時は電話ﾘｽﾄ列は非表示
'*************************************************************
Public Sub SetTelColWidth(ByRef rObjCard As Object)
    Dim i As Integer
    
    For i = GCno To GCtellist
        If pubAcType = 0 Then
            'ユーザーモード（機能制限あり）の時は電話番号関連の項目を非表示にする
            Select Case i
            Case GCtellist
                '電話ﾘｽﾄ
                rObjCard.ColWidth(i) = 0
            Case Else
                rObjCard.ColWidth(i) = GColWidth(i)
            End Select
        Else
            '管理者モード（機能制限なし）
            rObjCard.ColWidth(i) = GColWidth(i)
        End If
    Next
    
End Sub
'AZUMA 追加 END (VER625)



'AZUMA 追加 START (VER638)
'*************************************************************
'*  10ms単位で待つ
'*  最大10000msまで設定可能
'*************************************************************
Public Sub Wait10ms(ByVal vCount As Integer)
    
    '10msタイマクリア
    pubTimer10msWait = 0
    'タイマー開始
    MAIN.TimerWait.Enabled = True
    '設定されたカウントまで待つ
    Do While pubTimer10msWait < vCount
        DoEvents  '割り込みルーチンを処理
    Loop
    
    '使用しない時は停止
    MAIN.TimerWait.Enabled = False
    
End Sub
'AZUMA 追加 END (VER638)

'AZUMA 追加 START (VER665)
'*************************************************************
'*  通信ボーレートを保存するレジストリのキー名を取得する
'*
'*   通信ボーレートは接続先(pubCOMSELECT)ごとに保存する
'*   ※VPN経由（TCP/IP通信）は中継機との間を115200bps、ﾛｰｶﾙﾎﾟｰﾄは9600bpsで使う為
'*
'*   戻り値  ：キー名　※接続先が未選択の時は""
'*************************************************************
Public Function GetBaudKeyName() As String

    '現在の接続先のキー名
    GetBaudKeyName = GetBaudKeyNameOf(pubCOMSELECT)

End Function

'*************************************************************
'*  指定した接続先の通信ボーレートを保存するレジストリのキー名を取得する
'*
'*   vComSelect ：接続先（LOCAL：ﾛｰｶﾙﾎﾟｰﾄ　MODEM：ﾓﾃﾞﾑ経由　VPN：VPN経由）
'*
'*   戻り値     ：キー名　※上記以外（未選択）の時は""
'*************************************************************
Public Function GetBaudKeyNameOf(ByVal vComSelect As String) As String

    Select Case vComSelect
    Case "LOCAL"
        GetBaudKeyNameOf = "CommportBaud"       'ﾛｰｶﾙﾎﾟｰﾄ経由　※従来のキーをそのまま使う
    Case "MODEM"
        GetBaudKeyNameOf = "CommportBaudModem"  'ﾓﾃﾞﾑ経由
    Case "VPN"
        GetBaudKeyNameOf = "CommportBaudVpn"    'VPN経由
    Case Else
        GetBaudKeyNameOf = ""                   '未選択
    End Select

End Function

'*************************************************************
'*  カード一覧／室番号一覧の受信データ(pubRCVDATA)を検証する
'*
'*   通信経路でデータが欠けると以降のデータがずれて、見出し行や
'*   別のメモリ番号の行に書き込んでしまう為、表に書き込む前に確認する
'*
'*   vRecLen ：1件のバイト数（カード一覧=11、室番号一覧=4）
'*
'*   戻り値  ：""=正常、""以外=エラー内容（メッセージ表示用）
'*
'*   ＜受信データの並び＞
'*     (0)(1)          件数（下位、上位）
'*     (2)以降         1件ごとのデータ　※先頭2バイトはメモリ番号（下位、上位）
'*     最後の2バイト   チェックサム（上位、下位）
'*   ＜チェックサム＞  下記の16ビット値を全件分、排他的論理和したもの
'*     カード一覧：メモリ番号、カード番号の上位16ビット、カード番号の下位16ビット、暗証番号、カード種類
'*     室番号一覧：メモリ番号、室番号
'*   ※バイト数の一致とチェックサムの確認はVER3000以降のユニットのみ行う
'*     VER3000より前のユニットは実データで確認できていない為、メモリ番号の範囲と最低限の長さだけ確認する
'*************************************************************
Public Function ChkCardListData(ByVal vRecLen As Long) As String
    Dim lLen As Long            '受信データのバイト数
    Dim lNum As Long            '件数
    Dim lNeed As Long           '正しいバイト数（チェックサムの2バイトを含む）
    Dim lOfs As Long            '1件の先頭位置
    Dim lPos As Long            'メモリ番号
    Dim lSum As Long            'チェックサムの計算値
    Dim lRcvSum As Long         'チェックサムの受信値
    Dim blnStrict As Boolean    'True：バイト数の一致とチェックサムも確認する
    Dim i As Long

    ChkCardListData = ""

    'AZUMA 修正 START (VER665)
    'lLen = UBound(pubRCVDATA) + 1
    'usrRECDATAは pubRCVDATA を「データのバイト数」でReDimしている為、配列の要素数はデータより1個多い
    '（最後の要素は未使用）。データのバイト数は UBound と同じになる
    lLen = UBound(pubRCVDATA)
    'AZUMA 修正 END (VER665)
    If lLen < 2 Then
        ChkCardListData = "受信データがありません"
        Exit Function
    End If

    '件数
    lNum = CLng(pubRCVDATA(0)) + 256& * CLng(pubRCVDATA(1))
    If lNum > K_CARDMAXNUM Then
        ChkCardListData = "件数が範囲外です（" & lNum & "件）"
        Exit Function
    End If

    'VER3000以降のユニットはバイト数の一致とチェックサムも確認する
    blnStrict = False
    If pubRCVUNITID >= 1 And pubRCVUNITID <= 16 Then
        If Val(M_VERSION(pubRCVUNITID)) >= 3000 Then
            blnStrict = True
        End If
    End If

    'バイト数　※厳密に確認しない時もチェックサムを除いた長さは必要
    lNeed = 2 + lNum * vRecLen + 2
    If (blnStrict And lLen <> lNeed) Or (lLen < lNeed - 2) Then
        ChkCardListData = "受信バイト数が合いません（受信 " & lLen & " バイト／正しくは " & lNeed & " バイト）"
        Exit Function
    End If

    'メモリ番号の範囲を確認しながらチェックサムを計算する
    lSum = 0
    For i = 0 To lNum - 1
        lOfs = 2 + i * vRecLen
        lPos = CLng(pubRCVDATA(lOfs)) + 256& * CLng(pubRCVDATA(lOfs + 1))
        If lPos < 1 Or lPos > K_CARDMAXNUM Then
            '0は見出し行、最大値超えは表の範囲外になる
            ChkCardListData = (i + 1) & "件目のメモリ番号が範囲外です（" & lPos & "）"
            Exit Function
        End If
        If vRecLen = 11 Then
            'カード一覧  (+2)-(+5):カード番号  (+6)(+7):暗証番号  (+10):カード種類
            lSum = lSum Xor lPos _
                        Xor (CLng(pubRCVDATA(lOfs + 4)) + 256& * CLng(pubRCVDATA(lOfs + 5))) _
                        Xor (CLng(pubRCVDATA(lOfs + 2)) + 256& * CLng(pubRCVDATA(lOfs + 3))) _
                        Xor (CLng(pubRCVDATA(lOfs + 6)) + 256& * CLng(pubRCVDATA(lOfs + 7))) _
                        Xor CLng(pubRCVDATA(lOfs + 10))
        Else
            '室番号一覧  (+2)(+3):室番号
            lSum = lSum Xor lPos _
                        Xor (CLng(pubRCVDATA(lOfs + 2)) + 256& * CLng(pubRCVDATA(lOfs + 3)))
        End If
    Next

    'チェックサム　※上位、下位の順で受信する
    If blnStrict Then
        lRcvSum = 256& * CLng(pubRCVDATA(lNeed - 2)) + CLng(pubRCVDATA(lNeed - 1))
        If lSum <> lRcvSum Then
            ChkCardListData = "チェックサムが合いません"
        End If
    End If

End Function
'AZUMA 追加 END (VER665)


