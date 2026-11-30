Attribute VB_Name = "modSample"
'==============================================================================
' Excess - 案件管理のサンプル（DB・テーブル・データ・クエリ・画面を一度に作る）
'==============================================================================
Option Explicit

Public Sub Excess_BuildSample()
    Dim p As Variant
    If Denied(CanManageDb(), "サンプルの作成") Then Exit Sub
    p = Application.GetSaveAsFilename(InitialFileName:=ThisWorkbook.Path & "\案件管理サンプル.accdb", _
                                      FileFilter:="Access データベース (*.accdb),*.accdb", Title:="サンプル DB の保存先")
    If VarType(p) = vbBoolean Then Exit Sub
    If LCase$(Right$(p, 6)) <> ".accdb" Then p = p & ".accdb"
    BuildSampleAt CStr(p)
End Sub

' サンプルを作る（テストからも呼ぶ）
Public Function BuildSampleAt(ByVal p As String) As Boolean
    Dim cn As Object, s As Variant, msg As String, defs As Object, errs As New Collection
    If Denied(CanManageDb(), "サンプルの作成") Then Exit Function
    If Ask("案件管理のサンプル DB を作ります。" & vbCrLf & _
           "同じ名前のクエリ（案件一覧・要注意の案件・ステータス別・対応履歴一覧）と画面レイアウト（顧客・案件）のシートは、サンプルで置き換わります。よろしいですか？", _
           vbOKCancel, vbOK) <> vbOK Then Exit Function
    If FileExists(p) Then
        If Ask("同じ名前のファイルがあります。消して作り直しますか？" & vbCrLf & p, vbYesNo Or vbDefaultButton2 Or vbExclamation, vbYes) <> vbYes Then Exit Function
        Kill p
    End If
    On Error GoTo EH
    BeginBusy
    CreateDatabaseFile p
    SetDbPath p
    Set cn = OpenConn()

    Set defs = ParseTableRows(SampleDefs(), errs)
    If errs.Count > 0 Then Err.Raise vbObjectError + 5001, "Excess", JoinCollection(errs, vbCrLf)
    CreateTablesCore cn, defs
    For Each s In SampleInserts()
        ExecSql cn, CStr(s)
    Next

    CreateQuerySheet "案件一覧", QueryCaseList(), Nothing, CaseListConds(), "", Nothing, SortCaseList()
    CreateQuerySheet "要注意の案件", QueryAttention(), AttentionGroups(), AttentionConds(), "", Nothing, SortRows("案件.期限", "昇順")
    CreateQuerySheet "ステータス別", QueryByStatus(), Nothing, Nothing, "", Nothing, SortRows("ステータス.並び順", "昇順")
    CreateQuerySheet "対応履歴一覧", QueryHistory(), Nothing, Nothing, "", Nothing, SortRows("対応履歴.対応日", "降順")
    CreateLayoutSheet cn, "顧客", True
    CreateLayoutSheet cn, "案件", True
    RefreshNavCore cn
    CloseConn cn
    EndBusy

    RunQueryNamed "ステータス別"
    RunQueryNamed "対応履歴一覧"
    RunQueryNamed "要注意の案件"
    RunQueryNamed "案件一覧"
    GetSheet(QuerySheetName("案件一覧")).Activate

    msg = "案件管理のサンプルを作りました。" & vbCrLf & p & vbCrLf & vbCrLf & _
          "・「Q_案件一覧」の行をダブルクリックすると、その案件の画面が開きます" & vbCrLf & _
          "・「Q_要注意の案件」は、左の条件をグループ（AND / OR）で組んだ例です" & vbCrLf & _
          "・画面では編集・保存、対応履歴の追加（［対応履歴 を追加］）ができます" & vbCrLf & _
          "・「L_案件」シートの図形を動かすと、画面の配置が変わります" & vbCrLf & _
          "・「一覧」からテーブルを開くと、列の定義とデータを見て直せます"
    WriteLog "サンプル作成", p
    Notify msg
    BuildSampleAt = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "サンプルを作れませんでした。" & vbCrLf & ehMsg, vbCritical
End Function

' テーブル名, 列名, データ型, サイズ, 主キー, 必須, インデックス, 既定値, 参照先, 説明
Private Function SampleDefs() As Collection
    Dim c As New Collection
    c.Add Array("ステータス", "ステータス", "テキスト", 20, "○", "", "", "", "", "案件の状態")
    c.Add Array("", "並び順", "整数", "", "", "○", "", "", "", "一覧で並べる順")
    c.Add Array("担当者", "担当者ID", "オートナンバー", "", "○", "", "", "", "", "")
    c.Add Array("", "氏名", "テキスト", 50, "", "○", "", "", "", "")
    c.Add Array("", "部署", "テキスト", 50, "", "", "", "", "", "")
    c.Add Array("", "メール", "テキスト", 255, "", "", "", "", "", "")
    c.Add Array("顧客", "顧客ID", "オートナンバー", "", "○", "", "", "", "", "")
    c.Add Array("", "顧客名", "テキスト", 100, "", "○", "あり", "", "", "")
    c.Add Array("", "業種", "テキスト", 50, "", "", "", "", "", "")
    c.Add Array("", "電話", "テキスト", 20, "", "", "", "", "", "")
    c.Add Array("", "窓口担当", "テキスト", 50, "", "", "", "", "", "先方の担当者")
    c.Add Array("案件", "案件ID", "オートナンバー", "", "○", "", "", "", "", "")
    c.Add Array("", "案件名", "テキスト", 200, "", "○", "", "", "", "")
    c.Add Array("", "顧客ID", "長整数", "", "", "○", "", "", "顧客.顧客ID", "")
    c.Add Array("", "担当者ID", "長整数", "", "", "", "", "", "担当者.担当者ID", "社内の担当")
    c.Add Array("", "ステータス", "テキスト", 20, "", "○", "", "新規", "ステータス.ステータス", "")
    c.Add Array("", "優先度", "テキスト", 10, "", "", "", "中", "", "高／中／低")
    c.Add Array("", "見込金額", "通貨", "", "", "", "", "", "", "税抜")
    c.Add Array("", "開始日", "日付/時刻", "", "", "", "", "", "", "")
    c.Add Array("", "期限", "日付/時刻", "", "", "", "あり", "", "", "")
    c.Add Array("", "内容", "長いテキスト", "", "", "", "", "", "", "")
    c.Add Array("", "登録日時", "日付/時刻", "", "", "○", "", "Now()", "", "")
    c.Add Array("対応履歴", "履歴ID", "オートナンバー", "", "○", "", "", "", "", "")
    c.Add Array("", "案件ID", "長整数", "", "", "○", "", "", "案件.案件ID", "")
    c.Add Array("", "対応日", "日付/時刻", "", "", "○", "", "Date()", "", "")
    c.Add Array("", "担当者ID", "長整数", "", "", "", "", "", "担当者.担当者ID", "")
    c.Add Array("", "対応内容", "長いテキスト", "", "", "", "", "", "", "")
    c.Add Array("", "次回予定", "日付/時刻", "", "", "", "", "", "", "")
    Set SampleDefs = c
End Function

Private Function SampleInserts() As Collection
    Dim c As New Collection
    c.Add "INSERT INTO [ステータス] VALUES ('新規', 1)"
    c.Add "INSERT INTO [ステータス] VALUES ('対応中', 2)"
    c.Add "INSERT INTO [ステータス] VALUES ('保留', 3)"
    c.Add "INSERT INTO [ステータス] VALUES ('完了', 4)"
    c.Add "INSERT INTO [担当者] ([氏名], [部署], [メール]) VALUES ('佐藤 一郎', '営業部', 'sato@example.com')"
    c.Add "INSERT INTO [担当者] ([氏名], [部署], [メール]) VALUES ('鈴木 花子', '営業部', 'suzuki@example.com')"
    c.Add "INSERT INTO [担当者] ([氏名], [部署], [メール]) VALUES ('高橋 健', '技術部', 'takahashi@example.com')"
    c.Add "INSERT INTO [顧客] ([顧客名], [業種], [電話], [窓口担当]) VALUES ('株式会社サンプル商事', '卸売', '03-0000-0001', '田中')"
    c.Add "INSERT INTO [顧客] ([顧客名], [業種], [電話], [窓口担当]) VALUES ('山田工業株式会社', '製造', '06-0000-0002', '山田')"
    c.Add "INSERT INTO [顧客] ([顧客名], [業種], [電話], [窓口担当]) VALUES ('みどり食品株式会社', '食品', '052-000-0003', '緑川')"
    c.Add "INSERT INTO [顧客] ([顧客名], [業種], [電話], [窓口担当]) VALUES ('青空システム合同会社', 'IT', '011-000-0004', '青木')"
    c.Add "INSERT INTO [案件] ([案件名], [顧客ID], [担当者ID], [ステータス], [優先度], [見込金額], [開始日], [期限], [内容]) VALUES ('基幹システム更新', 1, 1, '対応中', '高', 3500000, #2026-09-01#, #2026-12-25#, '現行システムの保守期限切れに伴う更新')"
    c.Add "INSERT INTO [案件] ([案件名], [顧客ID], [担当者ID], [ステータス], [優先度], [見込金額], [期限]) VALUES ('工場IoT導入', 2, 3, '新規', '中', 1200000, #2027-01-31#)"
    c.Add "INSERT INTO [案件] ([案件名], [顧客ID], [担当者ID], [ステータス], [優先度], [見込金額], [開始日], [期限]) VALUES ('物流倉庫の在庫管理', 1, 2, '対応中', '中', 800000, #2026-10-15#, #2026-12-10#)"
    c.Add "INSERT INTO [案件] ([案件名], [顧客ID], [担当者ID], [ステータス], [優先度], [見込金額], [開始日], [期限]) VALUES ('Webサイト刷新', 3, 2, '完了', '低', 450000, #2026-06-01#, #2026-09-30#)"
    c.Add "INSERT INTO [案件] ([案件名], [顧客ID], [担当者ID], [ステータス], [優先度], [見込金額]) VALUES ('社内ヘルプデスク', 4, 1, '保留', '低', 300000)"
    c.Add "INSERT INTO [案件] ([案件名], [顧客ID], [担当者ID], [ステータス], [優先度], [見込金額], [開始日], [期限]) VALUES ('品質管理データ分析', 2, 3, '対応中', '高', 950000, #2026-11-01#, #2027-02-28#)"
    c.Add "INSERT INTO [対応履歴] ([案件ID], [対応日], [担当者ID], [対応内容], [次回予定]) VALUES (1, #2026-09-03#, 1, 'キックオフ。現行の課題をヒアリング', #2026-09-17#)"
    c.Add "INSERT INTO [対応履歴] ([案件ID], [対応日], [担当者ID], [対応内容], [次回予定]) VALUES (1, #2026-09-17#, 1, '要件定義の打ち合わせ', #2026-10-01#)"
    c.Add "INSERT INTO [対応履歴] ([案件ID], [対応日], [担当者ID], [対応内容]) VALUES (1, #2026-10-01#, 3, '技術検証の結果を報告')"
    c.Add "INSERT INTO [対応履歴] ([案件ID], [対応日], [担当者ID], [対応内容], [次回予定]) VALUES (3, #2026-10-20#, 2, '倉庫を見学', #2026-11-05#)"
    c.Add "INSERT INTO [対応履歴] ([案件ID], [対応日], [担当者ID], [対応内容]) VALUES (4, #2026-09-28#, 2, '納品・検収完了')"
    c.Add "INSERT INTO [対応履歴] ([案件ID], [対応日], [担当者ID], [対応内容], [次回予定]) VALUES (6, #2026-11-05#, 3, '分析対象データの確認', #2026-11-26#)"
    c.Add "INSERT INTO [対応履歴] ([案件ID], [対応日], [担当者ID], [対応内容], [次回予定]) VALUES (2, #2026-11-10#, 3, '初回訪問。概算見積を依頼された', #2026-11-30#)"
    Set SampleInserts = c
End Function

' クエリの［列］: Array(列, 表示名, 集計, メモ)　［並べ替え］: Array(列, 向き, メモ)
'   条件: Array(グループ, 列, 比べ方, 値, 値（まで）, メモ)　グループ: Array(グループ, つなぎ方, 否定, メモ)
Private Function SortRows(ByVal col As String, ByVal dirn As String) As Collection
    Dim c As New Collection
    c.Add Array(col, dirn, "")
    Set SortRows = c
End Function

Private Function QueryCaseList() As Collection
    Dim c As New Collection
    c.Add Array("案件.案件ID", "", "", "完了していない案件")
    c.Add Array("案件.案件名", "", "", "")
    c.Add Array("顧客.顧客名", "", "", "")
    c.Add Array("担当者.氏名", "担当者", "", "")
    c.Add Array("案件.ステータス", "", "", "")
    c.Add Array("案件.優先度", "", "", "")
    c.Add Array("案件.期限", "", "", "")
    c.Add Array("案件.見込金額", "", "", "")
    Set QueryCaseList = c
End Function

Private Function SortCaseList() As Collection
    Dim c As New Collection
    c.Add Array("ステータス.並び順", "昇順", "表示しない列でも並べ替えられる")
    c.Add Array("案件.期限", "昇順", "")
    Set SortCaseList = c
End Function

Private Function CaseListConds() As Collection
    Dim c As New Collection
    c.Add Array("", "案件.ステータス", "等しくない", "完了", "", "")
    Set CaseListConds = c
End Function

' 条件のグループの例: 完了していない かつ（優先度が高 または 期限が 12/15 より前）
Private Function QueryAttention() As Collection
    Dim c As New Collection
    c.Add Array("案件.案件ID", "", "", "")
    c.Add Array("案件.案件名", "", "", "")
    c.Add Array("顧客.顧客名", "", "", "")
    c.Add Array("担当者.氏名", "担当者", "", "")
    c.Add Array("案件.優先度", "", "", "")
    c.Add Array("案件.期限", "", "", "")
    Set QueryAttention = c
End Function

Private Function AttentionGroups() As Collection
    Dim c As New Collection
    c.Add Array("（全体）", "AND", "", "")
    c.Add Array("A", "OR", "", "どちらかに当てはまる")
    Set AttentionGroups = c
End Function

Private Function AttentionConds() As Collection
    Dim c As New Collection
    c.Add Array("", "案件.ステータス", "等しくない", "完了", "", "")
    c.Add Array("A", "案件.優先度", "等しい", "高", "", "")
    c.Add Array("A", "案件.期限", "より小さい", "2026/12/15", "", "期限が近い")
    Set AttentionConds = c
End Function

Private Function QueryByStatus() As Collection
    Dim c As New Collection
    c.Add Array("ステータス.ステータス", "", "グループ化", "案件のないステータスも出る")
    c.Add Array("案件.案件ID", "件数", "件数", "")
    c.Add Array("案件.見込金額", "見込金額計", "合計", "")
    Set QueryByStatus = c
End Function

Private Function QueryHistory() As Collection
    Dim c As New Collection
    c.Add Array("対応履歴.対応日", "", "", "")
    c.Add Array("案件.案件ID", "", "", "")
    c.Add Array("案件.案件名", "", "", "")
    c.Add Array("顧客.顧客名", "", "", "対応履歴 → 案件 → 顧客 と自動で結合")
    c.Add Array("担当者.氏名", "担当者", "", "対応履歴の担当者")
    c.Add Array("対応履歴.対応内容", "", "", "")
    c.Add Array("対応履歴.次回予定", "", "", "")
    Set QueryHistory = c
End Function
