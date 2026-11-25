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
    Dim cn As Object, ws As Worksheet, oldSilent As Boolean, s As Variant, msg As String
    If Denied(CanManageDb(), "サンプルの作成") Then Exit Function
    If Ask("案件管理のサンプル DB を作ります。" & vbCrLf & _
           "「テーブル定義」「クエリ定義」シートの内容は、サンプルで置き換わります。よろしいですか？", _
           vbOKCancel, vbOK) <> vbOK Then Exit Function
    If FileExists(p) Then
        If Ask("同じ名前のファイルがあります。消して作り直しますか？" & vbCrLf & p, vbYesNo Or vbDefaultButton2 Or vbExclamation, vbYes) <> vbYes Then Exit Function
        Kill p
    End If
    oldSilent = g_Silent
    On Error GoTo EH
    BeginBusy
    CreateDatabaseFile p
    SetDbPath p

    ' テーブル定義を書いて、テーブルを作る（途中のダイアログは出さない）
    Set ws = GetSheet(SH_DEF)
    ClearDefinitions ws
    WriteDefRows ws, SampleDefs()
    Set cn = OpenConn()
    g_Silent = True
    CreateTablesCore cn
    g_Silent = oldSilent
    If InStr(g_LastMessage, "失敗") > 0 Then Err.Raise vbObjectError + 5001, "Excess", g_LastMessage

    For Each s In SampleInserts()
        ExecSql cn, CStr(s)
    Next

    ' クエリ定義
    Set ws = GetSheet(SH_QDEF)
    With ws.Range(ws.Cells(QDEF_FIRST_ROW, 1), ws.Cells(ws.Rows.Count, QC_LAST))
        .ClearContents
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone
    End With
    WriteQueryDefRows ws, ToArray(SampleQueries())
    RefreshTableListCore cn

    ' 画面レイアウト
    CreateLayoutSheet cn, "顧客", True
    CreateLayoutSheet cn, "案件", True
    RefreshTableListCore cn
    CloseConn cn
    EndBusy

    RunQueryNamed "ステータス別"
    RunQueryNamed "対応履歴一覧"
    RunQueryNamed "案件一覧"
    GetSheet(QuerySheetName("案件一覧")).Activate

    msg = "案件管理のサンプルを作りました。" & vbCrLf & p & vbCrLf & vbCrLf & _
          "・「Q_案件一覧」の行をダブルクリックすると、その案件の画面が開きます" & vbCrLf & _
          "・画面では編集・保存、対応履歴の追加（［対応履歴 を追加］）ができます" & vbCrLf & _
          "・「L_案件」シートの図形を動かすと、画面の配置が変わります" & vbCrLf & _
          "・「クエリ定義」シートで一覧の列や条件を変えられます"
    WriteLog "サンプル作成", p
    Notify msg
    BuildSampleAt = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    g_Silent = oldSilent
    EndBusy
    CloseConn cn
    Notify "サンプルを作れませんでした。" & vbCrLf & ehMsg, vbCritical
End Function

Private Sub WriteDefRows(ByVal ws As Worksheet, ByVal rows As Collection)
    Dim r As Long, i As Long
    For r = 0 To rows.Count - 1
        For i = 0 To DC_LAST - 1
            If Len(CStr(rows(r + 1)(i))) > 0 Then ws.Cells(DEF_FIRST_ROW + r, i + 1).Value = rows(r + 1)(i)
        Next
        If Len(CStr(rows(r + 1)(0))) > 0 Then
            ws.Range(ws.Cells(DEF_FIRST_ROW + r, 1), ws.Cells(DEF_FIRST_ROW + r, DC_LAST)).Borders(8).Weight = xlThin
        End If
    Next
End Sub

' テーブル名, 列名, データ型, サイズ, 小数桁, 主キー, 必須, 一意, インデックス, 既定値, 参照先, 説明
Private Function SampleDefs() As Collection
    Dim c As New Collection
    c.Add Array("ステータス", "ステータス", "テキスト", 20, "", "○", "", "", "", "", "", "案件の状態")
    c.Add Array("", "並び順", "整数", "", "", "", "○", "", "", "", "", "一覧で並べる順")
    c.Add Array("担当者", "担当者ID", "オートナンバー", "", "", "○", "", "", "", "", "", "")
    c.Add Array("", "氏名", "テキスト", 50, "", "", "○", "", "", "", "", "")
    c.Add Array("", "部署", "テキスト", 50, "", "", "", "", "", "", "", "")
    c.Add Array("", "メール", "テキスト", 255, "", "", "", "", "", "", "", "")
    c.Add Array("顧客", "顧客ID", "オートナンバー", "", "", "○", "", "", "", "", "", "")
    c.Add Array("", "顧客名", "テキスト", 100, "", "", "○", "", "○", "", "", "")
    c.Add Array("", "業種", "テキスト", 50, "", "", "", "", "", "", "", "")
    c.Add Array("", "電話", "テキスト", 20, "", "", "", "", "", "", "", "")
    c.Add Array("", "窓口担当", "テキスト", 50, "", "", "", "", "", "", "", "先方の担当者")
    c.Add Array("案件", "案件ID", "オートナンバー", "", "", "○", "", "", "", "", "", "")
    c.Add Array("", "案件名", "テキスト", 200, "", "", "○", "", "", "", "", "")
    c.Add Array("", "顧客ID", "長整数", "", "", "", "○", "", "", "", "顧客.顧客ID", "")
    c.Add Array("", "担当者ID", "長整数", "", "", "", "", "", "", "", "担当者.担当者ID", "社内の担当")
    c.Add Array("", "ステータス", "テキスト", 20, "", "", "○", "", "", "新規", "ステータス.ステータス", "")
    c.Add Array("", "優先度", "テキスト", 10, "", "", "", "", "", "中", "", "高／中／低")
    c.Add Array("", "見込金額", "通貨", "", "", "", "", "", "", "", "", "税抜")
    c.Add Array("", "開始日", "日付/時刻", "", "", "", "", "", "", "", "", "")
    c.Add Array("", "期限", "日付/時刻", "", "", "", "", "", "○", "", "", "")
    c.Add Array("", "内容", "長いテキスト", "", "", "", "", "", "", "", "", "")
    c.Add Array("", "登録日時", "日付/時刻", "", "", "", "○", "", "", "Now()", "", "")
    c.Add Array("対応履歴", "履歴ID", "オートナンバー", "", "", "○", "", "", "", "", "", "")
    c.Add Array("", "案件ID", "長整数", "", "", "", "○", "", "", "", "案件.案件ID", "")
    c.Add Array("", "対応日", "日付/時刻", "", "", "", "○", "", "", "Date()", "", "")
    c.Add Array("", "担当者ID", "長整数", "", "", "", "", "", "", "", "担当者.担当者ID", "")
    c.Add Array("", "対応内容", "長いテキスト", "", "", "", "", "", "", "", "", "")
    c.Add Array("", "次回予定", "日付/時刻", "", "", "", "", "", "", "", "", "")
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

' クエリ名, 列, 表示名, 集計, 並べ替え, 並べ順, 条件, 非表示, メモ
Private Function SampleQueries() As Collection
    Dim c As New Collection
    c.Add Array("案件一覧", "案件.案件ID", "", "", "", "", "", "", "完了していない案件")
    c.Add Array("", "案件.案件名", "", "", "", "", "", "", "")
    c.Add Array("", "顧客.顧客名", "", "", "", "", "", "", "")
    c.Add Array("", "担当者.氏名", "担当者", "", "", "", "", "", "")
    c.Add Array("", "案件.ステータス", "", "", "", "", "<> '完了'", "", "")
    c.Add Array("", "案件.優先度", "", "", "", "", "", "", "")
    c.Add Array("", "案件.期限", "", "", "昇順", 2, "", "", "")
    c.Add Array("", "案件.見込金額", "", "", "", "", "", "", "")
    c.Add Array("", "ステータス.並び順", "", "", "昇順", 1, "", "○", "並べ替えだけに使う")
    c.Add Array("ステータス別", "ステータス.ステータス", "", "グループ化", "", "", "", "", "案件のないステータスも出る")
    c.Add Array("", "ステータス.並び順", "", "", "昇順", "", "", "○", "")
    c.Add Array("", "案件.案件ID", "件数", "件数", "", "", "", "", "")
    c.Add Array("", "案件.見込金額", "見込金額計", "合計", "", "", "", "", "")
    c.Add Array("対応履歴一覧", "対応履歴.対応日", "", "", "降順", "", "", "", "")
    c.Add Array("", "案件.案件ID", "", "", "", "", "", "", "")
    c.Add Array("", "案件.案件名", "", "", "", "", "", "", "")
    c.Add Array("", "顧客.顧客名", "", "", "", "", "", "", "対応履歴 → 案件 → 顧客 と自動で結合")
    c.Add Array("", "担当者.氏名", "担当者", "", "", "", "", "", "対応履歴の担当者")
    c.Add Array("", "対応履歴.対応内容", "", "", "", "", "", "", "")
    c.Add Array("", "対応履歴.次回予定", "", "", "", "", "", "", "")
    Set SampleQueries = c
End Function

Private Function ToArray(ByVal c As Collection) As Variant
    Dim a() As Variant, i As Long
    ReDim a(0 To c.Count - 1)
    For i = 1 To c.Count
        a(i - 1) = c(i)
    Next
    ToArray = a
End Function
