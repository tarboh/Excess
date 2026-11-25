<#
  Excess の通しテスト（Excel を裏で動かし、ダイアログを出さないモードで操作する）
    powershell -ExecutionPolicy Bypass -File .\tests\test.ps1
#>
param(
    [string]$Workbook = (Join-Path $PSScriptRoot '..\dist\Excess.xlsm')
)
$ErrorActionPreference = 'Stop'
$Workbook = [System.IO.Path]::GetFullPath($Workbook)
$work = Join-Path ([System.IO.Path]::GetTempPath()) ('excess_test_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
$db = Join-Path $work 'test.accdb'

$script:fail = 0; $script:pass = 0
function Check($name, $cond, $detail = '') {
    if ($cond) { $script:pass++; Write-Host "  OK   $name" }
    else { $script:fail++; Write-Host "  NG   $name  $detail" -ForegroundColor Red }
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Workbook, 0, $true)
    function Run($macro) { $xl.Run("'$($wb.Name)'!$macro") }
    function Run1($macro, $a) { $xl.Run("'$($wb.Name)'!$macro", $a) }
    function Msg { [string]$xl.Run("'$($wb.Name)'!Excess_LastMessage") }
    function Sh($n) { $wb.Worksheets.Item($n) }
    function Fill($ws, $rows) {
        $r = 6
        foreach ($row in $rows) {
            for ($c = 0; $c -lt $row.Count; $c++) {
                if ($null -ne $row[$c]) { $ws.Cells.Item($r, $c + 1).Formula = [string]$row[$c] }
            }
            $r++
        }
    }
    function Query($sql) {
        $cn = New-Object -ComObject ADODB.Connection
        $cn.Open("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$db")
        $rs = $cn.Execute($sql); $v = $rs.Fields.Item(0).Value; $rs.Close(); $cn.Close(); $v
    }

    $null = Run1 'Excess_SetSilent' $true

    Write-Host "[1] DB 作成"
    $null = Run1 'CreateDatabaseAt' $db
    Check 'accdb ができた' (Test-Path $db)

    Write-Host "[2] テーブル作成（サンプル定義）"
    $null = Run 'Excess_CreateTables'
    Check '作成メッセージ' ((Msg) -like '*作成: 3 テーブル*') (Msg)
    $menu = Sh 'メニュー'
    Check '一覧に 3 テーブル' ($menu.Range('C10').Text -like '3 テーブル*') $menu.Range('C10').Text

    Write-Host "[3] DDL プレビュー"
    $null = Run 'Excess_PreviewDdl'
    $ddl = Sh 'DDLプレビュー'
    Check 'CREATE TABLE が出る' ($ddl.Range('A3').Text -like 'CREATE TABLE*') $ddl.Range('A3').Text
    $all = ($ddl.UsedRange.Value2 | Out-String)
    Check 'FOREIGN KEY が出る' ($all -like '*FOREIGN KEY*')

    Write-Host "[4] 入力シート作成"
    $null = Run 'Excess_CreateAllDataSheets'
    $dc = Sh 'D_顧客'; $dp = Sh 'D_商品'; $do = Sh 'D_注文'
    Check '見出し' ($dc.Range('A5').Text -eq '顧客ID' -and $dc.Range('B5').Text -eq '顧客名') "$($dc.Range('A5').Text),$($dc.Range('B5').Text)"

    Write-Host "[5] 投入（追加）"
    Fill $dc @( @($null, '山田太郎', 'ヤマダタロウ', 'yamada@example.com', $null, $null),
                @($null, '佐藤花子', 'サトウハナコ', 'sato@example.com', '2026/01/15 10:30', 'FALSE') )
    $dc.Activate(); $null = Run 'Excess_InsertActiveSheet'
    Check '顧客 2 件' ((Msg) -like '*追加: 2 件*') (Msg)
    Check 'DB に 2 件' ((Query "SELECT COUNT(*) FROM [顧客]") -eq 2)
    Check '既定値 Now() が入った' ($null -ne (Query "SELECT 登録日時 FROM [顧客] WHERE 顧客名='山田太郎'"))
    Check 'Yes/No FALSE' ((Query "SELECT 有効 FROM [顧客] WHERE 顧客名='佐藤花子'") -eq $false)

    Fill $dp @( @('A001', 'りんご', 120, 50, '青森産'),
                @('B002', 'みかん', 80.5, $null, $null),
                @('0003', 'ぶどう', 300, 10, ('長い' * 300)) )
    $dp.Activate(); $null = Run 'Excess_InsertActiveSheet'
    Check '商品 3 件' ((Msg) -like '*追加: 3 件*') (Msg)
    Check '空欄には既定値' ((Query "SELECT 在庫数 FROM [商品] WHERE 商品コード='B002'") -eq 0)
    Check '先頭ゼロが残る' ((Query "SELECT COUNT(*) FROM [商品] WHERE 商品コード='0003'") -eq 1)
    Check '長いテキスト' ((Query "SELECT LEN(備考) FROM [商品] WHERE 商品コード='0003'") -eq 600)

    Fill $do @( @($null, 1, 'A001', 3, 0.1, $null),
                @($null, 2, 'B002', 1, $null, '2026/02/01') )
    $do.Activate(); $null = Run 'Excess_InsertActiveSheet'
    Check '注文 2 件' ((Msg) -like '*追加: 2 件*') (Msg)
    Check '10進数' ((Query "SELECT 割引率 FROM [注文] WHERE 顧客ID=1") -eq 0.1)

    Write-Host "[6] 入力ミスは DB に入れない"
    $do.Range('A6:F100').ClearContents()
    Fill $do @( @($null, 1, 'A001', 'たくさん', $null, $null),
                @($null, $null, 'A001', 2, $null, $null) )
    $null = Run 'Excess_InsertActiveSheet'
    Check '入力エラー検出' ((Msg) -like '*入力に問題*' -and (Msg) -like '*D6*' -and (Msg) -like '*B7*') (Msg)
    Check '注文は 2 件のまま' ((Query "SELECT COUNT(*) FROM [注文]") -eq 2)

    Write-Host "[7] DB エラーは全部取り消す（外部キー違反）"
    $do.Range('A6:F100').ClearContents()
    Fill $do @( @($null, 1, 'A001', 5, $null, $null),
                @($null, 999, 'A001', 1, $null, $null) )
    $null = Run 'Excess_InsertActiveSheet'
    Check 'ロールバック' ((Msg) -like '*7 行目*取り消し*') (Msg)
    Check '注文は 2 件のまま' ((Query "SELECT COUNT(*) FROM [注文]") -eq 2)

    Write-Host "[8] 主キーで更新"
    $dp.Activate()
    $dp.Range('A6:E100').ClearContents()
    $dp.Range('B3').Value2 = '主キーで更新'
    Fill $dp @( @('A001', $null, 150, $null, $null),
                @('C004', 'もも', 400, 5, $null) )
    $null = Run 'Excess_InsertActiveSheet'
    Check '更新 1 追加 1' ((Msg) -like '*追加: 1 件*更新: 1 件*') (Msg)
    Check '単価が変わった' ((Query "SELECT 単価 FROM [商品] WHERE 商品コード='A001'") -eq 150)
    Check '商品名はそのまま' ((Query "SELECT 商品名 FROM [商品] WHERE 商品コード='A001'") -eq 'りんご')

    Write-Host "[9] 全件入替"
    $dc.Activate()
    $null = Run 'Excess_LoadActiveSheet'
    Check '顧客を読込' ((Msg) -like '*2 件読み込み*') (Msg)
    Check '読込値' ($dc.Range('B6').Text -eq '山田太郎' -and $dc.Range('A7').Value2 -eq 2) "$($dc.Range('B6').Text) $($dc.Range('A7').Value2)"
    $dc.Range('C6').Value2 = 'ヤマダ'
    $dc.Range('B3').Value2 = '全件入替'
    $null = Run 'Excess_InsertActiveSheet'
    Check '入替は外部キーで止まる' ((Msg) -like '*取り消し*') (Msg)
    Check '顧客は 2 件のまま' ((Query "SELECT COUNT(*) FROM [顧客]") -eq 2)
    $do.Activate()
    $null = Run 'Excess_LoadActiveSheet'
    Check '注文を読込' ((Msg) -like '*2 件読み込み*') (Msg)
    $do.Range('D7').Value2 = 7
    $do.Range('B3').Value2 = '全件入替'
    $null = Run 'Excess_InsertActiveSheet'
    Check '注文を入替' ((Msg) -like '*追加: 2 件*') (Msg)
    Check '入替後の値' ((Query "SELECT SUM(数量) FROM [注文]") -eq 10) (Query "SELECT SUM(数量) FROM [注文]")
    Check 'オートナンバーの値を保つ' ((Query "SELECT COUNT(*) FROM [注文] WHERE 注文ID IN (1,2)") -eq 2)

    Write-Host "[10] 列を更新"
    $null = Run 'Excess_RefreshColumnsActiveSheet'
    Check 'データが残る' ($do.Range('A6').Value2 -eq 1 -and $do.Range('D7').Value2 -eq 7) "$($do.Range('A6').Value2) $($do.Range('D7').Value2)"

    Write-Host "[11] SQL シート"
    $sq = Sh 'SQL'
    $sq.Range('B4').Value2 = "SELECT c.顧客名, SUM(o.数量) AS 合計 FROM 注文 o INNER JOIN 顧客 c ON o.顧客ID = c.顧客ID GROUP BY c.顧客名 ORDER BY c.顧客名"
    $null = Run 'Excess_RunSql'
    Check 'SELECT 結果' ($sq.Range('B13').Text -like '2 件*' -and $sq.Range('A15').Text -eq '顧客名') "$($sq.Range('B13').Text) / $($sq.Range('A15').Text)"
    $sq.Range('B4').Value2 = "UPDATE 商品 SET 在庫数 = 99 WHERE 商品コード = 'B002';"
    $null = Run 'Excess_RunSql'
    Check 'UPDATE 件数' ($sq.Range('B13').Text -like '*対象 1 件*') $sq.Range('B13').Text
    $sq.Range('B4').Value2 = "SELECT * FROM ないテーブル"
    $null = Run 'Excess_RunSql'
    Check 'SQL エラー表示' ($sq.Range('B13').Text -like 'エラー*') $sq.Range('B13').Text

    Write-Host "[12] DB から定義を読込"
    $def = Sh 'テーブル定義'
    $null = Run 'Excess_LoadDefinitions'
    Check '読込メッセージ' ((Msg) -like '*3 テーブル*') (Msg)
    function FindRow($tbl, $col) {
        $cur = ''
        for ($r = 6; $r -le 40; $r++) {
            if ($def.Cells.Item($r, 1).Text) { $cur = $def.Cells.Item($r, 1).Text }
            if ($cur -eq $tbl -and $def.Cells.Item($r, 2).Text -eq $col) { return $r }
        }
        return 0
    }
    $r = FindRow '顧客' '顧客ID'; Check '顧客ID はオートナンバー主キー' ($r -gt 0 -and $def.Cells.Item($r, 3).Text -eq 'オートナンバー' -and $def.Cells.Item($r, 6).Text -eq '○')
    Check '説明' ($def.Cells.Item($r, 12).Text -eq '顧客を表す番号') $def.Cells.Item($r, 12).Text
    $r = FindRow '顧客' 'メール'; Check 'メールは一意' ($r -gt 0 -and $def.Cells.Item($r, 8).Text -eq '○')
    $r = FindRow '顧客' 'フリガナ'; Check 'フリガナはインデックス' ($r -gt 0 -and $def.Cells.Item($r, 9).Text -eq '○')
    $r = FindRow '注文' '顧客ID'; Check '参照先' ($r -gt 0 -and $def.Cells.Item($r, 11).Text -eq '顧客.顧客ID' -and $def.Cells.Item($r, 9).Text -eq '') "$($def.Cells.Item($r, 11).Text) idx=$($def.Cells.Item($r, 9).Text)"
    $r = FindRow '注文' '割引率'; Check '10進数(5,2)' ($r -gt 0 -and $def.Cells.Item($r, 4).Text -eq '5' -and $def.Cells.Item($r, 5).Text -eq '2')
    $r = FindRow '商品' '商品コード'; Check 'テキスト(20)' ($r -gt 0 -and $def.Cells.Item($r, 4).Text -eq '20')

    Write-Host "[13] 読み込んだ定義で別の DB を作る（往復）"
    $db2 = Join-Path $work 'roundtrip.accdb'
    $null = Run1 'CreateDatabaseAt' $db2
    $null = Run 'Excess_CreateTables'
    Check '往復で 3 テーブル' ((Msg) -like '*作成: 3 テーブル*' -and (Msg) -notlike '*失敗*' -and (Msg) -notlike '*注意*') (Msg)

    Write-Host "[14] 定義のミスを見つける"
    $def.Range('A6:L60').ClearContents()
    $def.Range('A6').Value2 = 'T1'; $def.Range('B6').Value2 = 'a'; $def.Range('C6').Value2 = 'テキスト'; $def.Range('D6').Value2 = 300
    $def.Range('B7').Value2 = 'a'; $def.Range('C7').Value2 = '長整数'
    $def.Range('B8').Value2 = 'b'; $def.Range('C8').Value2 = 'ふしぎ型'
    $def.Range('B9').Value2 = 'c[1]'; $def.Range('C9').Value2 = '長整数'
    $null = Run 'Excess_CreateTables'
    $m = Msg
    Check '定義エラー 4 件' ($m -like '*行 6*' -and $m -like '*行 7*' -and $m -like '*行 8*' -and $m -like '*行 9*') $m

    # ---- ツール2・ツール3 ----------------------------------------------------
    function RunIn($w, $macro) { $xl.Run("'$($w.Name)'!$macro") }
    function MsgIn($w) { [string]$xl.Run("'$($w.Name)'!Excess_LastMessage") }
    function Actions($w) { @($w.Worksheets.Item('メニュー').Shapes | ForEach-Object { [string]$_.OnAction }) }
    function HasAction($w, $m) { @((Actions $w) | Where-Object { $_ -like "*$m" }).Count -gt 0 }
    function HasSheet($w, $n) { @($w.Worksheets | Where-Object { $_.Name -eq $n }).Count -gt 0 }
    function AddDef($w, $tbl, $col) {
        $d = $w.Worksheets.Item('テーブル定義')
        $r = $d.Cells.Item($d.Rows.Count, 2).End(-4162).Row + 1
        $d.Cells.Item($r, 1).Value2 = $tbl; $d.Cells.Item($r, 2).Value2 = $col; $d.Cells.Item($r, 3).Value2 = '長整数'
    }

    Write-Host "[15] ツール2・3 を作る"
    $null = Run 'Excess_LoadDefinitions'          # 定義シートを DB の内容に戻しておく
    $null = Run1 'SetDbPath' $db
    $dc.Range('A6').Value2 = 'のこるか'          # 入力データはコピーに残らないはず
    $t2 = Join-Path $work 'tool2.xlsm'; $t3 = Join-Path $work 'tool3.xlsm'; $t3b = Join-Path $work 'tool3b.xlsm'
    $null = $xl.Run("'$($wb.Name)'!MakeToolAt", $t2, 2, $false, $false)
    Check 'ツール2 ができた' ((Test-Path $t2) -and (Msg) -like '*ツール2*作りました*') (Msg)
    $null = $xl.Run("'$($wb.Name)'!MakeToolAt", $t3, 3, $false, $false)
    Check 'ツール3 ができた' ((Test-Path $t3) -and (Msg) -like '*テーブル作成: 無効*テーブル削除: 無効*') (Msg)
    $null = $xl.Run("'$($wb.Name)'!MakeToolAt", $t3b, 3, $true, $false)
    Check 'ツール3（作成のみ有効）ができた' ((Test-Path $t3b) -and (Msg) -like '*テーブル作成: 有効*テーブル削除: 無効*') (Msg)
    Check 'ツール1 は版 1 のまま' ((Run 'Edition') -eq 1)

    Write-Host "[16] ツール2（既存DB版）"
    $w2 = $xl.Workbooks.Open($t2)
    $null = $xl.Run("'$($w2.Name)'!Excess_SetSilent", $true)
    Check '版 2' ((RunIn $w2 'Edition') -eq 2)
    $m2 = $w2.Worksheets.Item('メニュー')
    Check 'DB パスは相対で引き継ぐ' ($m2.Range('C4').Text -eq 'test.accdb') $m2.Range('C4').Text
    Check 'テーブル一覧' ($m2.Range('C10').Text -like '3 テーブル*') $m2.Range('C10').Text
    Check '新規DB作成・DB削除・ツール作成のボタンがない' (-not (HasAction $w2 'Excess_NewDatabase') -and -not (HasAction $w2 'Excess_DeleteDatabase') -and -not (HasAction $w2 'Excess_MakeTool3')) ((Actions $w2) -join ',')
    Check 'テーブル削除のボタンはある' (HasAction $w2 'Excess_DropTargetTable')
    Check 'DDLプレビューは消える' (-not (HasSheet $w2 'DDLプレビュー'))
    Check '入力データは消える' ($w2.Worksheets.Item('D_顧客').Range('A6').Text -eq '')
    $x = Join-Path $work 'x.accdb'
    $null = $xl.Run("'$($w2.Name)'!CreateDatabaseAt", $x)
    Check 'DB は作れない' (-not (Test-Path $x) -and (MsgIn $w2) -like '*使えません*') (MsgIn $w2)
    $null = $xl.Run("'$($w2.Name)'!MakeToolAt", (Join-Path $work 'y.xlsm'), 3, $true, $true)
    Check 'ツールは作れない' (-not (Test-Path (Join-Path $work 'y.xlsm')) -and (MsgIn $w2) -like '*使えません*') (MsgIn $w2)
    AddDef $w2 'T2表' 'n'
    $null = RunIn $w2 'Excess_CreateTables'
    Check 'テーブルは作れる' ((MsgIn $w2) -like '*作成: 1 テーブル*T2表*') (MsgIn $w2)
    $m2.Range('C7').Value2 = 'T2表'
    $null = RunIn $w2 'Excess_DropTargetTable'
    Check 'テーブルは削除できる' ((MsgIn $w2) -like '*T2表*削除しました*') (MsgIn $w2)
    $s2 = $w2.Worksheets.Item('SQL')
    $s2.Range('B4').Value2 = "UPDATE 商品 SET 在庫数 = 98 WHERE 商品コード = 'B002'"
    $null = RunIn $w2 'Excess_RunSql'
    Check 'UPDATE できる' ($s2.Range('B13').Text -like '*対象 1 件*') $s2.Range('B13').Text
    $w2.Close($false)

    Write-Host "[17] ツール3（配布版・作成も削除も無効）"
    $w3 = $xl.Workbooks.Open($t3)
    $null = $xl.Run("'$($w3.Name)'!Excess_SetSilent", $true)
    Check '版 3' ((RunIn $w3 'Edition') -eq 3)
    Check 'テーブル定義シートがない' (-not (HasSheet $w3 'テーブル定義'))
    Check 'テーブル削除・Access のボタンがない' (-not (HasAction $w3 'Excess_DropTargetTable') -and -not (HasAction $w3 'Excess_OpenInAccess') -and -not (HasAction $w3 'Excess_GoDef')) ((Actions $w3) -join ',')
    Check '設定が見える' (($w3.Worksheets.Item('メニュー').UsedRange.Value2 | Out-String) -like '*テーブル作成 無効*テーブル削除 無効*')
    $null = RunIn $w3 'Excess_CreateTables'
    Check 'テーブル作成は拒否' ((MsgIn $w3) -like '*テーブルの作成*使えません*') (MsgIn $w3)
    $w3.Worksheets.Item('メニュー').Range('C7').Value2 = '注文'
    $null = RunIn $w3 'Excess_DropTargetTable'
    Check 'テーブル削除は拒否' ((MsgIn $w3) -like '*テーブルの削除*使えません*' -and (Query "SELECT COUNT(*) FROM [注文]") -eq 2) (MsgIn $w3)
    $s3 = $w3.Worksheets.Item('SQL')
    $s3.Range('B4').Value2 = "SELECT * FROM 商品 WHERE 商品名 <> 'INTO x'"
    $null = RunIn $w3 'Excess_RunSql'
    Check 'SELECT はできる' ($s3.Range('B13').Text -like '4 件*') $s3.Range('B13').Text
    $s3.Range('B4').Value2 = "UPDATE 商品 SET 在庫数 = 1"
    $null = RunIn $w3 'Excess_RunSql'
    Check 'UPDATE は拒否' ((MsgIn $w3) -like '*SELECT 文だけ*' -and (Query "SELECT 在庫数 FROM [商品] WHERE 商品コード='B002'") -eq 98) (MsgIn $w3)
    $s3.Range('B4').Value2 = "SELECT * INTO 複製 FROM 商品"
    $null = RunIn $w3 'Excess_RunSql'
    $made = $true; try { $null = Query "SELECT COUNT(*) FROM [複製]" } catch { $made = $false }
    Check 'SELECT INTO は拒否' ((MsgIn $w3) -like '*SELECT 文だけ*' -and -not $made) (MsgIn $w3)
    $p3 = $w3.Worksheets.Item('D_商品')
    $p3.Activate()
    $p3.Range('A6').Value2 = 'D005'; $p3.Range('B6').Value2 = 'なし'; $p3.Range('C6').Value2 = 10
    $null = RunIn $w3 'Excess_InsertActiveSheet'
    Check 'データ投入はできる' ((MsgIn $w3) -like '*追加: 1 件*') (MsgIn $w3)
    $null = $xl.Run("'$($w3.Name)'!Excess_ApplyEdition", 1, $true, $true, '')
    Check '上の版には戻せない' ((RunIn $w3 'Edition') -eq 3 -and -not (HasSheet $w3 'テーブル定義')) (MsgIn $w3)
    $w3.Close($false)

    Write-Host "[18] ツール3（テーブル作成だけ有効）"
    $w3b = $xl.Workbooks.Open($t3b)
    $null = $xl.Run("'$($w3b.Name)'!Excess_SetSilent", $true)
    Check 'テーブル定義シートがある' (HasSheet $w3b 'テーブル定義')
    Check 'テーブル削除のボタンはない' (-not (HasAction $w3b 'Excess_DropTargetTable') -and (HasAction $w3b 'Excess_GoDef'))
    AddDef $w3b 'T3表' 'n'
    $null = RunIn $w3b 'Excess_CreateTables'
    Check '既存はそのまま、新しいテーブルだけ作る' ((MsgIn $w3b) -like '*作成: 1 テーブル*T3表*そのまま*' -and (Query "SELECT COUNT(*) FROM [顧客]") -eq 2) (MsgIn $w3b)
    $w3b.Worksheets.Item('メニュー').Range('C7').Value2 = 'T3表'
    $null = RunIn $w3b 'Excess_DropTargetTable'
    Check 'テーブル削除は拒否' ((MsgIn $w3b) -like '*使えません*') (MsgIn $w3b)
    $w3b.Close($false)

    Write-Host "[19] ツール1 で DB を削除"
    $null = Run1 'SetDbPath' $db2
    $null = Run 'Excess_DeleteDatabase'
    Check 'DB ファイルが消える' (-not (Test-Path $db2) -and $menu.Range('C4').Text -eq '') (Msg)

    # ---- クエリ・画面 ----------------------------------------------------------
    function RunW($w, $macro, $a) {
        $n = "'$($w.Name)'!$macro"
        if ($null -eq $a) { return $xl.Run($n) }
        $a = @($a)
        switch ($a.Count) {
            1 { return $xl.Run($n, $a[0]) }
            2 { return $xl.Run($n, $a[0], $a[1]) }
            3 { return $xl.Run($n, $a[0], $a[1], $a[2]) }
            4 { return $xl.Run($n, $a[0], $a[1], $a[2], $a[3]) }
        }
    }
    function F($m, $a) { RunW $wb $m $a }
    function AddQRows($ws, $rows) {
        $r = [Math]::Max($ws.Cells.Item($ws.Rows.Count, 2).End(-4162).Row, $ws.Cells.Item($ws.Rows.Count, 1).End(-4162).Row) + 1
        foreach ($row in $rows) {
            for ($c = 0; $c -lt $row.Count; $c++) { if ($null -ne $row[$c]) { $ws.Cells.Item($r, $c + 1).Formula = [string]$row[$c] } }
            $r++
        }
    }
    function FindShape($ws, $text) {
        foreach ($s in $ws.Shapes) { try { if ($s.TextFrame2.TextRange.Text -eq $text) { return $s } } catch {} }
        return $null
    }

    Write-Host "[20] クエリ（リレーションから自動で結合）"
    $null = Run1 'SetDbPath' $db
    $null = Run 'Excess_RefreshTableList'
    $qd = Sh 'クエリ定義'
    $qd.Activate(); $null = $qd.Range('B7').Select()
    $null = Run 'Excess_RunQuery'
    Check '注文一覧を実行' ((Msg) -eq '注文一覧: 2 件') (Msg)
    $q1 = Sh 'Q_注文一覧'
    Check '見出し' ($q1.Range('A5').Text -eq '注文ID' -and $q1.Range('C5').Text -eq '顧客名' -and $q1.Range('G5').Text -eq '金額') "$($q1.Range('A5').Text),$($q1.Range('C5').Text),$($q1.Range('G5').Text)"
    Check '降順・式' ($q1.Range('A6').Value2 -eq 2 -and [double]$q1.Range('G6').Value2 -eq 563.5) "$($q1.Range('A6').Value2) $($q1.Range('G6').Value2)"
    Check '列の元を覚える' ($q1.Range('C4').Text -eq '顧客.顧客名') $q1.Range('C4').Text
    $null = Run1 'RunQueryNamed' '顧客別の数量'
    $q2 = Sh 'Q_顧客別の数量'
    $sumCnt = [double]$q2.Range('B6').Value2 + [double]$q2.Range('B7').Value2
    $sumQty = [double]$q2.Range('C6').Value2 + [double]$q2.Range('C7').Value2
    Check '集計' ((Msg) -eq '顧客別の数量: 2 件' -and $q2.Range('C5').Text -eq '数量の合計' -and $sumCnt -eq 2 -and $sumQty -eq 10) "$(Msg) $($q2.Range('C5').Text) $sumCnt $sumQty"
    AddQRows $qd @( @('テスト条件', '注文.注文ID'), @($null, '顧客.顧客名', $null, $null, $null, $null, '山田*'), @($null, '商品.商品名', $null, $null, $null, $null, "<> 'みかん'") )
    $null = Run1 'RunQueryNamed' 'テスト条件'
    Check '条件（Like・<>）' ((Msg) -eq 'テスト条件: 1 件') (Msg)
    $qd.Activate(); $null = $qd.Range('B7').Select()
    $null = Run 'Excess_PreviewQuerySql'
    Check 'SQL を見る' ((Sh 'SQL').Range('B4').Text -like '*LEFT JOIN*') (Sh 'SQL').Range('B4').Text
    $qd.Activate()
    AddQRows $qd @(,@('エラー', 'ないテーブル.x'))
    $null = Run1 'RunQueryNamed' 'エラー'
    Check '定義のミスを見つける' ((Msg) -like '*ないテーブル*') (Msg)
    $er = $qd.Cells.Item($qd.Rows.Count, 1).End(-4162).Row
    $null = $qd.Rows.Item($er).Delete()
    $null = Run 'Excess_SaveQueriesToDb'
    Check 'DB に保存' ((Msg) -like '*保存したクエリ: 3 個*' -and (Query "SELECT COUNT(*) FROM [注文一覧]") -eq 2) (Msg)
    $null = Run 'Excess_RefreshTableList'
    Check '保存したクエリはテーブル一覧に出ない' ($menu.Range('C10').Text -like '4 テーブル*') $menu.Range('C10').Text   # 顧客・商品・注文・T3表

    Write-Host "[21] 画面（図形のレイアウトからユーザーフォーム）"
    $null = F 'FormTest_Open' @('顧客', '1')
    Check 'レイアウトシートが自動でできる' (HasSheet $wb 'L_顧客')
    Check '1 件表示' ((F 'FormTest_Depth') -eq 1 -and (F 'FormTest_Get' '顧客名') -eq '山田太郎') (F 'FormTest_Get' '顧客名')
    Check '子の一覧' ((F 'FormTest_ListCount' '注文') -eq 2 -and (F 'FormTest_ListText' @('注文', 1, 2)) -eq 'A001 : りんご') "$(F 'FormTest_ListCount' '注文') $(F 'FormTest_ListText' @('注文', 1, 2))"
    $null = F 'FormTest_Set' @('フリガナ', 'ヤマダ タロウ')
    Check '変更すると未保存の印' ((F 'FormTest_Caption') -like '*未保存*') (F 'FormTest_Caption')
    $null = F 'FormTest_Do' '保存'
    Check '保存' ((Query "SELECT フリガナ FROM [顧客] WHERE 顧客ID=1") -eq 'ヤマダ タロウ' -and (F 'FormTest_Caption') -like '*保存しました*') (F 'FormTest_Caption')
    $null = F 'FormTest_Set' @('メール', 'sato@example.com')
    $null = F 'FormTest_Do' '保存'
    Check 'DB エラーは保存しない' ((Msg) -like '*保存できませんでした*' -and (Query "SELECT メール FROM [顧客] WHERE 顧客ID=1") -eq 'yamada@example.com') (Msg)
    $null = F 'FormTest_Do' '次へ'
    Check '未保存を捨てて次へ' ((F 'FormTest_Key') -eq '2') (F 'FormTest_Key')
    $null = F 'FormTest_Do' '次へ'
    Check '最後' ((Msg) -eq '最後のデータです' -and (F 'FormTest_Key') -eq '2') (Msg)
    $null = F 'FormTest_Do' '前へ'
    Check '前へ' ((F 'FormTest_Key') -eq '1')
    $null = F 'FormTest_Do' '追加:注文'
    Check '子を追加する画面' ((F 'FormTest_Depth') -eq 2 -and (F 'FormTest_Table') -eq '注文' -and (F 'FormTest_Get' '顧客ID') -eq '1 : 山田太郎') "$(F 'FormTest_Table') $(F 'FormTest_Get' '顧客ID')"
    $null = F 'FormTest_Set' @('商品コード', 'B002 : みかん')
    $null = F 'FormTest_Set' @('数量', '4')
    $null = F 'FormTest_Do' '保存'
    Check '子を保存' ((F 'FormTest_Key') -ne '' -and (Query "SELECT COUNT(*) FROM [注文] WHERE 顧客ID=1") -eq 2) (Msg)
    $null = F 'FormTest_Close'
    Check '閉じると親の一覧が増える' ((F 'FormTest_Depth') -eq 1 -and (F 'FormTest_ListCount' '注文') -eq 3) (F 'FormTest_ListCount' '注文')
    $null = F 'FormTest_OpenListRow' @('注文', 1)
    Check '一覧から子を開く' ((F 'FormTest_Depth') -eq 2 -and (F 'FormTest_Table') -eq '注文')
    $null = F 'FormTest_Close'
    $null = F 'FormTest_Do' '新規'
    $null = F 'FormTest_Do' '保存'
    Check '必須のチェック' ((Msg) -like '*顧客名: 必須*') (Msg)
    $null = F 'FormTest_Set' @('顧客名', '画面太郎')
    $null = F 'FormTest_Do' '保存'
    Check '新規で追加' ((Query "SELECT COUNT(*) FROM [顧客]") -eq 3 -and (F 'FormTest_Key') -eq '3') (F 'FormTest_Key')
    $null = F 'FormTest_Do' '削除'
    Check '削除' ((Query "SELECT COUNT(*) FROM [顧客]") -eq 2 -and (Msg) -eq '削除しました') (Msg)
    $null = F 'FormTest_Do' '削除'
    Check '参照されているデータは消さない' ((Msg) -like '*削除できませんでした*' -and (Query "SELECT COUNT(*) FROM [顧客]") -eq 2) (Msg)
    $null = F 'FormTest_Search' '1 : 山田太郎'
    Check '検索で移る' ((F 'FormTest_Key') -eq '1') (F 'FormTest_Key')
    $before = (F 'FormTest_CtlInfo' '顧客名').Split(',')
    $null = F 'FormTest_Close'
    Check '閉じた' ((F 'FormTest_Depth') -eq 0)

    $ly = Sh 'L_顧客'
    $shp = FindShape $ly '[顧客名]'
    $shp.Left = $shp.Left + 60; $shp.Width = 250
    $bad = $ly.Shapes.AddShape(1, $shp.Left, $shp.Top + 300, 80, 20); $bad.TextFrame2.TextRange.Text = '[ないもの]'
    $null = F 'FormTest_Open' @('顧客', '1')
    $after = (F 'FormTest_CtlInfo' '顧客名').Split(',')
    Check '図形を動かすと画面も変わる' ([int]$after[0] -eq [int]$before[0] + 60 -and [int]$after[2] -eq 250 -and $after[4] -eq 'TextBox') "$($before -join ',') → $($after -join ',')"
    Check 'わからない図形は知らせる' ((Msg) -like '*ないもの*' -and (F 'FormTest_Depth') -eq 1) (Msg)
    $null = F 'FormTest_Close'
    $bad.Delete()

    $ok = $xl.Run("'$($wb.Name)'!Excess_OnDoubleClick", $q1, $q1.Range('C6'))
    Check 'クエリ結果のダブルクリックで開く' ($ok -and (F 'FormTest_Table') -eq '注文' -and (F 'FormTest_Key') -eq [string]$q1.Range('A6').Value2) "$ok $(F 'FormTest_Table') $(F 'FormTest_Key')"
    $null = F 'FormTest_Close'
    $ok = $xl.Run("'$($wb.Name)'!Excess_OnDoubleClick", $dc, $dc.Range('B6'))
    Check '入力シートは主キーの列だけ' (-not $ok -and (F 'FormTest_Depth') -eq 0)

    Write-Host "[22] 案件管理サンプル"
    $smp = Join-Path $work 'sample.accdb'
    $null = Run1 'BuildSampleAt' $smp
    Check 'サンプルができた' ((Msg) -like '*サンプルを作りました*' -and (Test-Path $smp)) (Msg)
    function SQuery($sql) {
        $cn = New-Object -ComObject ADODB.Connection
        $cn.Open("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$smp")
        $rs = $cn.Execute($sql); $v = $rs.Fields.Item(0).Value; $rs.Close(); $cn.Close(); $v
    }
    $qa = Sh 'Q_案件一覧'
    Check '案件一覧（完了を除き、ステータス順）' ($qa.Range('A2').Text -like '5 件*' -and $qa.Range('B6').Text -eq '工場IoT導入' -and $qa.Range('D6').Text -eq '高橋 健') "$($qa.Range('A2').Text) $($qa.Range('B6').Text) $($qa.Range('D6').Text)"
    $qs = Sh 'Q_ステータス別'
    Check 'ステータス別' ($qs.Range('A6').Text -eq '新規' -and $qs.Range('A7').Text -eq '対応中' -and $qs.Range('B7').Value2 -eq 3 -and $qs.Range('A9').Text -eq '完了') "$($qs.Range('A6').Text) $($qs.Range('A7').Text) $($qs.Range('B7').Value2)"
    $qh = Sh 'Q_対応履歴一覧'
    Check '対応履歴一覧（3 テーブル先まで結合）' ($qh.Range('A2').Text -like '7 件*' -and $qh.Range('D6').Text -eq '山田工業株式会社' -and $qh.Range('E6').Text -eq '高橋 健') "$($qh.Range('A2').Text) $($qh.Range('D6').Text) $($qh.Range('E6').Text)"
    Check '画面レイアウト' ((HasSheet $wb 'L_案件') -and (HasSheet $wb 'L_顧客'))

    $ok = $xl.Run("'$($wb.Name)'!Excess_OnDoubleClick", $qa, $qa.Range('C6'))
    Check '一覧から案件を開く' ($ok -and (F 'FormTest_Table') -eq '案件' -and (F 'FormTest_Key') -eq '2') "$(F 'FormTest_Table') $(F 'FormTest_Key')"
    Check '参照先は「キー : 名前」' ((F 'FormTest_Get' '顧客ID') -eq '2 : 山田工業株式会社' -and (F 'FormTest_Get' 'ステータス') -eq '新規') "$(F 'FormTest_Get' '顧客ID') / $(F 'FormTest_Get' 'ステータス')"
    Check '対応履歴の一覧' ((F 'FormTest_ListCount' '対応履歴') -eq 2 -and (F 'FormTest_ListText' @('対応履歴', 1, 3)) -eq '3 : 高橋 健') "$(F 'FormTest_ListCount' '対応履歴') $(F 'FormTest_ListText' @('対応履歴', 1, 3))"
    Check '長いテキストは複数行の欄' ((F 'FormTest_CtlInfo' '内容') -like '*,56,TextBox') (F 'FormTest_CtlInfo' '内容')
    $null = F 'FormTest_Set' @('ステータス', '対応中')
    $null = F 'FormTest_Do' '保存'
    Check 'ステータスを変えて保存' ((SQuery "SELECT ステータス FROM [案件] WHERE 案件ID=2") -eq '対応中')
    $null = F 'FormTest_Set' @('見込金額', 'たくさん')
    $null = F 'FormTest_Do' '保存'
    Check '型のチェック' ((Msg) -like '*見込金額*' -and (SQuery "SELECT 見込金額 FROM [案件] WHERE 案件ID=2") -eq 1200000) (Msg)
    $null = F 'FormTest_Do' '新規'
    $null = F 'FormTest_Set' @('案件名', '新案件')
    $null = F 'FormTest_Set' @('顧客ID', '3 : みどり食品株式会社')
    $null = F 'FormTest_Do' '保存'
    Check '新しい案件（既定値が入る）' ((F 'FormTest_Key') -eq '7' -and (SQuery "SELECT ステータス & '/' & 優先度 FROM [案件] WHERE 案件ID=7") -eq '新規/中') (F 'FormTest_Key')
    $null = F 'FormTest_Do' '追加:対応履歴'
    Check '対応履歴を追加する画面' ((F 'FormTest_Table') -eq '対応履歴' -and (F 'FormTest_Get' '案件ID') -eq '7 : 新案件') (F 'FormTest_Get' '案件ID')
    $null = F 'FormTest_Set' @('対応内容', "電話で状況を確認`r`n来週に再訪問")
    $null = F 'FormTest_Do' '保存'
    $null = F 'FormTest_Close'
    Check '対応履歴を保存（対応日は既定値）' ((F 'FormTest_ListCount' '対応履歴') -eq 2 -and $null -ne (SQuery "SELECT 対応日 FROM [対応履歴] WHERE 案件ID=7")) (F 'FormTest_ListCount' '対応履歴')
    $null = F 'FormTest_Do' '削除'
    Check '履歴のある案件は消さない' ((Msg) -like '*削除できませんでした*' -and (SQuery "SELECT COUNT(*) FROM [案件]") -eq 7) (Msg)
    $null = F 'FormTest_Close'

    Write-Host "[23] 配布版でクエリと画面"
    $t3q = Join-Path $work 'tool3q.xlsm'
    $null = $xl.Run("'$($wb.Name)'!MakeToolAt", $t3q, 3, $false, $false)
    $w4 = $xl.Workbooks.Open($t3q)
    $null = $xl.Run("'$($w4.Name)'!Excess_SetSilent", $true)
    Check 'クエリ結果は消えている' ($w4.Worksheets.Item('Q_案件一覧').Range('A6').Text -eq '' -and (HasSheet $w4 'クエリ定義') -and (HasSheet $w4 'L_案件'))
    $null = RunW $w4 'RunQueryNamed' '案件一覧'
    Check 'クエリは実行できる' ((MsgIn $w4) -eq '案件一覧: 6 件') (MsgIn $w4)
    $null = RunW $w4 'Excess_SaveQueriesToDb'
    Check 'DB への保存は拒否' ((MsgIn $w4) -like '*使えません*') (MsgIn $w4)
    $null = RunW $w4 'FormTest_Open' @('案件', '1')
    Check '画面は使える' ((RunW $w4 'FormTest_Get' '案件名') -eq '基幹システム更新')
    $null = RunW $w4 'FormTest_Close'
    $w4.Close($false)

    $wb.Close($false)
}
finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
}
Write-Host ""
Write-Host "結果: OK $script:pass / NG $script:fail"
if ($script:fail -gt 0) { exit 1 }
