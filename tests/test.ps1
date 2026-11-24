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
