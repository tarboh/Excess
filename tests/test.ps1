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
# このテストが起こした Excel（最後に残っていたら終了する。ほかの Excel には触らない）
Add-Type -Namespace ExcessTest -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);'
$xlPid = [uint32]0
$null = [ExcessTest.Win]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
try {
    $wb = $xl.Workbooks.Open($Workbook, 0, $true)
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
    function Msg { [string](F 'Excess_LastMessage') }
    function MsgIn($w) { [string](RunW $w 'Excess_LastMessage') }
    function Sh($n) { $wb.Worksheets.Item($n) }
    function HasSheet($w, $n) { @($w.Worksheets | Where-Object { $_.Name -eq $n }).Count -gt 0 }
    function Actions($ws) { @($ws.Shapes | ForEach-Object { [string]$_.OnAction }) }
    function HasAction($ws, $m) { @((Actions $ws) | Where-Object { $_ -like "*!$m" -or $_ -eq $m }).Count -gt 0 }
    # テーブルのシートの定義を書く（行: 5 型 6 サイズ 7 主キー 8 必須 9 インデックス 10 既定値 11 参照先 12 説明 13 列名）
    function SetDef($ws, $c, $h) {
        $map = @{ type = 5; size = 6; pk = 7; req = 8; idx = 9; def = 10; ref = 11; desc = 12; name = 13 }
        foreach ($k in $h.Keys) { $ws.Cells.Item($map[$k], $c).Value2 = [string]$h[$k] }
    }
    function Fill($ws, $r0, $c0, $rows) {
        $r = $r0
        foreach ($row in $rows) {
            for ($c = 0; $c -lt $row.Count; $c++) {
                if ($null -ne $row[$c]) { $ws.Cells.Item($r, $c0 + $c).Formula = [string]$row[$c] }
            }
            $r++
        }
    }
    function Grid($ws, $cols) {
        # クエリのデザイン（行: 5 列 6 表示名 7 集計 8 並べ替え 9 並べ順 10 条件 11 非表示）
        $c = 2
        foreach ($col in $cols) {
            for ($i = 0; $i -lt $col.Count; $i++) { if ($null -ne $col[$i]) { $ws.Cells.Item(5 + $i, $c).Value2 = [string]$col[$i] } }
            $c++
        }
    }
    function DbQ($path, $sql) {
        $cn = New-Object -ComObject ADODB.Connection
        $cn.Open("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$path")
        $rs = $cn.Execute($sql); $v = $rs.Fields.Item(0).Value; $rs.Close(); $cn.Close(); $v
    }
    function Query($sql) { DbQ $db $sql }
    function Exec($sql) {
        $cn = New-Object -ComObject ADODB.Connection
        $cn.Open("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$db")
        $null = $cn.Execute($sql); $cn.Close()
    }
    function Fks {
        $cn = New-Object -ComObject ADODB.Connection
        $cn.Open("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$db")
        $rs = $cn.OpenSchema(27); $n = 0
        while (-not $rs.EOF) { $n++; $rs.MoveNext() }
        $rs.Close(); $cn.Close(); $n
    }
    function NavRow($col, $name) {
        $nav = Sh '一覧'
        for ($r = 10; $r -le 60; $r++) { if ($nav.Cells.Item($r, $col).Text -eq $name) { return $r } }
        return 0
    }
    function FindShape($ws, $text) {
        foreach ($s in $ws.Shapes) { try { if ($s.TextFrame2.TextRange.Text -eq $text) { return $s } } catch {} }
        return $null
    }

    $null = F 'Excess_SetSilent' $true

    Write-Host "[1] DB を作ると一覧へ"
    $null = F 'CreateDatabaseAt' $db
    Check 'accdb ができた' (Test-Path $db)
    Check '一覧に移る' ($xl.ActiveSheet.Name -eq '一覧' -and (Sh '一覧').Range('A2').Text -like '*0 テーブル*') (Sh '一覧').Range('A2').Text
    Check 'DB シートは開く・作るだけ' ((HasAction (Sh 'DB') 'Excess_OpenDatabase') -and (HasAction (Sh 'DB') 'Excess_NewDatabase') -and @(Actions (Sh 'DB')).Count -le 4) ((Actions (Sh 'DB')) -join ',')

    Write-Host "[2] テーブルを追加すると ID だけのテーブルとシート"
    $null = F 'AddTableCore' '顧客'
    $tc = Sh 'T_顧客'
    Check 'T_ シートが開く' ($xl.ActiveSheet.Name -eq 'T_顧客')
    Check 'ID はオートナンバーの主キー' ($tc.Range('C13').Value2 -eq 'ID' -and $tc.Range('C5').Text -eq 'オートナンバー' -and $tc.Range('C7').Text -eq '○') "$($tc.Range('C13').Text) $($tc.Range('C5').Text)"

    Check 'オートナンバーは見出しに（自動）、データは灰色' ($tc.Range('C13').Text -eq 'ID（自動）' -and $tc.Range('C14').Interior.Color -eq 0xE7E7E7 -and $tc.Range('D14').Interior.Color -ne 0xE7E7E7) "$($tc.Range('C13').Text) $($tc.Range('C14').Interior.Color)"
    # 入力規則のセルを選ぶと、Excel がプルダウンの図形（Drop Down）を足す。それがあってもボタンが動くこと
    $null = $tc.Range('A14').Select(); $null = $tc.Range('C5').Select()
    $null = F 'Excess_ToggleTableDef'
    $folded = $tc.Rows.Item(5).Hidden
    $null = F 'Excess_ToggleTableDef'
    Check '定義をたたむ・ひらく（プルダウンの図形があっても）' ($folded -and -not $tc.Rows.Item(5).Hidden -and @($tc.Shapes | Where-Object { $_.Type -eq 8 }).Count -gt 0) "$folded"

    Write-Host "[3] 列を足して定義を反映（名前の変更も）"
    SetDef $tc 3 @{ name = '顧客ID' }
    SetDef $tc 4 @{ name = '顧客名'; type = 'テキスト'; size = '100'; req = '○'; desc = '会社名か氏名' }
    SetDef $tc 5 @{ name = 'フリガナ'; type = 'テキスト'; size = '100'; idx = 'あり' }
    SetDef $tc 6 @{ name = 'メール'; type = 'テキスト'; idx = '一意' }
    SetDef $tc 7 @{ name = '登録日時'; type = '日付/時刻'; req = '○'; def = 'Now()' }
    SetDef $tc 8 @{ name = '有効'; type = 'Yes/No'; def = 'True' }
    Check '変えたセルは橙' ($tc.Range('D13').Interior.Color -eq 0x99E5FF) $tc.Range('D13').Interior.Color
    $null = F 'ApplyTableDefCore' $tc
    Check '反映' ((Msg) -like '*反映しました*足した列: 5*名前を変えた列: 1*' -and (Msg) -notlike '*注意*') (Msg)
    Check '読み直した定義' ($tc.Range('C13').Value2 -eq '顧客ID' -and $tc.Range('C4').Text -eq '顧客ID' -and $tc.Range('D6').Text -eq '100' -and $tc.Range('D8').Text -eq '○') "$($tc.Range('C13').Text) $($tc.Range('D6').Text) $($tc.Range('D8').Text)"
    Check 'インデックス・一意・既定値・説明' ($tc.Range('E9').Text -eq 'あり' -and $tc.Range('F9').Text -eq '一意' -and $tc.Range('F6').Text -eq '255' -and $tc.Range('G10').Text -eq 'Now()' -and $tc.Range('D12').Text -eq '会社名か氏名') "$($tc.Range('E9').Text) $($tc.Range('F9').Text) $($tc.Range('G10').Text) $($tc.Range('D12').Text)"
    Check '橙は消える' ($tc.Range('D13').Interior.Color -ne 0x99E5FF)
    Check '反映しても入力規則の▼の図形は残す' (@($tc.Shapes | Where-Object { $_.Type -eq 8 }).Count -gt 0 -and $tc.Range('D5').Validation.Type -eq 3) "$(@($tc.Shapes | Where-Object { $_.Type -eq 8 }).Count)"

    Write-Host "[4] 主キーの名前と型を変える（オートナンバー → テキスト）"
    $null = F 'AddTableCore' '商品'
    $tp = Sh 'T_商品'
    SetDef $tp 3 @{ name = '商品コード'; type = 'テキスト'; size = '20' }
    SetDef $tp 4 @{ name = '商品名'; type = 'テキスト'; size = '100'; req = '○' }
    SetDef $tp 5 @{ name = '単価'; type = '通貨'; req = '○'; def = '0'; desc = '税抜' }
    SetDef $tp 6 @{ name = '在庫数'; type = '長整数'; def = '0' }
    SetDef $tp 7 @{ name = '備考'; type = '長いテキスト' }
    $null = F 'ApplyTableDefCore' $tp
    Check '商品を反映' ((Msg) -like '*反映しました*' -and $tp.Range('C5').Text -eq 'テキスト' -and $tp.Range('C6').Text -eq '20' -and $tp.Range('C7').Text -eq '○') "$(Msg) / $($tp.Range('C5').Text)"

    Write-Host "[5] 参照先（リレーション）と 10 進数"
    $null = F 'AddTableCore' '注文'
    $to = Sh 'T_注文'
    SetDef $to 3 @{ name = '注文ID' }
    SetDef $to 4 @{ name = '顧客ID'; type = '長整数'; req = '○'; ref = '顧客.顧客ID' }
    SetDef $to 5 @{ name = '商品コード'; type = 'テキスト'; size = '20'; req = '○'; ref = '商品.商品コード' }
    SetDef $to 6 @{ name = '数量'; type = '整数'; req = '○'; def = '1' }
    SetDef $to 7 @{ name = '割引率'; type = '10進数'; size = '5,2'; def = '0' }
    SetDef $to 8 @{ name = '注文日時'; type = '日付/時刻'; req = '○'; def = 'Now()' }
    $null = F 'ApplyTableDefCore' $to
    Check '注文を反映' ((Msg) -like '*反映しました*' -and (Msg) -notlike '*注意*') (Msg)
    Check 'リレーション 2 本' ((Fks) -eq 2) (Fks)
    Check '参照先と 10 進数を読み直す' ($to.Range('D11').Text -eq '顧客.顧客ID' -and $to.Range('G6').Text -eq '5,2') "$($to.Range('D11').Text) $($to.Range('G6').Text)"

    Write-Host "[6] データを書いて保存（追加）"
    Fill $tc 14 4 @( @('山田太郎', 'ヤマダタロウ', 'yamada@example.com', $null, $null),
                     @('佐藤花子', 'サトウハナコ', 'sato@example.com', '2026/01/15 10:30', 'FALSE') )
    Check '書くと「追加」の印' ($tc.Range('A14').Text -eq '追加' -and $tc.Range('A15').Text -eq '追加') $tc.Range('A14').Text
    $null = F 'SaveTableDataCore' $tc
    Check '顧客 2 件' ((Msg) -like '*追加: 2 件*' -and (Query "SELECT COUNT(*) FROM [顧客]") -eq 2) (Msg)
    Check '既定値 Now() と True' ($null -ne (Query "SELECT 登録日時 FROM [顧客] WHERE 顧客名='山田太郎'") -and (Query "SELECT 有効 FROM [顧客] WHERE 顧客名='山田太郎'") -eq $true)
    Check 'Yes/No FALSE' ((Query "SELECT 有効 FROM [顧客] WHERE 顧客名='佐藤花子'") -eq $false)
    Check '読み直すと ID が入り、印は消える' ($tc.Range('C14').Value2 -eq 1 -and $tc.Range('A14').Text -eq '' -and $tc.Range('G14').Text -ne '') "$($tc.Range('C14').Value2) $($tc.Range('A14').Text)"

    $tc.Range('C16').Value2 = 7
    Check '新しい行に番号を書くと知らせる' ($tc.Range('C3').Text -like '*C 列（顧客ID）はオートナンバーです*') $tc.Range('C3').Text
    $tc.Range('C14').Value2 = 9
    Check '読み込んだ行の番号を変えると知らせる' ($tc.Range('C3').Text -like '*読み込んだ行の番号は変えられません*') $tc.Range('C3').Text
    $null = F 'SaveTableDataCore' $tc
    Check '読み込んだ行の番号は保存しない' ((Msg) -like '*オートナンバーの列は変えられません*' -and $tc.Range('C14').Interior.Color -eq 0xC0C0FF) (Msg)
    $null = F 'ReloadTableCore' $tc
    Check '再読込で戻る（灰色も）' ($tc.Range('C14').Value2 -eq 1 -and $tc.Range('C16').Text -eq '' -and $tc.Range('C16').Interior.Color -eq 0xE7E7E7 -and $tc.Range('C3').Text -like '*空欄のままに*') $tc.Range('C3').Text

    Fill $tp 14 3 @( @('A001', 'りんご', 120, 50, '青森産'),
                     @('B002', 'みかん', 80.5, $null, $null),
                     @('0003', 'ぶどう', 300, 10, ('長い' * 300)) )
    $null = F 'SaveTableDataCore' $tp
    Check '商品 3 件' ((Msg) -like '*追加: 3 件*') (Msg)
    Check '空欄には既定値' ((Query "SELECT 在庫数 FROM [商品] WHERE 商品コード='B002'") -eq 0)
    Check '先頭ゼロが残る' ((Query "SELECT COUNT(*) FROM [商品] WHERE 商品コード='0003'") -eq 1)
    Check '長いテキスト' ((Query "SELECT LEN(備考) FROM [商品] WHERE 商品コード='0003'") -eq 600)

    Fill $to 14 4 @( @(1, 'A001', 3, 0.1, $null),
                     @(2, 'B002', 1, $null, '2026/02/01') )
    $null = F 'SaveTableDataCore' $to
    Check '注文 2 件' ((Msg) -like '*追加: 2 件*') (Msg)
    Check '10進数' ((Query "SELECT 割引率 FROM [注文] WHERE 顧客ID=1") -eq 0.1)

    Write-Host "[7] 入力ミスは DB に入れない"
    Fill $to 16 4 @( @(1, 'A001', 'たくさん'), @($null, 'A001', 2) )
    $null = F 'SaveTableDataCore' $to
    Check '入力エラー検出' ((Msg) -like '*入力に問題*' -and (Msg) -like '*F16*' -and (Msg) -like '*D17*') (Msg)
    Check '注文は 2 件のまま' ((Query "SELECT COUNT(*) FROM [注文]") -eq 2)
    $null = $to.Range('A16:H17').ClearContents()

    Write-Host "[8] DB エラーは全部取り消す（外部キー違反）"
    Fill $to 16 4 @( @(1, 'A001', 5), @(999, 'A001', 1) )
    $null = F 'SaveTableDataCore' $to
    Check 'ロールバック' ((Msg) -like '*17 行目*取り消し*') (Msg)
    Check '注文は 2 件のまま' ((Query "SELECT COUNT(*) FROM [注文]") -eq 2)
    $null = $to.Range('A16:H17').ClearContents()
    $to.Range('A16:H17').Interior.Pattern = -4142

    Write-Host "[9] 変更と削除"
    # 商品は主キー順: 14 0003 / 15 A001 / 16 B002
    $tp.Range('E15').Value2 = 150
    Check '書き換えると「変更」の印' ($tp.Range('A15').Text -eq '変更') $tp.Range('A15').Text
    $tp.Range('A14').Value2 = '削除'
    $null = F 'SaveTableDataCore' $tp
    Check '変更 1・削除 1' ((Msg) -like '*追加: 0 件*変更: 1 件*削除: 1 件*') (Msg)
    Check '単価が変わった' ((Query "SELECT 単価 FROM [商品] WHERE 商品コード='A001'") -eq 150)
    Check '商品名はそのまま・0003 は消えた' ((Query "SELECT 商品名 FROM [商品] WHERE 商品コード='A001'") -eq 'りんご' -and (Query "SELECT COUNT(*) FROM [商品]") -eq 2)
    $null = F 'SaveTableDataCore' $tp
    Check '変更がなければ何もしない' ((Msg) -like '*保存する変更はありません*') (Msg)
    $tp.Range('A15').Value2 = '削除'
    $null = F 'SaveTableDataCore' $tp
    Check '参照されている行は消さない' ((Msg) -like '*取り消し*' -and (Query "SELECT COUNT(*) FROM [商品]") -eq 2) (Msg)
    $null = F 'ReloadTableCore' $tp
    Fill $to 16 4 @(, @(1, 'B002', 2))
    $null = F 'SaveTableDataCore' $to
    Check '注文を 1 件追加' ((Query "SELECT COUNT(*) FROM [注文]") -eq 3) (Msg)

    Write-Host "[10] データがあるテーブルの定義を変える"
    # 商品: C 商品コード / D 商品名 / E 単価 / F 在庫数 / G 備考
    SetDef $tp 6 @{ name = '在庫'; type = '倍精度' }
    SetDef $tp 4 @{ req = '' }
    SetDef $tp 8 @{ name = '仕入先'; type = 'テキスト'; size = '50'; desc = '取引先' }
    $null = F 'ApplyTableDefCore' $tp
    Check '反映（名前・型・必須・追加）' ((Msg) -like '*反映しました*' -and (Msg) -notlike '*注意*') (Msg)
    Check 'データは残る' ((Query "SELECT 在庫 FROM [商品] WHERE 商品コード='A001'") -eq 50 -and (Query "SELECT COUNT(*) FROM [商品]") -eq 2)
    Check 'ほかのテーブルからのリレーションも残る' ((Fks) -eq 2) (Fks)
    Check '読み直した定義' ($tp.Range('F13').Text -eq '在庫' -and $tp.Range('F5').Text -eq '倍精度' -and $tp.Range('D8').Text -eq '' -and $tp.Range('H13').Text -eq '仕入先' -and $tp.Range('H12').Text -eq '取引先') "$($tp.Range('F13').Text) $($tp.Range('F5').Text) [$($tp.Range('D8').Text)] $($tp.Range('H13').Text)"
    $ok = $true; try { Exec "INSERT INTO [商品] ([商品コード], [単価]) VALUES ('Z9', 1)"; Exec "DELETE FROM [商品] WHERE [商品コード]='Z9'" } catch { $ok = $false }
    Check '必須を外した列は空でよい' $ok
    SetDef $tp 3 @{ type = 'オートナンバー' }
    $null = F 'ApplyTableDefCore' $tp
    Check '今ある列をオートナンバーにはできない' ((Msg) -like '*オートナンバーには変えられません*') (Msg)
    $null = F 'ReloadTableCore' $tp

    Write-Host "[11] 列を削除"
    $null = F 'DropColumnCore' @($tp, '仕入先')
    Check '列が消える' ((Msg) -like '*仕入先*削除しました*' -and $tp.Range('H13').Text -eq '' -and $tp.Range('G13').Text -eq '備考') (Msg)
    $c = F 'AddColumnDraft' @($tp, '下書き')
    Check '［列を追加］は右に書くだけ' ($c -eq 8 -and $tp.Range('H13').Text -eq '下書き' -and $tp.Range('H5').Text -eq 'テキスト') "$c"
    $null = F 'ReloadTableCore' $tp
    Check '再読込で消える' ($tp.Range('H13').Text -eq '')

    Write-Host "[12] 保存していない変更と、定義・データの相互ロック"
    Check '変更がなければロックなし' (-not $tc.ProtectContents)
    $tc.Range('E14').Value2 = 'ヤマダ'
    Check 'データを変えると定義の行をロック' ($tc.ProtectContents -and $tc.Range('D12').Locked -and $tc.Range('X13').Locked -and -not $tc.Range('E20').Locked -and -not $tc.Range('A14').Locked -and $tc.Range('C3').Text -like '*列の定義は変えられません*') "$($tc.ProtectContents) $($tc.Range('C3').Text)"
    $c = F 'AddColumnDraft' @($tc, '足したい列')
    Check '保存していないデータがあると列は足せない' ($c -eq 0 -and (Msg) -like '*保存していないデータの変更があります*' -and $tc.Range('I13').Text -eq '') (Msg)
    $null = F 'ApplyTableDefCore' $tc
    Check '定義が同じなら何もしない' ((Msg) -like '*変わっていません*') (Msg)
    $tc.Range('A14').ClearContents()
    Check '印を消すとロックが外れる' (-not $tc.ProtectContents -and $tc.Range('C3').Text -like '*変更はなくなりました*') $tc.Range('C3').Text
    $tc.Range('A20').Value2 = '削除'
    Check '削除の印でも定義をロック' ($tc.ProtectContents -and $tc.Range('D12').Locked)
    $tc.Range('A20').ClearContents()
    $null = $tc.Range('D10').ClearContents(); $null = $tc.Range('Z9').ClearContents()
    Check '空のセルで Del を押しただけでは変更にしない' (-not $tc.ProtectContents -and $tc.Range('D10').Interior.Color -ne 0x99E5FF -and $tc.Range('Z9').Interior.Color -ne 0x99E5FF) "$($tc.ProtectContents)"
    $tc.Range('D12').Value2 = '会社名か氏名'
    Check '同じ値を書き直しただけでは変更にしない' (-not $tc.ProtectContents -and $tc.Range('D12').Interior.Color -ne 0x99E5FF)
    $tc.Range('D9').Value2 = 'あり'
    $tc.Range('D9').ClearContents()
    Check '元に戻すと印もロックも消える' (-not $tc.ProtectContents -and $tc.Range('D9').Interior.Color -ne 0x99E5FF) "$($tc.ProtectContents)"
    # 印だけ残ってしまったとき（中身は同じ）でも、［定義を反映］で外れる
    $xl.EnableEvents = $false; $tc.Range('D12').Interior.Color = 0x99E5FF; $xl.EnableEvents = $true
    $null = F 'UpdateTableLock' $tc
    $locked = $tc.ProtectContents
    $null = F 'ApplyTableDefCore' $tc
    Check '中身が同じなら［定義を反映］で印とロックが外れる' ($locked -and (Msg) -like '*変わっていません*' -and -not $tc.ProtectContents -and $tc.Range('D12').Interior.Color -ne 0x99E5FF) "$locked $(Msg)"
    $tc.Range('D12').Value2 = '説明を変えた'
    Check '定義を変えるとレコードの行をロック' ($tc.ProtectContents -and $tc.Range('E14').Locked -and $tc.Range('A30').Locked -and -not $tc.Range('D12').Locked -and -not $tc.Range('Z13').Locked -and $tc.Range('C3').Text -like '*レコードは変えられません*') "$($tc.ProtectContents) $($tc.Range('C3').Text)"
    $null = F 'SaveTableDataCore' $tc
    Check '定義を変えたままではデータを保存しない' ((Msg) -like '*列の定義が変わっています*' -and (Query "SELECT フリガナ FROM [顧客] WHERE 顧客ID=1") -eq 'ヤマダタロウ') (Msg)
    $null = $tc.Activate()
    $null = F 'Excess_ToggleTableDef'
    $null = F 'Excess_ToggleTableDef'
    Check 'ロック中もボタンは動く' (-not $tc.Rows.Item(5).Hidden -and $tc.ProtectContents)
    $null = F 'ReloadTableCore' $tc
    Check '再読込で元に戻り、ロックも外れる' ($tc.Range('E14').Text -eq 'ヤマダタロウ' -and $tc.Range('D12').Text -eq '会社名か氏名' -and -not $tc.ProtectContents) "$($tc.Range('E14').Text) $($tc.Range('D12').Text)"
    $c = F 'AddColumnDraft' @($tc, '足したい列')
    Check '［列を追加］でもレコードをロック' ($c -gt 0 -and $tc.ProtectContents -and $tc.Range('E14').Locked) "$c"
    $null = F 'ReloadTableCore' $tc
    Check '再読込で外れる' (-not $tc.ProtectContents)

    Write-Host "[12-2] 主キーの案内と、参照先のチェック"
    Check '主キーの見出しと案内' ($tc.Range('A7').Text -eq '主キー（組合せ可）' -and $tc.Range('D7').Validation.InputMessage -like '*組み合わせで 1 つの主キー*' -and $tc.Range('D11').Validation.InputMessage -like '*1 列だけの主キーか、一意*') $tc.Range('A7').Text
    # 注文: C 注文ID / D 顧客ID / E 商品コード / F 数量 / G 割引率 / H 注文日時
    $fk0 = Fks
    SetDef $to 9 @{ name = '参照1'; type = 'テキスト'; size = '100'; ref = '顧客.フリガナ' }
    $null = F 'ApplyTableDefCore' $to
    Check '一意でない列は参照先にできない' ((Msg) -like '*顧客.フリガナ*一意のインデックスのある列でもない*' -and $to.Range('I11').Interior.Color -eq 0xC0C0FF -and $to.Range('I4').Text -eq '') (Msg)
    SetDef $to 9 @{ ref = 'ない表.ID' }
    $null = F 'ApplyTableDefCore' $to
    Check 'ないテーブルは参照先にできない' ((Msg) -like '*参照先のテーブル「ない表」がありません*') (Msg)
    SetDef $to 9 @{ ref = '顧客.ない列' }
    $null = F 'ApplyTableDefCore' $to
    Check 'ない列は参照先にできない' ((Msg) -like '*参照先の列「顧客.ない列」がありません*') (Msg)
    SetDef $to 9 @{ type = '長整数'; size = ''; ref = '注文.注文ID' }
    SetDef $to 4 @{ pk = '○' }
    $null = F 'ApplyTableDefCore' $to
    Check '複合主キーの 1 列は参照先にできない' ((Msg) -like '*注文.注文ID*一意のインデックスのある列でもない*' -and (Fks) -eq $fk0) (Msg)
    $null = F 'ReloadTableCore' $to
    Check '再読込で戻る' ($to.Range('I13').Text -eq '' -and $to.Range('D7').Text -eq '')
    SetDef $to 9 @{ name = '紹介元'; type = 'テキスト'; size = '255'; ref = '顧客.顧客ID' }
    $null = F 'ApplyTableDefCore' $to
    Check 'オートナンバーを参照する列はテキストでは止める' ((Msg) -like '*顧客.顧客ID*オートナンバーなので*「長整数」にしてください*いまは「テキスト」*' -and $to.Range('I4').Text -eq '') (Msg)
    SetDef $to 9 @{ type = 'オートナンバー'; size = '' }
    $null = F 'ApplyTableDefCore' $to
    Check 'オートナンバーにしても止める' ((Msg) -like '*オートナンバー*' -and $to.Range('I4').Text -eq '') (Msg)
    SetDef $to 9 @{ type = '長整数'; ref = '商品.商品コード' }
    $null = F 'ApplyTableDefCore' $to
    Check 'テキストの列を参照するならテキスト' ((Msg) -like '*商品.商品コード*「テキスト」なので*「テキスト」にしてください*いまは「長整数」*') (Msg)
    SetDef $to 9 @{ ref = '顧客.顧客ID' }
    $null = F 'ApplyTableDefCore' $to
    Check '長整数ならオートナンバーを参照できる' ((Msg) -like '*反映しました*' -and (Msg) -notlike '*注意*' -and (Fks) -eq ($fk0 + 1) -and $to.Range('I11').Text -eq '顧客.顧客ID') (Msg)
    $null = F 'DropColumnCore' @($to, '紹介元')
    Check '列を消すとリレーションも消える' ((Fks) -eq $fk0) (Msg)

    Write-Host "[12-3] 参照の列のプルダウン"
    $lk = $null; foreach ($w in $wb.Worksheets) { if ($w.Name -eq '_参照候補') { $lk = $w } }
    Check '候補のシートは隠してある' ($null -ne $lk -and $lk.Visible -eq 2)
    $f1 = [string]$to.Range('D14').Validation.Formula1
    Check '顧客ID の列はプルダウン' ($to.Range('D14').Validation.Type -eq 3 -and $f1 -like "*_参照候補*") $f1
    $items = @($lk.Range($f1.TrimStart('=').Split('!')[1]).Value2)
    Check '候補は「キー : 名前」' ($items -contains '1 : 山田太郎' -and $items -contains '2 : 佐藤花子') ($items -join ',')
    $items2 = @($lk.Range(([string]$to.Range('E14').Validation.Formula1).TrimStart('=').Split('!')[1]).Value2)
    Check 'テキストのキーも' ($items2 -contains 'A001 : りんご') ($items2 -join ',')
    $to.Range('D20').Value2 = '2 : 佐藤花子'
    $to.Range('E20').Value2 = 'B002 : みかん'
    Check '選ぶとキーだけが入る' ($to.Range('D20').Value2 -eq 2 -and $to.Range('D20').Value2 -is [double] -and $to.Range('E20').Value2 -eq 'B002' -and $to.Range('A20').Text -eq '追加') "$($to.Range('D20').Value2) $($to.Range('E20').Value2)"
    Check 'セルの参照先の名前' ((F 'RefCaption' @($to, $to.Range('D14'))) -like '*顧客.顧客ID*1 : 山田太郎*') (F 'RefCaption' @($to, $to.Range('D14')))
    $to.Range('D20').Value2 = 99
    Check '候補にないキー' ((F 'RefCaption' @($to, $to.Range('D20'))) -like '*「99」はありません*')
    $null = $to.Range('A20:H20').ClearContents()
    $null = $to.Activate(); $null = $to.Range('E15').Select()
    $sb1 = [string]$xl.StatusBar
    $null = $to.Range('C15').Select()
    Check '選ぶとステータスバーに出し、離れると消す' ($sb1 -like '*商品.商品コード*' -and $xl.StatusBar -eq $false) "$sb1 / $($xl.StatusBar)"
    Check 'ふつうの列はプルダウンなし' ($to.Range('F14').Validation.Type -ne 3)

    Write-Host "[13] 一覧"
    $null = F 'Excess_GoList'
    $nav = Sh '一覧'
    Check '3 テーブル' ($nav.Range('A2').Text -like '*3 テーブル*') $nav.Range('A2').Text
    $r = NavRow 2 '注文'
    Check '件数と列数' ($r -gt 0 -and $nav.Cells.Item($r, 3).Value2 -eq 3 -and $nav.Cells.Item($r, 4).Value2 -eq 6) "$r"
    $ok = $xl.Run("'$($wb.Name)'!Excess_OnDoubleClick", $nav, $nav.Cells.Item($r, 2))
    Check 'ダブルクリックでテーブルを開く' ($ok -and $xl.ActiveSheet.Name -eq 'T_注文') $xl.ActiveSheet.Name
    $null = F 'OpenDatabaseAt' (Join-Path $work 'ない.accdb')
    Check 'ない DB は開かない' ((Msg) -like '*見つかりません*')

    Write-Host "[14] SQL シート"
    $sq = Sh 'SQL'
    $sq.Range('B4').Value2 = "SELECT c.顧客名, SUM(o.数量) AS 合計 FROM 注文 o INNER JOIN 顧客 c ON o.顧客ID = c.顧客ID GROUP BY c.顧客名 ORDER BY c.顧客名"
    $null = F 'Excess_RunSql'
    Check 'SELECT 結果' ($sq.Range('B13').Text -like '2 件*' -and $sq.Range('A15').Text -eq '顧客名') "$($sq.Range('B13').Text) / $($sq.Range('A15').Text)"
    $sq.Range('B4').Value2 = "UPDATE 商品 SET 在庫 = 99 WHERE 商品コード = 'B002';"
    $null = F 'Excess_RunSql'
    Check 'UPDATE 件数' ($sq.Range('B13').Text -like '*対象 1 件*') $sq.Range('B13').Text
    $sq.Range('B4').Value2 = "SELECT * FROM ないテーブル"
    $null = F 'Excess_RunSql'
    Check 'SQL エラー表示' ($sq.Range('B13').Text -like 'エラー*') $sq.Range('B13').Text
    Check 'SQL シートに［DBに保存］' (HasAction $sq 'Excess_SaveSqlToDb')
    $null = F 'SaveSqlToDbCore' '名簿'
    Check 'エラーになる SQL は保存しない' ((Msg) -like '*実行できなかったので、保存していません*') (Msg)
    $sq.Range('B4').Value2 = "UPDATE 顧客 SET 顧客名 = 'x'"
    $null = F 'SaveSqlToDbCore' '名簿'
    Check 'SELECT 以外は保存しない' ((Msg) -like '*SELECT 文だけ*' -and (Query "SELECT COUNT(*) FROM 顧客 WHERE 顧客名 = 'x'") -eq 0) (Msg)
    $sq.Range('B4').Value2 = "SELECT 顧客名, メール FROM 顧客 ORDER BY 顧客名;"
    $null = F 'SaveSqlToDbCore' '名簿'
    Check 'SELECT を DB のクエリとして保存' ((Msg) -like '*「名簿」を DB に保存しました*' -and (Query "SELECT COUNT(*) FROM [名簿]") -eq 2 -and $sq.Range('B13').Text -like '*名簿*保存しました*') (Msg)
    $null = F 'OpenQueryNamed' '名簿'
    Check '保存した SQL を一覧から開く' ((Msg) -eq '名簿: 2 件' -and (Sh 'Q_名簿').Range('B13').Text -like '*顧客名*メール*' -and (Sh 'Q_名簿').Range('B5').Text -eq '') (Msg)
    $null = F 'Excess_GoSql'
    $null = F 'SaveSqlToDbCore' '名簿'
    Check 'シートと同じ名前では保存しない' ((Msg) -like '*同じ名前のクエリのシート*') (Msg)
    $null = F 'DeleteQueryCore' '名簿'
    $null = F 'DeleteQueryCore' '名簿'
    $null = F 'Excess_GoList'
    Check '後片付け' (-not (HasSheet $wb 'Q_名簿') -and (NavRow 8 '名簿') -eq 0) (Msg)

    Write-Host "[15] クエリ（リレーションから自動で結合）"
    $null = F 'AddQueryCore' '注文一覧'
    $q1 = Sh 'Q_注文一覧'
    Check 'クエリのシートができる' ($xl.ActiveSheet.Name -eq 'Q_注文一覧' -and $q1.Range('A5').Text -eq '列')
    Grid $q1 @( @('注文.注文ID', $null, $null, '降順'), @(, '注文.注文日時'), @(, '顧客.顧客名'), @(, '商品.商品名'),
                @(, '注文.数量'), @(, '商品.単価'), @('[商品].[単価]*[注文].[数量]', '金額') )
    $null = F 'RunQueryNamed' '注文一覧'
    Check '実行' ((Msg) -eq '注文一覧: 3 件') (Msg)
    Check '結果はデザインの列の下' ($q1.Range('B16').Text -eq '注文ID' -and $q1.Range('D16').Text -eq '顧客名' -and $q1.Range('H16').Text -eq '金額') "$($q1.Range('B16').Text),$($q1.Range('D16').Text),$($q1.Range('H16').Text)"
    Check '降順・式' ([double]$q1.Range('B17').Value2 -gt [double]$q1.Range('B18').Value2 -and [double]$q1.Range('H17').Value2 -eq 161) "$($q1.Range('B17').Value2) $($q1.Range('H17').Value2)"
    Check '列の元を覚える' ($q1.Range('D15').Text -eq '顧客.顧客名') $q1.Range('D15').Text
    $null = F 'AddQueryCore' '顧客別の数量'
    $q2 = Sh 'Q_顧客別の数量'
    Grid $q2 @( @('顧客.顧客名', $null, 'グループ化', '昇順'), @('注文.注文ID', '注文数', '件数'), @('注文.数量', $null, '合計') )
    $null = F 'RunQueryNamed' '顧客別の数量'
    $sumCnt = [double]$q2.Range('C17').Value2 + [double]$q2.Range('C18').Value2
    $sumQty = [double]$q2.Range('D17').Value2 + [double]$q2.Range('D18').Value2
    Check '集計' ((Msg) -eq '顧客別の数量: 2 件' -and $q2.Range('D16').Text -eq '数量の合計' -and $sumCnt -eq 3 -and $sumQty -eq 6) "$(Msg) $($q2.Range('D16').Text) $sumCnt $sumQty"
    $null = F 'AddQueryCore' 'テスト条件'
    Grid (Sh 'Q_テスト条件') @( @(, '注文.注文ID'), @('顧客.顧客名', $null, $null, $null, $null, '山田*'), @('商品.商品名', $null, $null, $null, $null, "<> 'みかん'") )
    $null = F 'RunQueryNamed' 'テスト条件'
    Check '条件（あいまい・<>）' ((Msg) -eq 'テスト条件: 1 件') (Msg)
    $null = F 'PreviewQuerySqlCore' $q1
    Check 'SQL を見る' ((Sh 'SQL').Range('B4').Text -like '*LEFT JOIN*') (Sh 'SQL').Range('B4').Text
    $null = F 'AddQueryCore' 'エラー'
    Grid (Sh 'Q_エラー') @(, @(, 'ないテーブル.x'))
    $null = F 'RunQueryNamed' 'エラー'
    Check 'デザインのミスを見つける' ((Msg) -like '*B 列*ないテーブル*') (Msg)
    $null = F 'DeleteQueryCore' 'エラー'
    Check 'クエリを削除' (-not (HasSheet $wb 'Q_エラー'))
    $null = F 'SaveQueryToDbCore' '注文一覧'
    Check 'DB に保存' ((Msg) -like '*保存しました*' -and (Query "SELECT COUNT(*) FROM [注文一覧]") -eq 3) (Msg)
    $null = F 'Excess_GoList'
    $r = NavRow 8 '注文一覧'
    Check '一覧に保存先' ($r -gt 0 -and $nav.Cells.Item($r, 9).Text -eq 'ブック・DB' -and $nav.Cells.Item($r, 10).Text -like '3 件*') "$r $($nav.Cells.Item($r, 9).Text) $($nav.Cells.Item($r, 10).Text)"
    Check '保存したクエリはテーブルに数えない' ($nav.Range('A2').Text -like '*3 テーブル・3 クエリ*') $nav.Range('A2').Text
    $null = F 'DeleteQueryCore' '注文一覧'
    $null = F 'Excess_GoList'
    $r = NavRow 8 '注文一覧'
    Check 'シートを消しても DB のクエリは残る' (-not (HasSheet $wb 'Q_注文一覧') -and $r -gt 0 -and $nav.Cells.Item($r, 9).Text -eq 'DB') "$r"
    $ok = $xl.Run("'$($wb.Name)'!Excess_OnDoubleClick", $nav, $nav.Cells.Item($r, 8))
    Check 'DB のクエリを開く' ($ok -and (Msg) -eq '注文一覧: 3 件' -and (HasSheet $wb 'Q_注文一覧')) (Msg)
    $q1 = Sh 'Q_注文一覧'
    Check '保存したときのデザインを戻す' ($q1.Range('B5').Text -eq '注文.注文ID' -and $q1.Range('B8').Text -eq '降順' -and $q1.Range('H5').Text -eq '[商品].[単価]*[注文].[数量]' -and $q1.Range('H6').Text -eq '金額' -and $q1.Range('B13').Text -like '*デザインを戻しました*' -and $q1.Range('H16').Text -eq '金額') "$($q1.Range('B5').Text) $($q1.Range('H6').Text) $($q1.Range('B13').Text)"
    Check 'デザインの覚え書きは一覧に出さない' ((NavRow 2 'USysExcessQueries') -eq 0)
    Exec "CREATE VIEW 手作り AS SELECT 顧客名 FROM 顧客"
    $null = F 'OpenQueryNamed' '手作り'
    $qh = Sh 'Q_手作り'
    Check 'デザインのないクエリは SQL を見せる' ((Msg) -eq '手作り: 2 件' -and $qh.Range('B5').Text -eq '' -and $qh.Range('B4').Text -like '*Excess のデザインがありません*' -and $qh.Range('A13').Text -eq 'DB の SQL' -and $qh.Range('B13').Text -like '*SELECT*顧客名*FROM*顧客*') "$(Msg) / $($qh.Range('B13').Text)"
    $null = F 'PreviewQuerySqlCore' $qh
    $sv = (Sh 'SQL').Range('B4').Text
    Check '［SQLを見る］は DB のクエリの中身を出す' ($sv -like '*顧客名*FROM*顧客*' -and $sv -notlike '*FROM `[手作り`]*' -and (Sh 'SQL').Range('B13').Text -like '*DB に保存されている中身*') $sv
    # 1 セルに入らない（32,767 字を超える）SQL
    $items = 1..3500 | ForEach-Object { "'kk" + $_.ToString('0000000') + "'" }
    Exec ("CREATE VIEW 長いSQL AS SELECT 顧客名 FROM 顧客 WHERE 顧客名 NOT IN (" + ($items -join ', ') + ")")
    $null = F 'OpenQueryNamed' '長いSQL'
    $ql = Sh 'Q_長いSQL'
    Check '長い SQL のクエリを開く（13 行目は頭だけ）' ((Msg) -eq '長いSQL: 2 件' -and $ql.Range('B13').Text -like '*全文は［SQLを見る］*' -and $ql.Range('B13').Text.Length -lt 1000) "$(Msg) / $($ql.Range('B13').Text.Length)"
    $null = F 'PreviewQuerySqlCore' $ql
    $s = Sh 'SQL'
    $all = [string]$s.Range('B4').Value2 + [string]$s.Range('L4').Value2 + [string]$s.Range('V4').Value2
    Check '長い SQL は SQL シートの枠を分けて全部出す' ($s.Range('L4').Text.Length -gt 0 -and $all.Length -gt 45000 -and $all -like '*kk0003500*' -and $s.Range('L3').Text -like 'SQL の続き*') "$($all.Length)"
    $null = F 'Excess_RunSql'
    Check '分けた SQL をつないで実行' ($s.Range('B13').Text -like '2 件*') $s.Range('B13').Text
    $null = F 'PreviewQuerySqlCore' $qh
    Check '短い SQL では続きの枠を消す' ($s.Range('L4').Text -eq '' -and $s.Range('L3').Text -eq '' -and $s.Range('B4').Text -like '*顧客名*') $s.Range('L4').Text
    $null = F 'DeleteQueryCore' '長いSQL'
    Exec "DROP VIEW 長いSQL"
    $null = F 'SaveQueryToDbCore' '顧客別の数量'
    $null = F 'DeleteQueryCore' '顧客別の数量'
    Exec "DROP VIEW 顧客別の数量"
    Exec "CREATE VIEW 顧客別の数量 AS SELECT 顧客ID FROM 顧客"
    $null = F 'OpenQueryNamed' '顧客別の数量'
    $qk = Sh 'Q_顧客別の数量'
    Check 'あとで SQL が変わったクエリはデザインを戻さない' ((Msg) -eq '顧客別の数量: 2 件' -and $qk.Range('B5').Text -eq '' -and $qk.Range('B4').Text -like '*SQL が変わっている*' -and $qk.Range('B13').Text -like '*顧客ID*') "$(Msg) / $($qk.Range('B4').Text)"
    $null = F 'DeleteQueryCore' '顧客別の数量'
    $null = F 'DeleteQueryCore' '顧客別の数量'
    Check 'DB から消すとデザインの覚え書きも消す' ((Query "SELECT COUNT(*) FROM USysExcessQueries WHERE 名前='顧客別の数量'") -eq 0 -and (Query "SELECT COUNT(*) FROM USysExcessQueries WHERE 名前='注文一覧'") -eq 1) (Msg)
    $null = F 'DeleteQueryCore' '手作り'
    Exec "DROP VIEW 手作り"
    $null = F 'RenameQueryCore' @('テスト条件', '山田さんの注文')
    Check 'クエリの名前を変える' ((HasSheet $wb 'Q_山田さんの注文') -and (Sh 'Q_山田さんの注文').Range('B1').Text -eq '山田さんの注文')

    Write-Host "[16] 画面（図形のレイアウトからユーザーフォーム）"
    $null = F 'FormTest_Open' @('顧客', '1')
    Check 'レイアウトシートが自動でできる' (HasSheet $wb 'L_顧客')
    Check '1 件表示' ((F 'FormTest_Depth') -eq 1 -and (F 'FormTest_Get' '顧客名') -eq '山田太郎') (F 'FormTest_Get' '顧客名')
    Check '子の一覧（見出しを含む行数）' ((F 'FormTest_ListCount' '注文') -eq 3 -and (F 'FormTest_ListText' @('注文', 1, 2)) -eq 'A001 : りんご') "$(F 'FormTest_ListCount' '注文') $(F 'FormTest_ListText' @('注文', 1, 2))"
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
    Check '子を保存' ((F 'FormTest_Key') -ne '' -and (Query "SELECT COUNT(*) FROM [注文] WHERE 顧客ID=1") -eq 3) (Msg)
    $null = F 'FormTest_Close'
    Check '閉じると親の一覧が増える' ((F 'FormTest_Depth') -eq 1 -and (F 'FormTest_ListCount' '注文') -eq 4) (F 'FormTest_ListCount' '注文')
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

    $null = F 'AddQueryCore' '注文の確認'
    $q3 = Sh 'Q_注文の確認'
    Grid $q3 @( @(, '注文.注文ID'), @(, '顧客.顧客名') )
    $null = F 'RunQueryNamed' '注文の確認'
    $ok = $xl.Run("'$($wb.Name)'!Excess_OnDoubleClick", $q3, $q3.Range('C17'))
    Check 'クエリ結果のダブルクリックで開く' ($ok -and (F 'FormTest_Table') -eq '注文' -and (F 'FormTest_Key') -eq [string]$q3.Range('B17').Value2) "$ok $(F 'FormTest_Table') $(F 'FormTest_Key')"
    $null = F 'FormTest_Close'
    $null = F 'ReloadTableCore' $tc
    $ok = $xl.Run("'$($wb.Name)'!Excess_OnDoubleClick", $tc, $tc.Range('C14'))
    Check 'テーブルの主キーをダブルクリックで開く' ($ok -and (F 'FormTest_Table') -eq '顧客' -and (F 'FormTest_Key') -eq '1') "$ok"
    $null = F 'FormTest_Close'
    $ok = $xl.Run("'$($wb.Name)'!Excess_OnDoubleClick", $tc, $tc.Range('D14'))
    Check 'ほかの列はふつうに編集' (-not $ok -and (F 'FormTest_Depth') -eq 0)

    Write-Host "[16-2] リンクのテーブル（別の accdb）"
    $src = Join-Path $work 'link_src.accdb'; $src2 = Join-Path $work 'link_src2.accdb'; $srcX = Join-Path $work 'link_x.accdb'
    foreach ($p in @($src, $srcX)) {
        $cat = New-Object -ComObject ADOX.Catalog; $null = $cat.Create("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$p"); $cat.ActiveConnection.Close()
    }
    $cn = New-Object -ComObject ADODB.Connection; $cn.Open("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$src")
    $null = $cn.Execute("CREATE TABLE 取引先 (取引先ID COUNTER CONSTRAINT PK PRIMARY KEY, 取引先名 TEXT(50))")
    $null = $cn.Execute("CREATE TABLE 地域 (地域コード TEXT(10) CONSTRAINT PK PRIMARY KEY)")
    $null = $cn.Execute("INSERT INTO 取引先 (取引先名) VALUES ('A商事')"); $null = $cn.Execute("INSERT INTO 取引先 (取引先名) VALUES ('B物産')")
    $cn.Close()
    Copy-Item $src $src2
    Check 'リンク先のテーブルを読む' ((F 'SourceTableNames' $src).Count -eq 2)
    $null = F 'AddLinkCore' @($src, '取引先', '取引先')
    $tl = Sh 'T_取引先'
    Check 'リンクを作ってシートを開く' ((Msg) -like '*リンクしました*' -and $xl.ActiveSheet.Name -eq 'T_取引先' -and $tl.Range('D14').Text -eq 'A商事' -and $tl.Range('C3').Text -like 'リンク: *link_src.accdb*') (Msg)
    Check 'リンクは定義をロックして、定義のボタンなし' ($tl.ProtectContents -and $tl.Range('D5').Locked -and -not $tl.Range('D16').Locked -and -not (HasAction $tl 'Excess_ApplyTableDef') -and -not (HasAction $tl 'Excess_AddTableColumn') -and -not (HasAction $tl 'Excess_DropTableColumn'))
    $null = F 'ApplyTableDefCore' $tl
    Check 'リンクの定義は変えない' ((Msg) -like '*リンクのテーブルです*')
    $null = F 'Excess_GoList'
    $r = NavRow 2 '取引先'
    Check '一覧にリンク先' ($r -gt 0 -and $nav.Cells.Item($r, 6).Text -eq 'link_src.accdb' -and $nav.Cells.Item($r, 3).Value2 -eq 2 -and $nav.Range('A2').Text -like '*4 テーブル*') "$r $($nav.Cells.Item($r, 6).Text) $($nav.Range('A2').Text)"
    $tl.Range('D16').Value2 = 'C興業'
    $tl.Range('D15').Value2 = 'B物産（改）'
    Check 'リンクでもデータの印とロック' ($tl.Range('A16').Text -eq '追加' -and $tl.ProtectContents)
    $null = F 'SaveTableDataCore' $tl
    Check 'リンク先に保存' ((Msg) -like '*追加: 1 件*変更: 1 件*' -and (DbQ $src "SELECT COUNT(*) FROM 取引先") -eq 3 -and (DbQ $src "SELECT 取引先名 FROM 取引先 WHERE 取引先ID=2") -eq 'B物産（改）' -and $tl.ProtectContents) (Msg)

    # 注文から取引先（リンク）を参照する: 制約なしの参照
    $fk0 = Fks
    SetDef $to 9 @{ name = '取引先ID'; type = 'テキスト'; size = '255'; ref = '取引先.取引先ID' }
    $null = F 'ApplyTableDefCore' $to
    Check 'リンクへの参照も型を調べる' ((Msg) -like '*オートナンバーなので*長整数*') (Msg)
    SetDef $to 9 @{ type = '長整数'; size = '' }
    $null = F 'ApplyTableDefCore' $to
    Check 'リンクへの参照は制約なしで覚える' ((Msg) -like '*反映しました*' -and (Msg) -notlike '*注意*' -and (Fks) -eq $fk0 -and (Query "SELECT COUNT(*) FROM USysExcessRefs WHERE 参照表='取引先'") -eq 1 -and $to.Range('I11').Text -eq '取引先.取引先ID') (Msg)
    $f1 = [string]$to.Range('I14').Validation.Formula1
    $items = @((Sh '_参照候補').Range($f1.TrimStart('=').Split('!')[1]).Value2)
    Check 'リンクへの参照もプルダウン' ($items -contains '1 : A商事' -and $items -contains '3 : C興業') ($items -join ',')
    $null = F 'Excess_GoList'
    Check '覚え書きのテーブルは一覧に出さない' ((NavRow 2 'USysExcessRefs') -eq 0 -and $nav.Range('A2').Text -like '*4 テーブル*') $nav.Range('A2').Text

    $null = F 'RelinkCore' @('取引先', $srcX)
    Check 'テーブルのない DB にはリンクし直さない' ((Msg) -like '*「取引先」というテーブルがありません*') (Msg)
    $null = F 'RelinkCore' @('取引先', $src2)
    $r = NavRow 2 '取引先'
    Check 'リンク先を変える' ((Msg) -like '*リンク先を変えました*' -and $nav.Cells.Item($r, 6).Text -eq 'link_src2.accdb' -and $nav.Cells.Item($r, 3).Value2 -eq 2 -and $tl.Range('C3').Text -like '*link_src2.accdb*') (Msg)
    $null = F 'RenameTableCore' @('取引先', '仕入先')
    Check 'リンクの名前を変えると参照もつけ替える' ((Query "SELECT COUNT(*) FROM USysExcessRefs WHERE 参照表='仕入先'") -eq 1 -and (HasSheet $wb 'T_仕入先')) (Msg)
    $null = F 'DropColumnCore' @($to, '取引先ID')
    Check '列を消すと制約なしの参照も消える' ((Query "SELECT COUNT(*) FROM USysExcessRefs") -eq 0) (Msg)
    $null = F 'DropTableCore' '仕入先'
    Check 'リンクを外してもリンク先は残る' ((Msg) -like '*リンク「仕入先」を外しました*' -and (DbQ $src2 "SELECT COUNT(*) FROM 取引先") -eq 2 -and -not (HasSheet $wb 'T_仕入先') -and $nav.Range('A2').Text -like '*3 テーブル*') (Msg)

    Write-Host "[17] 案件管理サンプル"
    $smp = Join-Path $work 'sample.accdb'
    $null = F 'BuildSampleAt' $smp
    Check 'サンプルができた' ((Msg) -like '*サンプルを作りました*' -and (Test-Path $smp)) (Msg)
    function SQuery($sql) { DbQ $smp $sql }
    $qa = Sh 'Q_案件一覧'
    Check '案件一覧（完了を除き、ステータス順）' ($qa.Range('A3').Text -like '5 件*' -and $qa.Range('C17').Text -eq '工場IoT導入' -and $qa.Range('E17').Text -eq '高橋 健') "$($qa.Range('A3').Text) $($qa.Range('C17').Text) $($qa.Range('E17').Text)"
    $qs = Sh 'Q_ステータス別'
    Check 'ステータス別' ($qs.Range('B17').Text -eq '新規' -and $qs.Range('B18').Text -eq '対応中' -and $qs.Range('C18').Value2 -eq 3 -and $qs.Range('B20').Text -eq '完了') "$($qs.Range('B17').Text) $($qs.Range('B18').Text) $($qs.Range('C18').Value2)"
    $qh = Sh 'Q_対応履歴一覧'
    Check '対応履歴一覧（3 テーブル先まで結合）' ($qh.Range('A3').Text -like '7 件*' -and $qh.Range('E17').Text -eq '山田工業株式会社' -and $qh.Range('F17').Text -eq '高橋 健') "$($qh.Range('A3').Text) $($qh.Range('E17').Text) $($qh.Range('F17').Text)"
    Check '画面レイアウト' ((HasSheet $wb 'L_案件') -and (HasSheet $wb 'L_顧客'))
    $null = F 'Excess_GoList'
    Check '一覧は新しい DB' ($nav.Range('A2').Text -like '*sample.accdb*5 テーブル*') $nav.Range('A2').Text
    $null = F 'OpenTableNamed' '顧客'
    Check '前の DB のテーブルのシートは読み直す' ($tc.Range('D14').Text -eq '株式会社サンプル商事' -and ([string]$tc.Range('B3').Value2) -like '*sample.accdb') $tc.Range('D14').Text

    $null = F 'OpenTableNamed' '案件'
    $tk = Sh 'T_案件'
    Check '文字の既定値は引用符ごと出る' ($tk.Range('G10').Text -eq "'新規'" -and $tk.Range('H10').Text -eq "'中'") "$($tk.Range('G10').Text) $($tk.Range('H10').Text)"
    Check '日付だけの列は時刻を出さない' ($tk.Range('K14').Text -eq '2026/12/25' -and $tk.Range('I14').Text -eq '3,500,000') "$($tk.Range('K14').Text) $($tk.Range('I14').Text)"
    $tk.Range('H15').Value2 = '低'
    $null = F 'SaveTableDataCore' $tk
    Check 'サンプルのテーブルも保存できる' ((Msg) -like '*変更: 1 件*' -and (SQuery "SELECT 優先度 FROM [案件] WHERE 案件ID=2") -eq '低') (Msg)
    $ok = $xl.Run("'$($wb.Name)'!Excess_OnDoubleClick", $qa, $qa.Range('D17'))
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

    # ---- ツール2・ツール3 ----------------------------------------------------
    Write-Host "[18] ツール2・3 を作る"
    $null = F 'OpenDatabaseAt' $db
    $t2 = Join-Path $work 'tool2.xlsm'; $t3 = Join-Path $work 'tool3.xlsm'; $t3b = Join-Path $work 'tool3b.xlsm'
    $null = $xl.Run("'$($wb.Name)'!MakeToolAt", $t2, 2, $false, $false)
    Check 'ツール2 ができた' ((Test-Path $t2) -and (Msg) -like '*ツール2*作りました*') (Msg)
    $null = $xl.Run("'$($wb.Name)'!MakeToolAt", $t3, 3, $false, $false)
    Check 'ツール3 ができた' ((Test-Path $t3) -and (Msg) -like '*テーブル作成: 無効*テーブル削除: 無効*') (Msg)
    $null = $xl.Run("'$($wb.Name)'!MakeToolAt", $t3b, 3, $true, $false)
    Check 'ツール3（作成のみ有効）ができた' ((Test-Path $t3b) -and (Msg) -like '*テーブル作成: 有効*テーブル削除: 無効*') (Msg)
    Check 'ツール1 は版 1 のまま' ((F 'Edition') -eq 1)

    Write-Host "[19] ツール2（既存DB版）"
    $w2 = $xl.Workbooks.Open($t2)
    $null = RunW $w2 'Excess_SetSilent' $true
    Check '版 2' ((RunW $w2 'Edition') -eq 2)
    Check 'DB パスは相対で引き継ぐ' ($w2.Worksheets.Item('DB').Range('C4').Text -eq 'test.accdb') $w2.Worksheets.Item('DB').Range('C4').Text
    Check '一覧' ($w2.Worksheets.Item('一覧').Range('A2').Text -like '*3 テーブル*') $w2.Worksheets.Item('一覧').Range('A2').Text
    Check '新規DB作成とツール作成がない' (-not (HasAction $w2.Worksheets.Item('DB') 'Excess_NewDatabase') -and -not (HasSheet $w2 'ツール作成')) ((Actions $w2.Worksheets.Item('DB')) -join ',')
    Check 'テーブルの追加・削除はある' ((HasAction $w2.Worksheets.Item('一覧') 'Excess_NavAddTable') -and (HasAction $w2.Worksheets.Item('一覧') 'Excess_NavDropTable'))
    Check 'テーブルのシートと参照の候補は入れない' (-not (HasSheet $w2 'T_顧客') -and -not (HasSheet $w2 '_参照候補') -and (HasSheet $w2 'L_顧客') -and (HasSheet $w2 'Q_注文の確認'))
    $x = Join-Path $work 'x.accdb'
    $null = RunW $w2 'CreateDatabaseAt' $x
    Check 'DB は作れない' (-not (Test-Path $x) -and (MsgIn $w2) -like '*使えません*') (MsgIn $w2)
    $null = RunW $w2 'MakeToolAt' @((Join-Path $work 'y.xlsm'), 3, $true, $true)
    Check 'ツールは作れない' (-not (Test-Path (Join-Path $work 'y.xlsm')) -and (MsgIn $w2) -like '*使えません*') (MsgIn $w2)
    $null = RunW $w2 'AddTableCore' 'T2表'
    Check 'テーブルは作れる' ((MsgIn $w2) -like '*T2表*作りました*' -and (HasSheet $w2 'T_T2表')) (MsgIn $w2)
    $null = RunW $w2 'DropTableCore' 'T2表'
    Check 'テーブルは削除できる' ((MsgIn $w2) -like '*T2表*削除しました*' -and -not (HasSheet $w2 'T_T2表')) (MsgIn $w2)
    $s2 = $w2.Worksheets.Item('SQL')
    $s2.Range('B4').Value2 = "UPDATE 商品 SET 在庫 = 98 WHERE 商品コード = 'B002'"
    $null = RunW $w2 'Excess_RunSql'
    Check 'UPDATE できる' ($s2.Range('B13').Text -like '*対象 1 件*') $s2.Range('B13').Text
    $w2.Close($false)

    Write-Host "[20] ツール3（配布版・作成も削除も無効）"
    $w3 = $xl.Workbooks.Open($t3)
    $null = RunW $w3 'Excess_SetSilent' $true
    Check '版 3' ((RunW $w3 'Edition') -eq 3)
    Check '作成が無効なら SQL シートに［DBに保存］はない' (-not (HasAction $w3.Worksheets.Item('SQL') 'Excess_SaveSqlToDb'))
    $n3 = $w3.Worksheets.Item('一覧')
    Check 'テーブルの追加・名前変更・削除・Access のボタンがない' (-not (HasAction $n3 'Excess_NavAddTable') -and -not (HasAction $n3 'Excess_NavRenameTable') -and -not (HasAction $n3 'Excess_NavDropTable') -and -not (HasAction $n3 'Excess_OpenInAccess')) ((Actions $n3) -join ',')
    Check '設定が見える' (($w3.Worksheets.Item('DB').UsedRange.Value2 | Out-String) -like '*テーブル作成・列の変更 無効*テーブル・列の削除 無効*')
    $null = RunW $w3 'AddTableCore' 'T3x'
    Check 'テーブル追加は拒否' ((MsgIn $w3) -like '*テーブルの追加*使えません*') (MsgIn $w3)
    $null = RunW $w3 'DropTableCore' '注文'
    Check 'テーブル削除は拒否' ((MsgIn $w3) -like '*テーブルの削除*使えません*' -and (Query "SELECT COUNT(*) FROM [注文]") -eq 4) (MsgIn $w3)
    $null = RunW $w3 'OpenTableNamed' '商品'
    $p3 = $w3.Worksheets.Item('T_商品')
    Check '定義のボタンはない' (-not (HasAction $p3 'Excess_ApplyTableDef') -and -not (HasAction $p3 'Excess_DropTableColumn') -and (HasAction $p3 'Excess_SaveTableData')) ((Actions $p3) -join ',')
    $null = RunW $w3 'ApplyTableDefCore' $p3
    Check '定義の変更は拒否' ((MsgIn $w3) -like '*列の定義の変更*使えません*') (MsgIn $w3)
    $s3 = $w3.Worksheets.Item('SQL')
    $s3.Range('B4').Value2 = "SELECT * FROM 商品 WHERE 商品名 <> 'INTO x'"
    $null = RunW $w3 'Excess_RunSql'
    Check 'SELECT はできる' ($s3.Range('B13').Text -like '2 件*') $s3.Range('B13').Text
    $s3.Range('B4').Value2 = "UPDATE 商品 SET 在庫 = 1"
    $null = RunW $w3 'Excess_RunSql'
    Check 'UPDATE は拒否' ((MsgIn $w3) -like '*SELECT 文だけ*' -and (Query "SELECT 在庫 FROM [商品] WHERE 商品コード='B002'") -eq 98) (MsgIn $w3)
    $s3.Range('B4').Value2 = "SELECT * INTO 複製 FROM 商品"
    $null = RunW $w3 'Excess_RunSql'
    $made = $true; try { $null = Query "SELECT COUNT(*) FROM [複製]" } catch { $made = $false }
    Check 'SELECT INTO は拒否' ((MsgIn $w3) -like '*SELECT 文だけ*' -and -not $made) (MsgIn $w3)
    Fill $p3 16 3 @(, @('D005', 'なし', 10))
    $null = RunW $w3 'SaveTableDataCore' $p3
    Check 'データの追加はできる' ((MsgIn $w3) -like '*追加: 1 件*' -and (Query "SELECT COUNT(*) FROM [商品]") -eq 3) (MsgIn $w3)
    $null = RunW $w3 'Excess_ApplyEdition' @(1, $true, $true, '')
    Check '上の版には戻せない' ((RunW $w3 'Edition') -eq 3 -and -not (HasAction $w3.Worksheets.Item('一覧') 'Excess_NavAddTable')) (MsgIn $w3)
    $w3.Close($false)

    Write-Host "[21] ツール3（テーブル作成だけ有効）"
    $w3b = $xl.Workbooks.Open($t3b)
    $null = RunW $w3b 'Excess_SetSilent' $true
    Check '作成が有効なら SQL シートに［DBに保存］' (HasAction $w3b.Worksheets.Item('SQL') 'Excess_SaveSqlToDb')
    Check '追加はあって削除はない' ((HasAction $w3b.Worksheets.Item('一覧') 'Excess_NavAddTable') -and -not (HasAction $w3b.Worksheets.Item('一覧') 'Excess_NavDropTable'))
    $null = RunW $w3b 'AddTableCore' 'T3表'
    $t3s = $w3b.Worksheets.Item('T_T3表')
    Check 'テーブルを作れる・列は変えられるが消せない' ((MsgIn $w3b) -like '*T3表*作りました*' -and (HasAction $t3s 'Excess_ApplyTableDef') -and -not (HasAction $t3s 'Excess_DropTableColumn')) (MsgIn $w3b)
    $null = RunW $w3b 'DropTableCore' 'T3表'
    Check 'テーブル削除は拒否' ((MsgIn $w3b) -like '*使えません*') (MsgIn $w3b)
    $w3b.Close($false)

    Write-Host "[22] 配布版でクエリと画面"
    $null = F 'OpenDatabaseAt' $smp
    $t3q = Join-Path $work 'tool3q.xlsm'
    $null = $xl.Run("'$($wb.Name)'!MakeToolAt", $t3q, 3, $false, $false)
    $w4 = $xl.Workbooks.Open($t3q)
    $null = RunW $w4 'Excess_SetSilent' $true
    $qa4 = $w4.Worksheets.Item('Q_案件一覧')
    Check 'クエリ結果は消えて、デザインは残る' ($qa4.Range('C17').Text -eq '' -and $qa4.Range('B5').Text -eq '案件.案件ID' -and -not (HasAction $qa4 'Excess_SaveQueryToDb')) "$($qa4.Range('C17').Text) $($qa4.Range('B5').Text)"
    $null = RunW $w4 'RunQueryNamed' '案件一覧'
    Check 'クエリは実行できる' ((MsgIn $w4) -eq '案件一覧: 6 件') (MsgIn $w4)
    $null = RunW $w4 'SaveQueryToDbCore' '案件一覧'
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
    if ($xlPid) {
        Start-Sleep -Milliseconds 500
        Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    }
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
}
Write-Host ""
Write-Host "結果: OK $script:pass / NG $script:fail"
if ($script:fail -gt 0) { exit 1 }
