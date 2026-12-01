<#
  Excess ビルドスクリプト
  src\*.bas を読み込んだ Excel ブック（.xlsm）を作ります。

  使い方:
    powershell -ExecutionPolicy Bypass -File .\build.ps1
    powershell -ExecutionPolicy Bypass -File .\build.ps1 -OutPath .\dist\Excess.xlsm

  必要なもの:
    - Microsoft Excel（デスクトップ版）
    - Excel の設定「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」が ON
      （ファイル → オプション → トラスト センター → トラスト センターの設定 → マクロの設定）
#>
param(
    [string]$OutPath = (Join-Path $PSScriptRoot 'dist\Excess.xlsm')
)

$ErrorActionPreference = 'Stop'
$srcDir = Join-Path $PSScriptRoot 'src'
$OutPath = [System.IO.Path]::GetFullPath($OutPath)
$outDir = Split-Path $OutPath -Parent
if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir | Out-Null }

# VBA のインポートは Shift_JIS（cp932）・CRLF でないと日本語が化けるので変換してから読み込む
$tmpDir = Join-Path ([System.IO.Path]::GetTempPath()) ('excess_build_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $tmpDir | Out-Null
$sjis = [System.Text.Encoding]::GetEncoding(932)
$utf8 = New-Object System.Text.UTF8Encoding($false)
$modules = @(Get-ChildItem -Path $srcDir -File | Where-Object { $_.Extension -in '.bas', '.cls' } | Sort-Object Name)
foreach ($m in $modules) {
    $text = [System.IO.File]::ReadAllText($m.FullName, $utf8)
    $text = ($text -replace "`r`n", "`n") -replace "`n", "`r`n"
    [System.IO.File]::WriteAllText((Join-Path $tmpDir $m.Name), $text, $sjis)
}

$xl = $null; $wb = $null; $xlPid = $null
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    $xl.ScreenUpdating = $false

    $wb = $xl.Workbooks.Add()
    try {
        $vbp = $wb.VBProject
        $null = $vbp.VBComponents.Count
    } catch {
        throw "VBA プロジェクトにアクセスできません。Excel の「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を ON にしてください。"
    }

    # 画面用のユーザーフォーム（中身は実行時にレイアウトシートから組み立てる）。
    # 先に作ると Microsoft Forms 2.0 の参照設定も入る
    $frm = $vbp.VBComponents.Add(3)   # 3 = vbext_ct_MSForm
    $frm.Name = 'frmRecord'
    $frm.CodeModule.AddFromString([System.IO.File]::ReadAllText((Join-Path $srcDir 'document/frmRecord.txt'), $utf8))
    $hasForms = $false
    foreach ($r in $vbp.References) { if ($r.Name -eq 'MSForms') { $hasForms = $true } }
    if (-not $hasForms) { $null = $vbp.References.AddFromGuid('{0D452EE1-E08F-101A-852E-02608C4D0BB4}', 2, 0) }
    Write-Host "  作成: frmRecord"

    foreach ($m in $modules) {
        $null = $vbp.VBComponents.Import((Join-Path $tmpDir $m.Name))
        Write-Host "  取り込み: $($m.Name)"
    }

    # ブックのイベント（一覧のダブルクリック）
    $doc = $null
    foreach ($c in $vbp.VBComponents) { if ($c.Type -eq 100 -and $c.Name -eq $wb.CodeName) { $doc = $c } }
    if (-not $doc) { throw "ThisWorkbook のモジュールが見つかりません。" }
    $doc.CodeModule.AddFromString([System.IO.File]::ReadAllText((Join-Path $srcDir 'document/ThisWorkbook.txt'), $utf8))
    Write-Host "  イベント: $($wb.CodeName)"

    # VBA 全体をコンパイルして、構文エラーを先に見つける。
    # エラーのダイアログは見張り役が読み取ってすぐ閉じる（VBE を開いたままにしない）
    $xlPid = [uint32]0
    Add-Type -Namespace ExcessBuild -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);'
    $null = [ExcessBuild.Win]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
    $watch = Start-Job -ArgumentList $xlPid -ScriptBlock {
        param($procId)
        Add-Type @'
using System; using System.Text; using System.Runtime.InteropServices; using System.Collections.Generic;
public class DlgWatch {
  public delegate bool EP(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumWindows(EP f, IntPtr l);
  [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr p, EP f, IntPtr l);
  [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  public static string CloseDialogs(uint target) {
    var sb = new StringBuilder();
    EnumWindows((h, l) => { uint p; GetWindowThreadProcessId(h, out p);
      var c = new StringBuilder(256); GetClassName(h, c, 256);
      if (p == target && IsWindowVisible(h) && c.ToString() == "#32770") {
        EnumChildWindows(h, (ch, l2) => { var t = new StringBuilder(2048); var cc = new StringBuilder(64);
          GetClassName(ch, cc, 64); GetWindowText(ch, t, 2048);
          if (cc.ToString() == "Static" && t.Length > 0) sb.Append(t.ToString()).Append(" "); return true; }, IntPtr.Zero);
        SendMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero);
      }
      return true; }, IntPtr.Zero);
    return sb.ToString(); } }
'@
        for ($i = 0; $i -lt 600; $i++) {
            $t = [DlgWatch]::CloseDialogs($procId)
            if ($t) { $t }
            Start-Sleep -Milliseconds 200
        }
    }
    Start-Sleep -Seconds 2
    $vbe = $xl.VBE
    $compile = $vbe.CommandBars.FindControl(1, 578)
    if ($compile -and $compile.Enabled) { $compile.Execute() }
    Start-Sleep -Milliseconds 500
    $failed = ($compile -and $compile.Enabled)
    $where = ''
    if ($failed) {
        try {
            $pane = $vbe.ActiveCodePane
            $sl = 0; $sc = 0; $el = 0; $ec = 0
            $pane.GetSelection([ref]$sl, [ref]$sc, [ref]$el, [ref]$ec)
            $where = "$($pane.CodeModule.Parent.Name) の $sl 行目: " + $pane.CodeModule.Lines($sl, 1).Trim()
        } catch {}
        try { $vbe.MainWindow.Visible = $false } catch {}
    }
    Stop-Job $watch
    $dlg = (Receive-Job $watch) -join ' '
    Remove-Job $watch -Force
    if ($failed) { throw "VBA のコンパイルエラー: $dlg / $where" }
    Write-Host "  コンパイル: OK"

    $null = $xl.Run("Excess_BuildSheets")

    if (Test-Path $OutPath) { Remove-Item $OutPath -Force }
    # 作成者などの名前をブックに残さない（公開するため）
    $props = $wb.BuiltinDocumentProperties
    foreach ($n in 'Author', 'Last Author', 'Company', 'Manager') {
        try {
            $p = [System.__ComObject].InvokeMember('Item', [System.Reflection.BindingFlags]::GetProperty, $null, $props, @($n))
            [System.__ComObject].InvokeMember('Value', [System.Reflection.BindingFlags]::SetProperty, $null, $p, @(''))
        } catch { }
    }
    $wb.SaveAs($OutPath, 52)   # 52 = xlOpenXMLWorkbookMacroEnabled
    Write-Host "できました: $OutPath"
}
finally {
    if ($wb) { $wb.Close($false) | Out-Null }
    if ($xl) { $xl.Quit() }
    foreach ($o in @($wb, $xl)) { if ($o) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    # このスクリプトが起こした Excel が残っていたら終了する（ほかの Excel には触らない）
    if ($xlPid) {
        Start-Sleep -Milliseconds 500
        Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    }
    Remove-Item $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
}

# 最終更新者は保存のときに Excel のユーザー名が入るので、ブックの中（docProps/core.xml）で空にする
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::Open($OutPath, 'Update')
try {
    $entry = $zip.GetEntry('docProps/core.xml')
    if ($entry) {
        $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        $xml = $sr.ReadToEnd(); $sr.Close()
        $xml = $xml -replace '<dc:creator>[^<]*</dc:creator>', '<dc:creator></dc:creator>' `
                    -replace '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy></cp:lastModifiedBy>'
        $entry.Delete()
        $sw = New-Object System.IO.StreamWriter($zip.CreateEntry('docProps/core.xml').Open(), (New-Object System.Text.UTF8Encoding($false)))
        $sw.Write($xml); $sw.Close()
    }
}
finally { $zip.Dispose() }
