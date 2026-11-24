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
$modules = Get-ChildItem -Path $srcDir -Filter '*.bas' | Sort-Object Name
foreach ($m in $modules) {
    $text = [System.IO.File]::ReadAllText($m.FullName, $utf8)
    $text = ($text -replace "`r`n", "`n") -replace "`n", "`r`n"
    [System.IO.File]::WriteAllText((Join-Path $tmpDir $m.Name), $text, $sjis)
}

$xl = $null; $wb = $null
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

    foreach ($m in $modules) {
        $null = $vbp.VBComponents.Import((Join-Path $tmpDir $m.Name))
        Write-Host "  取り込み: $($m.Name)"
    }

    # コンパイルエラーがあればここで止まる
    $null = $xl.Run("Excess_BuildSheets")

    if (Test-Path $OutPath) { Remove-Item $OutPath -Force }
    $wb.SaveAs($OutPath, 52)   # 52 = xlOpenXMLWorkbookMacroEnabled
    Write-Host "できました: $OutPath"
}
finally {
    if ($wb) { $wb.Close($false) | Out-Null }
    if ($xl) { $xl.Quit() }
    foreach ($o in @($wb, $xl)) { if ($o) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Remove-Item $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
}
