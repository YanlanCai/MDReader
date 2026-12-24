# 安裝或移除 MDReader 小助手。只影響目前的使用者，不需要系統管理員權限
param([switch]$Uninstall)
$ErrorActionPreference = 'Stop'
$dir = Join-Path $env:LOCALAPPDATA 'MDReader'
$exe = Join-Path $dir 'MDReaderHelper.exe'
$key = 'HKCU:\Software\Classes\mdreader'
try {
    if ($Uninstall) {
        if (Test-Path $key) { Remove-Item $key -Recurse -Force }
        foreach ($f in $exe, (Join-Path $dir 'locations.txt')) { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force } }
        if ((Test-Path -LiteralPath $dir) -and -not (Get-ChildItem -LiteralPath $dir -Force)) { Remove-Item -LiteralPath $dir }
        Write-Host '已移除 MDReader 小助手。'
        exit 0
    }
    New-Item -ItemType Directory -Force $dir | Out-Null
    if (Test-Path -LiteralPath $exe) { Remove-Item -LiteralPath $exe -Force }
    # 用 Windows 內建的編譯器由原始碼產生，不需下載任何東西
    $code = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'MDReaderHelper.cs'), [Text.Encoding]::UTF8)
    Add-Type -TypeDefinition $code -OutputAssembly $exe -OutputType WindowsApplication -ReferencedAssemblies System.Core, System.Drawing, System.Windows.Forms

    New-Item "$key\shell\open\command" -Force | Out-Null
    Set-ItemProperty $key '(default)' 'URL:MDReader'
    Set-ItemProperty $key 'URL Protocol' ''
    Set-ItemProperty "$key\shell\open\command" '(default)' "`"$exe`" `"%1`""
    Write-Host '安裝完成。回到 MDReader，在檔案上按右鍵選「在檔案總管中顯示」即可。'
} catch {
    Write-Host "失敗：$($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
