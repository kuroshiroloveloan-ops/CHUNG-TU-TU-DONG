$ErrorActionPreference = "Stop"
$uv = "C:\Users\VONMAX-KDPC03\AppData\Local\Microsoft\WinGet\Packages\astral-sh.uv_Microsoft.Winget.Source_8wekyb3d8bbwe\uv.exe"
if (-not (Test-Path $uv)) {
    $cmd = Get-Command uv -ErrorAction SilentlyContinue
    if ($cmd) { $uv = $cmd.Source }
}
$proj = "C:\Users\VONMAX-KDPC03\.gemini\antigravity\scratch\tpv-automation"
$url = "http://127.0.0.1:8765"

function Test-PortOpen([int]$Port) {
    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $iar = $client.BeginConnect("127.0.0.1", $Port, $null, $null)
        $ok = $iar.AsyncWaitHandle.WaitOne(350, $false)
        if ($ok -and $client.Connected) {
            $client.EndConnect($iar)
            return $true
        }
        return $false
    } catch {
        return $false
    } finally {
        $client.Close()
    }
}

if (Test-PortOpen 8765) {
    Start-Process $url
    exit 0
}

Write-Host "==============================================================" -ForegroundColor Cyan
Write-Host "  PIONEER TPV - BAN LAM CHUNG TU TO KHAI" -ForegroundColor Cyan
Write-Host "  Dang khoi dong may chu tai: $url" -ForegroundColor Green
Write-Host "  (Thu nho cua so nay khi su dung. Dong cua so de tat App)" -ForegroundColor Yellow
Write-Host "==============================================================" -ForegroundColor Cyan

& $uv run --project $proj python -m tpv_auto.webapp --host 127.0.0.1 --port 8765 --open-browser
