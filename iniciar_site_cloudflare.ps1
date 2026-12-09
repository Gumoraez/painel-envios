# Liga o painel de envios e publica na internet pelo Cloudflare Tunnel.
# Uso: dois cliques em "Iniciar site.bat". Para desligar, feche esta janela.
$ErrorActionPreference = "Stop"
$pasta = Split-Path -Parent $MyInvocation.MyCommand.Path
$app   = Join-Path $pasta "correios-auto"
$cf    = "C:\Program Files (x86)\cloudflared\cloudflared.exe"
$logCf = Join-Path $pasta "tunel.log"

# desliga alguma cópia que tenha ficado aberta antes
Get-Process cloudflared -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Get-NetTCPConnection -LocalPort 5000 -State Listen -ErrorAction SilentlyContinue |
    ForEach-Object { Stop-Process -Id $_.OwningProcess -Force -ErrorAction SilentlyContinue }

Write-Host "Ligando o painel..." -ForegroundColor Cyan
$site = Start-Process python -ArgumentList "app.py" -WorkingDirectory $app -WindowStyle Hidden -PassThru `
        -RedirectStandardOutput (Join-Path $pasta "server.log") -RedirectStandardError (Join-Path $pasta "server_erro.log")
for ($i = 0; $i -lt 30; $i++) {
    try { Invoke-WebRequest "http://localhost:5000/login" -UseBasicParsing -TimeoutSec 2 | Out-Null; break } catch { Start-Sleep 1 }
}

Write-Host "Abrindo o tunel do Cloudflare..." -ForegroundColor Cyan
if (Test-Path $logCf) { Remove-Item $logCf }
$tunel = Start-Process $cf -ArgumentList "tunnel --no-autoupdate --url http://localhost:5000 --logfile `"$logCf`"" `
         -WindowStyle Hidden -PassThru
$url = $null
for ($i = 0; $i -lt 60 -and -not $url; $i++) {
    Start-Sleep 1
    if (Test-Path $logCf) { $url = (Select-String -Path $logCf -Pattern "https://[a-z0-9-]+\.trycloudflare\.com" | Select-Object -First 1).Matches.Value }
}

if ($url) {
    Set-Content (Join-Path $pasta "ENDERECO DO SITE.txt") "$url`r`n(gerado em $(Get-Date -Format 'dd/MM/yyyy HH:mm'))" -Encoding utf8
    Set-Clipboard $url
    Write-Host ""
    Write-Host "  SITE NA INTERNET: $url" -ForegroundColor Green
    Write-Host "  (endereco copiado; tambem salvo em 'ENDERECO DO SITE.txt')"
    Start-Process $url
} else {
    Write-Host "Nao consegui abrir o tunel. Veja o arquivo tunel.log." -ForegroundColor Red
}
Write-Host ""
Write-Host "Deixe esta janela aberta. Para DESLIGAR o site, feche ou aperte Enter." -ForegroundColor Yellow
try { Read-Host | Out-Null } finally {
    Stop-Process -Id $tunel.Id -ErrorAction SilentlyContinue
    Stop-Process -Id $site.Id -ErrorAction SilentlyContinue
}
