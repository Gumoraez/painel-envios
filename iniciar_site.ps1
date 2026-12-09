# Liga o painel de envios e publica na internet pelo Tailscale Funnel (endereco fixo).
# Uso: dois cliques em "Iniciar site.bat". Para desligar, feche esta janela.
# Se o Tailscale falhar, cai no tunel do Cloudflare (endereco muda) - ver iniciar_site_cloudflare.ps1.
$ErrorActionPreference = "Stop"
$pasta = Split-Path -Parent $MyInvocation.MyCommand.Path
$app   = Join-Path $pasta "correios-auto"
$ts    = "C:\Program Files\Tailscale\tailscale.exe"
$url   = "https://oppo-2025.tail49a1f7.ts.net"

# desliga alguma copia que tenha ficado aberta antes
Get-Process cloudflared -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Get-NetTCPConnection -LocalPort 5000 -State Listen -ErrorAction SilentlyContinue |
    ForEach-Object { Stop-Process -Id $_.OwningProcess -Force -ErrorAction SilentlyContinue }

Write-Host "Ligando o painel..." -ForegroundColor Cyan
$site = Start-Process python -ArgumentList "app.py" -WorkingDirectory $app -WindowStyle Hidden -PassThru `
        -RedirectStandardOutput (Join-Path $pasta "server.log") -RedirectStandardError (Join-Path $pasta "server_erro.log")
for ($i = 0; $i -lt 60; $i++) {
    try { Invoke-WebRequest "http://localhost:5000/login" -UseBasicParsing -TimeoutSec 2 | Out-Null; break } catch { Start-Sleep 1 }
}

Write-Host "Ligando o endereco fixo (Tailscale)..." -ForegroundColor Cyan
$ok = $false
try {
    & $ts funnel --bg 5000 | Out-Null
    for ($i = 0; $i -lt 20 -and -not $ok; $i++) {
        try { Invoke-WebRequest "$url/login" -UseBasicParsing -TimeoutSec 10 | Out-Null; $ok = $true } catch { Start-Sleep 3 }
    }
} catch { }

if (-not $ok) {
    Write-Host "Tailscale nao respondeu. Usando o Cloudflare (endereco temporario)..." -ForegroundColor Yellow
    $site | Stop-Process -ErrorAction SilentlyContinue
    & (Join-Path $pasta "iniciar_site_cloudflare.ps1")
    return
}

Set-Content (Join-Path $pasta "ENDERECO DO SITE.txt") "$url`r`n(endereco fixo - nao muda)" -Encoding utf8
Set-Clipboard $url
Write-Host ""
Write-Host "  SITE NA INTERNET: $url" -ForegroundColor Green
Write-Host "  (endereco fixo; copiado e salvo em 'ENDERECO DO SITE.txt')"
Start-Process $url
Write-Host ""
Write-Host "Deixe esta janela aberta. Para DESLIGAR o site, feche ou aperte Enter." -ForegroundColor Yellow
try { Read-Host | Out-Null } finally {
    Stop-Process -Id $site.Id -ErrorAction SilentlyContinue
}
