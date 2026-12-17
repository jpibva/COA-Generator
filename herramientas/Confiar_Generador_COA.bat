@echo off
REM Confiar_Generador_COA.bat - hace que Windows confie en GeneradorCOA.exe en ESTE PC
REM Dejalo junto a GeneradorCOA.exe y dale doble clic. Repetirlo con cada exe nuevo.
set "COA_DIR=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s = Get-Content -LiteralPath '%~f0' -Raw; iex $s.Substring($s.IndexOf('#PS#' + 'INICIO'))"
echo.
pause
exit /b

#PS#INICIO
$ErrorActionPreference = 'Stop'
$exe = Join-Path $env:COA_DIR 'GeneradorCOA.exe'
if (-not (Test-Path -LiteralPath $exe)) { Write-Host 'No encuentro GeneradorCOA.exe junto a este archivo.' -ForegroundColor Red; return }

# 1) Quitar la marca de "descargado de internet"
Unblock-File -LiteralPath $exe
Write-Host 'Programa desbloqueado.' -ForegroundColor Green

# 2) Certificado a nombre de Jose Ibarra (con tilde), se crea una sola vez
$editor = 'CN=Jos' + [char]0x00E9 + ' Ibarra'
$cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object { $_.Subject -eq $editor } | Select-Object -First 1
if (-not $cert) {
    $cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject $editor -CertStoreLocation Cert:\CurrentUser\My -NotAfter (Get-Date).AddYears(10)
    $tmp = Join-Path $env:TEMP 'jose_ibarra.cer'
    Export-Certificate -Cert $cert -FilePath $tmp | Out-Null
    Write-Host 'Windows va a preguntar si confias en el certificado: responde SI.' -ForegroundColor Yellow
    Import-Certificate -FilePath $tmp -CertStoreLocation Cert:\CurrentUser\Root | Out-Null
    Import-Certificate -FilePath $tmp -CertStoreLocation Cert:\CurrentUser\TrustedPublisher | Out-Null
    Remove-Item $tmp
    Write-Host 'Certificado creado y marcado como confiable.' -ForegroundColor Green
}

# 3) Firmar el exe (con sello de tiempo si hay internet)
try { $r = Set-AuthenticodeSignature -FilePath $exe -Certificate $cert -TimestampServer 'http://timestamp.digicert.com' }
catch { $r = Set-AuthenticodeSignature -FilePath $exe -Certificate $cert }
Write-Host ('Firma: ' + $r.Status + ' - Editor: ' + $editor.Substring(3)) -ForegroundColor Green
