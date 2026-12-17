# Confiar_Generador_COA.ps1
# Hace que Windows deje de preguntar si el Generador COA es confiable en ESTE PC.
# Uso: deja este archivo en la misma carpeta que GeneradorCOA.exe,
#      clic derecho -> "Ejecutar con PowerShell". Repetirlo con cada versión nueva del exe.

$ErrorActionPreference = 'Stop'
$exe = Join-Path $PSScriptRoot 'GeneradorCOA.exe'
if (-not (Test-Path $exe)) { Write-Host "No encuentro GeneradorCOA.exe junto a este script." -ForegroundColor Red; pause; exit 1 }

# 1) Quitar la marca de "descargado de internet" (es lo que dispara "Windows protegió su PC")
Unblock-File -Path $exe
Write-Host "Archivo desbloqueado." -ForegroundColor Green

# 2) Certificado de firma a nombre de José Ibarra (se crea una sola vez, solo para este usuario)
$editor = 'CN=José Ibarra'
$cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object Subject -eq $editor | Select-Object -First 1
if (-not $cert) {
    $cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject $editor `
        -CertStoreLocation Cert:\CurrentUser\My -NotAfter (Get-Date).AddYears(10)
    $tmp = Join-Path $env:TEMP 'jose_ibarra.cer'
    Export-Certificate -Cert $cert -FilePath $tmp | Out-Null
    # Windows mostrará un aviso para confiar en el certificado: responde "Sí"
    Import-Certificate -FilePath $tmp -CertStoreLocation Cert:\CurrentUser\Root | Out-Null
    Import-Certificate -FilePath $tmp -CertStoreLocation Cert:\CurrentUser\TrustedPublisher | Out-Null
    Remove-Item $tmp
    Write-Host "Certificado 'José Ibarra' creado y marcado como confiable." -ForegroundColor Green
}

# 3) Firmar el exe (con sello de tiempo si hay internet)
try {
    $r = Set-AuthenticodeSignature -FilePath $exe -Certificate $cert -TimestampServer 'http://timestamp.digicert.com'
} catch {
    $r = Set-AuthenticodeSignature -FilePath $exe -Certificate $cert
}
Write-Host "Firma: $($r.Status) - Editor: José Ibarra" -ForegroundColor Green
pause
