# Deploy manual dari komputer Windows (PowerShell).
#   .\deploy.ps1                      -> kirim kode + perbarui deployment
#   .\deploy.ps1 -Keterangan "..."    -> dengan keterangan versi sendiri
#   .\deploy.ps1 -HanyaPush           -> kirim kode saja, tanpa deploy
#
# Syarat: Node.js terpasang, lalu sekali saja:
#   npm install -g @google/clasp@2.4.2
#   clasp login

param(
    [string]$Keterangan = "Deploy manual $(Get-Date -Format 'yyyy-MM-dd HH:mm')",
    [switch]$HanyaPush
)

$ErrorActionPreference = 'Stop'
Set-Location -Path $PSScriptRoot

if (-not (Get-Command clasp -ErrorAction SilentlyContinue)) {
    Write-Error "clasp belum terpasang. Jalankan: npm install -g @google/clasp@2.4.2"
}
if (-not (Test-Path "$HOME\.clasprc.json")) {
    Write-Error "Belum login. Jalankan: clasp login"
}
foreach ($berkas in @('src\Code.gs', 'src\Index.html', 'src\Database.gs')) {
    if (-not (Test-Path $berkas)) { Write-Error "Berkas $berkas tidak ada." }
}

Write-Host "Mengirim kode ke Apps Script..." -ForegroundColor Cyan
clasp push --force
if ($LASTEXITCODE -ne 0) { Write-Error "clasp push gagal." }

if ($HanyaPush) {
    Write-Host "Selesai. Kode terkirim, deployment belum diperbarui." -ForegroundColor Yellow
    exit 0
}

$idDeploy = $env:DEPLOYMENT_ID
if (-not $idDeploy) {
    $idDeploy = Read-Host "Masukkan DEPLOYMENT_ID (AKfycb...), kosongkan untuk membuat deployment baru"
}

if ($idDeploy) {
    Write-Host "Memperbarui deployment $idDeploy (alamat aplikasi tetap)..." -ForegroundColor Cyan
    clasp deploy --deploymentId $idDeploy --description $Keterangan
} else {
    Write-Host "Membuat deployment BARU (alamat aplikasi akan berubah)..." -ForegroundColor Yellow
    clasp deploy --description $Keterangan
}
if ($LASTEXITCODE -ne 0) { Write-Error "clasp deploy gagal." }
Write-Host "Selesai." -ForegroundColor Green
