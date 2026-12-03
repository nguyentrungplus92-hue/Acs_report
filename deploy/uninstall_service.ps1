# =============================================================================
#  Go service ACS_Report (NSSM). Chay bang PowerShell QUYEN ADMINISTRATOR:
#     powershell -ExecutionPolicy Bypass -File C:\Project\Acs_report\deploy\uninstall_service.ps1
#  Sau khi go, co the chay tay lai:  venv\Scripts\python.exe manage.py runserver 0.0.0.0:8013
# =============================================================================
$ErrorActionPreference = 'Stop'
$Service = 'ACS_Report'
$Nssm    = 'C:\nssm\nssm.exe'

if (-not (Get-Service $Service -ErrorAction SilentlyContinue)) { Write-Host "Khong co service $Service"; exit 0 }
& $Nssm stop $Service | Out-Null
& $Nssm remove $Service confirm
Write-Host "Da go service $Service" -ForegroundColor Green
