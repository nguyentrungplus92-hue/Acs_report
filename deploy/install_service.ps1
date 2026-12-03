# =============================================================================
#  Cai ACS Report thanh Windows Service: NSSM + Waitress, cong 8013
#  (giong get_BAPI_MVT :8007, Slow_moving :8008, Accounting-Web :8009)
#
#  Chay bang PowerShell QUYEN ADMINISTRATOR:
#     powershell -ExecutionPolicy Bypass -File C:\Project\Acs_report\deploy\install_service.ps1
#
#  Chay lai nhieu lan duoc: service da co thi cap nhat cau hinh + restart.
# =============================================================================
$ErrorActionPreference = 'Stop'

$Service = 'ACS_Report'
$Nssm    = 'C:\nssm\nssm.exe'
$Root    = 'C:\Project\Acs_report'
$Python  = "$Root\venv\Scripts\python.exe"
$Port    = 8013
$AppArgs = "-m waitress --host=0.0.0.0 --port=$Port --threads=4 --channel-timeout=120 --connection-limit=200 acs_report.wsgi:application"
$LogDir  = "$Root\log"

function Step($msg) { Write-Host "`n==> $msg" -ForegroundColor Cyan }

# --- 0. Kiem tra -------------------------------------------------------------
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw "Can chay PowerShell bang quyen Administrator (Run as administrator)."
}
foreach ($f in $Nssm, $Python) { if (-not (Test-Path $f)) { throw "Khong tim thay $f" } }
New-Item -ItemType Directory -Force $LogDir | Out-Null

# --- 1. Kiem tra code + gom file tinh ---------------------------------------
Step "Kiem tra Django + collectstatic"
Push-Location $Root
try {
    & $Python -c "import waitress" ; if ($LASTEXITCODE) { throw "Chua cai waitress: $Python -m pip install waitress" }
    & $Python manage.py check ; if ($LASTEXITCODE) { throw "manage.py check loi" }
    & $Python manage.py migrate --noinput ; if ($LASTEXITCODE) { throw "migrate loi" }
    & $Python manage.py collectstatic --noinput | Select-Object -Last 1
} finally { Pop-Location }

# --- 2. Dung runserver cu (chay tay / VS Code) tren cong 8013 ----------------
Step "Dung runserver cu tren cong $Port (neu co)"
$old = Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
       Where-Object { $_.CommandLine -match "runserver\s+\S*$Port" }
if ($old) {
    $old | ForEach-Object { Write-Host "   dung PID $($_.ProcessId): $($_.CommandLine)"; Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    Start-Sleep 2
} else { Write-Host "   khong co" }

# --- 3. Tao / cap nhat service -----------------------------------------------
$exists = Get-Service $Service -ErrorAction SilentlyContinue
if ($exists) {
    Step "Service $Service da ton tai -> dung de cap nhat cau hinh"
    & $Nssm stop $Service | Out-Null
} else {
    Step "Tao service $Service"
    & $Nssm install $Service $Python | Out-Null
    if ($LASTEXITCODE) { throw "nssm install loi" }
}

$conn = Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue
if ($conn) { throw "Cong $Port van dang bi chiem boi PID $($conn[0].OwningProcess). Hay tat chuong trinh do roi chay lai." }

Step "Cau hinh service"
$settings = [ordered]@{
    Application        = $Python
    AppParameters      = $AppArgs
    AppDirectory       = $Root
    DisplayName        = "ACS Report (Waitress :$Port)"
    Description        = "ACS Reports - Django + Waitress, cong $Port. Code: $Root"
    Start              = 'SERVICE_AUTO_START'
    ObjectName         = 'LocalSystem'
    AppStdout          = "$LogDir\service_stdout.log"
    AppStderr          = "$LogDir\service_stderr.log"
    AppRotateFiles     = '1'
    AppRotateOnline    = '1'
    AppRotateBytes     = '10485760'
    AppRestartDelay    = '5000'
    AppStopMethodSkip  = '0'
}
foreach ($k in $settings.Keys) {
    & $Nssm set $Service $k $settings[$k] | Out-Null
    if ($LASTEXITCODE) { throw "nssm set $k loi" }
}
# AppExit can 2 tham so rieng: <exit code|Default> <Restart|Ignore|Exit>
& $Nssm set $Service AppExit Default Restart | Out-Null
if ($LASTEXITCODE) { throw "nssm set AppExit loi" }
& $Nssm set $Service AppEnvironmentExtra "PYTHONIOENCODING=utf-8" "PYTHONUNBUFFERED=1" | Out-Null

# --- 4. Khoi dong + kiem tra -------------------------------------------------
Step "Khoi dong service"
& $Nssm start $Service | Out-Null
$ok = $false
for ($i = 0; $i -lt 20; $i++) {
    Start-Sleep 1
    if (Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction SilentlyContinue) { $ok = $true; break }
}
Get-Service $Service | Format-Table Name, Status, StartType -AutoSize
if (-not $ok) {
    Write-Host "Service chua nghe cong $Port. Xem log:" -ForegroundColor Red
    Get-Content "$LogDir\service_stderr.log" -Tail 30 -ErrorAction SilentlyContinue
    exit 1
}
try {
    $r = Invoke-WebRequest "http://127.0.0.1:$Port/static/admin/css/base.css" -UseBasicParsing
    Write-Host "Static OK ($($r.StatusCode))"
} catch { Write-Host "Static loi: $($_.Exception.Message)" -ForegroundColor Yellow }
try { Invoke-WebRequest "http://127.0.0.1:$Port/api/v1/reports/" -UseBasicParsing | Out-Null }
catch { Write-Host "API tra ve: $($_.Exception.Message)  (401 = binh thuong, can X-API-Key)" }

Write-Host "`nXONG: ACS Report dang chay bang NSSM + Waitress tai http://<ip-server>:$Port/" -ForegroundColor Green
Write-Host "Quan ly:  nssm restart $Service | nssm stop $Service | services.msc"
Write-Host "Log:      $LogDir\service_stderr.log (waitress + loi), $LogDir\acs_report.log (ung dung)"
