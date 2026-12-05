param(
    [string]$Target = (Join-Path $env:LOCALAPPDATA 'AI-Usage-Widget'),
    [switch]$NoStartup,
    [switch]$NoLaunch
)
# Native probes write to stderr on purpose; failures are checked explicitly.
$ErrorActionPreference = 'Continue'
$Here = Split-Path -Parent $MyInvocation.MyCommand.Path
$Files = @('quota_widget.pyw', 'widget_app.py', 'widget_support.py',
           'tray-green.ico', 'tray-amber.ico', 'tray-red.ico', 'tray-gray.ico', '사용 안내.txt')

function Find-Python {
    $candidates = @()
    $py = Get-Command py.exe -ErrorAction SilentlyContinue
    if ($py) {
        $exe = & $py.Source -3 -c "import sys; print(sys.executable)" 2>$null
        if ($LASTEXITCODE -eq 0 -and $exe) { $candidates += $exe.Trim() }
    }
    $cmd = Get-Command python.exe -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.Source -notlike '*WindowsApps*') { $candidates += $cmd.Source }
    $candidates += Get-ChildItem (Join-Path $env:LOCALAPPDATA 'Programs\Python') -Filter python.exe -Recurse -Depth 1 -ErrorAction SilentlyContinue |
        Sort-Object FullName -Descending | ForEach-Object FullName
    $candidates = $candidates | Where-Object { $_ -and (Test-Path $_) } | Select-Object -Unique
    foreach ($c in $candidates) {
        & $c -c "import tkinter, win32gui, win32api, win32con, win32process" 2>$null
        if ($LASTEXITCODE -eq 0) { return $c }
    }
    foreach ($c in $candidates) {
        & $c -c "import tkinter" 2>$null
        if ($LASTEXITCODE -eq 0) { return $c }
    }
    return $null
}

Write-Host '[1/5] 파이썬 확인'
$python = Find-Python
if (-not $python) {
    Write-Host '파이썬(3.10 이상)을 찾지 못했습니다. python.org에서 설치한 뒤 다시 실행해 주세요.' -ForegroundColor Red
    Write-Host '설치 화면에서 "Add python.exe to PATH"와 "tcl/tk" 항목을 선택해 주세요.'
    exit 1
}
$pythonw = Join-Path (Split-Path $python) 'pythonw.exe'
if (-not (Test-Path $pythonw)) { throw "pythonw.exe가 없습니다: $pythonw" }
Write-Host "  $python"

Write-Host '[2/5] pywin32 확인'
& $python -c "import win32gui, win32api, win32con, win32process" 2>$null
if ($LASTEXITCODE -ne 0) {
    $answer = Read-Host '  pywin32가 없습니다. 지금 설치할까요? (Y/N)'
    if ($answer -notmatch '^[Yy]') { Write-Host '설치를 중단했습니다.'; exit 1 }
    & $python -m pip install --user pywin32
    & $python -c "import win32gui, win32api, win32con, win32process"
    if ($LASTEXITCODE -ne 0) { throw 'pywin32 설치 후에도 불러오지 못했습니다.' }
}

Write-Host '[3/5] OpenCodex 확인'
$ocx = Get-Command ocx.cmd -ErrorAction SilentlyContinue
if (-not $ocx) {
    Write-Host '  ocx 명령을 찾지 못했습니다. 위젯은 설치하지만 OpenCodex를 설치해야 사용량이 표시됩니다.' -ForegroundColor Yellow
} else {
    $null = & $ocx.Source provider quota --json 2>$null
    if ($LASTEXITCODE -eq 0) { Write-Host '  사용량 조회 정상' }
    else { Write-Host '  사용량 조회 실패. OpenCodex 실행과 계정 연결을 확인해 주세요. 위젯 설치는 계속합니다.' -ForegroundColor Yellow }
}

Write-Host "[4/5] 파일 복사: $Target"
Get-CimInstance Win32_Process -Filter "Name = 'pythonw.exe'" |
    Where-Object { $_.CommandLine -like "*$Target*" } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -ErrorAction SilentlyContinue }
New-Item -ItemType Directory -Force -Path $Target -ErrorAction Stop | Out-Null
foreach ($f in $Files) { Copy-Item -LiteralPath (Join-Path $Here $f) -Destination $Target -Force -ErrorAction Stop }
& $python -c "import sys; sys.path.insert(0, r'$Target'); import widget_app"
if ($LASTEXITCODE -ne 0) { throw '복사한 위젯을 불러오지 못했습니다.' }

$widget = Join-Path $Target 'quota_widget.pyw'
if (-not $NoStartup) {
    Write-Host '[5/5] 로그인 시 자동 실행 등록'
    $link = Join-Path ([Environment]::GetFolderPath('Startup')) 'AI 사용량 위젯.lnk'
    $sc = (New-Object -ComObject WScript.Shell).CreateShortcut($link)
    $sc.TargetPath = $pythonw
    $sc.Arguments = '"' + $widget + '"'
    $sc.WorkingDirectory = $Target
    $sc.IconLocation = (Join-Path $Target 'tray-green.ico')
    $sc.Save()
    if (-not (Test-Path -LiteralPath $link)) { throw "자동 실행 바로가기를 만들지 못했습니다." }
} else { Write-Host '[5/5] 자동 실행 등록 생략' }

if (-not $NoLaunch) {
    Start-Process -FilePath $pythonw -ArgumentList ('"' + $widget + '"') -WorkingDirectory $Target
    Write-Host '설치 완료. 작업 표시줄 오른쪽 아래 트레이의 동그란 아이콘을 누르면 사용량이 보입니다.' -ForegroundColor Green
} else { Write-Host '설치 확인 완료(실행 생략).' -ForegroundColor Green }
