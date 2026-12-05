$ErrorActionPreference = 'Continue'
$Target = Join-Path $env:LOCALAPPDATA 'AI-Usage-Widget'
Get-CimInstance Win32_Process -Filter "Name = 'pythonw.exe'" |
    Where-Object { $_.CommandLine -like "*$Target*" } |
    ForEach-Object { Stop-Process -Id $_.ProcessId }
$link = Join-Path ([Environment]::GetFolderPath('Startup')) 'AI 사용량 위젯.lnk'
if (Test-Path -LiteralPath $link) { Remove-Item -LiteralPath $link }
if ((Test-Path -LiteralPath $Target) -and ((Split-Path $Target -Leaf) -eq 'AI-Usage-Widget')) {
    Remove-Item -LiteralPath $Target -Recurse -Force
}
Write-Host '사용량 위젯을 제거했습니다. 파이썬과 OpenCodex는 그대로 둡니다.'
