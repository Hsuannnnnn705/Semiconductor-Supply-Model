$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
$taskPython = Join-Path $env:LOCALAPPDATA 'Programs\Python\Python313\python.exe'
if (Test-Path -LiteralPath $taskPython) {
    & $taskPython -X utf8 '程式/run_all.py' @args
} else {
    python -X utf8 '程式/run_all.py' @args
}
if ($LASTEXITCODE -ne 0) { throw '重建失敗，請查看上方錯誤。' }
