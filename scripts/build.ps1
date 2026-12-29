<#
.SYNOPSIS
  Compila o ExSQL e, com -Test, compila e executa os testes automatizados.
  -SkipApp pula a compilação do aplicativo.
.EXAMPLE
  scripts\build.ps1 -Test
.EXAMPLE
  scripts\build.ps1 -Lazarus C:\lazarus64 -Mode Release
#>
param(
  [string]$Lazarus = $env:LAZARUS_DIR,
  [ValidateSet('Default', 'Debug', 'Release')][string]$Mode = 'Default',
  [switch]$Test,
  [switch]$SkipApp
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent

if (-not $Lazarus) {
  $Lazarus = 'C:\lazarus', 'C:\lazarus64', 'C:\lazarus32' |
    Where-Object { Test-Path "$_\lazbuild.exe" } | Select-Object -First 1
}
if (-not $Lazarus -or -not (Test-Path "$Lazarus\lazbuild.exe")) {
  throw 'lazbuild.exe não encontrado. Informe a pasta com -Lazarus ou na variável LAZARUS_DIR.'
}

function Invoke-Lazbuild([string[]]$Arguments) {
  $output = & "$Lazarus\lazbuild.exe" @Arguments 2>&1
  if ($LASTEXITCODE -ne 0) {
    $output | Select-String 'Error|Fatal' | ForEach-Object { Write-Host $_ }
    throw "Falha ao compilar $($Arguments[-1])."
  }
}

if (-not $SkipApp) {
  Invoke-Lazbuild '-B', "--bm=$Mode", "$root\project1.lpi"
  Write-Host "Compilado: modo $Mode, $Lazarus"
}

if ($Test) {
  Invoke-Lazbuild '-B', "$root\tests\exsql_tests.lpi"
  # Os testes nunca usam a pasta de dados real do usuário.
  $previous = $env:EXSQL_DATA_DIR
  $env:EXSQL_DATA_DIR = Join-Path ([IO.Path]::GetTempPath()) "exsql-tests-$PID"
  try {
    & "$root\exsql_tests.exe"
    if ($LASTEXITCODE -ne 0) { throw 'Há testes com falha.' }
  } finally {
    if (Test-Path $env:EXSQL_DATA_DIR) { Remove-Item $env:EXSQL_DATA_DIR -Recurse -Force }
    $env:EXSQL_DATA_DIR = $previous
  }
}
