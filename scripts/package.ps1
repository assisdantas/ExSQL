<#
.SYNOPSIS
  Compila o ExSQL em modo Release e gera os instaladores para Windows em dist\.
  Exige o Inno Setup 6.6 ou mais novo e um Lazarus para cada arquitetura.
.EXAMPLE
  scripts\package.ps1
.EXAMPLE
  scripts\package.ps1 -Arch x64 -Lazarus64 C:\lazarus
#>
param(
  [ValidateSet('x64', 'x86')][string[]]$Arch = @('x64', 'x86'),
  [string]$Lazarus64 = 'C:\lazarus64',
  [string]$Lazarus32 = 'C:\lazarus32',
  [string]$InnoSetup
)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent

if (-not $InnoSetup) {
  $InnoSetup = Get-ChildItem "$env:ProgramFiles\Inno Setup *\ISCC.exe", "${env:ProgramFiles(x86)}\Inno Setup *\ISCC.exe",
    "$env:LOCALAPPDATA\Programs\Inno Setup *\ISCC.exe" -ErrorAction SilentlyContinue |
    Sort-Object { $_.VersionInfo.FileMajorPart } -Descending | Select-Object -First 1 -ExpandProperty FullName
}
if (-not $InnoSetup) { throw 'ISCC.exe não encontrado. Instale o Inno Setup ou informe o caminho com -InnoSetup.' }

foreach ($item in $Arch) {
  $lazarus = if ($item -eq 'x64') { $Lazarus64 } else { $Lazarus32 }
  & "$PSScriptRoot\build.ps1" -Lazarus $lazarus -Mode Release
  $exe = "$root\ExSQL.exe"

  # Os dois modos geram o mesmo nome; confere a arquitetura no cabeçalho do executável.
  $bytes = [IO.File]::ReadAllBytes($exe)
  $machine = [BitConverter]::ToUInt16($bytes, [BitConverter]::ToInt32($bytes, 0x3C) + 4)
  $expected = if ($item -eq 'x64') { 0x8664 } else { 0x14C }
  if ($machine -ne $expected) { throw "O Lazarus em $lazarus não gera executáveis $item." }

  & $InnoSetup /Qp "/DArch=$item" "/DSourceExe=$exe" "$root\installer\windows\exsql.iss"
  if ($LASTEXITCODE -ne 0) { throw "Falha ao gerar o instalador $item." }
}
Get-ChildItem "$root\dist\*-setup.exe" | ForEach-Object {
  '{0}  {1}' -f (Get-FileHash $_ -Algorithm SHA256).Hash.ToLower(), $_.Name
}
