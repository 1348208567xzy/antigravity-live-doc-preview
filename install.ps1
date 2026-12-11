param(
  [ValidateSet('auto', 'prism', 'standalone')]
  [string]$Mode = 'auto',
  [switch]$Uninstall
)

$ErrorActionPreference = 'Stop'
$Root = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $Root

$argsList = @('scripts/install.mjs')
if ($Mode -ne 'auto') { $argsList += "--mode=$Mode" }
if ($Uninstall) { $argsList += '--uninstall' }

node @argsList
