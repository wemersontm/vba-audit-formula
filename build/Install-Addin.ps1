[CmdletBinding()]
param(
    [string]$AddinPath
)

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($AddinPath)) {
    $AddinPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\wm-formula-audit.xlam'
}
$source = (Resolve-Path -LiteralPath $AddinPath).Path
$addinDirectory = Join-Path $env:APPDATA 'Microsoft\AddIns'
New-Item -ItemType Directory -Path $addinDirectory -Force | Out-Null
$destination = Join-Path $addinDirectory 'wm-formula-audit.xlam'
Copy-Item -LiteralPath $source -Destination $destination -Force
Unblock-File -LiteralPath $destination -ErrorAction SilentlyContinue

Write-Host "Suplemento copiado e desbloqueado em: $destination"
Write-Host 'Não foi ativado automaticamente. Ative-o em Arquivo > Opções > Suplementos > Gerenciar Suplementos do Excel > Ir.'
