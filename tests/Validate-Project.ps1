$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
$sourceRoot = Join-Path $repoRoot 'src'
$buildScript = Join-Path $repoRoot 'build\Build-Addin.ps1'
$ribbonPath = Join-Path $repoRoot 'ribbon\customUI14.xml'

$tokens = $null
$parseErrors = $null
[void][System.Management.Automation.Language.Parser]::ParseFile($buildScript, [ref]$tokens, [ref]$parseErrors)
if ($parseErrors.Count -gt 0) {
    throw "Erro de sintaxe em Build-Addin.ps1: $($parseErrors[0].Message)"
}

[xml]$ribbon = Get-Content -LiteralPath $ribbonPath -Raw
$sources = @(Get-ChildItem -LiteralPath $sourceRoot -Recurse -File |
    Where-Object { $_.Extension -in @('.bas', '.cls', '.frm') })
if ($sources.Count -eq 0) {
    throw 'Nenhuma fonte VBA foi encontrada.'
}

$publicNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($source in $sources) {
    $text = [System.IO.File]::ReadAllText($source.FullName, [System.Text.Encoding]::UTF8)
    if ($text -notmatch '(?im)^\s*Option Explicit\s*$') {
        throw "Option Explicit ausente em $($source.FullName)"
    }
    foreach ($match in [regex]::Matches($text, '(?im)^\s*Public\s+(?:Sub|Function)\s+([A-Za-z][A-Za-z0-9_]*)')) {
        [void]$publicNames.Add($match.Groups[1].Value)
    }
}

$callbackAttributes = @('onLoad', 'onAction', 'getPressed')
$namespace = New-Object System.Xml.XmlNamespaceManager($ribbon.NameTable)
$namespace.AddNamespace('ui', 'http://schemas.microsoft.com/office/2009/07/customui')
$elements = $ribbon.SelectNodes('//ui:*[@onLoad or @onAction or @getPressed]', $namespace)
foreach ($element in $elements) {
    foreach ($attributeName in $callbackAttributes) {
        $attribute = $element.GetAttributeNode($attributeName)
        if ($null -ne $attribute -and -not $publicNames.Contains($attribute.Value)) {
            throw "Callback Ribbon sem procedimento VBA público: $($attribute.Value)"
        }
    }
}

$ids = @($ribbon.SelectNodes('//ui:*[@id]', $namespace) | ForEach-Object { $_.GetAttribute('id') })
$uniqueIds = @($ids | Select-Object -Unique)
if ($uniqueIds.Count -ne $ids.Count) {
    throw 'Há IDs duplicados na Ribbon.'
}

Write-Host "Validação estática aprovada: $($sources.Count) fontes VBA, XML válido e callbacks resolvidos."
