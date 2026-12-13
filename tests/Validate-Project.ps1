$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
$sourceRoot = Join-Path $repoRoot 'src'
$ribbonPath = Join-Path $repoRoot 'ribbon\customUI14.xml'
$addinPath = Join-Path $repoRoot 'dist\wm-formula-audit.xlam'

$scriptsToCheck = @(
    (Join-Path $repoRoot 'build\Build-Addin.ps1'),
    (Join-Path $repoRoot 'build\Install-Addin.ps1'),
    (Join-Path $repoRoot 'build\Export-VbaSources.ps1'),
    (Join-Path $repoRoot 'tests\New-TestWorkbook.ps1'),
    (Join-Path $repoRoot 'tests\Run-ExcelTests.ps1')
)
foreach ($scriptPath in $scriptsToCheck) {
    $tokens = $null
    $parseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($scriptPath, [ref]$tokens, [ref]$parseErrors)
    if ($parseErrors.Count -gt 0) {
        throw "Erro de sintaxe em '$scriptPath': $($parseErrors[0].Message)"
    }
}

[xml]$ribbon = [System.IO.File]::ReadAllText($ribbonPath, [System.Text.Encoding]::UTF8)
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

$knownInvalidImageMsos = @('Back', 'ReviewShowMarkup', 'ReportShow', 'DatabaseOptions')
foreach ($imageNode in $ribbon.SelectNodes('//ui:*[@imageMso]', $namespace)) {
    $imageMso = $imageNode.GetAttribute('imageMso')
    if ([string]::IsNullOrWhiteSpace($imageMso) -or ($imageMso -in $knownInvalidImageMsos)) {
        throw "Valor imageMso inválido na Ribbon: '$imageMso'."
    }
}

if (Test-Path -LiteralPath $addinPath -PathType Leaf) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($addinPath)
    try {
        foreach ($requiredPart in @('[Content_Types].xml', '_rels/.rels', 'customUI/customUI14.xml')) {
            if ($null -eq $zip.GetEntry($requiredPart)) {
                throw "Pacote .xlam incompleto: '$requiredPart' ausente."
            }
        }
        $reader = New-Object System.IO.StreamReader($zip.GetEntry('[Content_Types].xml').Open())
        try { [xml]$ct = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $xmlDefault = $ct.SelectSingleNode("/*[local-name()='Types']/*[local-name()='Default' and @Extension='xml']")
        if ($null -eq $xmlDefault -or $xmlDefault.GetAttribute('ContentType') -ne 'application/xml') {
            throw "[Content_Types].xml no .xlam não define Default xml como application/xml."
        }
        $customUiOverride = $ct.SelectSingleNode("/*[local-name()='Types']/*[local-name()='Override' and @PartName='/customUI/customUI14.xml']")
        if ($null -ne $customUiOverride -and $customUiOverride.GetAttribute('ContentType') -ne 'application/xml') {
            throw "ContentType inválido para /customUI/customUI14.xml no .xlam: '$($customUiOverride.GetAttribute('ContentType'))'."
        }

        $reader = New-Object System.IO.StreamReader($zip.GetEntry('_rels/.rels').Open())
        try { [xml]$rels = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $rel = $rels.SelectSingleNode("/*[local-name()='Relationships']/*[local-name()='Relationship' and @Type='http://schemas.microsoft.com/office/2007/relationships/ui/extensibility']")
        if ($null -eq $rel -or ($rel.GetAttribute('Target') -notin @('/customUI/customUI14.xml', 'customUI/customUI14.xml'))) {
            throw "Relação ui/extensibility ausente ou incorreta em _rels/.rels do .xlam."
        }

        $reader = New-Object System.IO.StreamReader($zip.GetEntry('customUI/customUI14.xml').Open())
        try { [xml]$embeddedRibbon = $reader.ReadToEnd() } finally { $reader.Dispose() }
        if ($embeddedRibbon.OuterXml -ne $ribbon.OuterXml) {
            throw "O XML da Ribbon embutido em '$addinPath' difere de '$ribbonPath'. Recompile com Build-Addin.ps1."
        }
    }
    finally {
        $zip.Dispose()
    }
}

Write-Host "Validação estática aprovada: $($sources.Count) fontes VBA, XML válido, callbacks resolvidos e estrutura OpenXML verificada."
