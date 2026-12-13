[CmdletBinding()]
param(
    [string]$OutputPath
)

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\wm-formula-audit.xlam'
}

function Release-ComObject {
    param([Parameter(Mandatory = $false)]$ComObject)

    if ($null -ne $ComObject -and [Runtime.InteropServices.Marshal]::IsComObject($ComObject)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($ComObject)
    }
}

function Add-ZipTextEntry {
    param(
        [Parameter(Mandatory = $true)][object]$Archive,
        [Parameter(Mandatory = $true)][string]$EntryName,
        [Parameter(Mandatory = $true)][string]$Text
    )

    $existing = $Archive.GetEntry($EntryName)
    if ($null -ne $existing) {
        $existing.Delete()
    }

    $entry = $Archive.CreateEntry($EntryName, [System.IO.Compression.CompressionLevel]::Optimal)
    $stream = $entry.Open()
    try {
        $writer = New-Object System.IO.StreamWriter($stream, (New-Object System.Text.UTF8Encoding($false)))
        try {
            $writer.Write($Text)
        }
        finally {
            $writer.Dispose()
        }
    }
    finally {
        $stream.Dispose()
    }
}

$repoRoot = Split-Path -Parent $PSScriptRoot
$sourceDirectory = Join-Path $repoRoot 'src'
$ribbonPath = Join-Path $repoRoot 'ribbon\customUI14.xml'
$sourcePaths = @(Get-ChildItem -Path $sourceDirectory -Recurse -File |
    Where-Object { $_.Extension -in @('.bas', '.cls', '.frm') } |
    Sort-Object @{ Expression = { if ($_.Extension -eq '.cls') { 0 } elseif ($_.Extension -eq '.frm') { 1 } else { 2 } } }, FullName)

if ($sourcePaths.Count -eq 0) {
    throw "Nenhuma fonte VBA encontrada em '$sourceDirectory'."
}
if (-not (Test-Path -LiteralPath $ribbonPath -PathType Leaf)) {
    throw "Arquivo da Ribbon não encontrado: '$ribbonPath'."
}

[xml]$ribbonXml = [System.IO.File]::ReadAllText($ribbonPath, [System.Text.Encoding]::UTF8)
if ($ribbonXml.DocumentElement.LocalName -ne 'customUI') {
    throw "A raiz XML da Ribbon deve ser customUI."
}
$publicProcedures = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
foreach ($sourcePath in $sourcePaths) {
    $sourceText = [System.IO.File]::ReadAllText($sourcePath.FullName, [System.Text.Encoding]::UTF8)
    foreach ($match in [regex]::Matches($sourceText, '(?im)^\s*Public\s+(?:Sub|Function)\s+([A-Za-z][A-Za-z0-9_]*)')) {
        [void]$publicProcedures.Add($match.Groups[1].Value)
    }
}
foreach ($element in $ribbonXml.SelectNodes('//*[local-name()="customUI" or local-name()="tab" or local-name()="group" or local-name()="button" or local-name()="checkBox"]')) {
    foreach ($attributeName in @('onLoad', 'onAction', 'getPressed')) {
        $callbackName = $element.GetAttribute($attributeName)
        if ($callbackName -and -not $publicProcedures.Contains($callbackName)) {
            throw "Callback Ribbon sem procedimento VBA público: '$callbackName'."
        }
    }
}

$fullOutputPath = [System.IO.Path]::GetFullPath($OutputPath)
$outputDirectory = Split-Path -Parent $fullOutputPath
New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null
$buildOutputPath = Join-Path $outputDirectory ("." + [System.IO.Path]::GetFileNameWithoutExtension($fullOutputPath) + "-" +
    [Guid]::NewGuid().ToString('N') + [System.IO.Path]::GetExtension($fullOutputPath))

$excel = $null
$workbook = $null
$vbProject = $null
$components = $null
$zip = $null
$temporarySourceDirectory = $null
$buildError = $null

try {
    try {
        $excel = New-Object -ComObject Excel.Application
    }
    catch {
        throw "Não foi possível iniciar o Excel via COM. Instale o Excel desktop para Windows. Detalhe: $($_.Exception.Message)"
    }

    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Add()

    try {
        $vbProject = $workbook.VBProject
        $components = $vbProject.VBComponents
    }
    catch {
        throw "O Excel bloqueou o acesso ao projeto VBA. Habilite 'Confiar no acesso ao modelo de objeto do projeto VBA' ou solicite liberação à TI. Detalhe: $($_.Exception.Message)"
    }

    try {
        $vbaEncoding = [System.Text.Encoding]::GetEncoding(1252)
    }
    catch {
        throw "Não foi possível carregar a página de código Windows-1252 para importar fontes VBA. Detalhe: $($_.Exception.Message)"
    }
    $temporarySourceDirectory = Join-Path $env:TEMP ("wm-formula-audit-build-" + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $temporarySourceDirectory -Force | Out-Null
    $initialComponentCount = $components.Count

    foreach ($sourcePath in $sourcePaths) {
        $temporarySourcePath = Join-Path $temporarySourceDirectory $sourcePath.Name
        $sourceText = [System.IO.File]::ReadAllText($sourcePath.FullName, [System.Text.Encoding]::UTF8)
        [System.IO.File]::WriteAllText($temporarySourcePath, $sourceText, $vbaEncoding)
        if ($sourcePath.Extension -eq '.frm') {
            $codeStart = $sourceText.IndexOf("Option Explicit", [StringComparison]::OrdinalIgnoreCase)
            if ($codeStart -lt 0) {
                throw "A fonte do formulário não contém Option Explicit: '$($sourcePath.FullName)'."
            }
            $formComponent = $components.Add(3)
            $formComponent.Name = [System.IO.Path]::GetFileNameWithoutExtension($sourcePath.Name)
            $formComponent.CodeModule.AddFromString($sourceText.Substring($codeStart))
            Release-ComObject $formComponent
        }
        else {
            [void]$components.Import($temporarySourcePath)
        }
    }
    if (($components.Count - $initialComponentCount) -ne $sourcePaths.Count) {
        throw "O Excel não importou todas as fontes VBA: esperadas $($sourcePaths.Count), importadas $($components.Count - $initialComponentCount)."
    }

    $excel.Run("'" + $workbook.Name + "'!AuditValidateBuild")
    $workbook.IsAddin = $true
    $workbook.SaveAs($buildOutputPath, 55)
    $workbook.Close($false)
    Release-ComObject $workbook
    $workbook = $null

    $excel.Quit()
    Release-ComObject $components
    $components = $null
    Release-ComObject $vbProject
    $vbProject = $null
    Release-ComObject $workbook
    Release-ComObject $excel
    $excel = $null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::Open($buildOutputPath, [System.IO.Compression.ZipArchiveMode]::Update)

    $contentTypesEntry = $zip.GetEntry('[Content_Types].xml')
    if ($null -eq $contentTypesEntry) {
        throw "Pacote Excel inválido: [Content_Types].xml ausente."
    }
    $reader = New-Object System.IO.StreamReader($contentTypesEntry.Open())
    try {
        [xml]$contentTypes = $reader.ReadToEnd()
    }
    finally {
        $reader.Dispose()
    }
    $contentTypesNs = 'http://schemas.openxmlformats.org/package/2006/content-types'
    $xmlDefault = $contentTypes.SelectSingleNode("/*[local-name()='Types']/*[local-name()='Default' and @Extension='xml']")
    if ($null -eq $xmlDefault) {
        $xmlDefault = $contentTypes.CreateElement('Default', $contentTypesNs)
        $xmlDefault.SetAttribute('Extension', 'xml')
        $xmlDefault.SetAttribute('ContentType', 'application/xml')
        [void]$contentTypes.DocumentElement.AppendChild($xmlDefault)
    }
    elseif ($xmlDefault.GetAttribute('ContentType') -ne 'application/xml') {
        $xmlDefault.SetAttribute('ContentType', 'application/xml')
    }
    foreach ($staleOverride in @($contentTypes.SelectNodes("/*[local-name()='Types']/*[local-name()='Override' and @PartName='/customUI/customUI14.xml']"))) {
        [void]$contentTypes.DocumentElement.RemoveChild($staleOverride)
    }
    Add-ZipTextEntry -Archive $zip -EntryName '[Content_Types].xml' -Text $contentTypes.OuterXml

    $rootRelsEntry = $zip.GetEntry('_rels/.rels')
    if ($null -eq $rootRelsEntry) {
        throw "Pacote Excel inválido: _rels/.rels ausente."
    }
    $reader = New-Object System.IO.StreamReader($rootRelsEntry.Open())
    try {
        [xml]$rootRels = $reader.ReadToEnd()
    }
    finally {
        $reader.Dispose()
    }
    $relsNs = 'http://schemas.openxmlformats.org/package/2006/relationships'
    $customUiRel = $rootRels.SelectSingleNode("/*[local-name()='Relationships']/*[local-name()='Relationship' and @Type='http://schemas.microsoft.com/office/2007/relationships/ui/extensibility']")
    if ($null -eq $customUiRel) {
        $ids = @($rootRels.SelectNodes("/*[local-name()='Relationships']/*[local-name()='Relationship']") | ForEach-Object {
            if ($_.Id -match '^rId(\d+)$') { [int]$Matches[1] }
        })
        $nextId = 1
        if ($ids.Count -gt 0) {
            $nextId = (($ids | Measure-Object -Maximum).Maximum + 1)
        }
        $customUiRel = $rootRels.CreateElement('Relationship', $relsNs)
        $customUiRel.SetAttribute('Id', "rId$nextId")
        $customUiRel.SetAttribute('Type', 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility')
        $customUiRel.SetAttribute('Target', '/customUI/customUI14.xml')
        [void]$rootRels.DocumentElement.AppendChild($customUiRel)
    }
    else {
        $customUiRel.SetAttribute('Target', '/customUI/customUI14.xml')
    }
    Add-ZipTextEntry -Archive $zip -EntryName '_rels/.rels' -Text $rootRels.OuterXml

    Add-ZipTextEntry -Archive $zip -EntryName 'customUI/customUI14.xml' -Text $ribbonXml.OuterXml

    $corePropsEntry = $zip.GetEntry('docProps/core.xml')
    if ($null -ne $corePropsEntry) {
        $reader = New-Object System.IO.StreamReader($corePropsEntry.Open())
        try {
            [xml]$coreProps = $reader.ReadToEnd()
        }
        finally {
            $reader.Dispose()
        }
        $dcNs = 'http://purl.org/dc/elements/1.1/'
        $titleNode = $coreProps.SelectSingleNode("/*[local-name()='coreProperties']/*[local-name()='title']")
        if ($null -eq $titleNode) {
            $titleNode = $coreProps.CreateElement('dc', 'title', $dcNs)
            [void]$coreProps.DocumentElement.AppendChild($titleNode)
        }
        $titleNode.InnerText = 'WM Formula Audit'

        $descNode = $coreProps.SelectSingleNode("/*[local-name()='coreProperties']/*[local-name()='description']")
        if ($null -eq $descNode) {
            $descNode = $coreProps.CreateElement('dc', 'description', $dcNs)
            [void]$coreProps.DocumentElement.AppendChild($descNode)
        }
        $descNode.InnerText = 'Ferramenta de apoio à auditoria de fórmulas no Excel desktop.'

        Add-ZipTextEntry -Archive $zip -EntryName 'docProps/core.xml' -Text $coreProps.OuterXml
    }

    $zip.Dispose()
    $zip = $null

    $fileInfo = Get-Item -LiteralPath $buildOutputPath
    if ($fileInfo.Length -lt 1024) {
        throw "O suplemento gerado parece incompleto (tamanho: $($fileInfo.Length) bytes)."
    }

    $zip = [System.IO.Compression.ZipFile]::OpenRead($buildOutputPath)
    foreach ($requiredPart in @('[Content_Types].xml', '_rels/.rels', 'customUI/customUI14.xml')) {
        if ($null -eq $zip.GetEntry($requiredPart)) {
            throw "Pacote Excel incompleto: '$requiredPart' ausente."
        }
    }
    $verifyContentTypesReader = New-Object System.IO.StreamReader($zip.GetEntry('[Content_Types].xml').Open())
    try {
        [xml]$verifyContentTypes = $verifyContentTypesReader.ReadToEnd()
    }
    finally {
        $verifyContentTypesReader.Dispose()
    }
    $verifyXmlDefault = $verifyContentTypes.SelectSingleNode("/*[local-name()='Types']/*[local-name()='Default' and @Extension='xml']")
    if ($null -eq $verifyXmlDefault -or $verifyXmlDefault.GetAttribute('ContentType') -ne 'application/xml') {
        throw "Pacote Excel inválido: [Content_Types].xml não declara Default xml como application/xml."
    }
    $verifyCustomUiOverride = $verifyContentTypes.SelectSingleNode("/*[local-name()='Types']/*[local-name()='Override' and @PartName='/customUI/customUI14.xml']")
    if ($null -ne $verifyCustomUiOverride -and $verifyCustomUiOverride.GetAttribute('ContentType') -ne 'application/xml') {
        throw "Pacote Excel inválido: ContentType incompatível para /customUI/customUI14.xml ('$($verifyCustomUiOverride.GetAttribute('ContentType'))')."
    }
    $verifyRelsReader = New-Object System.IO.StreamReader($zip.GetEntry('_rels/.rels').Open())
    try {
        [xml]$verifyRels = $verifyRelsReader.ReadToEnd()
    }
    finally {
        $verifyRelsReader.Dispose()
    }
    $verifyCustomUiRel = $verifyRels.SelectSingleNode("/*[local-name()='Relationships']/*[local-name()='Relationship' and @Type='http://schemas.microsoft.com/office/2007/relationships/ui/extensibility']")
    if ($null -eq $verifyCustomUiRel -or ($verifyCustomUiRel.GetAttribute('Target') -notin @('/customUI/customUI14.xml', 'customUI/customUI14.xml'))) {
        throw "Pacote Excel inválido: relação ui/extensibility ausente ou incorreta em _rels/.rels."
    }
    $embeddedRibbonEntry = $zip.GetEntry('customUI/customUI14.xml')
    $reader = New-Object System.IO.StreamReader($embeddedRibbonEntry.Open())
    try {
        [xml]$embeddedRibbonXml = $reader.ReadToEnd()
    }
    finally {
        $reader.Dispose()
    }
    if ($embeddedRibbonXml.DocumentElement.LocalName -ne 'customUI') {
        throw "O XML da Ribbon embutido no suplemento é inválido."
    }
    $zip.Dispose()
    $zip = $null

    Move-Item -LiteralPath $buildOutputPath -Destination $fullOutputPath -Force
}
catch {
    $buildError = $_
}
finally {
    if ($null -ne $zip) {
        $zip.Dispose()
    }
    if ($null -ne $workbook) {
        try { $workbook.Close($false) } catch { }
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { }
    }
    if (-not [string]::IsNullOrWhiteSpace($temporarySourceDirectory) -and
        (Test-Path -LiteralPath $temporarySourceDirectory -PathType Container)) {
        Remove-Item -LiteralPath $temporarySourceDirectory -Recurse -Force
    }
    Release-ComObject $components
    Release-ComObject $vbProject
    Release-ComObject $workbook
    Release-ComObject $excel
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

if ($null -ne $buildError) {
    if (Test-Path -LiteralPath $buildOutputPath) {
        Remove-Item -LiteralPath $buildOutputPath -Force
    }
    throw $buildError
}

Write-Host "Suplemento criado: $fullOutputPath"
