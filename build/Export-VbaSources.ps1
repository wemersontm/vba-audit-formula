[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$WorkbookPath,
    [string]$DestinationPath
)

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($DestinationPath)) {
    $DestinationPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'src'
}
$fullWorkbookPath = (Resolve-Path -LiteralPath $WorkbookPath).Path
$destination = [System.IO.Path]::GetFullPath($DestinationPath)
New-Item -ItemType Directory -Path $destination -Force | Out-Null

$excel = $null
$workbook = $null
$components = $null
$failure = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Open($fullWorkbookPath, 0, $true)

    try {
        $components = $workbook.VBProject.VBComponents
    }
    catch {
        throw "O Excel bloqueou a leitura do projeto VBA. Habilite o acesso confiável ao modelo de objeto ou solicite liberação à TI. Detalhe: $($_.Exception.Message)"
    }

    foreach ($component in $components) {
        $extension = switch ([int]$component.Type) {
            1 { '.bas' }
            2 { '.cls' }
            3 { '.frm' }
            100 { '.cls' }
            default { $null }
        }
        if ($null -ne $extension) {
            $safeName = [IO.Path]::GetFileNameWithoutExtension($component.Name)
            $component.Export((Join-Path $destination ($safeName + $extension)))
        }
    }
}
catch {
    $failure = $_
}
finally {
    if ($null -ne $workbook) {
        try { $workbook.Close($false) } catch { }
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { }
    }
    if ($null -ne $components -and [Runtime.InteropServices.Marshal]::IsComObject($components)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($components)
    }
    if ($null -ne $workbook -and [Runtime.InteropServices.Marshal]::IsComObject($workbook)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($workbook)
    }
    if ($null -ne $excel -and [Runtime.InteropServices.Marshal]::IsComObject($excel)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

if ($null -ne $failure) {
    throw $failure
}

Write-Host "Fontes VBA exportadas para: $destination"
