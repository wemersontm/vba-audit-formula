[CmdletBinding()]
param(
    [string]$OutputPath
)

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $PSScriptRoot 'Modelo_Teste.xlsx'
}
$fullOutputPath = [System.IO.Path]::GetFullPath($OutputPath)
$outputDirectory = Split-Path -Parent $fullOutputPath
New-Item -ItemType Directory -Path $outputDirectory -Force | Out-Null

function ConvertTo-ExcelMatrix {
    param([Parameter(Mandatory = $true)]$Rows)

    $rowCount = $Rows.Count
    $columnCount = $Rows[0].Count
    $matrix = New-Object 'object[,]' $rowCount, $columnCount
    for ($row = 0; $row -lt $rowCount; $row++) {
        for ($column = 0; $column -lt $columnCount; $column++) {
            $matrix[$row, $column] = $Rows[$row][$column]
        }
    }
    return ,$matrix
}

$excel = $null
$workbook = $null
$failure = $null
try {
    try {
        $excel = New-Object -ComObject Excel.Application
    }
    catch {
        throw "O gerador do modelo requer Excel desktop para Windows. Detalhe: $($_.Exception.Message)"
    }
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $workbook = $excel.Workbooks.Add()

    while ($workbook.Worksheets.Count -lt 6) {
        [void]$workbook.Worksheets.Add()
    }
    $sheetNames = @('Entradas', 'Calculos', 'Erros', 'Externo', 'Tabela', 'Grande')
    for ($index = 1; $index -le $sheetNames.Count; $index++) {
        $workbook.Worksheets.Item($index).Name = $sheetNames[$index - 1]
    }

    $inputs = $workbook.Worksheets.Item('Entradas')
    $inputRows = @(
        @('Descrição', 'Número', 'Texto', 'Data'),
        @('Receita', 150, 'entrada', [datetime]'2026-01-01'),
        @('Custo', 75, 'texto', [datetime]'2026-02-01'),
        @('Unidades', 12, '', [datetime]'2026-03-01'),
        @('Taxa', 0.1, '', [datetime]'2026-04-01'),
        @('Vazio', $null, '', $null)
    )
    $inputs.Range('A1:D6').Value2 = ConvertTo-ExcelMatrix $inputRows

    $calculations = $workbook.Worksheets.Item('Calculos')
    $calculations.Range('A1:D1').Value2 = ConvertTo-ExcelMatrix @(@('Entradas', 'Apoio', 'Observação', 'Fórmulas'))
    $calculations.Range('A2:B5').Value2 = ConvertTo-ExcelMatrix @(
        @(160, 25),
        @(170, 30),
        @(180, 35),
        @(190, 40)
    )
    $calculations.Range('D2').Formula = '=A2+B2'
    $calculations.Range('D3').Formula = '=A3+B3'
    $calculations.Range('D4').Formula = '=A4+B4+365'
    $calculations.Range('D5').Formula = '=A5+B5'
    $calculations.Range('D7').Formula = '=Entradas!B2+Entradas!B3'
    $calculations.Range('D8').Formula = '=SUM(TestRange)'
    $workbook.Names.Add('TestRange', '=Entradas!$B$2:$B$6') | Out-Null

    $errors = $workbook.Worksheets.Item('Erros')
    $errors.Range('A1:B1').Value2 = ConvertTo-ExcelMatrix @(@('Caso', 'Fórmula'))
    $errorFormulas = @(
        @('REF', '=INDIRECT("MissingAddress")'),
        @('DIV/0', '=1/0'),
        @('N/A', '=NA()'),
        @('NAME', '=UNKNOWN_FUNCTION(A1)'),
        @('VALUE', '="texto"+1'),
        @('NUM', '=SQRT(-1)'),
        @('NULL', '=SUM(A1:A2 B1:B2)')
    )
    for ($row = 0; $row -lt $errorFormulas.Count; $row++) {
        $errors.Range("A{0}" -f ($row + 2)).Value2 = [string]$errorFormulas[$row][0]
        $errors.Range("B{0}" -f ($row + 2)).Formula = $errorFormulas[$row][1]
    }

    $external = $workbook.Worksheets.Item('Externo')
    $external.Range('A1:B1').Value2 = ConvertTo-ExcelMatrix @(@('Caso', 'Fórmula externa'))
    $external.Range('A2').Value2 = 'Link controlado para teste'
    $external.Range('B2').Formula = "='[External-Test.xlsx]Sheet1'!A1"

    $tableSheet = $workbook.Worksheets.Item('Tabela')
    $tableSheet.Range('A1:B3').Value2 = ConvertTo-ExcelMatrix @(
        @('Produto', 'Receita'),
        @('A', 100),
        @('B', 200)
    )
    $table = $tableSheet.ListObjects.Add(1, $tableSheet.Range('A1:B3'), $null, 1)
    $table.Name = 'tblRevenue'
    $tableSheet.Range('D1').Value2 = 'Referência estruturada'
    $tableSheet.Range('D2').Formula = '=SUM(tblRevenue[Receita])'

    $large = $workbook.Worksheets.Item('Grande')
    $large.Range('A1:J10000').Formula = '=ROW()+COLUMN()'

    if (Test-Path -LiteralPath $fullOutputPath) {
        Remove-Item -LiteralPath $fullOutputPath -Force
    }
    $workbook.SaveAs($fullOutputPath, 51)
    $workbook.Close($false)
    $workbook = $null
    $excel.Quit()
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
    if (Test-Path -LiteralPath $fullOutputPath) {
        Remove-Item -LiteralPath $fullOutputPath -Force
    }
    throw $failure
}

Write-Host "Modelo de teste criado: $fullOutputPath"
