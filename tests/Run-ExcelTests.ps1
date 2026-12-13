[CmdletBinding()]
param(
    [string]$AddinPath,
    [string]$ModelPath
)

$ErrorActionPreference = 'Stop'
if ([string]::IsNullOrWhiteSpace($AddinPath)) {
    $AddinPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'dist\wm-formula-audit.xlam'
}
if ([string]::IsNullOrWhiteSpace($ModelPath)) {
    $ModelPath = Join-Path $PSScriptRoot 'Modelo_Teste.xlsx'
}
$AddinPath = (Resolve-Path -LiteralPath $AddinPath).Path
$ModelPath = (Resolve-Path -LiteralPath $ModelPath).Path

function Assert-Equal {
    param([string]$Name, $Expected, $Actual)
    if ($Expected -ne $Actual) {
        throw "$Name falhou. Esperado '$Expected'; obtido '$Actual'."
    }
}

function Assert-True {
    param([string]$Name, [bool]$Actual)
    if (-not $Actual) {
        throw "$Name falhou. Esperado verdadeiro."
    }
}

function Assert-False {
    param([string]$Name, [bool]$Actual)
    if ($Actual) {
        throw "$Name falhou. Esperado falso."
    }
}

function Release-ComObject {
    param([Parameter(Mandatory = $false)]$ComObject)
    if ($null -ne $ComObject -and [Runtime.InteropServices.Marshal]::IsComObject($ComObject)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($ComObject)
    }
}

function Release-RangeCollection {
    param([Parameter(Mandatory = $false)]$Collection)
    if ($null -eq $Collection) { return }
    for ($index = 1; $index -le $Collection.Count(); $index++) {
        $range = $Collection.Item($index)
        Release-ComObject $range
    }
    Release-ComObject $Collection
}

$excel = $null
$addin = $null
$workbook = $null
$worksheet = $null
$cell = $null
$references = $null
$issues = $null
$issue = $null
$failure = $null
$passed = 0
try {
    try {
        $excel = New-Object -ComObject Excel.Application
    }
    catch {
        throw "Os testes funcionais requerem Excel desktop para Windows. Detalhe: $($_.Exception.Message)"
    }
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $addin = $excel.Workbooks.Open($AddinPath, 0, $true)
    $workbook = $excel.Workbooks.Open($ModelPath, 0, $false)
    $macroPrefix = "'" + $addin.Name + "'!"

    $excel.Run($macroPrefix + 'AuditRegisterHotkeys')
    $passed++
    $excel.Run($macroPrefix + 'AuditReleaseHotkeys')
    $passed++

    $actual = $excel.Run($macroPrefix + 'AuditClassifyFormula', "='[External-Test.xlsx]Sheet1'!A1")
    Assert-Equal 'Classificação de link externo' 'Link externo' $actual
    $passed++

    $actual = $excel.Run($macroPrefix + 'AuditClassifyFormula', '=SUM(tblRevenue[Receita])')
    Assert-Equal 'Classificação de referência estruturada' 'Fórmula interna' $actual
    $passed++

    $actual = $excel.Run($macroPrefix + 'AuditClassifyFormula', '=Entradas!B2')
    Assert-Equal 'Classificação entre abas' 'Referência entre abas' $actual
    $passed++

    $actual = $excel.Run($macroPrefix + 'AuditFormulaIsSupported', '=SUM(A1:A5)')
    Assert-True 'Intervalo A1 suportado' ([bool]$actual)
    $passed++

    foreach ($formula in @('=LET(x,A1,x*2)', '=LAMBDA(x,x+1)(A1)', '=SUM(Tabela1[Receita])', '=SUM(A:A)', '=SUM(1:10)')) {
        $actual = $excel.Run($macroPrefix + 'AuditFormulaIsSupported', $formula)
        Assert-False "Fórmula não suportada: $formula" ([bool]$actual)
        $passed++
    }

    $actual = $excel.Run($macroPrefix + 'AuditHasNumericHardcode', '=A1')
    Assert-False 'Referência A1 não é constante numérica' ([bool]$actual)
    $passed++

    $actual = $excel.Run($macroPrefix + 'AuditHasNumericHardcode', '=A4+B4+365')
    Assert-True 'Constante 365 após operador + deve ser detectada' ([bool]$actual)
    $passed++

    $originalIgnoreHeaders = [bool]$excel.Run($macroPrefix + 'AuditReadIgnoreHeaders')
    try {
        $excel.Run($macroPrefix + 'AuditWriteIgnoreHeaders', $true)
        Assert-True 'Ignorar cabeçalhos deve persistir como verdadeiro' ([bool]$excel.Run($macroPrefix + 'AuditReadIgnoreHeaders'))
        $excel.Run($macroPrefix + 'AuditWriteIgnoreHeaders', $false)
        Assert-False 'Ignorar cabeçalhos deve persistir como falso' ([bool]$excel.Run($macroPrefix + 'AuditReadIgnoreHeaders'))
        $passed += 2
    }
    finally {
        $excel.Run($macroPrefix + 'AuditWriteIgnoreHeaders', $originalIgnoreHeaders)
    }

    $worksheet = $workbook.Worksheets.Item('Calculos')
    $cell = $worksheet.Range('D2')
    $references = $excel.Run($macroPrefix + 'AuditGetPrecedents', $cell)
    Assert-Equal 'D2 deve ter dois precedentes locais' 2 $references.Count()
    Assert-Equal 'Primeiro precedente local' 'A2' $references.Item(1).Address($false, $false)
    Assert-Equal 'Segundo precedente local' 'B2' $references.Item(2).Address($false, $false)
    $navCount = $excel.Run($macroPrefix + 'AuditVerifyNavigatorForm', $cell)
    Assert-Equal 'Formulário de navegação deve carregar precedentes de D2' 2 $navCount
    $passed += 4
    Release-RangeCollection $references
    $references = $null
    Release-ComObject $cell
    $cell = $null
    Release-ComObject $worksheet
    $worksheet = $null

    $worksheet = $workbook.Worksheets.Item('Calculos')
    $cell = $worksheet.Range('D7')
    $references = $excel.Run($macroPrefix + 'AuditGetPrecedents', $cell)
    Assert-Equal 'D7 deve ter dois precedentes entre abas' 2 $references.Count()
    Assert-Equal 'Primeiro precedente entre abas' 'Entradas' $references.Item(1).Worksheet.Name
    $passed += 2
    Release-RangeCollection $references
    $references = $null
    Release-ComObject $cell
    $cell = $null
    Release-ComObject $worksheet
    $worksheet = $null

    $worksheet = $workbook.Worksheets.Item('Calculos')
    $cell = $worksheet.Range('D8')
    $references = $excel.Run($macroPrefix + 'AuditGetPrecedents', $cell)
    Assert-Equal 'Nome definido deve resolver para uma faixa' 1 $references.Count()
    Assert-Equal 'Nome definido aponta para Entradas' 'Entradas' $references.Item(1).Worksheet.Name
    Assert-Equal 'Endereço do nome definido' 'B2:B6' $references.Item(1).Address($false, $false)
    $navCount = $excel.Run($macroPrefix + 'AuditVerifyNavigatorForm', $cell)
    Assert-Equal 'Formulário de navegação deve suportar precedente multi-célula (D8)' 1 $navCount
    $passed += 4
    Release-RangeCollection $references
    $references = $null
    Release-ComObject $cell
    $cell = $null
    Release-ComObject $worksheet
    $worksheet = $null

    $worksheet = $workbook.Worksheets.Item('Calculos')
    $cell = $worksheet.Range('D9')
    $cell.Formula = '="A1!B2"'
    $references = $excel.Run($macroPrefix + 'AuditGetPrecedents', $cell)
    Assert-Equal 'Texto literal não vira precedente' 0 $references.Count()
    $passed++
    Release-RangeCollection $references
    $references = $null
    Release-ComObject $cell
    $cell = $null
    Release-ComObject $worksheet
    $worksheet = $null

    $worksheet = $workbook.Worksheets.Item('Calculos')
    $sheetKey = [string]$excel.Run($macroPrefix + 'AuditGetSheetKey', $worksheet)
    $resolvedSheet = $excel.Run($macroPrefix + 'AuditFindSheetByCodeName', $workbook, $sheetKey)
    Assert-Equal 'Chave da aba Calculos deve resolver para Calculos em .xlsx' 'Calculos' $resolvedSheet.Name
    $passed++
    Release-ComObject $resolvedSheet
    $resolvedSheet = $null
    $cell = $worksheet.Range('A2')
    $references = $excel.Run($macroPrefix + 'AuditFindDependents', $cell)
    Assert-Equal 'Calculos!A2 deve ter 1 dependente local (D2)' 1 $references.Count()
    Assert-Equal 'Dependente local de A2 deve ser D2' 'D2' $references.Item(1).Address($false, $false)
    $passed += 2
    Release-RangeCollection $references
    $references = $null
    Release-ComObject $cell
    $cell = $null
    Release-ComObject $worksheet
    $worksheet = $null

    $worksheet = $workbook.Worksheets.Item('Entradas')
    $cell = $worksheet.Range('B2')
    $references = $excel.Run($macroPrefix + 'AuditFindDependents', $cell)
    Assert-Equal 'Entradas!B2 deve ter 2 dependentes em Calculos (D7 e D8)' 2 $references.Count()
    $passed++
    Release-RangeCollection $references
    $references = $null
    Release-ComObject $cell
    $cell = $null
    Release-ComObject $worksheet
    $worksheet = $null

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $issues = $excel.Run($macroPrefix + 'AuditCollectIssues', $workbook)
    $stopwatch.Stop()
    $issueTypes = @{}
    $outlierFound = $false
    for ($index = 1; $index -le $issues.Count(); $index++) {
        $issue = $issues.Item($index)
        $issueType = [string]$issue.IssueType
        if ($issueType -eq 'Fórmula fora do padrão' -and
            $issue.SheetName -eq 'Calculos' -and $issue.CellAddress -eq 'D4') {
            $outlierFound = $true
            Assert-True 'Sugestão D4 deve ser corrigível com segurança' ([bool]$issue.Repairable)
            Assert-Equal 'Sugestão segura deve preservar referências relativas em R1C1' '=RC[-3]+RC[-2]' $issue.RepairFormulaR1C1
            $passed += 2
        }
        $issue = $null
        if ($issueTypes.ContainsKey($issueType)) {
            $issueTypes[$issueType]++
        }
        else {
            $issueTypes[$issueType] = 1
        }
    }
    foreach ($requiredType in @('Erro #REF!', 'Erro #DIV/0!', 'Erro #N/D', 'Erro #NOME?', 'Erro #VALOR!', 'Erro #NUM!', 'Erro #NULO!', 'Fórmula fora do padrão', 'Constante numérica na fórmula')) {
        Assert-True "Varredura deve detectar $requiredType" ($issueTypes.ContainsKey($requiredType))
        $passed++
    }
    Assert-True 'A anomalia plantada em D4 deve aparecer no relatório de problemas' $outlierFound
    $passed++
    $worksheet = $workbook.Worksheets.Item('Calculos')
    Assert-Equal 'A varredura não deve alterar a fórmula plantada' '=A4+B4+365' $worksheet.Range('D4').Formula
    $passed++
    Release-ComObject $worksheet
    $worksheet = $null
    Assert-True 'Varredura deve registrar fórmulas não analisadas' ($issueTypes.ContainsKey('Fórmula não analisada'))
    $passed++
    Assert-True 'Varredura de 100 mil fórmulas deve levar menos de 30 segundos' ($stopwatch.Elapsed.TotalSeconds -lt 30)
    $passed++
}
catch {
    $failure = $_
}
finally {
    Release-ComObject $issue
    if ($null -ne $issues) {
        for ($index = 1; $index -le $issues.Count(); $index++) {
            $issue = $issues.Item($index)
            Release-ComObject $issue
        }
        Release-ComObject $issues
    }
    if ($null -ne $references) {
        Release-RangeCollection $references
    }
    Release-ComObject $cell
    Release-ComObject $worksheet
    if ($null -ne $workbook) {
        try { $workbook.Close($false) } catch { }
        Release-ComObject $workbook
    }
    if ($null -ne $addin) {
        try { $addin.Close($false) } catch { }
        Release-ComObject $addin
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch { }
        Release-ComObject $excel
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

if ($null -ne $failure) {
    throw $failure
}

Write-Host ("Testes funcionais no Excel aprovados: {0} verificações; varredura de 100 mil fórmulas em {1:N2}s." -f $passed, $stopwatch.Elapsed.TotalSeconds)
