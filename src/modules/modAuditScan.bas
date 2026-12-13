Attribute VB_Name = "modAuditScan"
Option Explicit

Public Sub AuditRunScan(control As Office.IRibbonControl)
    Dim workbook As Workbook
    Dim issues As Collection
    Dim report As Worksheet
    Dim priorStatusBar As Variant
    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo Failed
    AuditInitialize
    If ActiveWorkbook Is Nothing Then
        MsgBox "Abra uma pasta de trabalho antes de executar a auditoria.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If
    Set workbook = ActiveWorkbook
    priorStatusBar = Application.StatusBar
    AuditBeginFastMode

    Set issues = AuditCollectIssues(workbook)
    Set report = AuditCreateReport(workbook, issues)
    gAuditLastReportSheet = report.Name
    SaveSetting "WMFormulaAudit", "State", "LastReport", gAuditLastReportSheet
    SaveSetting "WMFormulaAudit", "State", "LastWorkbook", workbook.FullName

    AuditEndFastMode
    Application.StatusBar = priorStatusBar
    report.Activate
    If AuditCountRepairable(issues) > 0 Then AuditApplyRepairs workbook, issues, report
    MsgBox CStr(issues.Count) & " ocorrências registradas na aba '" & report.Name & "'.", _
           vbInformation, "Auditoria concluída"
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    AuditShowError "Varredura", failureNumber, failureDescription
End Sub

Public Function AuditCollectIssues(ByVal workbook As Workbook) As Collection
    Dim issues As Collection
    Dim sheet As Worksheet
    Dim usedRange As Range
    Dim cell As Range
    Dim formulaValues As Variant
    Dim cellValues As Variant
    Dim formulaValue As Variant
    Dim cellValue As Variant
    Dim formulaText As String
    Dim rowCount As Long
    Dim columnCount As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim isSingleCell As Boolean
    Dim item As clsAuditIssue
    Dim scanned As Long
    Dim totalCells As Double
    Dim priorStatusBar As Variant
    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo Failed
    priorStatusBar = Application.StatusBar
    Set issues = New Collection
    For Each sheet In workbook.Worksheets
        If Not AuditIsReportSheet(sheet) Then
            Set usedRange = sheet.UsedRange
            totalCells = totalCells + usedRange.Cells.CountLarge
        End If
    Next sheet

    For Each sheet In workbook.Worksheets
        If Not AuditIsReportSheet(sheet) Then
            Set usedRange = sheet.UsedRange
            rowCount = usedRange.Rows.Count
            columnCount = usedRange.Columns.Count
            isSingleCell = (rowCount = 1 And columnCount = 1)
            formulaValues = usedRange.Formula
            cellValues = usedRange.Value2

            For rowIndex = 1 To rowCount
                For columnIndex = 1 To columnCount
                    Set cell = usedRange.Cells(rowIndex, columnIndex)
                    If isSingleCell Then
                        formulaValue = formulaValues
                        cellValue = cellValues
                    Else
                        formulaValue = formulaValues(rowIndex, columnIndex)
                        cellValue = cellValues(rowIndex, columnIndex)
                    End If
                    formulaText = vbNullString
                    If VarType(formulaValue) = vbString Then
                        If Left$(CStr(formulaValue), 1) = "=" Then formulaText = CStr(formulaValue)
                    End If

                    If Not (gAuditIgnoreHeaders And cell.Row = 1) Then
                        If IsError(cellValue) Then
                            Set item = AuditMakeIssue(cell, AuditErrorType(cell.Text), "Alta", formulaValue, cellValue, True)
                            issues.Add item
                        End If

                        If Len(formulaText) > 0 Then
                            If cell.HasArray Or Not AuditFormulaIsSupported(formulaText) Then
                                Set item = AuditMakeIssue(cell, "Fórmula não analisada", "Informativa", formulaValue, cellValue, True)
                                If cell.HasArray Then
                                    item.Reason = "Fórmulas matriciais não são analisadas nem corrigidas pelo MVP."
                                Else
                                    item.Reason = "A fórmula contém sintaxe ou recursos fora do escopo seguro do analisador."
                                End If
                                issues.Add item
                            Else
                                If AuditHasNumericHardcode(formulaText) Then
                                    Set item = AuditMakeIssue(cell, "Constante numérica na fórmula", "Média", formulaValue, cellValue, True)
                                    item.Reason = "A fórmula contém uma constante numérica fora da lista padrão de exceções."
                                    issues.Add item
                                End If
                                Set item = AuditCreateOutlierIssue(cell)
                                If Not item Is Nothing Then issues.Add item
                            End If
                        End If
                    End If

                    scanned = scanned + 1
                    If totalCells > 5000 And scanned Mod 5000 = 0 Then
                        Application.StatusBar = "Auditoria: analisadas " & Format$(scanned, "#,##0") & _
                                                " de " & Format$(totalCells, "#,##0") & " células..."
                        DoEvents
                    End If
                Next columnIndex
            Next rowIndex
        End If
    Next sheet
    Application.StatusBar = priorStatusBar
    Set AuditCollectIssues = issues
    Exit Function

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    On Error Resume Next
    Application.StatusBar = priorStatusBar
    On Error GoTo 0
    Err.Raise failureNumber, "AuditCollectIssues", failureDescription
End Function

Private Function AuditErrorType(ByVal displayedError As String) As String
    Select Case UCase$(displayedError)
        Case "#REF!"
            AuditErrorType = "Erro #REF!"
        Case "#DIV/0!"
            AuditErrorType = "Erro #DIV/0!"
        Case "#N/A", "#N/D"
            AuditErrorType = "Erro #N/D"
        Case "#NAME?", "#NOME?"
            AuditErrorType = "Erro #NOME?"
        Case "#VALUE!", "#VALOR!"
            AuditErrorType = "Erro #VALOR!"
        Case "#NUM!", "#NÚM!"
            AuditErrorType = "Erro #NUM!"
        Case "#NULL!", "#NULO!"
            AuditErrorType = "Erro #NULO!"
        Case Else
            AuditErrorType = "Erro de fórmula"
    End Select
End Function

Private Function AuditCreateOutlierIssue(ByVal formulaCell As Range) As clsAuditIssue
    Dim rowCandidate As String
    Dim columnCandidate As String
    Dim selectedCandidate As String
    Dim candidateFormula As String
    Dim item As clsAuditIssue
    Dim hasCandidate As Boolean
    Dim conflict As Boolean

    If formulaCell.Column > 1 Then
        If formulaCell.Offset(0, -1).HasFormula And formulaCell.Column < formulaCell.Worksheet.Columns.Count Then
            If formulaCell.Offset(0, 1).HasFormula Then
                If CStr(formulaCell.Offset(0, -1).FormulaR1C1) = CStr(formulaCell.Offset(0, 1).FormulaR1C1) And _
                   CStr(formulaCell.FormulaR1C1) <> CStr(formulaCell.Offset(0, -1).FormulaR1C1) Then
                    rowCandidate = CStr(formulaCell.Offset(0, -1).FormulaR1C1)
                End If
            End If
        End If
    End If

    If formulaCell.Row > 1 And formulaCell.Row < formulaCell.Worksheet.Rows.Count Then
        If formulaCell.Offset(-1, 0).HasFormula And formulaCell.Offset(1, 0).HasFormula Then
            If CStr(formulaCell.Offset(-1, 0).FormulaR1C1) = CStr(formulaCell.Offset(1, 0).FormulaR1C1) And _
               CStr(formulaCell.FormulaR1C1) <> CStr(formulaCell.Offset(-1, 0).FormulaR1C1) Then
                columnCandidate = CStr(formulaCell.Offset(-1, 0).FormulaR1C1)
            End If
        End If
    End If

    If Len(rowCandidate) > 0 Then
        selectedCandidate = rowCandidate
        hasCandidate = True
    End If
    If Len(columnCandidate) > 0 Then
        If hasCandidate And columnCandidate <> selectedCandidate Then
            conflict = True
        Else
            selectedCandidate = columnCandidate
            hasCandidate = True
        End If
    End If
    If Len(rowCandidate) = 0 And Len(columnCandidate) = 0 Then Exit Function

    Set item = AuditMakeIssue(formulaCell, "Fórmula fora do padrão", "Média")
    item.Reason = "A fórmula difere das fórmulas vizinhas nas duas direções de uma sequência contígua."
    If hasCandidate And Not conflict Then
        candidateFormula = CStr(Application.ConvertFormula(selectedCandidate, xlR1C1, xlA1, xlRelative, formulaCell))
        item.SuggestedFormula = candidateFormula
        item.RepairFormulaR1C1 = selectedCandidate
        item.Repairable = True
        item.RepairStatus = "Aguardando confirmação"
    Else
        item.Reason = item.Reason & " As vizinhanças não concordam com uma única fórmula segura para sugerir."
    End If
    Set AuditCreateOutlierIssue = item
End Function

Private Function AuditCountRepairable(ByVal issues As Collection) As Long
    Dim item As clsAuditIssue
    For Each item In issues
        If item.Repairable Then AuditCountRepairable = AuditCountRepairable + 1
    Next item
End Function

Private Function AuditCreateReport(ByVal workbook As Workbook, ByVal issues As Collection) As Worksheet
    Dim report As Worksheet
    Dim counts As Object
    Dim item As clsAuditIssue
    Dim key As Variant
    Dim rowIndex As Long
    Dim summaryRow As Long
    Dim detailHeaderRow As Long
    Dim reportName As String
    Dim baseReportName As String
    Dim suffix As Long
    Dim target As Range
    Dim sheet As Worksheet
    Dim existingReport As Worksheet
    Dim headers As Variant
    Dim headerIndex As Long

    Set counts = CreateObject("Scripting.Dictionary")
    For Each item In issues
        If counts.Exists(item.IssueType) Then
            counts(item.IssueType) = CLng(counts(item.IssueType)) + 1
        Else
            counts.Add item.IssueType, 1
        End If
    Next item

    baseReportName = "Auditoria_" & Format$(Now, "yyyymmdd_hhnn")
    reportName = baseReportName
    suffix = 1
    Do
        Set existingReport = AuditGetWorksheet(workbook, reportName)
        If existingReport Is Nothing Then Exit Do
        reportName = Left$(baseReportName, 26) & "_" & Format$(suffix, "0000")
        suffix = suffix + 1
        If suffix > 9999 Then Err.Raise vbObjectError + 420, "AuditCreateReport", "Não foi possível gerar um nome exclusivo para o relatório."
    Loop
    Set report = workbook.Worksheets.Add(After:=workbook.Worksheets(workbook.Worksheets.Count))
    report.Name = reportName
    report.Cells(1, 1).Value = "Auditoria de fórmulas"
    report.Cells(2, 1).Value = "Gerado em"
    report.Cells(2, 2).Value = Now
    report.Cells(2, 2).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    report.Cells(4, 1).Value = "Resumo por tipo"
    report.Cells(5, 1).Value = "Tipo de problema"
    report.Cells(5, 2).Value = "Contagem"

    summaryRow = 6
    For Each key In counts.Keys
        report.Cells(summaryRow, 1).Value = CStr(key)
        report.Cells(summaryRow, 2).Value = CLng(counts(key))
        summaryRow = summaryRow + 1
    Next key
    detailHeaderRow = summaryRow + 1

    headers = Array( _
        "Aba", "Célula", "Tipo de problema", "Fórmula", "Valor", "Gravidade", _
        "Fórmula anterior", "Fórmula sugerida", "Fórmula final", "Status da correção", "Data/hora", "Motivo")
    For headerIndex = LBound(headers) To UBound(headers)
        report.Cells(detailHeaderRow, headerIndex + 1).Value = headers(headerIndex)
    Next headerIndex

    rowIndex = detailHeaderRow + 1
    For Each item In issues
        item.ReportRow = rowIndex
        report.Cells(rowIndex, 1).Value = item.SheetName
        report.Cells(rowIndex, 2).Value = item.CellAddress
        Set sheet = AuditGetWorksheet(workbook, item.SheetName)
        If Not sheet Is Nothing Then
            Set target = sheet.Range(item.CellAddress)
            report.Hyperlinks.Add Anchor:=report.Cells(rowIndex, 2), Address:="", _
                SubAddress:="'" & Replace(item.SheetName, "'", "''") & "'!" & item.CellAddress, _
                TextToDisplay:=item.CellAddress
        End If
        report.Cells(rowIndex, 3).Value = item.IssueType
        AuditWriteFormulaLiteral report.Cells(rowIndex, 4), item.FormulaText
        AuditWriteFormulaLiteral report.Cells(rowIndex, 5), item.CellValue
        report.Cells(rowIndex, 6).Value = item.Severity
        AuditWriteFormulaLiteral report.Cells(rowIndex, 7), item.FormulaText
        AuditWriteFormulaLiteral report.Cells(rowIndex, 8), item.SuggestedFormula
        report.Cells(rowIndex, 10).Value = item.RepairStatus
        report.Cells(rowIndex, 12).Value = item.Reason
        rowIndex = rowIndex + 1
    Next item

    report.Rows(1).Font.Bold = True
    report.Rows(1).Font.Size = 16
    report.Rows(detailHeaderRow).Font.Bold = True
    report.Range(report.Cells(detailHeaderRow, 1), _
                 report.Cells(detailHeaderRow + issues.Count, 12)).AutoFilter
    report.Columns("A:L").EntireColumn.AutoFit
    report.Columns("D:I").ColumnWidth = 34
    report.Columns("L:L").ColumnWidth = 50
    report.Columns("D:I").WrapText = True
    report.Columns("L:L").WrapText = True
    report.Activate
    report.Range("A1").Select
    Set AuditCreateReport = report
End Function

Private Sub AuditApplyRepairs(ByVal workbook As Workbook, ByVal issues As Collection, ByVal report As Worksheet)
    Dim item As clsAuditIssue
    Dim other As clsAuditIssue
    Dim categories As Object
    Dim category As Variant
    Dim repairCount As Long
    Dim decision As VbMsgBoxResult

    Set categories = CreateObject("Scripting.Dictionary")
    For Each item In issues
        If item.Repairable Then
            If Not categories.Exists(item.IssueType) Then categories.Add item.IssueType, 0
            categories(item.IssueType) = CLng(categories(item.IssueType)) + 1
        End If
    Next item
    If categories.Count = 0 Then Exit Sub

    report.Activate
    Set gAuditFormulaBackups = New Collection
    For Each category In categories.Keys
        decision = MsgBox("A aba '" & report.Name & "' mostra célula, fórmula atual, sugestão e motivo." & vbCrLf & _
                          "Categoria: " & CStr(category) & " (" & CStr(categories(category)) & " correções seguras)." & vbCrLf & _
                          "Sim: confirmar todas desta categoria; Não: revisar individualmente; Cancelar: ignorar esta categoria.", _
                          vbYesNoCancel + vbQuestion, "Revisar correções")
        If decision = vbYes Then
            For Each item In issues
                If item.Repairable And item.IssueType = CStr(category) Then
                    AuditApplyOneRepair workbook, report, item
                End If
            Next item
        ElseIf decision = vbNo Then
            For Each item In issues
                If item.Repairable And item.IssueType = CStr(category) Then
                    decision = MsgBox("Célula: " & item.SheetName & "!" & item.CellAddress & vbCrLf & _
                                      "Fórmula atual: " & item.FormulaText & vbCrLf & _
                                      "Fórmula sugerida: " & item.SuggestedFormula & vbCrLf & _
                                      "Motivo: " & item.Reason & vbCrLf & vbCrLf & _
                                      "Sim: corrigir; Não: rejeitar; Cancelar: parar nesta categoria.", _
                                      vbYesNoCancel + vbQuestion, "Confirmar correção")
                    If decision = vbYes Then
                        AuditApplyOneRepair workbook, report, item
                    ElseIf decision = vbNo Then
                        item.RepairStatus = "Rejeitado pelo usuário"
                        AuditWriteRepairResult report, item, vbNullString, item.RepairStatus
                    Else
                        Exit For
                    End If
                End If
            Next item
        Else
            For Each item In issues
                If item.Repairable And item.IssueType = CStr(category) Then
                    item.RepairStatus = "Categoria ignorada pelo usuário"
                    AuditWriteRepairResult report, item, vbNullString, item.RepairStatus
                End If
            Next item
        End If
    Next category

    repairCount = gAuditFormulaBackups.Count
    If repairCount > 0 Then
        MsgBox CStr(repairCount) & " fórmulas corrigidas. Use 'Desfazer reparos' para reverter esta operação.", _
               vbInformation, "WM Formula Audit"
    End If
End Sub

Private Sub AuditApplyOneRepair(ByVal workbook As Workbook, ByVal report As Worksheet, ByVal item As clsAuditIssue)
    Dim targetSheet As Worksheet
    Dim target As Range
    Dim backup As clsFormulaBackup
    Dim failureNumber As Long
    Dim failureDescription As String

    Set targetSheet = AuditGetWorksheet(workbook, item.SheetName)
    If targetSheet Is Nothing Then
        item.RepairStatus = "Falha: aba não encontrada"
        AuditWriteRepairResult report, item, vbNullString, item.RepairStatus
        Exit Sub
    End If
    Set target = targetSheet.Range(item.CellAddress)
    If CStr(target.Formula) <> item.FormulaText Then
        item.RepairStatus = "Ignorado: fórmula mudou após análise"
        AuditWriteRepairResult report, item, vbNullString, item.RepairStatus
        Exit Sub
    End If

    Set backup = New clsFormulaBackup
    backup.WorkbookName = workbook.FullName
    backup.SheetCodeName = AuditGetSheetKey(targetSheet)
    backup.CellAddress = item.CellAddress
    backup.OriginalFormula = CStr(target.FormulaR1C1)
    backup.SuggestedFormula = item.RepairFormulaR1C1
    backup.IssueType = item.IssueType
    backup.OperationDate = Now
    backup.ReportSheetName = report.Name
    backup.ReportRow = item.ReportRow

    On Error Resume Next
    target.FormulaR1C1 = item.RepairFormulaR1C1
    failureNumber = Err.Number
    failureDescription = Err.Description
    Err.Clear
    On Error GoTo 0
    If failureNumber <> 0 Then
        item.RepairStatus = "Falha " & CStr(failureNumber) & ": " & failureDescription
        AuditWriteRepairResult report, item, vbNullString, item.RepairStatus
        Exit Sub
    End If

    gAuditFormulaBackups.Add backup
    item.RepairStatus = "Corrigido"
    item.OperationDate = backup.OperationDate
    AuditWriteRepairResult report, item, CStr(target.Formula), item.RepairStatus
End Sub

Private Sub AuditWriteRepairResult(ByVal report As Worksheet, ByVal item As clsAuditIssue, _
                                   ByVal finalFormula As String, ByVal statusText As String)
    AuditWriteFormulaLiteral report.Cells(item.ReportRow, 9), finalFormula
    report.Cells(item.ReportRow, 10).Value = statusText
    If item.OperationDate <> 0 Then
        report.Cells(item.ReportRow, 11).Value = item.OperationDate
        report.Cells(item.ReportRow, 11).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    End If
End Sub

Private Sub AuditWriteFormulaLiteral(ByVal targetCell As Range, ByVal formulaText As String)
    Dim firstChar As String
    firstChar = Left$(formulaText, 1)
    If firstChar = "=" Or firstChar = "'" Or firstChar = "#" Then
        targetCell.Value = "'" & formulaText
    Else
        targetCell.Value = formulaText
    End If
End Sub

Public Sub AuditUndoLastRepairs(control As Office.IRibbonControl)
    Dim index As Long
    Dim backup As clsFormulaBackup
    Dim workbook As Workbook
    Dim targetSheet As Worksheet
    Dim report As Worksheet
    Dim target As Range
    Dim undone As Long
    Dim skipped As Long
    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo Failed
    AuditInitialize
    If gAuditFormulaBackups.Count = 0 Then
        MsgBox "Não há correções desta sessão para desfazer.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If
    If MsgBox("Restaurar as fórmulas originais da última operação de correção?", _
              vbYesNo + vbQuestion, "Desfazer reparos") <> vbYes Then Exit Sub

    AuditBeginFastMode
    For index = gAuditFormulaBackups.Count To 1 Step -1
        Set backup = gAuditFormulaBackups(index)
        Set workbook = AuditFindOpenWorkbook(backup.WorkbookName)
        If workbook Is Nothing Then
            skipped = skipped + 1
        Else
            Set targetSheet = AuditFindSheetByCodeName(workbook, backup.SheetCodeName)
            If targetSheet Is Nothing Then
                skipped = skipped + 1
            Else
                Set target = targetSheet.Range(backup.CellAddress)
                If CStr(target.FormulaR1C1) = backup.SuggestedFormula Then
                    target.FormulaR1C1 = backup.OriginalFormula
                    undone = undone + 1
                    Set report = AuditGetWorksheet(workbook, backup.ReportSheetName)
                    If Not report Is Nothing Then
                        AuditWriteFormulaLiteral report.Cells(backup.ReportRow, 9), CStr(target.Formula)
                        report.Cells(backup.ReportRow, 10).Value = "Desfeito"
                    End If
                Else
                    skipped = skipped + 1
                    Set report = AuditGetWorksheet(workbook, backup.ReportSheetName)
                    If Not report Is Nothing Then report.Cells(backup.ReportRow, 10).Value = "Não desfeito: fórmula alterada após correção"
                End If
            End If
        End If
        gAuditFormulaBackups.Remove index
    Next index
    AuditEndFastMode
    MsgBox CStr(undone) & " fórmulas restauradas; " & CStr(skipped) & " ignoradas para evitar sobrescrever alterações posteriores.", _
           vbInformation, "Desfazer reparos"
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    AuditShowError "Desfazer reparos", failureNumber, failureDescription
End Sub
