Attribute VB_Name = "modAuditNavigation"
Option Explicit

Public Sub AuditShowPrecedents(control As Office.IRibbonControl)
    AuditShowRelations True
End Sub

Public Sub AuditShowDependents(control As Office.IRibbonControl)
    AuditShowRelations False
End Sub

Public Sub AuditNavigateBack(control As Office.IRibbonControl)
    Dim location As clsAuditLocation
    Dim workbook As Workbook
    Dim targetSheet As Worksheet
    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo Failed
    AuditInitialize
    If gAuditNavigationHistory.Count = 0 Then
        MsgBox "Não há posições anteriores no histórico.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If

    Set location = gAuditNavigationHistory(gAuditNavigationHistory.Count)
    Set workbook = AuditFindOpenWorkbook(location.WorkbookName)
    If workbook Is Nothing Then
        Err.Raise vbObjectError + 410, "AuditNavigateBack", "A pasta de trabalho de origem não está aberta."
    End If
    Set targetSheet = AuditFindSheetByCodeName(workbook, location.SheetCodeName)
    If targetSheet Is Nothing Then
        Err.Raise vbObjectError + 411, "AuditNavigateBack", "A aba de origem não foi encontrada."
    End If
    Application.Goto targetSheet.Range(location.CellAddress), True
    gAuditNavigationHistory.Remove gAuditNavigationHistory.Count
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    AuditShowError "Navegação de retorno", failureNumber, failureDescription
End Sub

Public Sub AuditHotkeyPrecedents()
    AuditShowRelations True
End Sub

Public Sub AuditHotkeyDependents()
    AuditShowRelations False
End Sub

Public Sub AuditHotkeyBack()
    AuditNavigateBack Nothing
End Sub

Public Sub AuditRememberCurrentLocation()
    Dim location As clsAuditLocation

    If ActiveWorkbook Is Nothing Or ActiveSheet Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then Exit Sub
    AuditInitialize
    Set location = New clsAuditLocation
    location.WorkbookName = ActiveWorkbook.FullName
    location.SheetCodeName = ActiveSheet.CodeName
    location.CellAddress = Selection.Cells(1, 1).Address(False, False)

    If gAuditNavigationHistory.Count = 50 Then gAuditNavigationHistory.Remove 1
    gAuditNavigationHistory.Add location
End Sub

Public Sub AuditNavigateToListItem(ByVal listIndex As Long, ByVal targets As Collection)
    Dim target As Range
    If listIndex < 0 Or listIndex >= targets.Count Then Exit Sub

    On Error GoTo Failed
    Set target = targets(listIndex + 1)
    AuditRememberCurrentLocation
    Application.Goto target, True
    Exit Sub

Failed:
    AuditShowError "Navegação para referência", Err.Number, Err.Description
End Sub

Private Sub AuditShowRelations(ByVal showPrecedents As Boolean)
    Dim currentCell As Range
    Dim targets As Collection
    Dim caption As String

    On Error GoTo Failed
    AuditInitialize
    If ActiveWorkbook Is Nothing Or ActiveSheet Is Nothing Then
        MsgBox "Abra uma pasta de trabalho e selecione uma única célula para navegar.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If
    If TypeName(Selection) <> "Range" Then
        MsgBox "Selecione uma única célula para navegar.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If
    Set currentCell = Application.ActiveCell
    If currentCell Is Nothing Or Selection.Cells.CountLarge <> 1 Then
        MsgBox "Selecione uma única célula para navegar.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If

    If showPrecedents Then
        If Not currentCell.HasFormula Then
            MsgBox "A célula ativa não contém uma fórmula.", vbInformation, "WM Formula Audit"
            Exit Sub
        End If
        If Not AuditFormulaIsSupported(CStr(currentCell.Formula)) Or currentCell.HasArray Then
            MsgBox "A fórmula contém recursos não analisados pelo suplemento.", vbInformation, "WM Formula Audit"
            Exit Sub
        End If
        Set targets = AuditGetPrecedents(currentCell)
        caption = "Precedentes diretos de " & currentCell.Worksheet.Name & "!" & currentCell.Address(False, False)
    Else
        Set targets = AuditFindDependents(currentCell)
        caption = "Dependentes diretos de " & currentCell.Worksheet.Name & "!" & currentCell.Address(False, False)
    End If

    If targets.Count = 0 Then
        MsgBox "Nenhuma referência direta foi encontrada.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If
    Load frmAuditNavigator
    frmAuditNavigator.LoadTargets targets, caption
    frmAuditNavigator.Show vbModeless
    Exit Sub

Failed:
    AuditShowError "Navegação de precedentes/dependentes", Err.Number, Err.Description
End Sub

Public Function AuditVerifyNavigatorForm(ByVal sourceCell As Range) As Long
    Dim targets As Collection
    Set targets = AuditGetPrecedents(sourceCell)
    Load frmAuditNavigator
    frmAuditNavigator.LoadTargets targets, "Teste de navegação"
    AuditVerifyNavigatorForm = targets.Count
    Unload frmAuditNavigator
End Function

Private Function AuditFindDependents(ByVal sourceCell As Range) As Collection
    Dim targets As Collection
    Dim workbook As Workbook
    Dim sheet As Worksheet
    Dim usedRange As Range
    Dim formulaCells As Range
    Dim cell As Range
    Dim references As Collection
    Dim referenceRange As Range
    Dim found As Boolean
    Dim progress As Long
    Dim priorStatusBar As Variant
    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo Failed
    priorStatusBar = Application.StatusBar
    Set targets = New Collection
    Set workbook = sourceCell.Worksheet.Parent
    For Each sheet In workbook.Worksheets
        If Not AuditIsReportSheet(sheet) Then
            Set usedRange = sheet.UsedRange
            Set formulaCells = Nothing
            On Error Resume Next
            Set formulaCells = usedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo 0

            If Not formulaCells Is Nothing Then
                For Each cell In formulaCells.Cells
                    If Not (cell.Worksheet.CodeName = sourceCell.Worksheet.CodeName And _
                            cell.Address = sourceCell.Address) And _
                       AuditFormulaIsSupported(CStr(cell.Formula)) And Not cell.HasArray Then
                        Set references = AuditGetPrecedents(cell)
                        found = False
                        For Each referenceRange In references
                            If referenceRange.Worksheet.CodeName = sourceCell.Worksheet.CodeName Then
                                If Not Application.Intersect(referenceRange, sourceCell) Is Nothing Then
                                    found = True
                                    Exit For
                                End If
                            End If
                        Next referenceRange
                        If found Then targets.Add cell
                    End If

                    progress = progress + 1
                    If progress Mod 5000 = 0 Then
                        Application.StatusBar = "Auditoria: procurando dependentes (" & Format$(progress, "#,##0") & " fórmulas)..."
                        DoEvents
                    End If
                Next cell
            End If
        End If
    Next sheet
    Application.StatusBar = priorStatusBar
    Set AuditFindDependents = targets
    Exit Function

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    On Error Resume Next
    Application.StatusBar = priorStatusBar
    On Error GoTo 0
    Err.Raise failureNumber, "AuditFindDependents", failureDescription
End Function
