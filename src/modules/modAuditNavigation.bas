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
    location.SheetCodeName = AuditGetSheetKey(ActiveSheet)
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
    frmAuditNavigator.LoadTargets targets, caption, currentCell
    frmAuditNavigator.Show vbModeless
    Exit Sub

Failed:
    AuditShowError "Navegação de precedentes/dependentes", Err.Number, Err.Description
End Sub

Public Function AuditVerifyNavigatorForm(ByVal sourceCell As Range) As Long
    Dim targets As Collection
    Set targets = AuditGetPrecedents(sourceCell)
    Load frmAuditNavigator
    frmAuditNavigator.LoadTargets targets, "Teste de navegação", sourceCell
    AuditVerifyNavigatorForm = targets.Count
    Unload frmAuditNavigator
End Function

Public Function AuditFindDependents(ByVal sourceCell As Range) As Collection
    Dim targets As Collection
    Dim workbook As Workbook
    Dim sheet As Worksheet
    Dim usedRange As Range
    Dim formulaValues As Variant
    Dim formulaValue As Variant
    Dim formulaText As String
    Dim rowCount As Long
    Dim columnCount As Long
    Dim rowIndex As Long
    Dim columnIndex As Long
    Dim isSingleCell As Boolean
    Dim sameSheet As Boolean
    Dim sourceSheetName As String
    Dim matchingNames As Collection
    Dim definedName As Name
    Dim nameRange As Range
    Dim localName As String
    Dim candidate As Boolean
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
    sourceSheetName = sourceCell.Worksheet.Name

    Set matchingNames = New Collection
    For Each definedName In workbook.Names
        Set nameRange = Nothing
        On Error Resume Next
        Set nameRange = definedName.RefersToRange
        On Error GoTo 0
        If Not nameRange Is Nothing Then
            If AuditAreSameSheet(nameRange.Worksheet, sourceCell.Worksheet) Then
                If Not Application.Intersect(nameRange, sourceCell) Is Nothing Then
                    localName = CStr(definedName.Name)
                    If InStrRev(localName, "!") > 0 Then localName = Mid$(localName, InStrRev(localName, "!") + 1)
                    matchingNames.Add localName
                End If
            End If
        End If
    Next definedName

    For Each sheet In workbook.Worksheets
        If Not AuditIsReportSheet(sheet) Then
            sameSheet = AuditAreSameSheet(sheet, sourceCell.Worksheet)
            Set usedRange = sheet.UsedRange
            rowCount = usedRange.Rows.Count
            columnCount = usedRange.Columns.Count
            isSingleCell = (rowCount = 1 And columnCount = 1)
            formulaValues = usedRange.Formula

            For rowIndex = 1 To rowCount
                For columnIndex = 1 To columnCount
                    If isSingleCell Then
                        formulaValue = formulaValues
                    Else
                        formulaValue = formulaValues(rowIndex, columnIndex)
                    End If

                    If VarType(formulaValue) = vbString Then
                        formulaText = CStr(formulaValue)
                        If Left$(formulaText, 1) = "=" Then
                            candidate = AuditFormulaMightReference(formulaText, sameSheet, sourceSheetName, matchingNames)
                            If candidate Then
                                Set cell = usedRange.Cells(rowIndex, columnIndex)
                                If Not (sameSheet And cell.Address = sourceCell.Address) And _
                                   AuditFormulaIsSupported(formulaText) And Not cell.HasArray Then
                                    Set references = AuditGetPrecedents(cell)
                                    found = False
                                    For Each referenceRange In references
                                        If AuditAreSameSheet(referenceRange.Worksheet, sourceCell.Worksheet) Then
                                            If Not Application.Intersect(referenceRange, sourceCell) Is Nothing Then
                                                found = True
                                                Exit For
                                            End If
                                        End If
                                    Next referenceRange
                                    If found Then targets.Add cell
                                End If
                            End If
                        End If
                    End If

                    progress = progress + 1
                    If progress Mod 10000 = 0 Then
                        Application.StatusBar = "Auditoria: procurando dependentes (" & Format$(progress, "#,##0") & " células)..."
                        DoEvents
                    End If
                Next columnIndex
            Next rowIndex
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

Private Function AuditFormulaMightReference(ByVal formulaText As String, ByVal sameSheet As Boolean, _
                                            ByVal sourceSheetName As String, ByVal matchingNames As Collection) As Boolean
    Dim item As Variant

    For Each item In matchingNames
        If InStr(1, formulaText, CStr(item), vbTextCompare) > 0 Then
            AuditFormulaMightReference = True
            Exit Function
        End If
    Next item

    If sameSheet Then
        AuditFormulaMightReference = (formulaText Like "*[0-9]*")
    Else
        If InStr(1, formulaText, "!", vbBinaryCompare) > 0 Then
            AuditFormulaMightReference = (InStr(1, formulaText, sourceSheetName, vbTextCompare) > 0)
        End If
    End If
End Function
