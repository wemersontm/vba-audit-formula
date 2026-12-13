Attribute VB_Name = "modAuditColor"
Option Explicit

Public Sub AuditColorSelection(control As Office.IRibbonControl)
    Dim sourceRange As Range
    Dim scope As VbMsgBoxResult
    Dim changedCount As Long
    Dim cell As Range
    Dim targetRange As Range
    Dim message As String
    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo Failed
    If ActiveWorkbook Is Nothing Or ActiveSheet Is Nothing Then
        MsgBox "Abra uma pasta de trabalho e selecione uma faixa de células para classificar.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If
    If TypeName(Selection) <> "Range" Then
        MsgBox "Selecione uma faixa de células para classificar.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If

    scope = MsgBox("Sim: colorir a seleção atual." & vbCrLf & _
                   "Não: colorir a área usada da aba ativa." & vbCrLf & _
                   "Cancelar: não fazer alterações.", _
                   vbYesNoCancel + vbQuestion, "Confirmar classificação")
    If scope = vbCancel Then Exit Sub

    If scope = vbYes Then
        Set sourceRange = Selection
    Else
        Set sourceRange = ActiveSheet.UsedRange
    End If
    If sourceRange Is Nothing Then Exit Sub

    message = "Apenas a cor da fonte será alterada. Esta ação não pode ser desfeita pelo Ctrl+Z." & vbCrLf & _
              "Deseja continuar para " & Format$(sourceRange.Cells.CountLarge, "#,##0") & " células?"
    If MsgBox(message, vbYesNo + vbExclamation, "Confirmar recolorização") <> vbYes Then Exit Sub

    AuditInitialize
    AuditBeginFastMode
    For Each cell In sourceRange.Cells
        If Not (gAuditIgnoreHeaders And cell.Row = 1) Then
            If AuditTryGetColor(cell, changedCount) Then
                If changedCount Mod 5000 = 0 Then
                    Application.StatusBar = "Auditoria: classificando " & Format$(changedCount, "#,##0") & " células..."
                    DoEvents
                End If
            End If
        End If
    Next cell
    AuditEndFastMode
    MsgBox CStr(changedCount) & " células classificadas." & vbCrLf & _
           "Use 'Restaurar fonte' para voltar a fonte preta nas células alteradas.", _
           vbInformation, "WM Formula Audit"
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    AuditShowError "Classificação visual", failureNumber, failureDescription
End Sub

Public Sub AuditRestoreFont(control As Office.IRibbonControl)
    Dim index As Long
    Dim backup As clsFontBackup
    Dim workbook As Workbook
    Dim targetSheet As Worksheet
    Dim restoredCount As Long
    Dim failureNumber As Long
    Dim failureDescription As String

    On Error GoTo Failed
    AuditInitialize
    If gAuditFontBackups.Count = 0 Then
        MsgBox "Não há alterações de cor da fonte para restaurar nesta sessão.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If
    If MsgBox("Restaurar a fonte preta nas células classificadas pelo suplemento?", _
              vbYesNo + vbQuestion, "Restaurar fonte") <> vbYes Then Exit Sub

    AuditBeginFastMode
    For index = gAuditFontBackups.Count To 1 Step -1
        Set backup = gAuditFontBackups(index)
        Set workbook = AuditFindOpenWorkbook(backup.WorkbookName)
        If Not workbook Is Nothing Then
            Set targetSheet = AuditFindSheetByCodeName(workbook, backup.SheetCodeName)
            If Not targetSheet Is Nothing Then
                targetSheet.Range(backup.CellAddress).Font.Color = vbBlack
                restoredCount = restoredCount + 1
            End If
        End If
        gAuditFontBackups.Remove index
    Next index
    AuditEndFastMode

    MsgBox CStr(restoredCount) & " células restauradas para fonte preta.", vbInformation, "WM Formula Audit"
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    AuditShowError "Restauração da fonte", failureNumber, failureDescription
End Sub

Private Function AuditTryGetColor(ByVal cell As Range, ByRef changedCount As Long) As Boolean
    Dim formulaType As String
    Dim newColor As Long
    Dim backup As clsFontBackup
    Dim backupKey As String
    Dim keyExists As Boolean
    Dim existingBackup As clsFontBackup

    If IsEmpty(cell.Value2) Then Exit Function
    If Not cell.HasFormula Then
        If IsError(cell.Value) Then Exit Function
        If VarType(cell.Value2) = vbString Then Exit Function
        If Not IsNumeric(cell.Value2) Then Exit Function
        newColor = RGB(0, 0, 255)
    Else
        formulaType = AuditClassifyFormula(CStr(cell.Formula))
        Select Case formulaType
            Case "Fórmula interna"
                newColor = RGB(0, 0, 0)
            Case "Referência entre abas"
                newColor = RGB(0, 128, 0)
            Case "Link externo"
                newColor = RGB(255, 0, 0)
            Case Else
                Exit Function
        End Select
    End If

    backupKey = cell.Worksheet.Parent.FullName & "|" & AuditGetSheetKey(cell.Worksheet) & "|" & cell.Address(False, False)
    keyExists = False
    On Error Resume Next
    Set existingBackup = gAuditFontBackups(backupKey)
    keyExists = (Err.Number = 0 And Not existingBackup Is Nothing)
    Err.Clear
    On Error GoTo 0

    If Not keyExists Then
        Set backup = New clsFontBackup
        backup.WorkbookName = cell.Worksheet.Parent.FullName
        backup.SheetCodeName = AuditGetSheetKey(cell.Worksheet)
        backup.CellAddress = cell.Address(False, False)
        gAuditFontBackups.Add backup, backupKey
    End If

    cell.Font.Color = newColor
    changedCount = changedCount + 1
    AuditTryGetColor = True
End Function

Public Function AuditFindOpenWorkbook(ByVal workbookName As String) As Workbook
    Dim workbook As Workbook
    For Each workbook In Application.Workbooks
        If StrComp(workbook.FullName, workbookName, vbTextCompare) = 0 Or _
           StrComp(workbook.Name, workbookName, vbTextCompare) = 0 Then
            Set AuditFindOpenWorkbook = workbook
            Exit Function
        End If
    Next workbook
End Function

Public Function AuditFindSheetByCodeName(ByVal workbook As Workbook, ByVal sheetCodeName As String) As Worksheet
    Dim sheet As Worksheet
    Dim targetKey As String

    If workbook Is Nothing Or Len(sheetCodeName) = 0 Then Exit Function

    If Left$(sheetCodeName, 5) = "CODE:" Then
        targetKey = Mid$(sheetCodeName, 6)
        For Each sheet In workbook.Worksheets
            If Len(sheet.CodeName) > 0 And StrComp(sheet.CodeName, targetKey, vbTextCompare) = 0 Then
                Set AuditFindSheetByCodeName = sheet
                Exit Function
            End If
        Next sheet
    ElseIf Left$(sheetCodeName, 5) = "NAME:" Then
        targetKey = Mid$(sheetCodeName, 6)
        Set AuditFindSheetByCodeName = AuditGetWorksheet(workbook, targetKey)
    Else
        For Each sheet In workbook.Worksheets
            If Len(sheet.CodeName) > 0 And StrComp(sheet.CodeName, sheetCodeName, vbTextCompare) = 0 Then
                Set AuditFindSheetByCodeName = sheet
                Exit Function
            End If
        Next sheet
        Set AuditFindSheetByCodeName = AuditGetWorksheet(workbook, sheetCodeName)
    End If
End Function
