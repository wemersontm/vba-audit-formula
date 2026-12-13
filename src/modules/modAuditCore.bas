Attribute VB_Name = "modAuditCore"
Option Explicit

Public gAuditRibbon As Office.IRibbonUI
Public gAuditIgnoreHeaders As Boolean
Public gAuditNavigationHistory As Collection
Public gAuditFontBackups As Collection
Public gAuditFormulaBackups As Collection
Public gAuditLastReportSheet As String
Public gAuditFastMode As Boolean
Public gAuditHardcodeExceptions As Collection
Public gAuditHardcodeExceptionsLoaded As Boolean

Private mOldScreenUpdating As Boolean
Private mOldEnableEvents As Boolean
Private mOldDisplayStatusBar As Boolean
Private mOldCalculation As XlCalculation
Private mOldStatusBar As Variant

Public Sub AuditInitialize()
    Dim savedIgnoreHeaders As String
    If gAuditNavigationHistory Is Nothing Then Set gAuditNavigationHistory = New Collection
    If gAuditFontBackups Is Nothing Then Set gAuditFontBackups = New Collection
    If gAuditFormulaBackups Is Nothing Then Set gAuditFormulaBackups = New Collection
    savedIgnoreHeaders = UCase$(Trim$(GetSetting("WMFormulaAudit", "Options", "IgnoreHeaders", "False")))
    gAuditIgnoreHeaders = (savedIgnoreHeaders = "TRUE" Or savedIgnoreHeaders = "VERDADEIRO" Or savedIgnoreHeaders = "1")
    gAuditLastReportSheet = GetSetting("WMFormulaAudit", "State", "LastReport", vbNullString)
    AuditLoadHardcodeExceptions
End Sub

Public Function AuditIsReportSheet(ByVal sheet As Worksheet) As Boolean
    If sheet Is Nothing Then Exit Function
    If Left$(sheet.Name, 10) = "Auditoria_" Then
        If StrComp(CStr(sheet.Cells(1, 1).Value2), "Auditoria de fórmulas", vbTextCompare) = 0 Then
            AuditIsReportSheet = True
        End If
    End If
End Function

Public Function AuditGetSheetKey(ByVal sheet As Worksheet) As String
    If sheet Is Nothing Then Exit Function
    If Len(sheet.CodeName) > 0 Then
        AuditGetSheetKey = "CODE:" & sheet.CodeName
    Else
        AuditGetSheetKey = "NAME:" & sheet.Name
    End If
End Function

Public Function AuditAreSameSheet(ByVal firstSheet As Worksheet, ByVal secondSheet As Worksheet) As Boolean
    If firstSheet Is Nothing Or secondSheet Is Nothing Then Exit Function
    If firstSheet Is secondSheet Then
        AuditAreSameSheet = True
    Else
        AuditAreSameSheet = (StrComp(firstSheet.Parent.FullName, secondSheet.Parent.FullName, vbTextCompare) = 0 And _
                             StrComp(firstSheet.Name, secondSheet.Name, vbTextCompare) = 0)
    End If
End Function

Public Sub AuditLoadHardcodeExceptions()
    Dim configured As String
    Dim parts As Variant
    Dim item As Variant

    Set gAuditHardcodeExceptions = New Collection
    configured = GetSetting("WMFormulaAudit", "Options", "HardcodeExceptions", "0;1;-1;12;100;1000")
    If Len(Trim$(configured)) > 0 Then
        parts = Split(configured, ";")
        For Each item In parts
            If Len(Trim$(CStr(item))) > 0 Then
                If IsNumeric(Trim$(CStr(item))) Then
                    gAuditHardcodeExceptions.Add CDbl(Trim$(CStr(item)))
                End If
            End If
        Next item
    End If
    gAuditHardcodeExceptionsLoaded = True
End Sub

Public Sub AuditValidateBuild()
    AuditInitialize
End Sub

Public Function AuditReadIgnoreHeaders() As Boolean
    AuditInitialize
    AuditReadIgnoreHeaders = gAuditIgnoreHeaders
End Function

Public Sub AuditWriteIgnoreHeaders(ByVal ignoreHeaders As Boolean)
    gAuditIgnoreHeaders = ignoreHeaders
    SaveSetting "WMFormulaAudit", "Options", "IgnoreHeaders", IIf(ignoreHeaders, "True", "False")
End Sub

Public Sub AuditBeginFastMode()
    Dim failureNumber As Long
    Dim failureDescription As String
    Dim cleanupDescription As String
    If gAuditFastMode Then Exit Sub

    On Error GoTo Failed
    mOldScreenUpdating = Application.ScreenUpdating
    mOldEnableEvents = Application.EnableEvents
    mOldDisplayStatusBar = Application.DisplayStatusBar
    mOldCalculation = Application.Calculation
    mOldStatusBar = Application.StatusBar
    gAuditFastMode = True

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayStatusBar = True
    Application.Calculation = xlCalculationManual
    Exit Sub

Failed:
    failureNumber = Err.Number
    failureDescription = Err.Description
    On Error Resume Next
    Err.Clear
    AuditEndFastMode
    If Err.Number <> 0 Then cleanupDescription = Err.Description
    On Error GoTo 0
    If Len(cleanupDescription) > 0 Then
        failureDescription = failureDescription & vbCrLf & "Falha ao restaurar o estado do Excel: " & cleanupDescription
    End If
    Err.Raise failureNumber, "AuditBeginFastMode", failureDescription
End Sub

Public Sub AuditEndFastMode()
    Dim failureNumber As Long
    Dim failureDescription As String
    If Not gAuditFastMode Then Exit Sub

    On Error Resume Next
    Err.Clear
    Application.Calculation = mOldCalculation
    If Err.Number <> 0 Then
        failureNumber = Err.Number
        failureDescription = Err.Description
        Err.Clear
    End If
    Application.EnableEvents = mOldEnableEvents
    If Err.Number <> 0 And failureNumber = 0 Then
        failureNumber = Err.Number
        failureDescription = Err.Description
        Err.Clear
    End If
    Application.ScreenUpdating = mOldScreenUpdating
    If Err.Number <> 0 And failureNumber = 0 Then
        failureNumber = Err.Number
        failureDescription = Err.Description
        Err.Clear
    End If
    Application.DisplayStatusBar = mOldDisplayStatusBar
    If Err.Number <> 0 And failureNumber = 0 Then
        failureNumber = Err.Number
        failureDescription = Err.Description
        Err.Clear
    End If
    Application.StatusBar = mOldStatusBar
    If Err.Number <> 0 And failureNumber = 0 Then
        failureNumber = Err.Number
        failureDescription = Err.Description
        Err.Clear
    End If
    On Error GoTo 0
    gAuditFastMode = False
    If failureNumber <> 0 Then Err.Raise failureNumber, "AuditEndFastMode", failureDescription
End Sub

Public Sub AuditShowError(ByVal operationName As String, ByVal errorNumber As Long, ByVal errorDescription As String)
    Dim cleanupDescription As String
    On Error Resume Next
    Err.Clear
    AuditEndFastMode
    If Err.Number <> 0 Then cleanupDescription = Err.Description
    On Error GoTo 0
    If Len(cleanupDescription) > 0 Then
        errorDescription = errorDescription & vbCrLf & "Falha ao restaurar o estado do Excel: " & cleanupDescription
    End If
    MsgBox "A operação '" & operationName & "' não foi concluída." & vbCrLf & _
           "Erro " & CStr(errorNumber) & ": " & errorDescription, vbExclamation, "WM Formula Audit"
End Sub

Public Function AuditMakeIssue(ByVal target As Range, ByVal issueType As String, ByVal severity As String, _
                               Optional ByVal formulaValue As Variant, Optional ByVal cellValue As Variant, _
                               Optional ByVal valuesProvided As Boolean = False) As clsAuditIssue
    Dim item As clsAuditIssue
    Set item = New clsAuditIssue

    item.SheetName = target.Worksheet.Name
    item.CellAddress = target.Address(False, False)
    item.IssueType = issueType
    If valuesProvided Then
        If VarType(formulaValue) = vbString Then
            If Left$(CStr(formulaValue), 1) = "=" Then item.FormulaText = CStr(formulaValue)
        End If
        If IsError(cellValue) Then
            item.CellValue = target.Text
        ElseIf IsEmpty(cellValue) Then
            item.CellValue = vbNullString
        Else
            item.CellValue = CStr(cellValue)
        End If
    Else
        If target.HasFormula Then item.FormulaText = CStr(target.Formula)
        If IsError(target.Value) Then
            item.CellValue = target.Text
        ElseIf IsEmpty(target.Value2) Then
            item.CellValue = vbNullString
        Else
            item.CellValue = CStr(target.Value2)
        End If
    End If
    item.Severity = severity
    item.RepairStatus = "Não corrigido"
    Set AuditMakeIssue = item
End Function

Public Function AuditGetWorksheet(ByVal workbook As Workbook, ByVal sheetName As String) As Worksheet
    Dim sheet As Worksheet
    For Each sheet In workbook.Worksheets
        If StrComp(sheet.Name, sheetName, vbTextCompare) = 0 Then
            Set AuditGetWorksheet = sheet
            Exit Function
        End If
    Next sheet
End Function
