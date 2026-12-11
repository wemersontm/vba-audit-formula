Attribute VB_Name = "modAuditRibbon"
Option Explicit

Public Sub AuditRibbonOnLoad(ribbon As Office.IRibbonUI)
    On Error Resume Next
    Set gAuditRibbon = ribbon
    AuditInitialize
    AuditRegisterHotkeys
    On Error GoTo 0
End Sub

Public Sub AuditGetIgnoreHeaders(control As Office.IRibbonControl, ByRef returnedValue As Variant)
    AuditInitialize
    returnedValue = gAuditIgnoreHeaders
End Sub

Public Sub AuditSetIgnoreHeaders(control As Office.IRibbonControl, pressed As Boolean)
    gAuditIgnoreHeaders = pressed
    SaveSetting "WMFormulaAudit", "Options", "IgnoreHeaders", CStr(pressed)
    If Not gAuditRibbon Is Nothing Then gAuditRibbon.InvalidateControl control.Id
End Sub

Public Sub AuditConfigureHardcodes(control As Office.IRibbonControl)
    Dim currentValue As String
    Dim enteredValue As String
    Dim parts As Variant
    Dim item As Variant

    currentValue = GetSetting("WMFormulaAudit", "Options", "HardcodeExceptions", "0;1;-1;12;100;1000")
    enteredValue = InputBox("Informe os números que não devem ser sinalizados, separados por ponto e vírgula." & vbCrLf & _
                            "Use uma lista vazia para não ignorar nenhuma constante.", _
                            "Exceções de constantes", currentValue)
    If StrPtr(enteredValue) = 0 Then Exit Sub

    If Len(Trim$(enteredValue)) > 0 Then
        parts = Split(enteredValue, ";")
        For Each item In parts
            If Not IsNumeric(Trim$(CStr(item))) Then
                MsgBox "Valor inválido na lista de exceções: '" & CStr(item) & "'. Nenhuma alteração foi salva.", _
                       vbExclamation, "Exceções de constantes"
                Exit Sub
            End If
        Next item
        enteredValue = Join(parts, ";")
    End If
    SaveSetting "WMFormulaAudit", "Options", "HardcodeExceptions", enteredValue
    AuditLoadHardcodeExceptions
    MsgBox "Exceções salvas. A próxima auditoria usará a nova lista.", vbInformation, "Exceções de constantes"
End Sub

Public Sub AuditOpenReport(control As Office.IRibbonControl)
    Dim workbookName As String
    Dim defaultWorkbookName As String
    Dim workbook As Workbook
    Dim report As Worksheet

    On Error GoTo Failed
    AuditInitialize
    If Not ActiveWorkbook Is Nothing Then defaultWorkbookName = ActiveWorkbook.FullName
    workbookName = GetSetting("WMFormulaAudit", "State", "LastWorkbook", defaultWorkbookName)
    If Len(workbookName) = 0 Then
        MsgBox "Nenhuma pasta de trabalho com relatório anterior foi encontrada.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If
    Set workbook = AuditFindOpenWorkbook(workbookName)
    If workbook Is Nothing Then
        MsgBox "A pasta de trabalho do último relatório não está aberta.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If
    Set report = AuditGetWorksheet(workbook, gAuditLastReportSheet)
    If report Is Nothing Then
        MsgBox "O último relatório não está disponível nesta pasta de trabalho.", vbInformation, "WM Formula Audit"
        Exit Sub
    End If
    report.Activate
    Exit Sub

Failed:
    AuditShowError "Abrir relatório", Err.Number, Err.Description
End Sub

Public Sub AuditAbout(control As Office.IRibbonControl)
    MsgBox "WM Formula Audit" & vbCrLf & _
           "Versão 0.1.0" & vbCrLf & _
           "Ferramenta de apoio à auditoria de fórmulas no Excel desktop.", _
           vbInformation, "Sobre"
End Sub

Public Sub AuditRegisterHotkeys()
    Dim addinMacro As String
    addinMacro = "'" & ThisWorkbook.Name & "'!"
    Application.OnKey "^+{[}", addinMacro & "AuditHotkeyPrecedents"
    Application.OnKey "^+{]}", addinMacro & "AuditHotkeyDependents"
    Application.OnKey "^+{BACKSPACE}", addinMacro & "AuditHotkeyBack"
End Sub

Public Sub AuditReleaseHotkeys()
    On Error Resume Next
    Application.OnKey "^+{[}"
    Application.OnKey "^+{]}"
    Application.OnKey "^+{BACKSPACE}"
    On Error GoTo 0
End Sub

Public Sub Auto_Close()
    AuditReleaseHotkeys
End Sub
