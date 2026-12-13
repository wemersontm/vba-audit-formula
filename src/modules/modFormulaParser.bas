Attribute VB_Name = "modFormulaParser"
Option Explicit

Public Function AuditClassifyFormula(ByVal formulaText As String) As String
    Dim plainFormula As String
    Dim upperFormula As String
    plainFormula = AuditRemoveStringLiterals(formulaText)
    upperFormula = UCase$(plainFormula)

    If InStr(1, plainFormula, "[", vbBinaryCompare) > 0 And _
       InStr(1, plainFormula, "]", vbBinaryCompare) > 0 And _
       InStr(1, plainFormula, "!", vbBinaryCompare) > 0 And _
       (InStr(1, upperFormula, ".XLSX]", vbBinaryCompare) > 0 Or _
        InStr(1, upperFormula, ".XLSM]", vbBinaryCompare) > 0 Or _
        InStr(1, upperFormula, ".XLSB]", vbBinaryCompare) > 0 Or _
        InStr(1, upperFormula, ".XLS]", vbBinaryCompare) > 0 Or _
        InStr(1, upperFormula, ".CSV]", vbBinaryCompare) > 0 Or _
        InStr(1, upperFormula, ".ODS]", vbBinaryCompare) > 0) Then
        AuditClassifyFormula = "Link externo"
    ElseIf InStr(1, plainFormula, "!", vbBinaryCompare) > 0 Then
        AuditClassifyFormula = "Referência entre abas"
    Else
        AuditClassifyFormula = "Fórmula interna"
    End If
End Function

Public Function AuditHasNumericHardcode(ByVal formulaText As String) As Boolean
    Dim plainFormula As String
    Dim expression As Object
    Dim matches As Object
    Dim match As Object
    Dim token As String
    Dim tokenStart As Long
    Dim tokenEnd As Long
    Dim precedingCharacter As String
    Dim followingCharacter As String
    Dim numericValue As Double
    Dim beforeSignIndex As Long
    Dim beforeSignChar As String

    plainFormula = AuditRemoveStringLiterals(formulaText)
    Set expression = CreateObject("VBScript.RegExp")
    expression.Global = True
    expression.IgnoreCase = True
    expression.Pattern = "[0-9]+([.][0-9]+)?([Ee][+-]?[0-9]+)?"
    Set matches = expression.Execute(plainFormula)

    For Each match In matches
        token = match.Value
        tokenStart = match.FirstIndex
        tokenEnd = tokenStart + match.Length
        precedingCharacter = vbNullString
        followingCharacter = vbNullString
        If tokenStart > 0 Then precedingCharacter = Mid$(plainFormula, tokenStart, 1)
        If tokenEnd < Len(plainFormula) Then followingCharacter = Mid$(plainFormula, tokenEnd + 1, 1)

        If Not AuditIsIdentifierCharacter(precedingCharacter) And precedingCharacter <> "$" And _
           precedingCharacter <> ":" And precedingCharacter <> "'" And _
           Not AuditIsIdentifierCharacter(followingCharacter) And followingCharacter <> "$" And _
           followingCharacter <> ":" And followingCharacter <> "'" Then
            numericValue = CDbl(Val(token))
            If precedingCharacter = "-" Then
                beforeSignIndex = tokenStart - 1
                Do While beforeSignIndex > 0 And Mid$(plainFormula, beforeSignIndex, 1) = " "
                    beforeSignIndex = beforeSignIndex - 1
                Loop
                If beforeSignIndex = 0 Then
                    numericValue = -numericValue
                Else
                    beforeSignChar = Mid$(plainFormula, beforeSignIndex, 1)
                    If InStr(1, "=(,;+-*/^&<>", beforeSignChar, vbBinaryCompare) > 0 Then
                        numericValue = -numericValue
                    End If
                End If
            End If
            If Not AuditIsIgnoredHardcode(numericValue) Then
                AuditHasNumericHardcode = True
                Exit Function
            End If
        End If
    Next match
End Function

Public Function AuditGetPrecedents(ByVal formulaCell As Range) As Collection
    Dim result As Collection
    Dim formulaText As String
    Dim expression As Object
    Dim matches As Object
    Dim match As Object
    Dim sheetName As String
    Dim addressText As String
    Dim targetSheet As Worksheet
    Dim referenceRange As Range
    Dim remainder As String
    Dim definedName As Name
    Dim localName As String
    Dim nameExpression As Object

    Set result = New Collection
    formulaText = AuditRemoveStringLiterals(CStr(formulaCell.Formula))
    remainder = formulaText

    Set expression = CreateObject("VBScript.RegExp")
    expression.Global = True
    expression.IgnoreCase = True
    expression.Pattern = "'([^']+)'!([$]?[A-Z]{1,3}[$]?[0-9]{1,7}(:[$]?[A-Z]{1,3}[$]?[0-9]{1,7})?)"
    Set matches = expression.Execute(formulaText)
    For Each match In matches
        sheetName = Replace(match.SubMatches(0), "''", "'")
        addressText = Replace(match.SubMatches(1), "$", vbNullString)
        Set targetSheet = AuditGetWorksheet(formulaCell.Worksheet.Parent, sheetName)
        If Not targetSheet Is Nothing Then
            Set referenceRange = Nothing
            On Error Resume Next
            Set referenceRange = targetSheet.Range(addressText)
            On Error GoTo 0
            If Not referenceRange Is Nothing Then AuditAddUniqueReference result, referenceRange
        End If
        remainder = Replace(remainder, match.Value, Space$(Len(match.Value)), 1, -1, vbTextCompare)
    Next match

    Set expression = CreateObject("VBScript.RegExp")
    expression.Global = True
    expression.IgnoreCase = True
    expression.Pattern = "([A-Z_][A-Z0-9_.]*)!([$]?[A-Z]{1,3}[$]?[0-9]{1,7}(:[$]?[A-Z]{1,3}[$]?[0-9]{1,7})?)"
    Set matches = expression.Execute(remainder)
    For Each match In matches
        sheetName = match.SubMatches(0)
        addressText = Replace(match.SubMatches(1), "$", vbNullString)
        Set targetSheet = AuditGetWorksheet(formulaCell.Worksheet.Parent, sheetName)
        If Not targetSheet Is Nothing Then
            Set referenceRange = Nothing
            On Error Resume Next
            Set referenceRange = targetSheet.Range(addressText)
            On Error GoTo 0
            If Not referenceRange Is Nothing Then AuditAddUniqueReference result, referenceRange
        End If
        remainder = Replace(remainder, match.Value, Space$(Len(match.Value)), 1, -1, vbTextCompare)
    Next match

    Set expression = CreateObject("VBScript.RegExp")
    expression.Global = True
    expression.IgnoreCase = True
    expression.Pattern = "[$]?[A-Z]{1,3}[$]?[0-9]{1,7}(:[$]?[A-Z]{1,3}[$]?[0-9]{1,7})?"
    Set matches = expression.Execute(remainder)
    For Each match In matches
        If AuditReferenceHasBoundaries(remainder, match.FirstIndex, match.Length) Then
            addressText = Replace(match.Value, "$", vbNullString)
            Set referenceRange = Nothing
            On Error Resume Next
            Set referenceRange = formulaCell.Worksheet.Range(addressText)
            On Error GoTo 0
            If Not referenceRange Is Nothing Then AuditAddUniqueReference result, referenceRange
        End If
    Next match

    For Each definedName In formulaCell.Worksheet.Parent.Names
        localName = CStr(definedName.Name)
        If InStrRev(localName, "!") > 0 Then localName = Mid$(localName, InStrRev(localName, "!") + 1)
        If InStr(1, remainder, localName, vbTextCompare) > 0 Then
            Set nameExpression = CreateObject("VBScript.RegExp")
            nameExpression.Global = False
            nameExpression.IgnoreCase = True
            nameExpression.Pattern = "(^|[^A-Z0-9_.])" & AuditEscapeRegex(localName) & "([^A-Z0-9_.]|$)"
            If nameExpression.Test(remainder) Then
                Set referenceRange = Nothing
                On Error Resume Next
                Set referenceRange = definedName.RefersToRange
                On Error GoTo 0
                If Not referenceRange Is Nothing Then AuditAddUniqueReference result, referenceRange
            End If
        End If
    Next definedName

    Set AuditGetPrecedents = result
End Function

Public Function AuditFormulaIsSupported(ByVal formulaText As String) As Boolean
    Dim plainFormula As String
    plainFormula = UCase$(AuditRemoveStringLiterals(formulaText))

    AuditFormulaIsSupported = True
    If InStr(1, plainFormula, "[", vbBinaryCompare) > 0 Then AuditFormulaIsSupported = False
    If InStr(1, plainFormula, "LET(", vbBinaryCompare) > 0 Then AuditFormulaIsSupported = False
    If InStr(1, plainFormula, "LAMBDA(", vbBinaryCompare) > 0 Then AuditFormulaIsSupported = False
    If InStr(1, plainFormula, "#REF!", vbBinaryCompare) > 0 Then AuditFormulaIsSupported = False
    If InStr(1, plainFormula, "''", vbBinaryCompare) > 0 Then AuditFormulaIsSupported = False
    If InStr(1, plainFormula, "#", vbBinaryCompare) > 0 Then AuditFormulaIsSupported = False
    If InStr(1, plainFormula, ":", vbBinaryCompare) > 0 Then
        If AuditHasWholeRowOrColumnReference(plainFormula) Then AuditFormulaIsSupported = False
    End If
End Function

Private Function AuditRemoveStringLiterals(ByVal formulaText As String) As String
    Dim index As Long
    Dim inString As Boolean
    Dim result As String
    Dim currentCharacter As String

    index = 1
    Do While index <= Len(formulaText)
        currentCharacter = Mid$(formulaText, index, 1)
        If currentCharacter = """" Then
            If inString And index < Len(formulaText) And Mid$(formulaText, index + 1, 1) = """" Then
                result = result & "  "
                index = index + 2
            Else
                inString = Not inString
                result = result & " "
                index = index + 1
            End If
        ElseIf inString Then
            result = result & " "
            index = index + 1
        Else
            result = result & currentCharacter
            index = index + 1
        End If
    Loop
    AuditRemoveStringLiterals = result
End Function

Private Function AuditIsIdentifierCharacter(ByVal character As String) As Boolean
    If Len(character) = 0 Then Exit Function
    AuditIsIdentifierCharacter = (character Like "[A-Za-z0-9_]")
End Function

Private Function AuditEscapeRegex(ByVal value As String) As String
    Dim specialCharacters As Variant
    Dim character As Variant
    specialCharacters = Array("\", ".", "+", "*", "?", "^", "$", "(", ")", "[", "]", "{", "}", "|")
    AuditEscapeRegex = value
    For Each character In specialCharacters
        AuditEscapeRegex = Replace(AuditEscapeRegex, CStr(character), "\" & CStr(character))
    Next character
End Function

Private Function AuditHasWholeRowOrColumnReference(ByVal formulaText As String) As Boolean
    Dim expression As Object
    Set expression = CreateObject("VBScript.RegExp")
    expression.Global = False
    expression.IgnoreCase = True
    expression.Pattern = "(^|[^A-Z0-9_])[$]?[A-Z]{1,3}:[$]?[A-Z]{1,3}([^A-Z0-9_]|$)|" & _
                         "(^|[^A-Z0-9_])[$]?[0-9]{1,7}:[$]?[0-9]{1,7}([^A-Z0-9_]|$)"
    AuditHasWholeRowOrColumnReference = expression.Test(formulaText)
End Function

Private Function AuditIsIgnoredHardcode(ByVal value As Double) As Boolean
    Dim item As Variant

    If Not gAuditHardcodeExceptionsLoaded Or gAuditHardcodeExceptions Is Nothing Then
        AuditLoadHardcodeExceptions
    End If
    For Each item In gAuditHardcodeExceptions
        If Abs(value - CDbl(item)) < 0.0000001 Then
            AuditIsIgnoredHardcode = True
            Exit Function
        End If
    Next item
End Function

Private Function AuditReferenceHasBoundaries(ByVal formulaText As String, ByVal startIndex As Long, ByVal tokenLength As Long) As Boolean
    Dim beforeCharacter As String
    Dim afterCharacter As String
    Dim endIndex As Long
    beforeCharacter = vbNullString
    afterCharacter = vbNullString
    endIndex = startIndex + tokenLength
    If startIndex > 0 Then beforeCharacter = Mid$(formulaText, startIndex, 1)
    If endIndex < Len(formulaText) Then afterCharacter = Mid$(formulaText, endIndex + 1, 1)

    AuditReferenceHasBoundaries = Not AuditIsIdentifierCharacter(beforeCharacter) And _
                                  beforeCharacter <> "$" And beforeCharacter <> "!" And _
                                  Not AuditIsIdentifierCharacter(afterCharacter) And afterCharacter <> "$"
End Function

Private Sub AuditAddUniqueReference(ByVal references As Collection, ByVal referenceRange As Range)
    Dim key As String
    key = AuditGetSheetKey(referenceRange.Worksheet) & "!" & referenceRange.Address(False, False)
    On Error Resume Next
    references.Add referenceRange, key
    On Error GoTo 0
End Sub
