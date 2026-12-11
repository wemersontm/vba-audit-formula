VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsAuditIssue"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public SheetName As String
Public CellAddress As String
Public IssueType As String
Public FormulaText As String
Public CellValue As String
Public Severity As String
Public SuggestedFormula As String
Public RepairFormulaR1C1 As String
Public Reason As String
Public Repairable As Boolean
Public RepairStatus As String
Public OperationDate As Date
Public ReportRow As Long
