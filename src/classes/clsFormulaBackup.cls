VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFormulaBackup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public WorkbookName As String
Public SheetCodeName As String
Public CellAddress As String
Public OriginalFormula As String
Public SuggestedFormula As String
Public IssueType As String
Public OperationDate As Date
Public ReportSheetName As String
Public ReportRow As Long
