Option Explicit

Private WithEvents mList As MSForms.ListBox
Private WithEvents mCloseButton As MSForms.CommandButton
Private mTargets As Collection
Private mLoading As Boolean

Private Sub UserForm_Initialize()
    Me.Caption = "Navegação da auditoria"
    Me.Width = 550
    Me.Height = 300

    Set mList = Me.Controls.Add("Forms.ListBox.1", "lstTargets", True)
    mList.Left = 8
    mList.Top = 8
    mList.Width = 525
    mList.Height = 235
    mList.ColumnCount = 4
    mList.ColumnWidths = "110 pt;65 pt;100 pt;250 pt"
    mList.IntegralHeight = False

    Set mCloseButton = Me.Controls.Add("Forms.CommandButton.1", "btnClose", True)
    mCloseButton.Caption = "Fechar"
    mCloseButton.Left = 458
    mCloseButton.Top = 250
    mCloseButton.Width = 75
    mCloseButton.Height = 24
    mCloseButton.Cancel = True
End Sub

Public Sub LoadTargets(ByVal targets As Collection, ByVal windowCaption As String)
    Dim target As Range
    Dim listRow As Long

    Set mTargets = targets
    Me.Caption = windowCaption
    mLoading = True
    mList.Clear
    For Each target In targets
        mList.AddItem target.Worksheet.Name
        listRow = mList.ListCount - 1
        mList.List(listRow, 1) = target.Address(False, False)
        If IsError(target.Value) Then
            mList.List(listRow, 2) = target.Text
        ElseIf IsEmpty(target.Value2) Then
            mList.List(listRow, 2) = vbNullString
        Else
            mList.List(listRow, 2) = CStr(target.Value2)
        End If
        If target.HasFormula Then mList.List(listRow, 3) = CStr(target.Formula)
    Next target
    mLoading = False
End Sub

Private Sub mList_Click()
    If mLoading Then Exit Sub
    AuditNavigateToListItem mList.ListIndex, mTargets
End Sub

Private Sub mList_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        AuditNavigateToListItem mList.ListIndex, mTargets
        KeyCode = 0
    End If
End Sub

Private Sub mCloseButton_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub
