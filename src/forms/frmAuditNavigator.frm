Option Explicit

Private WithEvents mList As MSForms.ListBox
Private WithEvents mReturnButton As MSForms.CommandButton
Private WithEvents mCloseButton As MSForms.CommandButton
Private mTargets As Collection
Private mOriginCell As Range
Private mLoading As Boolean

Private Sub UserForm_Initialize()
    EnsureControls
End Sub

Private Sub EnsureControls()
    Dim listControl As MSForms.Control
    Dim returnControl As MSForms.Control
    Dim closeControl As MSForms.Control

    If Not mList Is Nothing And Not mReturnButton Is Nothing And Not mCloseButton Is Nothing Then Exit Sub

    Me.Caption = "Navegação da auditoria"
    Me.Width = 550
    Me.Height = 300

    Set listControl = Me.Controls.Add("Forms.ListBox.1", "lstTargets", True)
    listControl.Left = 8
    listControl.Top = 8
    listControl.Width = 525
    listControl.Height = 235
    Set mList = listControl
    mList.ColumnCount = 4
    mList.ColumnWidths = "110 pt;65 pt;100 pt;250 pt"
    mList.IntegralHeight = False

    Set returnControl = Me.Controls.Add("Forms.CommandButton.1", "btnReturnOrigin", True)
    returnControl.Left = 338
    returnControl.Top = 250
    returnControl.Width = 112
    returnControl.Height = 24
    Set mReturnButton = returnControl
    mReturnButton.Caption = "Voltar à origem"

    Set closeControl = Me.Controls.Add("Forms.CommandButton.1", "btnClose", True)
    closeControl.Left = 458
    closeControl.Top = 250
    closeControl.Width = 75
    closeControl.Height = 24
    closeControl.Cancel = True
    Set mCloseButton = closeControl
    mCloseButton.Caption = "Fechar"
End Sub

Public Sub LoadTargets(ByVal targets As Collection, ByVal windowCaption As String, Optional ByVal originCell As Range = Nothing)
    Dim target As Range
    Dim listRow As Long

    EnsureControls
    Set mTargets = targets
    Set mOriginCell = originCell
    mReturnButton.Enabled = (Not mOriginCell Is Nothing)
    Me.Caption = windowCaption
    mLoading = True
    mList.Clear
    For Each target In targets
        mList.AddItem target.Worksheet.Name
        listRow = mList.ListCount - 1
        mList.List(listRow, 1) = target.Address(False, False)
        If target.Cells.CountLarge = 1 Then
            If IsError(target.Value) Then
                mList.List(listRow, 2) = target.Text
            ElseIf IsEmpty(target.Value2) Then
                mList.List(listRow, 2) = vbNullString
            Else
                mList.List(listRow, 2) = CStr(target.Value2)
            End If
            If target.HasFormula Then mList.List(listRow, 3) = CStr(target.Formula)
        Else
            mList.List(listRow, 2) = "(Intervalo: " & Format$(target.Cells.CountLarge, "#,##0") & " células)"
        End If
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

Private Sub mReturnButton_Click()
    On Error GoTo Failed
    If Not mOriginCell Is Nothing Then
        Application.Goto mOriginCell, True
    End If
    Me.Hide
    Exit Sub

Failed:
    AuditShowError "Retornar à célula de origem", Err.Number, Err.Description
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
