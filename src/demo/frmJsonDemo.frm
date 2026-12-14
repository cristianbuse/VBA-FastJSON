VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmJsonDemo 
   Caption         =   "CustomJsonEditor Demo"
   ClientHeight    =   8820.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13365
   OleObjectBlob   =   "frmJsonDemo.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmJsonDemo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private WithEvents m_json As CustomJsonEditor
Attribute m_json.VB_VarHelpID = -1
Private WithEvents m_btnEnterprise As MSForms.CommandButton
Attribute m_btnEnterprise.VB_VarHelpID = -1
Private WithEvents m_btnTable As MSForms.CommandButton
Attribute m_btnTable.VB_VarHelpID = -1
Private WithEvents m_btnConfig As MSForms.CommandButton
Attribute m_btnConfig.VB_VarHelpID = -1
Private WithEvents m_btnSchema As MSForms.CommandButton
Attribute m_btnSchema.VB_VarHelpID = -1
Private WithEvents m_btnLockSchema As MSForms.CommandButton
Attribute m_btnLockSchema.VB_VarHelpID = -1
Private WithEvents m_btnReadOnly As MSForms.CommandButton
Attribute m_btnReadOnly.VB_VarHelpID = -1
Private WithEvents m_btnCopy As MSForms.CommandButton
Attribute m_btnCopy.VB_VarHelpID = -1
Private m_lblTitle As MSForms.Label
Private m_lblEvent As MSForms.Label
Private m_lblTips As MSForms.Label

Private Sub UserForm_Initialize()
    Me.Caption = "CustomJsonEditor Demo - Native VBA MSForms JSON Tree / Table / Raw Editor"
    Me.Width = 740
    Me.Height = 470
    Me.BackColor = RGB(248, 250, 252)
    '
    BuildDemoChrome
    '
    Set m_json = CustomJsonEditor.Create(Me, 10!, 36!, Me.InsideWidth - 20!, Me.InsideHeight - 78!)
    m_json.BeginUpdate
    m_json.LoadJson JsonDemo.GetSampleEnterpriseJson()
    m_json.EndUpdate
    '
    CenterFormOnApp
End Sub

Private Sub UserForm_Terminate()
    Set m_json = Nothing
End Sub

Private Sub UserForm_MouseDown(ByVal Button As Integer _
                             , ByVal Shift As Integer _
                             , ByVal X As Single _
                             , ByVal Y As Single)
    If Not m_json Is Nothing Then m_json.OnHostExit CommitChanges:=True
End Sub

Private Sub BuildDemoChrome()
    Set m_lblTitle = Me.Controls.Add("Forms.Label.1", "lblTitle", True)
    With m_lblTitle
        .Caption = "JSON Editor Demo"
        .Left = 10
        .Top = 10
        .Width = 132
        .Height = 16
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .Font.Weight = 700
        .ForeColor = RGB(30, 41, 59)
        .BackStyle = fmBackStyleTransparent
        .WordWrap = False
    End With
    '
    Dim rEdge As Single: rEdge = Me.InsideWidth - 10
    Set m_btnCopy = MakeDemoBtn("btnCopy", "Copy Pretty", rEdge - 68, 68)
    Set m_btnReadOnly = MakeDemoBtn("btnReadOnly", "Read-Only", rEdge - 150, 78)
    Set m_btnLockSchema = MakeDemoBtn("btnLockSch", "Lock Schema", rEdge - 238, 84)
    Set m_btnSchema = MakeDemoBtn("btnSchema", "Schema Demo", rEdge - 320, 78)
    Set m_btnConfig = MakeDemoBtn("btnConfig", "Deep Config", rEdge - 394, 70)
    Set m_btnTable = MakeDemoBtn("btnTable", "40-Row Table", rEdge - 474, 76)
    Set m_btnEnterprise = MakeDemoBtn("btnEnt", "Enterprise", rEdge - 542, 64)
    '
    Set m_lblEvent = Me.Controls.Add("Forms.Label.1", "lblEvent", True)
    With m_lblEvent
        .Left = 10
        .Top = Me.InsideHeight - 36
        .Width = Me.InsideWidth - 20
        .Height = 14
        .Font.Name = "Segoe UI"
        .Font.Size = 8.25
        .ForeColor = RGB(37, 99, 235)
        .BackStyle = fmBackStyleTransparent
        .Caption = "Ready - click any node, double-click employees -> Table view, or click a Type badge."
    End With
    '
    Set m_lblTips = Me.Controls.Add("Forms.Label.1", "lblTips", True)
    With m_lblTips
        .Left = 10
        .Top = Me.InsideHeight - 20
        .Width = Me.InsideWidth - 20
        .Height = 14
        .Font.Name = "Segoe UI"
        .Font.Size = 8
        .ForeColor = RGB(100, 116, 139)
        .BackStyle = fmBackStyleTransparent
        .Caption = "Tips: DblClick/F2 = Edit | Click Type Badge = Convert Type | Right-Click = Context Menu | Ctrl+T = Table | Ctrl+F = Search | Ctrl+Z/Y = Undo/Redo"
    End With
End Sub

Private Function MakeDemoBtn(ByVal ctlName As String _
                           , ByVal cap As String _
                           , ByVal LeftPt As Single _
                           , ByVal widthPt As Single) As MSForms.CommandButton
    Dim b As MSForms.CommandButton
    Set b = Me.Controls.Add("Forms.CommandButton.1", ctlName, True)
    With b
        .Caption = cap
        .Left = LeftPt
        .Top = 6
        .Width = widthPt
        .Height = 22
        .Font.Name = "Segoe UI"
        .Font.Size = 8.25
        .BackColor = RGB(241, 245, 249)
    End With
    Set MakeDemoBtn = b
End Function

Private Sub CenterFormOnApp()
    On Error Resume Next
    Dim lOff As Single: lOff = (Application.Width - Me.Width) / 2
    Dim tOff As Single: tOff = (Application.Height - Me.Height) / 2
    If lOff < 0 Then lOff = 0
    If tOff < 0 Then tOff = 0
    Me.StartUpPosition = 0
    Me.Left = Application.Left + lOff
    Me.Top = Application.Top + tOff
    On Error GoTo 0
End Sub

Private Sub SyncModeButtons()
    If m_json Is Nothing Then Exit Sub
    If m_json.HasSchema Then
        m_btnLockSchema.Caption = "Unlock Schema"
        m_btnLockSchema.BackColor = RGB(219, 234, 254)
    Else
        m_btnLockSchema.Caption = "Lock Schema"
        m_btnLockSchema.BackColor = RGB(241, 245, 249)
    End If
    If m_json.ReadOnly Then
        m_btnReadOnly.Caption = "Read-Only: ON"
        m_btnReadOnly.BackColor = RGB(254, 243, 199)
    Else
        m_btnReadOnly.Caption = "Read-Only"
        m_btnReadOnly.BackColor = RGB(241, 245, 249)
    End If
End Sub

Private Sub SetEventStatus(ByVal msg As String, Optional ByVal isError As Boolean = False)
    m_lblEvent.Caption = msg
    If isError Then
        m_lblEvent.ForeColor = RGB(220, 38, 38)
    Else
        m_lblEvent.ForeColor = RGB(37, 99, 235)
    End If
End Sub

Private Sub m_btnEnterprise_Click()
    m_json.BeginUpdate
    m_json.ClearSchema
    m_json.LoadJson JsonDemo.GetSampleEnterpriseJson()
    m_json.ViewMode = jeViewTree
    m_json.EndUpdate
    SyncModeButtons
    SetEventStatus "Loaded Enterprise Nested JSON (Tree Mode) - double-click 'employees' to drill into Table!"
End Sub

Private Sub m_btnTable_Click()
    m_json.BeginUpdate
    m_json.ClearSchema
    m_json.LoadJson JsonDemo.GetSampleArrayPayload()
    m_json.ViewMode = jeViewTable
    m_json.EndUpdate
    SyncModeButtons
    SetEventStatus "Loaded 40-Row Array Payload (Table Mode) - click headers to sort, double-click 'meta' cells to drill down!"
End Sub

Private Sub m_btnConfig_Click()
    m_json.BeginUpdate
    m_json.ClearSchema
    m_json.LoadJson JsonDemo.GetSampleDeepConfigJson()
    m_json.ViewMode = jeViewTree
    m_json.ExpandAll
    m_json.EndUpdate
    SyncModeButtons
    SetEventStatus "Loaded Deep Service Config JSON (Expanded) - try Ctrl+F search or right-click structural editing!"
End Sub

Private Sub m_btnSchema_Click()
    m_json.BeginUpdate
    m_json.ReadOnly = False
    m_json.LoadSchema JsonDemo.GetSampleAreaUnitsSchema()
    m_json.LoadJson JsonDemo.GetSampleAreaUnitsJson()
    m_json.ViewMode = jeViewTable
    m_json.EndUpdate
    SyncModeButtons
    SetEventStatus "Area Units Schema active! Try: + Add row, DblClick 'system' (Enum picker), or set 'factorToSqm' to 0 / text."
End Sub

Private Sub m_btnLockSchema_Click()
    If m_json.HasSchema Then
        m_json.ClearSchema
        SyncModeButtons
        SetEventStatus "Schema unlocked - free-form editing enabled."
    Else
        If m_json.LockSchemaFromData() Then
            SyncModeButtons
            SetEventStatus "Locked schema from current data (keys & types fixed; try adding a row or editing types)."
        Else
            SetEventStatus "Cannot lock schema: load valid JSON data first.", True
        End If
    End If
End Sub

Private Sub m_btnReadOnly_Click()
    m_json.ReadOnly = Not m_json.ReadOnly
    SyncModeButtons
    If m_json.ReadOnly Then
        SetEventStatus "Read-Only mode ON - all editing, structural changes, and Undo/Redo are disabled."
    Else
        SetEventStatus "Read-Only mode OFF - editing restored."
    End If
End Sub

Private Sub m_btnCopy_Click()
    Dim dobj As New MSForms.DataObject
    dobj.SetText m_json.PrettyJson(2)
    dobj.PutInClipboard
    SetEventStatus "Copied pretty-printed JSON (" & CStr(Len(m_json.PrettyJson(2))) & " chars) to clipboard."
End Sub

Private Sub m_json_SelectionChanged(ByVal JsonPath As String, ByVal NodeType As jeNodeType)
    SetEventStatus "Selected: " & JsonPath
End Sub

Private Sub m_json_NodeEdited(ByVal JsonPath As String _
                            , ByVal OldValue As String _
                            , ByVal NewValue As String _
                            , ByVal NodeType As jeNodeType)
    SetEventStatus "Edited " & JsonPath & "  (" & OldValue & " -> " & NewValue & ")"
End Sub

Private Sub m_json_ViewModeChanged(ByVal NewMode As jeViewMode, ByVal ScopePath As String)
    Dim mName As String
    Select Case NewMode
        Case jeViewTree:  mName = "Tree"
        Case jeViewTable: mName = "Table"
        Case jeViewRaw:   mName = "Raw"
    End Select
    SetEventStatus "View: " & mName & "  |  Scope: " & ScopePath
End Sub

Private Sub m_json_ParseError(ByVal ErrorMessage As String, ByVal ErrorLine As Long, ByVal ErrorCol As Long)
    SetEventStatus "Parse Error: " & ErrorMessage, True
End Sub

Private Sub m_json_ValidationError(ByVal JsonPath As String, ByVal ErrorMessage As String)
    SetEventStatus "Schema Blocked (" & JsonPath & "): " & ErrorMessage, True
End Sub

