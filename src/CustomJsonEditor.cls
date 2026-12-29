VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CustomJsonEditor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'''=============================================================================
''' VBA-FastJSON - CustomJsonEditor (Native MSForms JSON Editor)
''' ----------------------------------------------------------------------------
''' Pure VBA / MSForms single-class interactive JSON viewer & editor built on
''' LibJSON.bas (VBA-FastJSON) and Dictionary (VBA-FastDictionary / Scripting):
'''   - Hierarchical Tree-Grid (Key | Type Badge | Value / Preview)
'''   - JSONGrid-style Table-Grid for Arrays of Objects with Nested Drill-Down
'''   - Interactive Clickable JSONPath Breadcrumb Bar & Live Search Filter
'''   - Formatted / Minified Raw JSON Editor with Line:Col Error Diagnostics
'''   - Delegates 100% of RFC 8259 parsing & serialization to LibJSON.bas
'''   - Zero companion classes, 32/64-bit Windows & Mac compatible
''' ----------------------------------------------------------------------------
''' MIT License
'''=============================================================================

Option Explicit

'===============================================================================
' Public Enumerations
'===============================================================================
Public Enum jeNodeType
    jeNull = 0
    jeString = 1
    jeNumber = 2
    jeBoolean = 3
    jeObject = 4
    jeArray = 5
End Enum

Public Enum jeViewMode
    jeViewTree = 0
    jeViewTable = 1
    jeViewRaw = 2
End Enum

Public Enum jeToolbarItems
    jeToolNone = 0
    jeToolSearch = 1
    jeToolViewSwitch = 2
    jeToolExpandCollapse = 4
    jeToolAdd = 8
    jeToolFormat = 16
    jeToolAll = 31
End Enum

Public Enum jeSortDirection
    jeSortNone = 0
    jeSortAscending = 1
    jeSortDescending = -1
End Enum

'===============================================================================
' Win32 API Declarations (DPI Scaling & Modifier Keys)
'===============================================================================
#If Mac Then
#ElseIf VBA7 Then
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hDC As LongPtr, ByVal nIndex As Long) As Long
    Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
    Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hWnd As LongPtr, ByVal hDC As LongPtr) As Long
#Else
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
    Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
    Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
#End If

Private Const LOGPIXELSX As Long = 88
Private Const LOGPIXELSY As Long = 90

' MSForms Control ProgIDs
Private Const PROG_FRAME As String = "Forms.Frame.1"
Private Const PROG_LABEL As String = "Forms.Label.1"
Private Const PROG_IMAGE As String = "Forms.Image.1"
Private Const PROG_TEXTBOX As String = "Forms.TextBox.1"

' Geometry & Virtualization Constants
Private Const MAX_SAFE_SCROLL_PT As Single = 9990!
Private Const RESIZE_GRIP_PT As Single = 3.5!
Private Const MIN_COL_WIDTH_PT As Single = 36!
Private Const INDENT_STEP_PT As Single = 13.5!
Private Const CHEVRON_W_PT As Single = 11.25!
Private Const MAX_PARSE_DEPTH As Long = 128
Private Const MAX_TABLE_COLS As Long = 64
Private Const MAX_UNDO_STEPS As Long = 33
Private Const TOOL_PILL_COUNT As Long = 6
Private Const BREADCRUMB_MAX_SEGS As Long = 14
Private Const CTX_MENU_MAX_ITEMS As Long = 40
Private Const TYPE_MENU_ITEMS As Long = 6
Private Const ENUM_MENU_MAX_ITEMS As Long = 512
Private Const RAW_LIVE_VALIDATE_MAX_CHARS As Long = 65536

' Virtual Key & Variant Type Constants (32/64-bit Windows & Mac Safe)
Private Const VK_APPS As Long = 93
Private Const VT_LONGLONG As Long = 20

'===============================================================================
' Private Enumerations
'===============================================================================
' Schema Type Bitmasks (2^jeNodeType)
Private Enum SchemaTypeMask
    SCHEMA_MASK_NONE = 0
    SCHEMA_MASK_NULL = 1
    SCHEMA_MASK_STRING = 2
    SCHEMA_MASK_NUMBER = 4
    SCHEMA_MASK_BOOLEAN = 8
    SCHEMA_MASK_OBJECT = 16
    SCHEMA_MASK_ARRAY = 32
    SCHEMA_MASK_ALL = 63
End Enum

Private Enum SchemaAdditionalPropsMode
    sapAllow = 0
    sapDisallow = 1
    sapSchema = 2
End Enum

Private Enum TableSortBucket
    sbNumber = 0
    sbText = 1
    sbBoolean = 2
    sbBlank = 3
End Enum

Private Enum HoverZone
    hzToolbar = 0
    hzBreadcrumb = 1
    hzHeader = 2
    hzBody = 3
    hzSearchClear = 4
    hzRawBar = 5
    hzCtxMenu = 6
    hzTypeMenu = 7
    hzEnumMenu = 8
End Enum

Private Enum RawBarButton
    rawBtnApply = 0
    rawBtnPretty = 1
    rawBtnMinify = 2
    rawBtnCopy = 3
    rawBtnCount = 4
End Enum

Private Enum ToolPillAction
    tpaNone = 0
    tpaModeTree = 1
    tpaModeTable = 2
    tpaModeRaw = 3
    tpaExpand = 4
    tpaCollapse = 5
    tpaAdd = 6
    tpaUp = 7
    tpaAutoFit = 8
End Enum

' Unicode Glyph Codepoints (Pure 7-bit ASCII source safe)
Private Const UNICODE_CHEVRON_DOWN As Long = &H25BC&
Private Const UNICODE_CHEVRON_RIGHT As Long = &H25B6&
Private Const UNICODE_SORT_UP As Long = &H25B2&
Private Const UNICODE_SORT_DOWN As Long = &H25BC&
Private Const UNICODE_MULTIPLY_X As Long = &H2715&
Private Const UNICODE_FILTER_DOT As Long = &H2022&

'===============================================================================
' Internal UDTs (Zero companion classes, zero circular references)
'===============================================================================
Private Type JsonNode
    Alive As Boolean
    NodeType As jeNodeType
    keyName As String
    strVal As String
    numVal As Double
    IsExactDecimal As Boolean
    BoolVal As Boolean
    parentIdx As Long
    FirstChildIdx As Long
    LastChildIdx As Long
    PrevSibIdx As Long
    NextSibIdx As Long
    ChildCount As Long
    Expanded As Boolean
    SearchMatch As Boolean
    SearchAncestor As Boolean
    ArrayIndex As Long
End Type

Private Type TreeRowSpec
    nodeIdx As Long
    depth As Long
    isMatch As Boolean
    IsVisExpanded As Boolean
End Type

Private Type TableColSpec
    keyName As String
    widthPt As Single
    LeftPt As Single
    IsIndexCol As Boolean
End Type

Private Type TableSortRule
    col As Long
    colKey As String
    IsIndexCol As Boolean
    Direction As jeSortDirection
End Type

Private Type TableColFilter
    colKey As String
    IsIndexCol As Boolean
    colIdx As Long
    matchVal As String
    isExclude As Boolean
    isBlank As Boolean
End Type

Private Type BreadcrumbSeg
    nodeIdx As Long
    Caption As String
    LeftPt As Single
    widthPt As Single
    isBold As Boolean
End Type

Private Type ContextMenuEntry
    ActionKey As String
    Caption As String
    ShortcutText As String
    BeginGroup As Boolean
    Enabled As Boolean
    TopPt As Single
    HeightPt As Single
End Type

Private Type PoolCellCache
    LeftPt As Single
    TopPt As Single
    widthPt As Single
    HeightPt As Single
    Caption As String
    ForeColor As Long
    FontSize As Single
    Bold As Boolean
    Italic As Boolean
    Align As MSForms.fmTextAlign
    Visible As Boolean
End Type

Private Type PoolRectCache
    LeftPt As Single
    TopPt As Single
    widthPt As Single
    HeightPt As Single
    BackColor As Long
    BorderStyle As MSForms.fmBorderStyle
    BorderColor As Long
    Visible As Boolean
End Type

Private Type PoolRowSlot
    BoundViewRow As Long
    TopPt As Single
    HasVisibleControls As Boolean
    RowBand As MSForms.Label
    RowBandCache As PoolRectCache
    HorzLine As MSForms.Label
    HLineCache As PoolRectCache
    ChevronLbl As MSForms.Label
    ChevronFont As MSForms.NewFont
    ChevronCache As PoolCellCache
    BadgeBg As MSForms.Label
    BadgeBgCache As PoolRectCache
    Cells() As MSForms.Label
    CellFonts() As MSForms.NewFont
    CellCache() As PoolCellCache
    CellCap As Long
End Type

Private Type EditModeState
    Active As Boolean
    nodeIdx As Long
    parentNodeIdx As Long
    fieldKey As String
    IsSparseCell As Boolean
    isKeyEdit As Boolean
    IsSeeded As Boolean
    OrigText As String
    BoxText As String
End Type

Private Type UndoSnapshot
    JsonCompact As String
    SelectedPath As String
    ScopePath As String
    ViewMode As jeViewMode
    ExpandMap As String
End Type

Private Type SchemaNode
    TypeMask As SchemaTypeMask
    IsInteger As Boolean
    IsFalseSchema As Boolean
    propKey As String
    IsRequired As Boolean
    IsReadOnly As Boolean
    AdditionalPropsMode As SchemaAdditionalPropsMode
    AdditionalPropsIdx As Long
    FirstPropIdx As Long
    LastPropIdx As Long
    NextPropIdx As Long
    PropCount As Long
    RequiredPropCount As Long
    PropMap As Dictionary
    ItemsSchemaIdx As Long
    HasDefault As Boolean
    DefaultJson As String
    EnumCount As Long
    EnumJson() As String
    EnumDisplay() As String
    EnumIsNum() As Boolean
    EnumNumVal() As Double
    EnumIsDec() As Boolean
    HasMin As Boolean
    MinVal As Double
    MinExclusive As Boolean
    HasMax As Boolean
    MaxVal As Double
    MaxExclusive As Boolean
    HasMinLen As Boolean
    MinLen As Long
    HasMaxLen As Boolean
    MaxLen As Long
    HasMinItems As Boolean
    MinItems As Long
    HasMaxItems As Boolean
    MaxItems As Long
End Type

Private Type SchemaBackup
    HasNodes As Boolean
    Nodes() As SchemaNode
    Count As Long
    cap As Long
    RootIdx As Long
    HasSchema As Boolean
    errMsg As String
    errPath As String
    ignoredKw As String
End Type

'===============================================================================
' Public Events
'===============================================================================
Public Event Change()
Public Event SelectionChanged(ByVal JsonPath As String, ByVal NodeType As jeNodeType)
Public Event BeforeEdit(ByVal JsonPath As String, ByVal isKeyEdit As Boolean, ByRef Cancel As Boolean)
Public Event NodeEdited(ByVal JsonPath As String, ByVal OldValue As String, ByVal NewValue As String, ByVal NodeType As jeNodeType)
Public Event ViewModeChanged(ByVal NewMode As jeViewMode, ByVal ScopePath As String)
Public Event ParseError(ByVal ErrorMessage As String, ByVal ErrorLine As Long, ByVal ErrorCol As Long)
Public Event ValidationError(ByVal JsonPath As String, ByVal ErrorMessage As String)
Public Event KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
Public Event BeforeContextMenu(ByVal isHeader As Boolean, ByVal JsonPath As String, ByVal col As Long, ByRef Cancel As Boolean)
Public Event ContextMenuClick(ByVal ActionKey As String, ByVal JsonPath As String, ByVal col As Long)

'===============================================================================
' WithEvents UI Sinks (Singleton sinks - zero control-array wrapper classes)
'===============================================================================
Private WithEvents m_hostFrame As MSForms.Frame
Attribute m_hostFrame.VB_VarHelpID = -1
Private WithEvents m_toolbarFrame As MSForms.Frame
Attribute m_toolbarFrame.VB_VarHelpID = -1
Private WithEvents m_toolbarOverlay As MSForms.Image
Attribute m_toolbarOverlay.VB_VarHelpID = -1
Private WithEvents m_searchFrame As MSForms.Frame
Attribute m_searchFrame.VB_VarHelpID = -1
Private WithEvents m_searchBox As MSForms.TextBox
Attribute m_searchBox.VB_VarHelpID = -1
Private WithEvents m_searchClearHit As MSForms.Image
Attribute m_searchClearHit.VB_VarHelpID = -1
Private WithEvents m_pathFrame As MSForms.Frame
Attribute m_pathFrame.VB_VarHelpID = -1
Private WithEvents m_pathOverlay As MSForms.Image
Attribute m_pathOverlay.VB_VarHelpID = -1
Private WithEvents m_headerFrame As MSForms.Frame
Attribute m_headerFrame.VB_VarHelpID = -1
Private WithEvents m_headerOverlay As MSForms.Image
Attribute m_headerOverlay.VB_VarHelpID = -1
Private WithEvents m_bodyFrame As MSForms.Frame
Attribute m_bodyFrame.VB_VarHelpID = -1
Private WithEvents m_bodyOverlay As MSForms.Image
Attribute m_bodyOverlay.VB_VarHelpID = -1
Private WithEvents m_inputBox As MSForms.TextBox
Attribute m_inputBox.VB_VarHelpID = -1
Private WithEvents m_rawFrame As MSForms.Frame
Attribute m_rawFrame.VB_VarHelpID = -1
Private WithEvents m_rawTextBox As MSForms.TextBox
Attribute m_rawTextBox.VB_VarHelpID = -1
Private WithEvents m_rawBarOverlay As MSForms.Image
Attribute m_rawBarOverlay.VB_VarHelpID = -1
Private WithEvents m_footerFrame As MSForms.Frame
Attribute m_footerFrame.VB_VarHelpID = -1
Private WithEvents m_ctxMenuFrame As MSForms.Frame
Attribute m_ctxMenuFrame.VB_VarHelpID = -1
Private WithEvents m_ctxMenuOverlay As MSForms.Image
Attribute m_ctxMenuOverlay.VB_VarHelpID = -1
Private WithEvents m_typeMenuFrame As MSForms.Frame
Attribute m_typeMenuFrame.VB_VarHelpID = -1
Private WithEvents m_typeMenuOverlay As MSForms.Image
Attribute m_typeMenuOverlay.VB_VarHelpID = -1
Private WithEvents m_enumMenuFrame As MSForms.Frame
Attribute m_enumMenuFrame.VB_VarHelpID = -1
Private WithEvents m_enumMenuOverlay As MSForms.Image
Attribute m_enumMenuOverlay.VB_VarHelpID = -1
Private WithEvents m_focusSink As MSForms.TextBox
Attribute m_focusSink.VB_VarHelpID = -1

'===============================================================================
' Instance Identity, Chrome Controls & Layout State
'===============================================================================
Private m_isInitialized As Boolean
Private m_nextInstId As Long
Private m_ctlPrefix As String
Private m_bodyZOrderDirty As Boolean
Private m_headerZOrderDirty As Boolean

' Toolbar chrome
Private m_toolbarBg As MSForms.Label
Private m_toolbarLine As MSForms.Label
Private m_searchIcon As MSForms.Label
Private m_searchClearLbl As MSForms.Label
Private m_isSearchFocused As Boolean
Private m_suppressSearchEvent As Boolean
Private m_toolPillBg(0 To TOOL_PILL_COUNT - 1) As MSForms.Label
Private m_toolPillTxt(0 To TOOL_PILL_COUNT - 1) As MSForms.Label
Private m_toolPillLeft(0 To TOOL_PILL_COUNT - 1) As Single
Private m_toolPillWidth(0 To TOOL_PILL_COUNT - 1) As Single
Private m_toolPillVis(0 To TOOL_PILL_COUNT - 1) As Boolean
Private m_toolPillAction(0 To TOOL_PILL_COUNT - 1) As ToolPillAction
Private m_hoverToolIdx As Long

' Breadcrumb bar chrome
Private m_pathBg As MSForms.Label
Private m_pathLine As MSForms.Label
Private m_pathSegLbls(0 To BREADCRUMB_MAX_SEGS - 1) As MSForms.Label
Private m_pathSeps(0 To BREADCRUMB_MAX_SEGS - 1) As MSForms.Label
Private m_pathSegs(0 To BREADCRUMB_MAX_SEGS - 1) As BreadcrumbSeg
Private m_pathSegCount As Long
Private m_pathCopyBg As MSForms.Label
Private m_pathCopyTxt As MSForms.Label
Private m_pathCopyLeft As Single
Private m_pathCopyW As Single
Private m_hoverPathSeg As Long
Private m_hoverPathCopy As Boolean

' Header chrome
Private m_headerCornerBg As MSForms.Label
Private m_headerBg As MSForms.Label
Private m_headerLine As MSForms.Label
Private m_headerLabels() As MSForms.Label
Private m_headerSortLabels() As MSForms.Label
Private m_headerDivs() As MSForms.Label
Private m_headerColCap As Long

' Body chrome & overlays
Private m_hoverBand As MSForms.Label
Private m_hoverBandCache As PoolRectCache
Private m_activeRowBand As MSForms.Label
Private m_activeRowCache As PoolRectCache
Private m_activeCellBox As MSForms.Label
Private m_activeCellCache As PoolRectCache
Private m_vertGridLines() As MSForms.Label
Private m_vertGridCap As Long
Private m_emptyLabel As MSForms.Label
Private m_measureLabel As MSForms.Label

' Raw JSON view chrome
Private m_rawBuilt As Boolean
Private m_rawBarBg As MSForms.Label
Private m_rawBarLine As MSForms.Label
Private m_rawErrLbl As MSForms.Label
Private m_rawBtnBg(0 To rawBtnCount - 1) As MSForms.Label
Private m_rawBtnTxt(0 To rawBtnCount - 1) As MSForms.Label
Private m_rawBtnLeft(0 To rawBtnCount - 1) As Single
Private m_rawBtnW(0 To rawBtnCount - 1) As Single
Private m_hoverRawBtn As Long
Private m_rawDirty As Boolean
Private m_suppressRawChange As Boolean

' Footer chrome
Private m_footerBg As MSForms.Label
Private m_footerLine As MSForms.Label
Private m_footerLeftLbl As MSForms.Label
Private m_footerRightLbl As MSForms.Label

' Lazy Context Menu chrome
Private m_ctxBuilt As Boolean
Private m_ctxOpen As Boolean
Private m_ctxHoverIdx As Long
Private m_ctxItemCount As Long
Private m_ctxIsHeader As Boolean
Private m_ctxTargetRow As Long
Private m_ctxTargetCol As Long
Private m_ctxTargetNode As Long
Private m_ctxTargetPath As String
Private m_ctxItems(0 To CTX_MENU_MAX_ITEMS - 1) As ContextMenuEntry
Private m_ctxHoverBand As MSForms.Label
Private m_ctxSepLines(0 To CTX_MENU_MAX_ITEMS - 1) As MSForms.Label
Private m_ctxItemLbls(0 To CTX_MENU_MAX_ITEMS - 1) As MSForms.Label
Private m_ctxShortLbls(0 To CTX_MENU_MAX_ITEMS - 1) As MSForms.Label

' Lazy Type Picker Popup chrome
Private m_typeMenuBuilt As Boolean
Private m_typeMenuOpen As Boolean
Private m_typeMenuNodeIdx As Long
Private m_typeMenuHoverIdx As Long
Private m_typeMenuAllowed(0 To TYPE_MENU_ITEMS - 1) As Boolean
Private m_typeMenuHoverBand As MSForms.Label
Private m_typeMenuBadgeBg(0 To TYPE_MENU_ITEMS - 1) As MSForms.Label
Private m_typeMenuBadgeTxt(0 To TYPE_MENU_ITEMS - 1) As MSForms.Label
Private m_typeMenuLbls(0 To TYPE_MENU_ITEMS - 1) As MSForms.Label

' Lazy Enum Picker Popup chrome (Schema-driven dropdown for enum fields)
Private m_enumMenuBuilt As Boolean
Private m_enumMenuOpen As Boolean
Private m_enumMenuNodeIdx As Long
Private m_enumMenuParentIdx As Long
Private m_enumMenuFieldKey As String
Private m_enumMenuIsSparse As Boolean
Private m_enumMenuSchemaIdx As Long
Private m_enumMenuItemCount As Long
Private m_enumMenuHoverIdx As Long
Private m_enumMenuHoverBand As MSForms.Label
Private m_enumMenuLbls() As MSForms.Label
Private m_enumMenuLblCap As Long

' Arena-Based Schema / Template Engine State
Private m_schemaNodes() As SchemaNode
Private m_schemaCount As Long
Private m_schemaCap As Long
Private m_schemaRootIdx As Long
Private m_hasSchema As Boolean
Private m_schemaError As String
Private m_schemaErrorPath As String
Private m_schemaIgnoredKeywords As String
Private m_lastActionError As String
Private m_lastActionErrorPath As String
Private m_importTruncated As Boolean

' Row Pool
Private m_pool() As PoolRowSlot
Private m_poolCount As Long
Private m_usedSlotStamp() As Long
Private m_renderStamp As Long

'===============================================================================
' JSON AST Storage & Projection State
'===============================================================================
Private m_nodes() As JsonNode
Private m_nodeCap As Long
Private m_nodeCount As Long
Private m_nodeHighWater As Long
Private m_freeList() As Long
Private m_freeCount As Long
Private m_freeCap As Long
Private m_rootIdx As Long
Private m_scopeNodeIdx As Long

' LibJSON parse diagnostic state
Private m_isValid As Boolean
Private m_lastError As String
Private m_lastErrorLine As Long
Private m_lastErrorCol As Long
Private m_lastErrorPos As Long
Private m_escapeNonASCII As Boolean

' View mode & projections
Private m_viewMode As jeViewMode
Private m_searchFilter As String
Private m_searchMatchCount As Long

' Tree mode projection & column widths
Private m_treeRows() As TreeRowSpec
Private m_treeRowCount As Long
Private m_treeRowCap As Long
Private m_treeColW(0 To 2) As Single
Private m_treeColLeft(0 To 2) As Single

' Table mode projection & column specs
Private m_tblCols() As TableColSpec
Private m_tblColCount As Long
Private m_tblColCap As Long
Private m_tblColMap As Dictionary
Private m_tblBuiltScopeIdx As Long
Private m_tblRowCells() As Long
Private m_tblRowNodes() As Long
Private m_tblRowCount As Long
Private m_tblRowCap As Long
Private m_tblIsObjectPropTable As Boolean
Private m_tblIsPrimitiveArray As Boolean
Private m_tblColsCapped As Boolean
Private m_tblSortRules() As TableSortRule
Private m_tblSortCount As Long
Private m_tblColFilters() As TableColFilter
Private m_tblColFilterCount As Long

' Selection, Scroll & Interaction State
Private m_activeViewRow As Long
Private m_activeCol As Long
Private m_hoverViewRow As Long
Private m_lastMouseViewX As Single
Private m_lastMouseViewY As Single
Private m_inScrollSync As Boolean
Private m_scaledScrollMode As Boolean
Private m_tier2ScrollCarry As Double
Private m_maxTopRow As Long
Private m_maxScrollTop As Single
Private m_renderedFirstRow As Long
Private m_renderedLastRow As Long
Private m_bodyInW As Single
Private m_bodyInH As Single
Private m_canvasW As Single
Private m_canvasH As Single
Private m_totalColsW As Single

' Column resizing & header click tracking
Private m_isResizingCol As Boolean
Private m_resizeColIdx As Long
Private m_resizeStartX As Single
Private m_resizeOrigW As Single
Private m_lastHdrDownOnDiv As Boolean
Private m_lastHdrDownCol As Long
Private m_lastHdrDownShift As Integer

' Inline editing & click tracking
Private m_editState As EditModeState
Private m_openingInputBox As Boolean
Private m_lastDownValidCell As Boolean
Private m_hoverSearchClear As Boolean
Private m_searchClearVisible As Boolean
Private m_lastFooterLeft As String
Private m_lastFooterRight As String
Private m_lastFooterRightClr As Long
Private m_decSep As String
Private m_rawCharLen As Long
Private m_measureFontName As String
Private m_measureFontSize As Single
Private m_measureFontBold As Boolean
Private m_bcLastTarget As Long
Private m_bcLastScope As Long
Private m_bcLastCopyLeft As Single
Private m_bcDirty As Boolean

' Undo / Redo Ring Buffer
Private m_undoRing() As UndoSnapshot
Private m_undoAlloc As Boolean
Private m_undoHead As Long
Private m_undoCount As Long
Private m_redoCount As Long
Private m_suppressUndoPush As Boolean

'===============================================================================
' Appearance, Geometry & Configuration
'===============================================================================
Private m_pxToPtX As Single
Private m_pxToPtY As Single
Private m_ptToPxX As Double
Private m_ptToPxY As Double
Private m_linePtX As Single
Private m_linePtY As Single

Private m_updateDepth As Long
Private m_dirtyProjection As Boolean
Private m_dirtyLayout As Boolean
Private m_dirtyViewport As Boolean
Private m_batchDirty As Boolean
Private m_batchUndo As Boolean
Private m_batchStructChg As Boolean

Private m_showToolbar As Boolean
Private m_toolbarItems As jeToolbarItems
Private m_showBreadcrumb As Boolean
Private m_showHeaders As Boolean
Private m_showFooter As Boolean
Private m_enableContextMenu As Boolean
Private m_readOnly As Boolean
Private m_allowRawEdit As Boolean
Private m_indentSpaces As Long
Private m_enabled As Boolean
Private m_tag As String

Private m_toolbarHeight As Single
Private m_pathHeight As Single
Private m_headerHeight As Single
Private m_footerHeight As Single
Private m_rowHeight As Single
Private m_customRowHeight As Boolean
Private m_treeCol2CustomMinW As Single
Private m_measuredTextHeight As Single
Private m_cellLabelHeightPt As Single

Private m_fontName As String
Private m_fontSize As Single

' Theme Palette (Modern Slate / DevTools / JSONGrid Inspired)
Private m_backColor As Long
Private m_altRowColor As Long
Private m_foreColor As Long
Private m_headerBackColor As Long
Private m_headerForeColor As Long
Private m_gridLineColor As Long
Private m_selectionColor As Long
Private m_selectionForeColor As Long
Private m_hoverColor As Long
Private m_footerBackColor As Long
Private m_footerForeColor As Long

' Syntax & Type Badge Colors
Private m_clrKey As Long
Private m_clrIndex As Long
Private m_clrStr As Long
Private m_clrNum As Long
Private m_clrBool As Long
Private m_clrNull As Long
Private m_clrObj As Long
Private m_clrArr As Long
Private m_clrMatchBg As Long

'===============================================================================
' Class Initialize & Terminate
'===============================================================================
Private Sub Class_Initialize()
    InitDPI
    m_rootIdx = -1
    m_scopeNodeIdx = -1
    m_tblBuiltScopeIdx = -1
    m_isValid = True
    m_viewMode = jeViewTree
    m_indentSpaces = 2
    m_showToolbar = True
    m_toolbarItems = jeToolAll
    m_showBreadcrumb = True
    m_showHeaders = True
    m_showFooter = True
    m_enableContextMenu = True
    m_readOnly = False
    m_allowRawEdit = True
    m_enabled = True
    '
    ' Clean modern DevTools / JSONGrid palette
    m_backColor = RGB(255, 255, 255)
    m_altRowColor = RGB(248, 250, 252)
    m_foreColor = RGB(30, 41, 59)
    m_headerBackColor = RGB(241, 245, 249)
    m_headerForeColor = RGB(51, 65, 85)
    m_gridLineColor = RGB(226, 232, 240)
    m_selectionColor = RGB(37, 99, 235)
    m_selectionForeColor = RGB(255, 255, 255)
    m_hoverColor = RGB(239, 246, 255)
    m_footerBackColor = RGB(248, 250, 252)
    m_footerForeColor = RGB(100, 116, 139)
    '
    m_clrKey = RGB(30, 41, 59)
    m_clrIndex = RGB(109, 40, 217)
    m_clrStr = RGB(5, 122, 85)
    m_clrNum = RGB(29, 78, 216)
    m_clrBool = RGB(194, 65, 12)
    m_clrNull = RGB(148, 163, 184)
    m_clrObj = RGB(71, 85, 105)
    m_clrArr = RGB(124, 58, 237)
    m_clrMatchBg = RGB(254, 249, 195)
    '
    m_fontName = "Segoe UI"
    m_fontSize = 9!
    m_measuredTextHeight = SnapY(12!)
    m_cellLabelHeightPt = 36!
    m_toolbarHeight = SnapY(27.75!)
    m_pathHeight = SnapY(21!)
    m_headerHeight = SnapY(21!)
    m_footerHeight = SnapY(18.75!)
    m_rowHeight = SnapY(19.5!)
    '
    m_treeColW(0) = SnapX(185!)
    m_treeColW(1) = SnapX(48!)
    m_treeColW(2) = SnapX(260!)
    '
    m_activeViewRow = -1
    m_activeCol = 2
    m_hoverViewRow = -1
    m_hoverToolIdx = -1
    m_hoverPathSeg = -1
    m_hoverRawBtn = -1
    m_ctxHoverIdx = -1
    m_typeMenuHoverIdx = -1
    m_enumMenuHoverIdx = -1
    m_schemaRootIdx = -1
    ClearTableViewState
    m_renderedFirstRow = -1
    m_renderedLastRow = -1
    m_lastDownValidCell = False
    m_hoverSearchClear = False
    m_searchClearVisible = False
    m_lastFooterRightClr = -1
    m_decSep = mid$(Format$(0.5, "0.0"), 2, 1)
    m_bcLastTarget = -2
    m_bcLastScope = -2
    m_bcDirty = True
    ResetRectCache m_hoverBandCache
    ResetRectCache m_activeRowCache
    ResetRectCache m_activeCellCache
End Sub

Private Sub Class_Terminate()
    DestroyInputBox
    Erase m_pool
    Erase m_usedSlotStamp
    Erase m_headerLabels
    Erase m_headerSortLabels
    Erase m_headerDivs
    Erase m_vertGridLines
    Erase m_ctxSepLines
    Erase m_ctxItemLbls
    Erase m_ctxShortLbls
    Erase m_typeMenuBadgeBg
    Erase m_typeMenuBadgeTxt
    Erase m_typeMenuLbls
    Erase m_enumMenuLbls
    m_enumMenuLblCap = 0
    Erase m_schemaNodes
    Erase m_nodes
    Erase m_freeList
    Erase m_treeRows
    Erase m_tblCols
    Erase m_tblRowCells
    Erase m_tblRowNodes
    Erase m_tblSortRules
    Erase m_tblColFilters
    Erase m_undoRing
    Set m_tblColMap = Nothing
    Set m_headerCornerBg = Nothing
    Set m_typeMenuOverlay = Nothing
    Set m_typeMenuFrame = Nothing
    Set m_enumMenuOverlay = Nothing
    Set m_enumMenuFrame = Nothing
    Set m_ctxMenuOverlay = Nothing
    Set m_ctxMenuFrame = Nothing
    Set m_rawBarOverlay = Nothing
    Set m_rawTextBox = Nothing
    Set m_rawFrame = Nothing
    Set m_footerFrame = Nothing
    Set m_bodyOverlay = Nothing
    Set m_bodyFrame = Nothing
    Set m_headerOverlay = Nothing
    Set m_headerFrame = Nothing
    Set m_pathOverlay = Nothing
    Set m_pathFrame = Nothing
    Set m_searchClearHit = Nothing
    Set m_searchBox = Nothing
    Set m_searchFrame = Nothing
    Set m_toolbarOverlay = Nothing
    Set m_toolbarFrame = Nothing
    Set m_focusSink = Nothing
    Set m_hostFrame = Nothing
End Sub

'===============================================================================
' Lifecycle & Batching
'===============================================================================
Friend Function AllocInstancePrefix() As String
    m_nextInstId = m_nextInstId + 1
    AllocInstancePrefix = "cje" & CStr(m_nextInstId) & "_"
End Function

Public Function Init(ByVal HostFrame As MSForms.Frame) As CustomJsonEditor
    If HostFrame Is Nothing Then
        Err.Raise 91, TypeName(Me) & ".Init", "HostFrame cannot be Nothing."
    End If
    If Me Is CustomJsonEditor Then
        Dim inst As New CustomJsonEditor
        Set Init = inst.Init(HostFrame)
        Exit Function
    End If
    '
    If LenB(m_ctlPrefix) = 0 Then m_ctlPrefix = CustomJsonEditor.AllocInstancePrefix()
    CancelActiveEdit False
    CloseAllPopups
    If m_isInitialized And Not m_hostFrame Is Nothing Then
        If Not m_hostFrame Is HostFrame Then
            ClearControlsSafe m_hostFrame
        End If
    End If
    Set m_hostFrame = HostFrame
    BuildChrome
    m_hostFrame.Enabled = m_enabled
    m_isInitialized = True
    RecalcMetricsFromFont
    SyncSearchBoxText
    RebuildProjection
    UpdateLayout
    If m_viewMode = jeViewRaw And m_rawBuilt Then SyncRawTextBoxFromAst
    RefreshAll
    m_dirtyProjection = False
    m_dirtyLayout = False
    m_dirtyViewport = False
    Set Init = Me
End Function

Public Function Create(ByVal container As Object _
                     , ByVal LeftPt As Single _
                     , ByVal TopPt As Single _
                     , ByVal widthPt As Single _
                     , ByVal HeightPt As Single) As CustomJsonEditor
    If container Is Nothing Then
        Err.Raise 91, TypeName(Me) & ".Create", "Container cannot be Nothing."
    End If
    If Me Is CustomJsonEditor Then
        Dim inst As New CustomJsonEditor
        Set Create = inst.Create(container, LeftPt, TopPt, widthPt, HeightPt)
        Exit Function
    End If
    '
    Dim host As MSForms.Frame
    Set host = container.Controls.Add(PROG_FRAME, , True)
    With host
        .Left = SnapX(LeftPt)
        .Top = SnapY(TopPt)
        .Width = SnapX(MaxSng(widthPt, 120!))
        .Height = SnapY(MaxSng(HeightPt, 90!))
        .Caption = vbNullString
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(203, 213, 225)
        .specialEffect = fmSpecialEffectFlat
    End With
    Set Create = Me.Init(host)
End Function

Public Sub BeginUpdate()
    m_updateDepth = m_updateDepth + 1
End Sub

Public Sub EndUpdate()
    If m_updateDepth > 0 Then m_updateDepth = m_updateDepth - 1
    If m_updateDepth > 0 Then Exit Sub
    m_batchUndo = False
    If m_batchDirty Then
        m_batchDirty = False
        Dim bs As Boolean: bs = m_batchStructChg
        m_batchStructChg = False
        AfterAstMutated -1, bs
        Exit Sub
    End If
    If Not m_isInitialized Then
        If m_dirtyProjection Then
            m_dirtyProjection = False
            RebuildProjection
        End If
        Exit Sub
    End If
    FlushPendingRefresh
End Sub

Public Sub Refresh()
    If Not m_isInitialized Then Exit Sub
    m_dirtyProjection = True
    m_dirtyLayout = True
    m_dirtyViewport = True
    If m_updateDepth = 0 Then FlushPendingRefresh
End Sub

Public Sub Move(ByVal LeftPt As Single _
              , ByVal TopPt As Single _
              , ByVal widthPt As Single _
              , ByVal HeightPt As Single)
    If Not m_isInitialized Or m_hostFrame Is Nothing Then Exit Sub
    CancelActiveEdit True
    CloseAllPopups
    With m_hostFrame
        .Left = SnapX(LeftPt)
        .Top = SnapY(TopPt)
        .Width = SnapX(MaxSng(widthPt, 120!))
        .Height = SnapY(MaxSng(HeightPt, 90!))
    End With
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Sub

Public Function OnHostExit(Optional ByVal CommitChanges As Boolean = True) As Boolean
    OnHostExit = True
    If Not m_isInitialized Then Exit Function
    If m_isSearchFocused Then
        m_isSearchFocused = False
        RefreshToolbar
    End If
    CloseAllPopups
    If m_editState.Active Then CancelActiveEdit CommitChanges
    If m_viewMode = jeViewRaw And m_rawDirty And CommitChanges And Not m_readOnly And m_allowRawEdit Then
        OnHostExit = ApplyRawTextChanges(False)
    End If
End Function

Public Property Get HasPendingEdit() As Boolean
    HasPendingEdit = m_editState.Active Or (m_viewMode = jeViewRaw And m_rawDirty)
End Property

Public Sub ExitEditMode(Optional ByVal CommitChanges As Boolean = True)
    If m_editState.Active Then CancelActiveEdit CommitChanges
End Sub

Private Sub RequestRefresh(ByVal ProjChanged As Boolean, ByVal LayoutChanged As Boolean)
    If ProjChanged Then m_dirtyProjection = True
    If LayoutChanged Then m_dirtyLayout = True
    m_dirtyViewport = True
    If m_updateDepth = 0 And m_isInitialized Then FlushPendingRefresh
End Sub

Private Sub FlushPendingRefresh()
    Dim doProj As Boolean: doProj = m_dirtyProjection
    Dim doLay As Boolean: doLay = m_dirtyLayout
    Dim doView As Boolean: doView = m_dirtyViewport
    m_dirtyProjection = False
    m_dirtyLayout = False
    m_dirtyViewport = False
    '
    If doProj Then RebuildProjection
    If doLay Then UpdateLayout
    If doView Or doLay Or doProj Then RefreshAll
End Sub

'===============================================================================
' Public JSON I/O API
'===============================================================================
Public Function LoadJson(ByVal rawJson As Variant) As Boolean
    CancelActiveEdit False
    CloseAllPopups
    '
    Dim ok As Boolean
    ok = ParseJsonIntoArena(rawJson)
    m_isValid = ok
    '
    If ok Then
        m_batchDirty = False
        m_batchUndo = False
        m_batchStructChg = False
        ClearActionErrorState
        ClearUndoHistory
        ClearTableViewState
        FinalizeLoadedRoot
    Else
        RaiseEvent ParseError(m_lastError, m_lastErrorLine, m_lastErrorCol)
        If m_viewMode = jeViewRaw And m_rawBuilt Then UpdateRawErrorBanner
        RefreshFooter
    End If
    LoadJson = ok
End Function

' Exports the entire JSON tree (or a subtree at JsonPath) as live VBA
' Dictionary / Collection / primitive Variant compatible with LibJSON.Serialize
Public Function ExportValue(Optional ByVal JsonPath As String = "$") As Variant
    Dim idx As Long: idx = ResolveJsonPath(JsonPath)
    If idx < 0 Then
        ExportValue = Empty
        Exit Function
    End If
    Dim res As Variant
    ExportNodeIntoVariant idx, 0, res
    If IsObject(res) Then
        Set ExportValue = res
    Else
        ExportValue = res
    End If
End Function

' LibJSON.Serialize hook: allows passing CustomJsonEditor directly to LibJSON.Serialize(ed)
Public Function ToSerializable() As Variant
    If m_rootIdx < 0 Then
        ToSerializable = Null
        Exit Function
    End If
    Dim res As Variant
    ExportNodeIntoVariant m_rootIdx, 0, res
    If IsObject(res) Then
        Set ToSerializable = res
    Else
        ToSerializable = res
    End If
End Function

' Seamless late-bound interop with LibJSON.Parse / Scripting.Dictionary /
' VBA-FastDictionary / VBA.Collection / Arrays / Primitives (zero references!)
Public Function LoadValue(ByVal Value As Variant) As Boolean
    CancelActiveEdit False
    CloseAllPopups
    m_importTruncated = False
    Dim savedRoot As Long: savedRoot = m_rootIdx
    Dim newRoot As Long: newRoot = ImportVariantIntoNode(Value, -1, vbNullString, 0)
    If m_importTruncated Then
        FreeSubtree newRoot
        m_rootIdx = savedRoot
        m_isValid = False
        m_lastError = "Value exceeds maximum nesting depth (" & CStr(MAX_PARSE_DEPTH) & ") or supported array dimensions (4D)"
        m_lastErrorLine = 1
        m_lastErrorCol = 1
        m_lastErrorPos = 1
        Exit Function
    End If
    If savedRoot >= 0 Then FreeSubtree savedRoot
    m_batchDirty = False
    m_batchUndo = False
    m_batchStructChg = False
    ClearActionErrorState
    ClearUndoHistory
    ClearTableViewState
    ClearParseErrorState
    '
    m_rootIdx = newRoot
    FinalizeLoadedRoot
    LoadValue = True
End Function

Public Property Get JsonText() As String
    If m_rootIdx < 0 Then
        JsonText = vbNullString
    ElseIf m_indentSpaces > 0 Then
        JsonText = SerializeNode(m_rootIdx, True, m_indentSpaces)
    Else
        JsonText = SerializeNode(m_rootIdx, False, 0)
    End If
End Property

Public Property Let JsonText(ByVal Value As String)
    LoadJson Value
End Property

Public Function PrettyJson(Optional ByVal Indent As Long = 2) As String
    If m_rootIdx < 0 Then Exit Function
    Dim sp As Long: sp = ClampLng(Indent, 0, 8)
    PrettyJson = SerializeNode(m_rootIdx, (sp > 0), sp)
End Function

Public Function CompactJson() As String
    If m_rootIdx < 0 Then Exit Function
    CompactJson = SerializeNode(m_rootIdx, False, 0)
End Function

Public Sub Clear()
    CancelActiveEdit False
    CloseAllPopups
    ClearUndoHistory
    ResetArena
    m_batchDirty = False
    m_batchUndo = False
    m_batchStructChg = False
    m_scopeNodeIdx = -1
    m_activeViewRow = -1
    m_searchFilter = vbNullString
    m_searchMatchCount = 0
    ClearParseErrorState
    ClearSchemaErrorState
    ClearActionErrorState
    ClearTableViewState
    m_rawDirty = False
    m_bcDirty = True
    SyncSearchBoxText
    If m_rawBuilt Then SyncRawTextBoxFromAst
    RequestRefresh ProjChanged:=True, LayoutChanged:=True
    RaiseEvent Change
End Sub

Public Property Get IsValid() As Boolean
    IsValid = m_isValid
End Property

Public Property Get LastError() As String
    LastError = m_lastError
End Property

Public Property Get LastErrorLine() As Long
    LastErrorLine = m_lastErrorLine
End Property

Public Property Get LastErrorCol() As Long
    LastErrorCol = m_lastErrorCol
End Property

Public Property Get NodeCount() As Long
    NodeCount = m_nodeCount
End Property

'===============================================================================
' Public JSON Schema & Template Constraint API
'===============================================================================
Public Function LoadSchema(ByVal SchemaJson As Variant) As Boolean
    CancelActiveEdit False
    CloseAllPopups
    Dim rootObj As Object
    If IsDictionaryObject(SchemaJson) Then
        Set rootObj = SchemaJson
    Else
        Dim pr As ParseResult
        pr = LibJSON.Parse(SchemaJson, maxNestingDepth:=MAX_PARSE_DEPTH)
        If Not pr.IsValid Then
            m_schemaErrorPath = "$"
            m_schemaError = "Invalid schema JSON: " & pr.Error
            RefreshFooter
            Exit Function
        End If
        If Not IsDictionaryObject(pr.Value) Then
            m_schemaErrorPath = "$"
            m_schemaError = "Schema root must be a JSON object"
            RefreshFooter
            Exit Function
        End If
        Set rootObj = pr.Value
    End If
    '
    ' Preserve previous schema so any mid-compile failure rolls back atomically
    Dim bk As SchemaBackup
    CaptureSchemaBackup bk
    '
    On Error GoTo CompileErr
    ResetSchemaArena
    m_schemaIgnoredKeywords = vbNullString
    m_schemaRootIdx = CompileJsonSchemaDict(rootObj, vbNullString, 0)
    m_hasSchema = (m_schemaRootIdx >= 0)
    On Error GoTo 0
    If Not m_hasSchema Then GoTo RollbackSchema
    '
    ClearActionErrorState
    FinishSchemaChange
    LoadSchema = True
    Exit Function
CompileErr:
    Dim compErr As String: compErr = Err.Description
    On Error GoTo 0
RollbackSchema:
    RestoreSchemaBackup bk
    m_schemaErrorPath = "$"
    m_schemaError = IIf(LenB(compErr) > 0, "Schema compile error: " & compErr, "Schema exceeds maximum nesting depth")
    RefreshFooter
End Function

Public Function LoadSchemaTemplate(ByVal TemplateJson As Variant) As Boolean
    CancelActiveEdit False
    CloseAllPopups
    Dim tplVal As Variant
    If IsObject(TemplateJson) Or IsArray(TemplateJson) Then
        If IsObject(TemplateJson) Then
            Set tplVal = TemplateJson
        Else
            tplVal = TemplateJson
        End If
    ElseIf VarType(TemplateJson) = vbString Then
        Dim rawT As String: rawT = CStr(TemplateJson)
        If IsJsonBlank(rawT) Then Exit Function
        Dim pr As ParseResult
        pr = LibJSON.Parse(rawT, maxNestingDepth:=MAX_PARSE_DEPTH)
        If Not pr.IsValid Then Exit Function
        If IsObject(pr.Value) Then Set tplVal = pr.Value Else tplVal = pr.Value
    Else
        tplVal = TemplateJson
    End If
    '
    Dim bk As SchemaBackup
    CaptureSchemaBackup bk
    '
    On Error GoTo CompileErr
    ResetSchemaArena
    m_schemaRootIdx = CompileTemplateVariant(tplVal, vbNullString, 0, True)
    If m_schemaRootIdx >= 0 Then FinalizeTemplateSchemaNulls
    m_hasSchema = (m_schemaRootIdx >= 0)
    On Error GoTo 0
    If Not m_hasSchema Then GoTo RollbackSchema
    '
    FinishSchemaChange
    LoadSchemaTemplate = True
    Exit Function
CompileErr:
    On Error GoTo 0
RollbackSchema:
    RestoreSchemaBackup bk
End Function

Public Function LockSchemaFromData() As Boolean
    If m_rootIdx < 0 Then Exit Function
    CancelActiveEdit True
    CloseAllPopups
    Dim liveVal As Variant
    ExportNodeIntoVariant m_rootIdx, 0, liveVal
    '
    Dim bk As SchemaBackup
    CaptureSchemaBackup bk
    '
    On Error GoTo CompileErr
    ResetSchemaArena
    m_schemaRootIdx = CompileTemplateVariant(liveVal, vbNullString, 0, False)
    If m_schemaRootIdx >= 0 Then FinalizeTemplateSchemaNulls
    m_hasSchema = (m_schemaRootIdx >= 0)
    On Error GoTo 0
    If Not m_hasSchema Then GoTo RollbackSchema
    '
    FinishSchemaChange
    LockSchemaFromData = True
    Exit Function
CompileErr:
    On Error GoTo 0
RollbackSchema:
    RestoreSchemaBackup bk
End Function

Public Sub ClearSchema()
    If Not m_hasSchema And LenB(m_schemaError) = 0 Then Exit Sub
    CancelActiveEdit False
    CloseAllPopups
    ResetSchemaArena
    FinishSchemaChange
End Sub

Private Sub CaptureSchemaBackup(ByRef bk As SchemaBackup)
    bk.Count = m_schemaCount
    bk.cap = m_schemaCap
    bk.RootIdx = m_schemaRootIdx
    bk.HasSchema = m_hasSchema
    bk.errMsg = m_schemaError
    bk.errPath = m_schemaErrorPath
    bk.ignoredKw = m_schemaIgnoredKeywords
    bk.HasNodes = (m_schemaCap > 0)
    If bk.HasNodes Then bk.Nodes = m_schemaNodes
End Sub

Private Sub RestoreSchemaBackup(ByRef bk As SchemaBackup)
    ResetSchemaArena
    If bk.HasNodes Then m_schemaNodes = bk.Nodes
    m_schemaCount = bk.Count
    m_schemaCap = bk.cap
    m_schemaRootIdx = bk.RootIdx
    m_hasSchema = bk.HasSchema
    m_schemaError = bk.errMsg
    m_schemaErrorPath = bk.errPath
    m_schemaIgnoredKeywords = bk.ignoredKw
End Sub

Private Sub FinishSchemaChange()
    SyncSchemaValidationAfterChange
    RebuildProjection
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Sub

Public Property Get HasSchema() As Boolean
    HasSchema = m_hasSchema
End Property

Public Property Get SchemaError() As String
    SchemaError = m_schemaError
End Property

Public Property Get SchemaErrorPath() As String
    SchemaErrorPath = m_schemaErrorPath
End Property

Public Property Get SchemaIgnoredKeywords() As String
    SchemaIgnoredKeywords = m_schemaIgnoredKeywords
End Property

Public Property Get LastValidationError() As String
    LastValidationError = m_lastActionError
End Property

Public Function ValidateAgainstSchema(Optional ByRef ErrorPath As String = vbNullString _
                                    , Optional ByRef ErrorMessage As String = vbNullString) As Boolean
    ErrorPath = vbNullString
    ErrorMessage = vbNullString
    If Not m_hasSchema Or m_schemaRootIdx < 0 Then
        ClearSchemaErrorState
        ValidateAgainstSchema = True
        Exit Function
    End If
    If m_rootIdx < 0 Then
        ErrorPath = "$"
        ErrorMessage = "Document is empty"
        m_schemaErrorPath = ErrorPath
        m_schemaError = ErrorMessage
        ValidateAgainstSchema = False
        Exit Function
    End If
    Dim ok As Boolean
    ok = ValidateAstAgainstSchema(m_rootIdx, m_schemaRootIdx, "$", ErrorPath, ErrorMessage)
    If ok Then
        ClearSchemaErrorState
    Else
        m_schemaErrorPath = ErrorPath
        m_schemaError = ErrorMessage
    End If
    ValidateAgainstSchema = ok
End Function

'===============================================================================
' Public JSONPath Query & Mutation API
'===============================================================================
Public Function PathExists(ByVal JsonPath As String) As Boolean
    PathExists = (ResolveJsonPath(JsonPath) >= 0)
End Function

Public Function GetNodeType(ByVal JsonPath As String) As jeNodeType
    Dim idx As Long: idx = ResolveJsonPath(JsonPath)
    If idx < 0 Then
        GetNodeType = jeNull
    Else
        GetNodeType = m_nodes(idx).NodeType
    End If
End Function

Public Function GetValue(ByVal JsonPath As String _
                       , Optional ByVal DefaultValue As Variant = Empty) As Variant
    Dim idx As Long: idx = ResolveJsonPath(JsonPath)
    If idx < 0 Then
        If IsObject(DefaultValue) Then
            Set GetValue = DefaultValue
        Else
            GetValue = DefaultValue
        End If
        Exit Function
    End If
    GetValue = GetNodeScalarVariant(idx)
End Function

Public Function GetSubtreeJson(ByVal JsonPath As String _
                             , Optional ByVal pretty As Boolean = True) As String
    Dim idx As Long: idx = ResolveJsonPath(JsonPath)
    If idx < 0 Then Exit Function
    GetSubtreeJson = SerializeNode(idx, pretty, IIf(pretty, MaxLng(m_indentSpaces, 2), 0))
End Function

Public Function SetValue(ByVal JsonPath As String _
                       , ByVal Value As Variant _
                       , Optional ByVal explicitType As Long = -1) As Boolean
    If explicitType < -1 Or explicitType > jeArray Then Exit Function
    CancelActiveEdit True
    CloseAllPopups
    If m_viewMode = jeViewRaw And m_rawDirty And Not m_readOnly And m_allowRawEdit Then
        If Not ApplyRawTextChanges(False) Then Exit Function
    End If
    Dim idx As Long: idx = ResolveJsonPath(JsonPath)
    If idx < 0 Then Exit Function
    Dim curDepth As Long: curDepth = GetNodeDepth(idx)
    If IsContainerMutationValue(Value, explicitType) And curDepth >= MAX_PARSE_DEPTH Then Exit Function
    Dim oldType As jeNodeType: oldType = m_nodes(idx).NodeType
    Dim oldText As String: oldText = FormatNodeValuePlain(idx)
    Dim focusIdx As Long: focusIdx = idx
    Dim wasScopeOrAnc As Boolean: wasScopeOrAnc = IsNodeAncestorOrSame(idx, m_scopeNodeIdx)
    Dim prevScopePath As String: prevScopePath = Me.ScopePath
    Dim scopeChanged As Boolean
    If ShouldUseContainerImport(Value, explicitType) Then
        Dim keepKey As String: keepKey = m_nodes(idx).keyName
        Dim pIdx As Long: pIdx = m_nodes(idx).parentIdx
        m_importTruncated = False
        Dim newNd As Long: newNd = ImportVariantIntoNode(Value, -1, keepKey, curDepth)
        If m_importTruncated Then
            FreeSubtree newNd
            Exit Function
        End If
        PushUndoSnapshot
        If pIdx < 0 Then
            FreeSubtree m_rootIdx
            m_rootIdx = newNd
            m_scopeNodeIdx = newNd
            m_nodes(newNd).Expanded = True
            ClearTableViewState
            scopeChanged = (StrComp(prevScopePath, Me.ScopePath, vbBinaryCompare) <> 0)
        Else
            InsertSiblingAfter idx, newNd
            DetachNode idx
            FreeSubtree idx
            If wasScopeOrAnc Then
                ClearTableViewState
                If idx = m_scopeNodeIdx And (m_nodes(newNd).NodeType = jeObject Or m_nodes(newNd).NodeType = jeArray) Then
                    m_scopeNodeIdx = newNd
                    m_nodes(newNd).Expanded = True
                Else
                    m_scopeNodeIdx = m_rootIdx
                    scopeChanged = True
                End If
            End If
        End If
        focusIdx = newNd
    Else
        PushUndoSnapshot
        ApplyVariantToNode idx, Value, explicitType
        If wasScopeOrAnc And (m_nodes(idx).NodeType <> oldType Or explicitType = jeObject Or explicitType = jeArray) Then
            ClearTableViewState
            If (m_nodes(idx).NodeType <> jeObject And m_nodes(idx).NodeType <> jeArray) Or (idx <> m_scopeNodeIdx And (explicitType = jeObject Or explicitType = jeArray)) Then
                m_scopeNodeIdx = m_rootIdx
            End If
            If StrComp(prevScopePath, Me.ScopePath, vbBinaryCompare) <> 0 Then scopeChanged = True
        End If
    End If
    Dim evPath As String: evPath = GetNodeJsonPath(focusIdx)
    Dim evType As jeNodeType: evType = m_nodes(focusIdx).NodeType
    Dim newText As String: newText = FormatNodeValuePlain(focusIdx)
    Dim structChg As Boolean: structChg = (oldType <> evType) Or (oldType = jeObject) Or (oldType = jeArray)
    AfterAstMutated focusIdx, structChg
    If scopeChanged Then RaiseEvent ViewModeChanged(m_viewMode, Me.ScopePath)
    RaiseEvent NodeEdited(evPath, oldText, newText, evType)
    SetValue = True
End Function

Public Function AddChild(ByVal parentPath As String _
                       , ByVal keyName As String _
                       , ByVal Value As Variant _
                       , Optional ByVal explicitType As Long = -1) As String
    If explicitType < -1 Or explicitType > jeArray Then Exit Function
    CancelActiveEdit True
    CloseAllPopups
    If m_viewMode = jeViewRaw And m_rawDirty And Not m_readOnly And m_allowRawEdit Then
        If Not ApplyRawTextChanges(False) Then Exit Function
    End If
    Dim pIdx As Long: pIdx = ResolveJsonPath(parentPath)
    If pIdx < 0 Then Exit Function
    Dim pt As jeNodeType: pt = m_nodes(pIdx).NodeType
    If pt <> jeObject And pt <> jeArray Then Exit Function
    Dim childDepth As Long: childDepth = GetNodeDepth(pIdx) + 1
    If childDepth > MAX_PARSE_DEPTH Then Exit Function
    If IsContainerMutationValue(Value, explicitType) And childDepth >= MAX_PARSE_DEPTH Then Exit Function
    '
    Dim childKey As String
    If pt = jeObject Then
        childKey = MakeUniqueKey(pIdx, IIf(LenB(keyName) > 0, keyName, "newKey"))
    End If
    Dim cIdx As Long
    If ShouldUseContainerImport(Value, explicitType) Then
        m_importTruncated = False
        cIdx = ImportVariantIntoNode(Value, -1, childKey, childDepth)
        If m_importTruncated Then
            FreeSubtree cIdx
            Exit Function
        End If
        PushUndoSnapshot
        AppendChildNode pIdx, cIdx
    Else
        PushUndoSnapshot
        cIdx = AllocNode(jeString)
        ApplyVariantToNode cIdx, Value, explicitType
        m_nodes(cIdx).keyName = childKey
        AppendChildNode pIdx, cIdx
    End If
    m_nodes(pIdx).Expanded = True
    Dim resPath As String: resPath = GetNodeJsonPath(cIdx)
    AfterAstMutated cIdx, True
    AddChild = resPath
End Function

Private Function IsContainerMutationValue(ByRef val As Variant, ByVal explicitType As Long) As Boolean
    If explicitType = jeObject Or explicitType = jeArray Then
        IsContainerMutationValue = True
    ElseIf explicitType < 0 Then
        If IsArray(val) Or IsDictionaryObject(val) Then
            IsContainerMutationValue = True
        ElseIf IsObject(val) Then
            If Not val Is Nothing Then IsContainerMutationValue = (TypeOf val Is VBA.Collection)
        End If
    End If
End Function

Private Function ShouldUseContainerImport(ByRef val As Variant, ByVal explicitType As Long) As Boolean
    If explicitType < 0 Then
        ShouldUseContainerImport = IsObject(val) Or IsArray(val)
    ElseIf explicitType = jeObject Then
        ShouldUseContainerImport = IsDictionaryObject(val)
    ElseIf explicitType = jeArray Then
        If IsArray(val) Then
            ShouldUseContainerImport = True
        ElseIf IsObject(val) Then
            If Not val Is Nothing Then ShouldUseContainerImport = (TypeOf val Is VBA.Collection)
        End If
    End If
End Function

Public Function DeletePath(ByVal JsonPath As String) As Boolean
    CancelActiveEdit True
    CloseAllPopups
    If m_viewMode = jeViewRaw And m_rawDirty And Not m_readOnly And m_allowRawEdit Then
        If Not ApplyRawTextChanges(False) Then Exit Function
    End If
    Dim idx As Long: idx = ResolveJsonPath(JsonPath)
    If idx < 0 Or idx = m_rootIdx Then Exit Function
    PushUndoSnapshot
    Dim nextSel As Long: nextSel = FindNeighborAfterDelete(idx)
    Dim resetScope As Boolean: resetScope = IsNodeAncestorOrSame(idx, m_scopeNodeIdx)
    If resetScope Then
        m_scopeNodeIdx = m_rootIdx
        ClearTableViewState
    End If
    DetachNode idx
    FreeSubtree idx
    AfterAstMutated nextSel, True
    If resetScope Then RaiseEvent ViewModeChanged(m_viewMode, Me.ScopePath)
    DeletePath = True
End Function

Public Function SelectPath(ByVal JsonPath As String) As Boolean
    CancelActiveEdit True
    CloseAllPopups
    If m_viewMode = jeViewRaw And m_rawDirty And Not m_readOnly And m_allowRawEdit Then
        If Not ApplyRawTextChanges(True) Then Exit Function
    End If
    Dim idx As Long: idx = ResolveJsonPath(JsonPath)
    If idx < 0 Then Exit Function
    '
    ' Fast path: if already in Table mode and idx is directly selectable as a visible row/cell, keep Table intact!
    If m_dirtyProjection Then
        RebuildProjection
        m_dirtyProjection = False
    End If
    Dim vRow As Long
    If m_viewMode = jeViewTable Then
        vRow = FindViewRowForNode(idx)
        If vRow >= 0 Then
            Dim tblCol As Long: tblCol = -1
            If m_tblRowNodes(vRow) = idx Then
                If m_tblIsObjectPropTable Then
                    tblCol = 2
                ElseIf m_tblIsPrimitiveArray Then
                    tblCol = 1
                Else
                    tblCol = 0
                End If
            ElseIf (Not m_tblIsObjectPropTable) And (Not m_tblIsPrimitiveArray) And Not m_tblColMap Is Nothing Then
                If m_nodes(idx).parentIdx = m_tblRowNodes(vRow) And m_tblColMap.Exists(m_nodes(idx).keyName) Then
                    tblCol = CLng(m_tblColMap(m_nodes(idx).keyName))
                End If
            End If
            If tblCol >= 0 And tblCol < m_tblColCount Then
                m_activeViewRow = vRow
                m_activeCol = tblCol
                InvalidatePoolCaches
                RequestRefresh ProjChanged:=False, LayoutChanged:=False
                If m_updateDepth = 0 And m_isInitialized Then
                    EnsureRowVisible vRow
                    EnsureColVisible tblCol
                End If
                RaiseSelectionChanged
                SelectPath = True
                Exit Function
            End If
        End If
    End If
    '
    ' Verify active SearchFilter does not hide idx before mutating scope/viewMode/filters
    Dim qCheck As String: qCheck = LCase$(Trim$(m_searchFilter))
    If LenB(qCheck) > 0 Then
        If Not NodeMatchesFlatSearch(idx, qCheck) Then Exit Function
    End If
    '
    Dim prevMode As jeViewMode: prevMode = m_viewMode
    Dim prevScope As Long: prevScope = m_scopeNodeIdx
    If m_viewMode = jeViewTable Or m_viewMode = jeViewRaw Then
        m_viewMode = jeViewTree
        m_scopeNodeIdx = m_rootIdx
        ClearTableViewState
    ElseIf Not IsNodeAncestorOrSame(m_scopeNodeIdx, idx) Then
        m_scopeNodeIdx = m_rootIdx
        ClearTableViewState
    End If
    ExpandAncestorsOf idx
    RebuildProjection
    m_dirtyProjection = False
    vRow = FindViewRowForNode(idx)
    If vRow >= 0 Then
        m_activeViewRow = vRow
        If m_viewMode = jeViewTree Then m_activeCol = 2
        InvalidatePoolCaches
        RequestRefresh ProjChanged:=False, LayoutChanged:=True
        If m_updateDepth = 0 And m_isInitialized Then EnsureRowVisible vRow
        If prevMode <> m_viewMode Or prevScope <> m_scopeNodeIdx Then
            RaiseEvent ViewModeChanged(m_viewMode, Me.ScopePath)
        End If
        RaiseSelectionChanged
        SelectPath = True
    End If
End Function

'===============================================================================
' Public View Mode, Navigation, Search, Expand/Collapse & Undo/Redo API
'===============================================================================
Public Property Get ViewMode() As jeViewMode
    ViewMode = m_viewMode
End Property

Public Property Let ViewMode(ByVal Value As jeViewMode)
    SwitchViewMode Value, -1
End Property

Public Property Get ScopePath() As String
    If m_scopeNodeIdx < 0 Then
        ScopePath = "$"
    Else
        ScopePath = GetNodeJsonPath(m_scopeNodeIdx)
    End If
End Property

Public Function DrillToPath(ByVal JsonPath As String _
                          , Optional ByVal openAsTable As Boolean = True) As Boolean
    CancelActiveEdit True
    CloseAllPopups
    If m_viewMode = jeViewRaw And m_rawDirty And Not m_readOnly And m_allowRawEdit Then
        If Not ApplyRawTextChanges(True) Then Exit Function
    End If
    Dim idx As Long: idx = ResolveJsonPath(JsonPath)
    If idx < 0 Then Exit Function
    Dim nt As jeNodeType: nt = m_nodes(idx).NodeType
    If nt <> jeObject And nt <> jeArray Then Exit Function
    m_nodes(idx).Expanded = True
    Dim targetMode As jeViewMode
    If openAsTable Then
        targetMode = jeViewTable
    Else
        targetMode = jeViewTree
    End If
    SwitchViewMode targetMode, idx
    DrillToPath = (m_viewMode = targetMode)
End Function

Public Function NavigateUp() As Boolean
    If m_viewMode = jeViewRaw Then Exit Function
    If m_scopeNodeIdx < 0 Or m_scopeNodeIdx = m_rootIdx Then Exit Function
    CancelActiveEdit True
    CloseAllPopups
    Dim parentIdx As Long: parentIdx = m_nodes(m_scopeNodeIdx).parentIdx
    If parentIdx < 0 Then parentIdx = m_rootIdx
    Dim prevScope As Long: prevScope = m_scopeNodeIdx
    m_scopeNodeIdx = parentIdx
    m_nodes(parentIdx).Expanded = True
    ClearTableViewState
    If m_viewMode = jeViewTable Then
        If Not IsArrayOfObjects(parentIdx) And m_nodes(parentIdx).NodeType = jeObject Then
            m_viewMode = jeViewTree
        End If
    End If
    RebuildProjection
    Dim vr As Long: vr = FindViewRowForNode(prevScope)
    If vr >= 0 Then m_activeViewRow = vr Else m_activeViewRow = IIf(GetViewRowCount() > 0, 0, -1)
    ResetViewportScroll
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
    If m_activeViewRow >= 0 And m_updateDepth = 0 And m_isInitialized Then EnsureRowVisible m_activeViewRow
    RaiseEvent ViewModeChanged(m_viewMode, Me.ScopePath)
    RaiseSelectionChanged
    NavigateUp = True
End Function

Public Sub SortBy(ByVal col As Long _
                , Optional ByVal Direction As jeSortDirection = jeSortAscending _
                , Optional ByVal AppendMultiSort As Boolean = False)
    If m_viewMode <> jeViewTable Then Exit Sub
    If col < 0 Or col >= m_tblColCount Then Exit Sub
    CancelActiveEdit True
    CloseAllPopups
    ApplyTableSortRule col, Direction, AppendMultiSort
End Sub

Public Sub ClearSort()
    If m_tblSortCount = 0 Then Exit Sub
    CancelActiveEdit True
    CloseAllPopups
    Dim prevActNd As Long: prevActNd = GetActiveNodeIndex()
    ClearTableSortRules
    If m_viewMode = jeViewTable Then
        RebuildProjection
        InvalidatePoolCaches
        RequestRefresh ProjChanged:=False, LayoutChanged:=False
        If GetActiveNodeIndex() <> prevActNd Then RaiseSelectionChanged
    End If
End Sub

Public Function GetColumnSortDirection(ByVal col As Long) As jeSortDirection
    GetColumnSortDirection = GetTableSortDirection(col)
End Function

Public Property Get SortCount() As Long
    SortCount = m_tblSortCount
End Property

Public Sub FilterColumn(ByVal col As Long _
                      , ByVal MatchValue As String _
                      , Optional ByVal isExclude As Boolean = False)
    If m_viewMode <> jeViewTable Then Exit Sub
    If col < 0 Or col >= m_tblColCount Then Exit Sub
    CancelActiveEdit True
    CloseAllPopups
    ApplyQuickTableCellFilter col, MatchValue, (LenB(MatchValue) = 0), isExclude
End Sub

Public Sub ClearColumnFilter(ByVal col As Long)
    If m_viewMode <> jeViewTable Then Exit Sub
    If col < 0 Or col >= m_tblColCount Then Exit Sub
    CancelActiveEdit True
    CloseAllPopups
    ClearSingleTableColFilter col
End Sub

Public Sub ClearFilters()
    If Not HasAnyActiveFilter() Then Exit Sub
    CancelActiveEdit True
    CloseAllPopups
    ClearAllFiltersAction
End Sub

Public Property Get HasActiveFilters() As Boolean
    HasActiveFilters = HasAnyActiveFilter()
End Property

Public Property Get ColumnFilterCount() As Long
    ColumnFilterCount = m_tblColFilterCount
End Property

Public Sub AddContextMenuItem(ByVal ActionKey As String _
                            , ByVal Caption As String _
                            , Optional ByVal BeginGroup As Boolean = False _
                            , Optional ByVal ShortcutText As String = vbNullString)
    AddCtxItem ActionKey, Caption, ShortcutText, BeginGroup, True
End Sub

Public Property Get SelectedPath() As String
    Dim idx As Long: idx = GetActiveNodeIndex()
    If idx < 0 Then
        SelectedPath = vbNullString
    Else
        SelectedPath = GetNodeJsonPath(idx)
    End If
End Property

Public Property Get SelectedKey() As String
    Dim idx As Long: idx = GetActiveNodeIndex()
    If idx < 0 Then Exit Property
    If m_nodes(idx).parentIdx >= 0 Then
        If m_nodes(m_nodes(idx).parentIdx).NodeType = jeArray Then
            SelectedKey = "[" & CStr(m_nodes(idx).ArrayIndex) & "]"
        Else
            SelectedKey = m_nodes(idx).keyName
        End If
    Else
        SelectedKey = "$"
    End If
End Property

Public Property Get SelectedValue() As Variant
    Dim idx As Long: idx = GetActiveNodeIndex()
    If idx < 0 Then
        SelectedValue = Empty
    Else
        SelectedValue = GetNodeScalarVariant(idx)
    End If
End Property

Public Property Get SelectedType() As jeNodeType
    Dim idx As Long: idx = GetActiveNodeIndex()
    If idx < 0 Then
        SelectedType = jeNull
    Else
        SelectedType = m_nodes(idx).NodeType
    End If
End Property

Public Sub ExpandAll()
    If m_rootIdx < 0 Then Exit Sub
    CancelActiveEdit True
    CloseAllPopups
    Dim prevActNd As Long: prevActNd = GetActiveNodeIndex()
    SetSubtreeExpanded m_rootIdx, True
    RebuildProjection
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
    If GetActiveNodeIndex() <> prevActNd Then RaiseSelectionChanged
End Sub

Public Sub CollapseAll()
    If m_rootIdx < 0 Then Exit Sub
    CancelActiveEdit True
    CloseAllPopups
    Dim prevActNd As Long: prevActNd = GetActiveNodeIndex()
    SetSubtreeExpanded m_rootIdx, False
    m_nodes(m_rootIdx).Expanded = True
    If m_scopeNodeIdx >= 0 Then m_nodes(m_scopeNodeIdx).Expanded = True
    RebuildProjection
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
    If GetActiveNodeIndex() <> prevActNd Then RaiseSelectionChanged
End Sub

Public Sub ExpandToDepth(ByVal maxDepth As Long)
    If m_rootIdx < 0 Then Exit Sub
    CancelActiveEdit True
    CloseAllPopups
    Dim prevActNd As Long: prevActNd = GetActiveNodeIndex()
    ExpandSubtreeToDepth m_rootIdx, 0, MaxLng(0, maxDepth)
    RebuildProjection
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
    If GetActiveNodeIndex() <> prevActNd Then RaiseSelectionChanged
End Sub

Public Property Get SearchFilter() As String
    SearchFilter = m_searchFilter
End Property

Public Property Let SearchFilter(ByVal Value As String)
    If m_searchFilter = Value Then Exit Property
    m_searchFilter = Value
    SyncSearchBoxText
    ApplySearchFilterLive
End Property

Public Property Get CanUndo() As Boolean
    CanUndo = (m_undoCount > 0) And (Not m_readOnly)
End Property

Public Property Get CanRedo() As Boolean
    CanRedo = (m_redoCount > 0) And (Not m_readOnly)
End Property

Public Function Undo() As Boolean
    If m_readOnly Or m_undoCount <= 0 Or Not m_undoAlloc Then Exit Function
    CancelActiveEdit False
    CloseAllPopups
    '
    ' Save current state at m_undoHead for Redo
    m_undoRing(m_undoHead) = CaptureUndoSnapshot()
    m_undoHead = (m_undoHead - 1 + MAX_UNDO_STEPS) Mod MAX_UNDO_STEPS
    m_undoCount = m_undoCount - 1
    m_redoCount = MinLng(m_redoCount + 1, MAX_UNDO_STEPS - 1)
    '
    Dim snap As UndoSnapshot: snap = m_undoRing(m_undoHead)
    RestoreUndoSnapshot snap
    Undo = True
End Function

Public Function Redo() As Boolean
    If m_readOnly Or m_redoCount <= 0 Or Not m_undoAlloc Then Exit Function
    CancelActiveEdit False
    CloseAllPopups
    '
    m_undoHead = (m_undoHead + 1) Mod MAX_UNDO_STEPS
    m_undoCount = MinLng(m_undoCount + 1, MAX_UNDO_STEPS - 1)
    m_redoCount = m_redoCount - 1
    '
    Dim snap As UndoSnapshot: snap = m_undoRing(m_undoHead)
    RestoreUndoSnapshot snap
    Redo = True
End Function

Public Sub ClearUndoHistory()
    m_undoHead = 0
    m_undoCount = 0
    m_redoCount = 0
    If m_undoAlloc Then
        Erase m_undoRing
        m_undoAlloc = False
    End If
End Sub

'===============================================================================
' Public Configuration & Theme Properties
'===============================================================================
Public Property Get HostFrame() As MSForms.Frame
    Set HostFrame = m_hostFrame
End Property

Public Property Get BodyFrame() As MSForms.Frame
    Set BodyFrame = m_bodyFrame
End Property

Public Property Get ReadOnly() As Boolean
    ReadOnly = m_readOnly
End Property

Public Property Let ReadOnly(ByVal Value As Boolean)
    If m_readOnly = Value Then Exit Property
    m_readOnly = Value
    If m_readOnly Then
        If m_editState.Active Then CancelActiveEdit False
        CloseAllPopups
        If m_rawDirty Then
            m_rawDirty = False
            If m_viewMode = jeViewRaw And m_rawBuilt Then SyncRawTextBoxFromAst
        End If
    End If
    If Not m_rawTextBox Is Nothing Then m_rawTextBox.Locked = m_readOnly Or (Not m_allowRawEdit)
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Property

Public Property Get AllowRawEdit() As Boolean
    AllowRawEdit = m_allowRawEdit
End Property

Public Property Let AllowRawEdit(ByVal Value As Boolean)
    m_allowRawEdit = Value
    If Not Value And m_rawDirty Then
        m_rawDirty = False
        If m_viewMode = jeViewRaw And m_rawBuilt Then SyncRawTextBoxFromAst
    End If
    If Not m_rawTextBox Is Nothing Then m_rawTextBox.Locked = m_readOnly Or (Not m_allowRawEdit)
End Property

Public Property Get ShowToolbar() As Boolean
    ShowToolbar = m_showToolbar
End Property

Public Property Let ShowToolbar(ByVal Value As Boolean)
    If m_showToolbar = Value Then Exit Property
    m_showToolbar = Value
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Property

Public Property Get ToolbarItems() As jeToolbarItems
    ToolbarItems = m_toolbarItems
End Property

Public Property Let ToolbarItems(ByVal Value As jeToolbarItems)
    If m_toolbarItems = Value Then Exit Property
    m_toolbarItems = Value
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Property

Public Property Get ShowBreadcrumb() As Boolean
    ShowBreadcrumb = m_showBreadcrumb
End Property

Public Property Let ShowBreadcrumb(ByVal Value As Boolean)
    If m_showBreadcrumb = Value Then Exit Property
    m_showBreadcrumb = Value
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Property

Public Property Get ShowHeaders() As Boolean
    ShowHeaders = m_showHeaders
End Property

Public Property Let ShowHeaders(ByVal Value As Boolean)
    If m_showHeaders = Value Then Exit Property
    m_showHeaders = Value
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Property

Public Property Get ShowFooter() As Boolean
    ShowFooter = m_showFooter
End Property

Public Property Let ShowFooter(ByVal Value As Boolean)
    If m_showFooter = Value Then Exit Property
    m_showFooter = Value
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Property

Public Property Get EnableContextMenu() As Boolean
    EnableContextMenu = m_enableContextMenu
End Property

Public Property Let EnableContextMenu(ByVal Value As Boolean)
    m_enableContextMenu = Value
    If Not Value And m_ctxOpen Then CloseContextMenu
End Property

Public Property Get IndentSpaces() As Long
    IndentSpaces = m_indentSpaces
End Property

Public Property Let IndentSpaces(ByVal Value As Long)
    m_indentSpaces = ClampLng(Value, 0, 16)
    If m_viewMode = jeViewRaw And m_rawBuilt And Not m_rawDirty Then
        SyncRawTextBoxFromAst
    End If
End Property

Public Property Get EscapeNonASCII() As Boolean
    EscapeNonASCII = m_escapeNonASCII
End Property

Public Property Let EscapeNonASCII(ByVal Value As Boolean)
    If m_escapeNonASCII = Value Then Exit Property
    m_escapeNonASCII = Value
    If m_viewMode = jeViewRaw And m_rawBuilt And Not m_rawDirty Then
        SyncRawTextBoxFromAst
    End If
End Property

Public Property Get RowHeight() As Single
    RowHeight = m_rowHeight
End Property

Public Property Let RowHeight(ByVal Value As Single)
    Dim nh As Single: nh = SnapY(ClampSng(Value, 15!, 48!))
    m_customRowHeight = True
    If Abs(m_rowHeight - nh) < 0.01! Then Exit Property
    m_rowHeight = nh
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Property

Public Property Get FontName() As String
    FontName = m_fontName
End Property

Public Property Let FontName(ByVal Value As String)
    If LenB(Value) = 0 Or m_fontName = Value Then Exit Property
    m_fontName = Value
    RecalcMetricsFromFont
    SyncAllFonts
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Property

Public Property Get FontSize() As Single
    FontSize = m_fontSize
End Property

Public Property Let FontSize(ByVal Value As Single)
    Dim sz As Single: sz = ClampSng(Value, 7!, 18!)
    If Abs(m_fontSize - sz) < 0.01! Then Exit Property
    m_fontSize = sz
    RecalcMetricsFromFont
    SyncAllFonts
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Property

Public Property Get BackColor() As Long
    BackColor = m_backColor
End Property

Public Property Let BackColor(ByVal Value As Long)
    m_backColor = Value
    If Not m_bodyFrame Is Nothing Then m_bodyFrame.BackColor = m_backColor
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=False
End Property

Public Property Get AlternateRowColor() As Long
    AlternateRowColor = m_altRowColor
End Property

Public Property Let AlternateRowColor(ByVal Value As Long)
    m_altRowColor = Value
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=False
End Property

Public Property Get ForeColor() As Long
    ForeColor = m_foreColor
End Property

Public Property Let ForeColor(ByVal Value As Long)
    m_foreColor = Value
    m_clrKey = Value
    If Not m_searchBox Is Nothing Then m_searchBox.ForeColor = Value
    If Not m_rawTextBox Is Nothing Then m_rawTextBox.ForeColor = Value
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=False
End Property

Public Property Get HeaderBackColor() As Long
    HeaderBackColor = m_headerBackColor
End Property

Public Property Let HeaderBackColor(ByVal Value As Long)
    m_headerBackColor = Value
    If Not m_headerFrame Is Nothing Then m_headerFrame.BackColor = Value
    If Not m_headerBg Is Nothing Then m_headerBg.BackColor = Value
    If Not m_headerCornerBg Is Nothing Then m_headerCornerBg.BackColor = Value
    If Not m_toolbarFrame Is Nothing Then m_toolbarFrame.BackColor = Value
    If Not m_toolbarBg Is Nothing Then m_toolbarBg.BackColor = Value
    RequestRefresh ProjChanged:=False, LayoutChanged:=False
End Property

Public Property Get HeaderForeColor() As Long
    HeaderForeColor = m_headerForeColor
End Property

Public Property Let HeaderForeColor(ByVal Value As Long)
    m_headerForeColor = Value
    RequestRefresh ProjChanged:=False, LayoutChanged:=False
End Property

Public Property Get GridLineColor() As Long
    GridLineColor = m_gridLineColor
End Property

Public Property Let GridLineColor(ByVal Value As Long)
    m_gridLineColor = Value
    If Not m_toolbarLine Is Nothing Then m_toolbarLine.BackColor = Value
    If Not m_pathLine Is Nothing Then m_pathLine.BackColor = Value
    If Not m_headerLine Is Nothing Then m_headerLine.BackColor = Value
    If Not m_footerLine Is Nothing Then m_footerLine.BackColor = Value
    If Not m_rawBarLine Is Nothing Then m_rawBarLine.BackColor = Value
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Property

Public Property Get SelectionColor() As Long
    SelectionColor = m_selectionColor
End Property

Public Property Let SelectionColor(ByVal Value As Long)
    m_selectionColor = Value
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=False
End Property

Public Property Get SelectionForeColor() As Long
    SelectionForeColor = m_selectionForeColor
End Property

Public Property Let SelectionForeColor(ByVal Value As Long)
    m_selectionForeColor = Value
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=False
End Property

Public Property Get HoverColor() As Long
    HoverColor = m_hoverColor
End Property

Public Property Let HoverColor(ByVal Value As Long)
    m_hoverColor = Value
    RequestRefresh ProjChanged:=False, LayoutChanged:=False
End Property

Public Property Get FooterBackColor() As Long
    FooterBackColor = m_footerBackColor
End Property

Public Property Let FooterBackColor(ByVal Value As Long)
    m_footerBackColor = Value
    If Not m_footerFrame Is Nothing Then m_footerFrame.BackColor = Value
    If Not m_footerBg Is Nothing Then m_footerBg.BackColor = Value
    RequestRefresh ProjChanged:=False, LayoutChanged:=False
End Property

Public Property Get FooterForeColor() As Long
    FooterForeColor = m_footerForeColor
End Property

Public Property Let FooterForeColor(ByVal Value As Long)
    m_footerForeColor = Value
    If Not m_footerLeftLbl Is Nothing Then m_footerLeftLbl.ForeColor = Value
    If Not m_emptyLabel Is Nothing Then m_emptyLabel.ForeColor = Value
    If Not m_searchIcon Is Nothing Then m_searchIcon.ForeColor = Value
    If Not m_searchClearLbl Is Nothing Then m_searchClearLbl.ForeColor = Value
    RequestRefresh ProjChanged:=False, LayoutChanged:=False
End Property

Public Property Get Enabled() As Boolean
    Enabled = m_enabled
End Property

Public Property Let Enabled(ByVal Value As Boolean)
    m_enabled = Value
    If Not m_hostFrame Is Nothing Then m_hostFrame.Enabled = Value
End Property

Public Property Get Tag() As String
    Tag = m_tag
End Property

Public Property Let Tag(ByVal Value As String)
    m_tag = Value
End Property

'===============================================================================
' Arena-Based JSON AST Engine (Zero Child Classes, Zero Circular References)
'===============================================================================
Private Sub ResetArena()
    m_nodeCount = 0
    m_nodeHighWater = 0
    m_freeCount = 0
    m_rootIdx = -1
    m_scopeNodeIdx = -1
    m_tblBuiltScopeIdx = -1
    m_treeCol2CustomMinW = 0!
    m_treeRowCount = 0
    m_tblRowCount = 0
    m_tblColCount = 0
    m_bcDirty = True
    If m_nodeCap > 0 Then
        Erase m_nodes
        m_nodeCap = 0
    End If
    If m_freeCap > 0 Then
        Erase m_freeList
        m_freeCap = 0
    End If
End Sub

Private Function AllocNode(ByVal nType As jeNodeType) As Long
    Dim idx As Long
    If m_freeCount > 0 Then
        m_freeCount = m_freeCount - 1
        idx = m_freeList(m_freeCount)
    Else
        If m_nodeHighWater >= m_nodeCap Then
            Dim newCap As Long
            If m_nodeCap = 0 Then newCap = 64 Else newCap = m_nodeCap * 2
            ReDim Preserve m_nodes(0 To newCap - 1)
            m_nodeCap = newCap
        End If
        idx = m_nodeHighWater
        m_nodeHighWater = m_nodeHighWater + 1
    End If
    '
    With m_nodes(idx)
        .Alive = True
        .NodeType = nType
        .keyName = vbNullString
        .strVal = vbNullString
        .numVal = 0#
        .IsExactDecimal = False
        .BoolVal = False
        .parentIdx = -1
        .FirstChildIdx = -1
        .LastChildIdx = -1
        .PrevSibIdx = -1
        .NextSibIdx = -1
        .ChildCount = 0
        .Expanded = False
        .SearchMatch = False
        .SearchAncestor = False
        .ArrayIndex = 0
    End With
    m_nodeCount = m_nodeCount + 1
    AllocNode = idx
End Function

Private Sub FreeNodeSingle(ByVal idx As Long)
    If idx < 0 Or idx >= m_nodeCap Then Exit Sub
    If Not m_nodes(idx).Alive Then Exit Sub
    m_nodes(idx).Alive = False
    m_nodes(idx).keyName = vbNullString
    m_nodes(idx).strVal = vbNullString
    m_nodes(idx).parentIdx = -1
    m_nodes(idx).FirstChildIdx = -1
    m_nodes(idx).LastChildIdx = -1
    m_nodes(idx).PrevSibIdx = -1
    m_nodes(idx).NextSibIdx = -1
    m_nodes(idx).ChildCount = 0
    If m_nodeCount > 0 Then m_nodeCount = m_nodeCount - 1
    '
    If m_freeCount >= m_freeCap Then
        Dim newCap As Long
        If m_freeCap = 0 Then newCap = 32 Else newCap = m_freeCap * 2
        ReDim Preserve m_freeList(0 To newCap - 1)
        m_freeCap = newCap
    End If
    m_freeList(m_freeCount) = idx
    m_freeCount = m_freeCount + 1
End Sub

Private Sub FreeSubtree(ByVal rootNode As Long)
    If rootNode < 0 Or rootNode >= m_nodeCap Then Exit Sub
    If Not m_nodes(rootNode).Alive Then Exit Sub
    ' Iterative post-order free to prevent stack overflow on deep trees
    Dim stk() As Long
    Dim stkTop As Long
    Dim stkCap As Long: stkCap = 64
    ReDim stk(0 To stkCap - 1)
    stk(0) = rootNode
    stkTop = 1
    '
    Dim cur As Long, ch As Long, nxt As Long
    Do While stkTop > 0
        stkTop = stkTop - 1
        cur = stk(stkTop)
        ch = m_nodes(cur).FirstChildIdx
        Do While ch >= 0
            nxt = m_nodes(ch).NextSibIdx
            If stkTop >= stkCap Then
                stkCap = stkCap * 2
                ReDim Preserve stk(0 To stkCap - 1)
            End If
            stk(stkTop) = ch
            stkTop = stkTop + 1
            ch = nxt
        Loop
        FreeNodeSingle cur
    Loop
End Sub

Private Sub AppendChildNode(ByVal parentIdx As Long, ByVal childIdx As Long)
    If parentIdx < 0 Or childIdx < 0 Then Exit Sub
    m_nodes(childIdx).parentIdx = parentIdx
    m_nodes(childIdx).NextSibIdx = -1
    Dim lastCh As Long: lastCh = m_nodes(parentIdx).LastChildIdx
    m_nodes(childIdx).PrevSibIdx = lastCh
    If lastCh >= 0 Then
        m_nodes(lastCh).NextSibIdx = childIdx
    Else
        m_nodes(parentIdx).FirstChildIdx = childIdx
    End If
    m_nodes(parentIdx).LastChildIdx = childIdx
    m_nodes(childIdx).ArrayIndex = m_nodes(parentIdx).ChildCount
    m_nodes(parentIdx).ChildCount = m_nodes(parentIdx).ChildCount + 1
End Sub

Private Sub InsertSiblingAfter(ByVal refIdx As Long, ByVal newIdx As Long)
    If refIdx < 0 Or newIdx < 0 Then Exit Sub
    Dim pIdx As Long: pIdx = m_nodes(refIdx).parentIdx
    If pIdx < 0 Then Exit Sub
    Dim nxt As Long: nxt = m_nodes(refIdx).NextSibIdx
    m_nodes(newIdx).parentIdx = pIdx
    m_nodes(newIdx).PrevSibIdx = refIdx
    m_nodes(newIdx).NextSibIdx = nxt
    m_nodes(refIdx).NextSibIdx = newIdx
    If nxt >= 0 Then
        m_nodes(nxt).PrevSibIdx = newIdx
    Else
        m_nodes(pIdx).LastChildIdx = newIdx
    End If
    m_nodes(pIdx).ChildCount = m_nodes(pIdx).ChildCount + 1
    If m_nodes(pIdx).NodeType = jeArray Then ReindexArrayChildren pIdx
End Sub

Private Sub DetachNode(ByVal idx As Long)
    If idx < 0 Then Exit Sub
    Dim pIdx As Long: pIdx = m_nodes(idx).parentIdx
    If pIdx < 0 Then Exit Sub
    Dim prevS As Long: prevS = m_nodes(idx).PrevSibIdx
    Dim nextS As Long: nextS = m_nodes(idx).NextSibIdx
    If prevS >= 0 Then
        m_nodes(prevS).NextSibIdx = nextS
    Else
        m_nodes(pIdx).FirstChildIdx = nextS
    End If
    If nextS >= 0 Then
        m_nodes(nextS).PrevSibIdx = prevS
    Else
        m_nodes(pIdx).LastChildIdx = prevS
    End If
    m_nodes(pIdx).ChildCount = MaxLng(0, m_nodes(pIdx).ChildCount - 1)
    m_nodes(idx).parentIdx = -1
    m_nodes(idx).PrevSibIdx = -1
    m_nodes(idx).NextSibIdx = -1
    If m_nodes(pIdx).NodeType = jeArray Then ReindexArrayChildren pIdx
End Sub

Private Function MoveNodeUp(ByVal idx As Long) As Boolean
    If idx < 0 Then Exit Function
    Dim pIdx As Long: pIdx = m_nodes(idx).parentIdx
    Dim prevS As Long: prevS = m_nodes(idx).PrevSibIdx
    If pIdx < 0 Or prevS < 0 Then Exit Function
    '
    Dim prevPrev As Long: prevPrev = m_nodes(prevS).PrevSibIdx
    Dim nextS As Long: nextS = m_nodes(idx).NextSibIdx
    '
    m_nodes(idx).PrevSibIdx = prevPrev
    m_nodes(idx).NextSibIdx = prevS
    m_nodes(prevS).PrevSibIdx = idx
    m_nodes(prevS).NextSibIdx = nextS
    '
    If prevPrev >= 0 Then
        m_nodes(prevPrev).NextSibIdx = idx
    Else
        m_nodes(pIdx).FirstChildIdx = idx
    End If
    If nextS >= 0 Then
        m_nodes(nextS).PrevSibIdx = prevS
    Else
        m_nodes(pIdx).LastChildIdx = prevS
    End If
    If m_nodes(pIdx).NodeType = jeArray Then ReindexArrayChildren pIdx
    MoveNodeUp = True
End Function

Private Function MoveNodeDown(ByVal idx As Long) As Boolean
    If idx < 0 Then Exit Function
    Dim nextS As Long: nextS = m_nodes(idx).NextSibIdx
    If nextS < 0 Then Exit Function
    MoveNodeDown = MoveNodeUp(nextS)
End Function

Private Function DuplicateNodeSubtree(ByVal srcIdx As Long, ByVal depth As Long) As Long
    If srcIdx < 0 Or depth > MAX_PARSE_DEPTH Then
        DuplicateNodeSubtree = -1
        Exit Function
    End If
    Dim dst As Long: dst = AllocNode(m_nodes(srcIdx).NodeType)
    m_nodes(dst).keyName = m_nodes(srcIdx).keyName
    m_nodes(dst).strVal = m_nodes(srcIdx).strVal
    m_nodes(dst).numVal = m_nodes(srcIdx).numVal
    m_nodes(dst).IsExactDecimal = m_nodes(srcIdx).IsExactDecimal
    m_nodes(dst).BoolVal = m_nodes(srcIdx).BoolVal
    m_nodes(dst).Expanded = m_nodes(srcIdx).Expanded
    '
    Dim ch As Long: ch = m_nodes(srcIdx).FirstChildIdx
    Do While ch >= 0
        Dim chClone As Long: chClone = DuplicateNodeSubtree(ch, depth + 1)
        If chClone >= 0 Then AppendChildNode dst, chClone
        ch = m_nodes(ch).NextSibIdx
    Loop
    DuplicateNodeSubtree = dst
End Function

Private Sub ReindexArrayChildren(ByVal arrIdx As Long)
    If arrIdx < 0 Then Exit Sub
    Dim ch As Long: ch = m_nodes(arrIdx).FirstChildIdx
    Dim k As Long
    Do While ch >= 0
        m_nodes(ch).ArrayIndex = k
        k = k + 1
        ch = m_nodes(ch).NextSibIdx
    Loop
End Sub

Private Sub SortObjectChildren(ByVal objIdx As Long, ByVal ascending As Boolean)
    If objIdx < 0 Then Exit Sub
    If m_nodes(objIdx).NodeType <> jeObject Then Exit Sub
    Dim cnt As Long: cnt = m_nodes(objIdx).ChildCount
    If cnt <= 1 Then Exit Sub
    '
    Dim ids() As Long
    Dim keys() As String
    ReDim ids(0 To cnt - 1)
    ReDim keys(0 To cnt - 1)
    Dim ch As Long: ch = m_nodes(objIdx).FirstChildIdx
    Dim i As Long
    Do While ch >= 0 And i < cnt
        ids(i) = ch
        keys(i) = LCase$(m_nodes(ch).keyName)
        i = i + 1
        ch = m_nodes(ch).NextSibIdx
    Loop
    If cnt <= 32 Then
        ' Insertion sort (stable, fast for small JSON object key counts)
        InsertionSortObjectKeys ids, keys, 0, cnt - 1, ascending
    Else
        ' Stable O(K log K) merge sort for large objects
        Dim tmpIds() As Long, tmpKeys() As String
        ReDim tmpIds(0 To cnt - 1)
        ReDim tmpKeys(0 To cnt - 1)
        MergeSortObjectKeys ids, keys, tmpIds, tmpKeys, 0, cnt - 1, ascending
    End If
    ' Relink doubly-linked sibling chain
    m_nodes(objIdx).FirstChildIdx = ids(0)
    m_nodes(objIdx).LastChildIdx = ids(cnt - 1)
    For i = 0 To cnt - 1
        If i = 0 Then m_nodes(ids(i)).PrevSibIdx = -1 Else m_nodes(ids(i)).PrevSibIdx = ids(i - 1)
        If i = cnt - 1 Then m_nodes(ids(i)).NextSibIdx = -1 Else m_nodes(ids(i)).NextSibIdx = ids(i + 1)
    Next i
End Sub

Private Sub InsertionSortObjectKeys(ByRef ids() As Long _
                                  , ByRef keys() As String _
                                  , ByVal lo As Long _
                                  , ByVal hi As Long _
                                  , ByVal ascending As Boolean)
    Dim ii As Long, jj As Long, kId As Long, kStr As String, c As Long
    For ii = lo + 1 To hi
        kId = ids(ii)
        kStr = keys(ii)
        jj = ii - 1
        Do While jj >= lo
            c = StrComp(keys(jj), kStr, vbBinaryCompare)
            If (ascending And c > 0) Or ((Not ascending) And c < 0) Then
                ids(jj + 1) = ids(jj)
                keys(jj + 1) = keys(jj)
                jj = jj - 1
            Else
                Exit Do
            End If
        Loop
        ids(jj + 1) = kId
        keys(jj + 1) = kStr
    Next ii
End Sub

Private Sub MergeSortObjectKeys(ByRef ids() As Long _
                              , ByRef keys() As String _
                              , ByRef tmpIds() As Long _
                              , ByRef tmpKeys() As String _
                              , ByVal lo As Long _
                              , ByVal hi As Long _
                              , ByVal ascending As Boolean)
    If hi - lo <= 15 Then
        InsertionSortObjectKeys ids, keys, lo, hi, ascending
        Exit Sub
    End If
    Dim mid As Long: mid = lo + (hi - lo) \ 2
    MergeSortObjectKeys ids, keys, tmpIds, tmpKeys, lo, mid, ascending
    MergeSortObjectKeys ids, keys, tmpIds, tmpKeys, mid + 1, hi, ascending
    Dim p As Long: p = lo
    Dim q As Long: q = mid + 1
    Dim dst As Long: dst = lo
    Do While p <= mid And q <= hi
        Dim cmpM As Long: cmpM = StrComp(keys(p), keys(q), vbBinaryCompare)
        If (ascending And cmpM <= 0) Or ((Not ascending) And cmpM >= 0) Then
            tmpIds(dst) = ids(p): tmpKeys(dst) = keys(p): p = p + 1
        Else
            tmpIds(dst) = ids(q): tmpKeys(dst) = keys(q): q = q + 1
        End If
        dst = dst + 1
    Loop
    Do While p <= mid
        tmpIds(dst) = ids(p): tmpKeys(dst) = keys(p): p = p + 1: dst = dst + 1
    Loop
    Do While q <= hi
        tmpIds(dst) = ids(q): tmpKeys(dst) = keys(q): q = q + 1: dst = dst + 1
    Loop
    For dst = lo To hi
        ids(dst) = tmpIds(dst): keys(dst) = tmpKeys(dst)
    Next dst
End Sub

Private Function GetNodeDepth(ByVal idx As Long) As Long
    Dim d As Long
    Dim cur As Long: cur = idx
    Do While cur >= 0 And cur < m_nodeCap And d <= MAX_PARSE_DEPTH + 2
        cur = m_nodes(cur).parentIdx
        If cur < 0 Then Exit Do
        d = d + 1
    Loop
    GetNodeDepth = d
End Function

Private Function FindObjectChild(ByVal objIdx As Long, ByRef keyName As String) As Long
    FindObjectChild = -1
    If objIdx < 0 Then Exit Function
    If m_nodes(objIdx).NodeType <> jeObject Then Exit Function
    Dim ch As Long: ch = m_nodes(objIdx).FirstChildIdx
    Do While ch >= 0
        If m_nodes(ch).keyName = keyName Then
            FindObjectChild = ch
            Exit Function
        End If
        ch = m_nodes(ch).NextSibIdx
    Loop
End Function

Private Function MakeUniqueKey(ByVal objIdx As Long _
                             , ByVal baseKey As String _
                             , Optional ByVal avoidSchemaIdx As Long = -1) As String
    Dim isTaken As Boolean: isTaken = (FindObjectChild(objIdx, baseKey) >= 0)
    If Not isTaken And avoidSchemaIdx >= 0 Then
        isTaken = (FindSchemaProp(avoidSchemaIdx, baseKey) >= 0)
    End If
    If Not isTaken Then
        MakeUniqueKey = baseKey
        Exit Function
    End If
    Dim n As Long: n = 2
    Dim cand As String
    Do
        cand = baseKey & "_" & CStr(n)
        isTaken = (FindObjectChild(objIdx, cand) >= 0)
        If Not isTaken And avoidSchemaIdx >= 0 Then
            isTaken = (FindSchemaProp(avoidSchemaIdx, cand) >= 0)
        End If
        If Not isTaken Then
            MakeUniqueKey = cand
            Exit Function
        End If
        n = n + 1
    Loop
End Function

Private Function IsNodeAncestorOrSame(ByVal ancIdx As Long, ByVal nodeIdx As Long) As Boolean
    If ancIdx < 0 Or nodeIdx < 0 Then Exit Function
    Dim cur As Long: cur = nodeIdx
    Dim guard As Long
    Dim maxWalk As Long: maxWalk = MaxLng(m_nodeCap, MAX_PARSE_DEPTH + 4)
    Do While cur >= 0 And guard < maxWalk
        If cur = ancIdx Then
            IsNodeAncestorOrSame = True
            Exit Function
        End If
        cur = m_nodes(cur).parentIdx
        guard = guard + 1
    Loop
End Function

Private Function FindNeighborAfterDelete(ByVal idx As Long) As Long
    If idx < 0 Then
        FindNeighborAfterDelete = -1
        Exit Function
    End If
    If m_nodes(idx).NextSibIdx >= 0 Then
        FindNeighborAfterDelete = m_nodes(idx).NextSibIdx
    ElseIf m_nodes(idx).PrevSibIdx >= 0 Then
        FindNeighborAfterDelete = m_nodes(idx).PrevSibIdx
    Else
        FindNeighborAfterDelete = m_nodes(idx).parentIdx
    End If
End Function

Private Function IsSimpleIdentifier(ByRef s As String) As Boolean
    Dim n As Long: n = Len(s)
    If n = 0 Then Exit Function
    Dim i As Long, ch As Long
    For i = 1 To n
        ch = AscW(mid$(s, i, 1))
        If i = 1 Then
            If Not ((ch >= 65 And ch <= 90) Or (ch >= 97 And ch <= 122) Or ch = 95) Then Exit Function
        Else
            If Not ((ch >= 65 And ch <= 90) Or (ch >= 97 And ch <= 122) Or (ch >= 48 And ch <= 57) Or ch = 95) Then Exit Function
        End If
    Next i
    IsSimpleIdentifier = True
End Function

Private Function GetNodeJsonPath(ByVal idx As Long) As String
    If idx < 0 Or idx >= m_nodeCap Then Exit Function
    If Not m_nodes(idx).Alive Then Exit Function
    If idx = m_rootIdx Then
        GetNodeJsonPath = "$"
        Exit Function
    End If
    '
    Dim segs() As String
    Dim segCnt As Long
    Dim segCap As Long: segCap = 16
    ReDim segs(0 To segCap - 1)
    '
    Dim cur As Long: cur = idx
    Dim pIdx As Long
    Do While cur >= 0 And cur <> m_rootIdx
        pIdx = m_nodes(cur).parentIdx
        If segCnt >= segCap Then
            segCap = segCap * 2
            ReDim Preserve segs(0 To segCap - 1)
        End If
        If pIdx >= 0 Then
            If m_nodes(pIdx).NodeType = jeArray Then
                segs(segCnt) = "[" & CStr(m_nodes(cur).ArrayIndex) & "]"
            ElseIf IsSimpleIdentifier(m_nodes(cur).keyName) Then
                segs(segCnt) = "." & m_nodes(cur).keyName
            Else
                segs(segCnt) = "['" & Replace$(Replace$(m_nodes(cur).keyName, "\", "\\"), "'", "\'") & "']"
            End If
        End If
        segCnt = segCnt + 1
        cur = pIdx
    Loop
    '
    Dim ordered() As String
    ReDim ordered(0 To segCnt)
    ordered(0) = "$"
    Dim i As Long
    For i = 0 To segCnt - 1
        ordered(i + 1) = segs(segCnt - 1 - i)
    Next i
    GetNodeJsonPath = Join(ordered, vbNullString)
End Function

Private Function ResolveJsonPath(ByVal rawPath As String) As Long
    ResolveJsonPath = -1
    If m_rootIdx < 0 Then Exit Function
    Dim p As String: p = Trim$(rawPath)
    If LenB(p) = 0 Then Exit Function
    If p = "$" Then
        ResolveJsonPath = m_rootIdx
        Exit Function
    End If
    '
    Dim cur As Long: cur = m_rootIdx
    Dim pos As Long: pos = 1
    Dim n As Long: n = Len(p)
    If mid$(p, 1, 1) = "$" Then pos = 2
    '
    Do While pos <= n And cur >= 0
        Dim c As String: c = mid$(p, pos, 1)
        If c = "." Then
            pos = pos + 1
            If pos > n Then
                ResolveJsonPath = -1
                Exit Function
            End If
            Dim nextC As String: nextC = mid$(p, pos, 1)
            If nextC = "." Or nextC = "[" Then
                ResolveJsonPath = -1
                Exit Function
            End If
        ElseIf c = "[" Then
            pos = pos + 1
            If pos > n Then
                ResolveJsonPath = -1
                Exit Function
            End If
            Dim q As String: q = mid$(p, pos, 1)
            If q = "'" Or q = """" Then
                pos = pos + 1
                Dim keyBuf As String: keyBuf = vbNullString
                Dim closedQuote As Boolean: closedQuote = False
                Do While pos <= n
                    Dim chQ As String: chQ = mid$(p, pos, 1)
                    If chQ = "\" And pos < n Then
                        pos = pos + 1
                        keyBuf = keyBuf & mid$(p, pos, 1)
                    ElseIf chQ = q Then
                        pos = pos + 1
                        closedQuote = True
                        Exit Do
                    Else
                        keyBuf = keyBuf & chQ
                    End If
                    pos = pos + 1
                Loop
                If Not closedQuote Then
                    ResolveJsonPath = -1
                    Exit Function
                End If
                If pos <= n Then
                    If mid$(p, pos, 1) = "]" Then
                        pos = pos + 1
                    Else
                        ResolveJsonPath = -1
                        Exit Function
                    End If
                Else
                    ResolveJsonPath = -1
                    Exit Function
                End If
                cur = FindObjectChild(cur, keyBuf)
            Else
                Dim closeBr As Long: closeBr = InStr(pos, p, "]")
                If closeBr = 0 Then
                    ResolveJsonPath = -1
                    Exit Function
                End If
                Dim idxStr As String: idxStr = Trim$(mid$(p, pos, closeBr - pos))
                pos = closeBr + 1
                If Not IsNonNegativeIntString(idxStr) Then
                    ResolveJsonPath = -1
                    Exit Function
                End If
                cur = GetArrayChildAt(cur, CLng(idxStr))
            End If
        Else
            Dim startP As Long: startP = pos
            Do While pos <= n
                Dim chK As String: chK = mid$(p, pos, 1)
                If chK = "." Or chK = "[" Then Exit Do
                pos = pos + 1
            Loop
            Dim tok As String: tok = mid$(p, startP, pos - startP)
            cur = FindObjectChild(cur, tok)
        End If
    Loop
    ResolveJsonPath = cur
End Function

Private Function IsNonNegativeIntString(ByRef s As String) As Boolean
    Dim n As Long: n = Len(s)
    If n <= 0 Or n > 9 Then Exit Function
    Dim i As Long, ch As Long
    For i = 1 To n
        ch = AscW(mid$(s, i, 1))
        If ch < 48 Or ch > 57 Then Exit Function
    Next i
    IsNonNegativeIntString = True
End Function

Private Function GetArrayChildAt(ByVal arrIdx As Long, ByVal targetIdx As Long) As Long
    GetArrayChildAt = -1
    If arrIdx < 0 Or targetIdx < 0 Then Exit Function
    If m_nodes(arrIdx).NodeType <> jeArray Then Exit Function
    If targetIdx >= m_nodes(arrIdx).ChildCount Then Exit Function
    Dim ch As Long: ch = m_nodes(arrIdx).FirstChildIdx
    Dim i As Long
    Do While ch >= 0
        If i = targetIdx Then
            GetArrayChildAt = ch
            Exit Function
        End If
        i = i + 1
        ch = m_nodes(ch).NextSibIdx
    Loop
End Function

Private Sub ExpandAncestorsOf(ByVal idx As Long)
    Dim cur As Long: cur = m_nodes(idx).parentIdx
    Do While cur >= 0
        m_nodes(cur).Expanded = True
        cur = m_nodes(cur).parentIdx
    Loop
End Sub

Private Sub SetSubtreeExpanded(ByVal rootNode As Long, ByVal isExp As Boolean)
    If rootNode < 0 Then Exit Sub
    Dim stk() As Long
    Dim stkTop As Long
    Dim stkCap As Long: stkCap = 64
    ReDim stk(0 To stkCap - 1)
    stk(0) = rootNode
    stkTop = 1
    Dim cur As Long, ch As Long
    Do While stkTop > 0
        stkTop = stkTop - 1
        cur = stk(stkTop)
        If m_nodes(cur).NodeType = jeObject Or m_nodes(cur).NodeType = jeArray Then
            m_nodes(cur).Expanded = isExp
            ch = m_nodes(cur).FirstChildIdx
            Do While ch >= 0
                If stkTop >= stkCap Then
                    stkCap = stkCap * 2
                    ReDim Preserve stk(0 To stkCap - 1)
                End If
                stk(stkTop) = ch
                stkTop = stkTop + 1
                ch = m_nodes(ch).NextSibIdx
            Loop
        End If
    Loop
End Sub

Private Sub ExpandSubtreeToDepth(ByVal nodeIdx As Long, ByVal curDepth As Long, ByVal maxDepth As Long)
    If nodeIdx < 0 Or curDepth > MAX_PARSE_DEPTH Then Exit Sub
    Dim nt As jeNodeType: nt = m_nodes(nodeIdx).NodeType
    If nt <> jeObject And nt <> jeArray Then Exit Sub
    m_nodes(nodeIdx).Expanded = (curDepth < maxDepth)
    Dim ch As Long: ch = m_nodes(nodeIdx).FirstChildIdx
    Do While ch >= 0
        ExpandSubtreeToDepth ch, curDepth + 1, maxDepth
        ch = m_nodes(ch).NextSibIdx
    Loop
End Sub

Private Function IsArrayOfObjects(ByVal idx As Long) As Boolean
    If idx < 0 Then Exit Function
    If m_nodes(idx).NodeType <> jeArray Then Exit Function
    If m_nodes(idx).ChildCount = 0 Then Exit Function
    Dim ch As Long: ch = m_nodes(idx).FirstChildIdx
    Do While ch >= 0
        If m_nodes(ch).NodeType <> jeObject Then Exit Function
        ch = m_nodes(ch).NextSibIdx
    Loop
    IsArrayOfObjects = True
End Function

Private Function ParseExactDecimalInvariant(ByRef numStr As String, ByVal fallbackD As Double) As Variant
    If InStr(1, numStr, "e", vbTextCompare) > 0 Then
        ParseExactDecimalInvariant = fallbackD
        Exit Function
    End If
    Dim locStr As String
    If m_decSep = "." Then
        locStr = numStr
    Else
        locStr = Replace$(numStr, ".", m_decSep)
    End If
    On Error Resume Next
    ParseExactDecimalInvariant = CDec(locStr)
    If Err.Number <> 0 Then
        Err.Clear
        ParseExactDecimalInvariant = fallbackD
    End If
    On Error GoTo 0
End Function

Private Function GetNodeScalarVariant(ByVal idx As Long) As Variant
    If idx < 0 Then
        GetNodeScalarVariant = Empty
        Exit Function
    End If
    Select Case m_nodes(idx).NodeType
        Case jeNull:    GetNodeScalarVariant = Null
        Case jeString:  GetNodeScalarVariant = m_nodes(idx).strVal
        Case jeNumber
            If m_nodes(idx).IsExactDecimal And LenB(m_nodes(idx).strVal) > 0 Then
                GetNodeScalarVariant = ParseExactDecimalInvariant(m_nodes(idx).strVal, m_nodes(idx).numVal)
            Else
                GetNodeScalarVariant = m_nodes(idx).numVal
            End If
        Case jeBoolean: GetNodeScalarVariant = m_nodes(idx).BoolVal
        Case Else:      GetNodeScalarVariant = SerializeNode(idx, False, 0)
    End Select
End Function

Private Function SafeVariantToString(ByVal val As Variant) As String
    If IsNull(val) Or IsEmpty(val) Then Exit Function
    If IsObject(val) Then
        If val Is Nothing Then Exit Function
        SafeVariantToString = "[" & TypeName(val) & "]"
        Exit Function
    End If
    If IsArray(val) Then
        SafeVariantToString = "[Array]"
        Exit Function
    End If
    On Error Resume Next
    SafeVariantToString = CStr(val)
    If Err.Number <> 0 Then Err.Clear: SafeVariantToString = vbNullString
    On Error GoTo 0
End Function

Private Function FormatDecimalVariantInvariant(ByVal val As Variant) As String
    Dim s As String: s = CStr(val)
    If LenB(s) = 0 Then
        FormatDecimalVariantInvariant = "0"
        Exit Function
    End If
    If m_decSep <> "." Then s = Replace$(s, m_decSep, ".")
    If AscW(s) = 46 Then
        s = "0" & s
    ElseIf Len(s) >= 2 Then
        If AscW(s) = 45 And AscW(mid$(s, 2, 1)) = 46 Then s = "-0." & mid$(s, 3)
    End If
    FormatDecimalVariantInvariant = s
End Function

Private Sub AssignNumericVariantToNode(ByVal idx As Long, ByVal val As Variant)
    Dim vt As VbVarType: vt = VarType(val)
    Dim normNum As String
    Dim parsedD As Double
    Dim isDec As Boolean
    If vt = vbDecimal Or vt = vbCurrency Or vt = VT_LONGLONG Then
        normNum = FormatDecimalVariantInvariant(val)
        parsedD = CDbl(val)
        isDec = True
    ElseIf vt = vbSingle Then
        Dim sngStr As String: sngStr = CStr(CSng(val))
        If m_decSep <> "." Then sngStr = Replace$(sngStr, m_decSep, ".")
        parsedD = VBA.Val(sngStr)
        normNum = FormatDoubleInvariant(parsedD)
    Else
        parsedD = CDbl(val)
        normNum = FormatDoubleInvariant(parsedD)
    End If
    If normNum = "null" Then
        m_nodes(idx).NodeType = jeNull
        m_nodes(idx).strVal = vbNullString
        m_nodes(idx).numVal = 0#
        m_nodes(idx).IsExactDecimal = False
        m_nodes(idx).BoolVal = False
    Else
        m_nodes(idx).NodeType = jeNumber
        m_nodes(idx).numVal = parsedD
        m_nodes(idx).IsExactDecimal = isDec
        m_nodes(idx).strVal = normNum
    End If
End Sub

Private Sub ApplyVariantToNode(ByVal idx As Long _
                             , ByVal val As Variant _
                             , Optional ByVal explicitType As Long = -1)
    If idx < 0 Then Exit Sub
    ' Clear existing children if replacing a container with scalar
    If explicitType >= 0 Then
        ConvertNodeType idx, explicitType
        Select Case explicitType
            Case jeNull
                m_nodes(idx).strVal = vbNullString
                m_nodes(idx).numVal = 0#
                m_nodes(idx).BoolVal = False
            Case jeString
                If Not IsObject(val) And Not IsArray(val) Then
                    If VarType(val) = vbBoolean Then
                        m_nodes(idx).strVal = IIf(CBool(val), "true", "false")
                    Else
                        m_nodes(idx).strVal = SafeVariantToString(val)
                    End If
                Else
                    m_nodes(idx).strVal = SafeVariantToString(val)
                End If
            Case jeNumber
                Dim parsedD As Double, normNum As String, isDecN As Boolean
                If IsNull(val) Or IsEmpty(val) Or IsObject(val) Or IsArray(val) Then
                    m_nodes(idx).numVal = 0#
                    m_nodes(idx).IsExactDecimal = False
                    m_nodes(idx).strVal = "0"
                Else
                    Dim vtNum As VbVarType: vtNum = VarType(val)
                    If vtNum = vbString Then
                        If TryParseJsonNumber(Trim$(CStr(val)), parsedD, normNum, isDecN) Then
                            m_nodes(idx).numVal = parsedD
                            m_nodes(idx).IsExactDecimal = isDecN
                            m_nodes(idx).strVal = normNum
                        Else
                            m_nodes(idx).numVal = 0#
                            m_nodes(idx).IsExactDecimal = False
                            m_nodes(idx).strVal = "0"
                        End If
                    ElseIf IsNumericScalarVariant(val) Then
                        AssignNumericVariantToNode idx, val
                    Else
                        m_nodes(idx).numVal = 0#
                        m_nodes(idx).IsExactDecimal = False
                        m_nodes(idx).strVal = "0"
                    End If
                End If
            Case jeBoolean
                If IsNull(val) Or IsEmpty(val) Or IsObject(val) Or IsArray(val) Then
                    m_nodes(idx).BoolVal = False
                ElseIf VarType(val) = vbBoolean Then
                    m_nodes(idx).BoolVal = CBool(val)
                Else
                    Dim lb As String: lb = LCase$(Trim$(SafeVariantToString(val)))
                    m_nodes(idx).BoolVal = (lb = "true" Or lb = "1" Or lb = "yes")
                End If
            Case jeObject, jeArray
                FreeNodeChildren idx
                m_nodes(idx).strVal = vbNullString
                m_nodes(idx).numVal = 0#
                m_nodes(idx).IsExactDecimal = False
                m_nodes(idx).BoolVal = False
                m_nodes(idx).Expanded = True
        End Select
        Exit Sub
    End If
    '
    ' Auto-detect type from Variant
    FreeNodeChildren idx
    Dim vt As VbVarType: vt = VarType(val)
    Select Case vt
        Case vbEmpty, vbNull
            m_nodes(idx).NodeType = jeNull
            m_nodes(idx).strVal = vbNullString
            m_nodes(idx).numVal = 0#
            m_nodes(idx).BoolVal = False
        Case vbBoolean
            m_nodes(idx).NodeType = jeBoolean
            m_nodes(idx).BoolVal = CBool(val)
            m_nodes(idx).strVal = vbNullString
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, VT_LONGLONG
            AssignNumericVariantToNode idx, val
        Case vbDate
            m_nodes(idx).NodeType = jeString
            m_nodes(idx).strVal = Format$(CDate(val), "yyyy-mm-ddThh\:nn\:ss")
        Case vbString
            m_nodes(idx).NodeType = jeString
            m_nodes(idx).strVal = CStr(val)
        Case Else
            m_nodes(idx).NodeType = jeString
            m_nodes(idx).strVal = SafeVariantToString(val)
    End Select
End Sub

Private Sub FreeNodeChildren(ByVal idx As Long)
    If idx < 0 Then Exit Sub
    Dim ch As Long: ch = m_nodes(idx).FirstChildIdx
    Dim nxt As Long
    Do While ch >= 0
        nxt = m_nodes(ch).NextSibIdx
        FreeSubtree ch
        ch = nxt
    Loop
    m_nodes(idx).FirstChildIdx = -1
    m_nodes(idx).LastChildIdx = -1
    m_nodes(idx).ChildCount = 0
End Sub

Private Sub ConvertNodeType(ByVal idx As Long, ByVal newType As jeNodeType)
    If idx < 0 Then Exit Sub
    Dim oldType As jeNodeType: oldType = m_nodes(idx).NodeType
    If oldType = newType Then Exit Sub
    '
    Dim prevText As String
    If oldType <> jeObject And oldType <> jeArray Then
        prevText = FormatNodeValuePlain(idx)
    End If
    If (oldType = jeObject Or oldType = jeArray) And (newType <> jeObject And newType <> jeArray) Then
        FreeNodeChildren idx
    ElseIf oldType = jeObject And newType = jeArray Then
        Dim c1 As Long: c1 = m_nodes(idx).FirstChildIdx
        Do While c1 >= 0
            m_nodes(c1).keyName = vbNullString
            c1 = m_nodes(c1).NextSibIdx
        Loop
        ReindexArrayChildren idx
    ElseIf oldType = jeArray And newType = jeObject Then
        Dim c2 As Long: c2 = m_nodes(idx).FirstChildIdx
        Dim k2 As Long
        Do While c2 >= 0
            m_nodes(c2).keyName = "item_" & CStr(k2)
            k2 = k2 + 1
            c2 = m_nodes(c2).NextSibIdx
        Loop
    End If
    '
    m_nodes(idx).NodeType = newType
    Select Case newType
        Case jeNull
            m_nodes(idx).strVal = vbNullString
            m_nodes(idx).numVal = 0#
            m_nodes(idx).BoolVal = False
        Case jeString
            If oldType = jeNull Or oldType = jeObject Or oldType = jeArray Then
                m_nodes(idx).strVal = vbNullString
            Else
                m_nodes(idx).strVal = prevText
            End If
        Case jeNumber
            Dim dVal As Double, nStr As String, isDecC As Boolean
            If oldType = jeBoolean Then
                m_nodes(idx).numVal = IIf(m_nodes(idx).BoolVal, 1#, 0#)
                m_nodes(idx).IsExactDecimal = False
                m_nodes(idx).strVal = IIf(m_nodes(idx).BoolVal, "1", "0")
            Else
                Dim parsedOk As Boolean
                If LenB(prevText) > 0 Then parsedOk = TryParseJsonNumber(Trim$(prevText), dVal, nStr, isDecC)
                If parsedOk Then
                    m_nodes(idx).numVal = dVal
                    m_nodes(idx).IsExactDecimal = isDecC
                    m_nodes(idx).strVal = nStr
                Else
                    m_nodes(idx).numVal = 0#
                    m_nodes(idx).IsExactDecimal = False
                    m_nodes(idx).strVal = "0"
                End If
            End If
        Case jeBoolean
            If oldType = jeNumber Then
                m_nodes(idx).BoolVal = (m_nodes(idx).numVal <> 0#)
            Else
                Dim ls As String: ls = LCase$(Trim$(prevText))
                m_nodes(idx).BoolVal = (ls = "true" Or ls = "1" Or ls = "yes")
            End If
        Case jeObject, jeArray
            m_nodes(idx).strVal = vbNullString
            m_nodes(idx).numVal = 0#
            m_nodes(idx).BoolVal = False
            m_nodes(idx).Expanded = True
    End Select
End Sub

Private Function SafeDictKeyToString(ByVal rawKey As Variant) As String
    If IsObject(rawKey) Or IsArray(rawKey) Then
        SafeDictKeyToString = SafeVariantToString(rawKey)
        Exit Function
    End If
    Dim vt As VbVarType: vt = VarType(rawKey)
    Select Case vt
        Case vbString: SafeDictKeyToString = CStr(rawKey)
        Case vbEmpty, vbNull: SafeDictKeyToString = vbNullString
        Case vbBoolean: SafeDictKeyToString = IIf(CBool(rawKey), "true", "false")
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, VT_LONGLONG
            SafeDictKeyToString = LibJSON.Serialize(rawKey, IndentSpaces:=0, EscapeNonASCII:=False)
        Case vbDate: SafeDictKeyToString = Format$(CDate(rawKey), "yyyy-mm-ddThh\:nn\:ss")
        Case Else: SafeDictKeyToString = SafeVariantToString(rawKey)
    End Select
End Function

' Late-bound Variant/Dictionary/Collection/Array importer (supports LibJSON.Parse output)
Private Function ImportVariantIntoNode(ByVal val As Variant _
                                     , ByVal parentIdx As Long _
                                     , ByVal keyName As String _
                                     , ByVal depth As Long _
                                     , Optional ByVal trustedUniqueStrKeys As Boolean = False) As Long
    If depth > MAX_PARSE_DEPTH Then
        m_importTruncated = True
        Dim limIdx As Long: limIdx = AllocNode(jeNull)
        m_nodes(limIdx).keyName = keyName
        If parentIdx >= 0 Then AppendChildNode parentIdx, limIdx
        ImportVariantIntoNode = limIdx
        Exit Function
    End If
    '
    Dim idx As Long
    If IsObject(val) Then
        If val Is Nothing Then
            idx = AllocNode(jeNull)
            m_nodes(idx).keyName = keyName
            If parentIdx >= 0 Then AppendChildNode parentIdx, idx
            ImportVariantIntoNode = idx
            Exit Function
        End If
        ' Early-bound Dictionary OR late-bound Scripting.Dictionary check
        Dim isEarlyDict As Boolean: isEarlyDict = (TypeOf val Is Dictionary)
        Dim isDict As Boolean: isDict = isEarlyDict
        If Not isDict Then isDict = (StrComp(TypeName(val), "Dictionary", vbBinaryCompare) = 0)
        If isDict Then
            If depth >= MAX_PARSE_DEPTH Then
                m_importTruncated = True
                idx = AllocNode(jeNull)
                m_nodes(idx).keyName = keyName
                If parentIdx >= 0 Then AppendChildNode parentIdx, idx
                ImportVariantIntoNode = idx
                Exit Function
            End If
            Dim dCount As Long, dKeys As Variant, dItems As Variant
            Dim needDedup As Boolean
            If isEarlyDict Then
                Dim dEarly As Dictionary: Set dEarly = val
                dCount = dEarly.Count
                If dCount > 0 Then
                    dKeys = dEarly.keys
                    dItems = dEarly.Items
                End If
            Else
                Dim dobj As Object: Set dobj = val
                dCount = dobj.Count
                If dCount > 0 Then
                    dKeys = dobj.keys
                    dItems = dobj.Items
                End If
            End If
            If Not trustedUniqueStrKeys And dCount > 0 Then
                Dim dProbe As Object: Set dProbe = val
                On Error Resume Next
                needDedup = CBool(dProbe.AllowDuplicateKeys)
                If Err.Number <> 0 Then Err.Clear
                On Error GoTo 0
            End If
            idx = AllocNode(jeObject)
            m_nodes(idx).keyName = keyName
            If parentIdx >= 0 Then AppendChildNode parentIdx, idx
            If dCount > 0 Then
                Dim k As Long
                Dim seenMap As Dictionary
                If needDedup And dCount > 32 Then
                    Set seenMap = New Dictionary
                    seenMap.CompareMode = vbBinaryCompare
                End If
                For k = LBound(dKeys) To UBound(dKeys)
                    Dim dkStr As String
                    If trustedUniqueStrKeys Then
                        dkStr = CStr(dKeys(k))
                    ElseIf VarType(dKeys(k)) = vbString Then
                        dkStr = CStr(dKeys(k))
                    Else
                        dkStr = SafeDictKeyToString(dKeys(k))
                        If Not needDedup Then
                            needDedup = True
                            If dCount > 32 Then
                                Set seenMap = New Dictionary
                                seenMap.CompareMode = vbBinaryCompare
                                Dim prevCh As Long: prevCh = m_nodes(idx).FirstChildIdx
                                Do While prevCh >= 0
                                    seenMap(m_nodes(prevCh).keyName) = prevCh
                                    prevCh = m_nodes(prevCh).NextSibIdx
                                Loop
                            End If
                        End If
                    End If
                    Dim existingCh As Long: existingCh = -1
                    If needDedup Then
                        If Not seenMap Is Nothing Then
                            If seenMap.Exists(dkStr) Then existingCh = CLng(seenMap(dkStr))
                        Else
                            existingCh = FindObjectChild(idx, dkStr)
                        End If
                    End If
                    If existingCh >= 0 Then
                        Dim repCh As Long: repCh = ImportVariantIntoNode(dItems(k), -1, dkStr, depth + 1, trustedUniqueStrKeys)
                        InsertSiblingAfter existingCh, repCh
                        DetachNode existingCh
                        FreeSubtree existingCh
                        If Not seenMap Is Nothing Then seenMap(dkStr) = repCh
                    Else
                        Dim addedCh As Long: addedCh = ImportVariantIntoNode(dItems(k), idx, dkStr, depth + 1, trustedUniqueStrKeys)
                        If Not seenMap Is Nothing Then seenMap(dkStr) = addedCh
                    End If
                Next k
            End If
            ImportVariantIntoNode = idx
            Exit Function
        End If
        ' Check VBA.Collection
        If TypeOf val Is VBA.Collection Then
            If depth >= MAX_PARSE_DEPTH Then
                m_importTruncated = True
                idx = AllocNode(jeNull)
                m_nodes(idx).keyName = keyName
                If parentIdx >= 0 Then AppendChildNode parentIdx, idx
                ImportVariantIntoNode = idx
                Exit Function
            End If
            idx = AllocNode(jeArray)
            m_nodes(idx).keyName = keyName
            If parentIdx >= 0 Then AppendChildNode parentIdx, idx
            Dim colItem As Variant
            For Each colItem In val
                ImportVariantIntoNode colItem, idx, vbNullString, depth + 1, trustedUniqueStrKeys
            Next colItem
            ImportVariantIntoNode = idx
            Exit Function
        End If
        ' Unknown COM object -> string TypeName
        idx = AllocNode(jeString)
        m_nodes(idx).keyName = keyName
        m_nodes(idx).strVal = "[" & TypeName(val) & "]"
        If parentIdx >= 0 Then AppendChildNode parentIdx, idx
        ImportVariantIntoNode = idx
        Exit Function
    End If
    '
    If IsArray(val) Then
        If depth >= MAX_PARSE_DEPTH Then
            m_importTruncated = True
            idx = AllocNode(jeNull)
            m_nodes(idx).keyName = keyName
            If parentIdx >= 0 Then AppendChildNode parentIdx, idx
            ImportVariantIntoNode = idx
            Exit Function
        End If
        idx = AllocNode(jeArray)
        m_nodes(idx).keyName = keyName
        If parentIdx >= 0 Then AppendChildNode parentIdx, idx
        Dim dims As Long: dims = GetArrayDims(val)
        If dims = 1 Then
            Dim i1 As Long
            For i1 = LBound(val, 1) To UBound(val, 1)
                ImportVariantIntoNode val(i1), idx, vbNullString, depth + 1, trustedUniqueStrKeys
            Next i1
        ElseIf dims = 2 Then
            Dim r2 As Long, c2 As Long, rowNode As Long
            For r2 = LBound(val, 1) To UBound(val, 1)
                If depth + 1 >= MAX_PARSE_DEPTH Then
                    m_importTruncated = True
                    rowNode = AllocNode(jeNull)
                    AppendChildNode idx, rowNode
                Else
                    rowNode = AllocNode(jeArray)
                    AppendChildNode idx, rowNode
                    For c2 = LBound(val, 2) To UBound(val, 2)
                        ImportVariantIntoNode val(r2, c2), rowNode, vbNullString, depth + 2, trustedUniqueStrKeys
                    Next c2
                End If
            Next r2
        ElseIf dims = 3 Then
            Dim d1 As Long, d2 As Long, d3 As Long, n1 As Long, n2 As Long
            For d1 = LBound(val, 1) To UBound(val, 1)
                If depth + 1 >= MAX_PARSE_DEPTH Then
                    m_importTruncated = True
                    n1 = AllocNode(jeNull)
                    AppendChildNode idx, n1
                Else
                    n1 = AllocNode(jeArray)
                    AppendChildNode idx, n1
                    For d2 = LBound(val, 2) To UBound(val, 2)
                        If depth + 2 >= MAX_PARSE_DEPTH Then
                            m_importTruncated = True
                            n2 = AllocNode(jeNull)
                            AppendChildNode n1, n2
                        Else
                            n2 = AllocNode(jeArray)
                            AppendChildNode n1, n2
                            For d3 = LBound(val, 3) To UBound(val, 3)
                                ImportVariantIntoNode val(d1, d2, d3), n2, vbNullString, depth + 3, trustedUniqueStrKeys
                            Next d3
                        End If
                    Next d2
                End If
            Next d1
        ElseIf dims = 4 Then
            Dim f1 As Long, f2 As Long, f3 As Long, f4 As Long, m1 As Long, m2 As Long, m3 As Long
            For f1 = LBound(val, 1) To UBound(val, 1)
                If depth + 1 >= MAX_PARSE_DEPTH Then
                    m_importTruncated = True
                    m1 = AllocNode(jeNull)
                    AppendChildNode idx, m1
                Else
                    m1 = AllocNode(jeArray)
                    AppendChildNode idx, m1
                    For f2 = LBound(val, 2) To UBound(val, 2)
                        If depth + 2 >= MAX_PARSE_DEPTH Then
                            m_importTruncated = True
                            m2 = AllocNode(jeNull)
                            AppendChildNode m1, m2
                        Else
                            m2 = AllocNode(jeArray)
                            AppendChildNode m1, m2
                            For f3 = LBound(val, 3) To UBound(val, 3)
                                If depth + 3 >= MAX_PARSE_DEPTH Then
                                    m_importTruncated = True
                                    m3 = AllocNode(jeNull)
                                    AppendChildNode m2, m3
                                Else
                                    m3 = AllocNode(jeArray)
                                    AppendChildNode m2, m3
                                    For f4 = LBound(val, 4) To UBound(val, 4)
                                        ImportVariantIntoNode val(f1, f2, f3, f4), m3, vbNullString, depth + 4, trustedUniqueStrKeys
                                    Next f4
                                End If
                            Next f3
                        End If
                    Next f2
                End If
            Next f1
        ElseIf dims > 4 Then
            m_importTruncated = True
        End If
        ImportVariantIntoNode = idx
        Exit Function
    End If
    '
    idx = AllocNode(jeNull)
    m_nodes(idx).keyName = keyName
    ApplyVariantToNode idx, val, -1
    If parentIdx >= 0 Then AppendChildNode parentIdx, idx
    ImportVariantIntoNode = idx
End Function

Private Function GetArrayDims(ByRef arr As Variant) As Long
    If Not IsArray(arr) Then Exit Function
    Dim d As Long, tmp As Long
    On Error Resume Next
    Do
        d = d + 1
        tmp = LBound(arr, d)
    Loop Until Err.Number <> 0
    Err.Clear
    On Error GoTo 0
    GetArrayDims = d - 1
End Function

'===============================================================================
' LibJSON.bas Parser & Serializer Adapter (Zero Duplicate Parser/Serializer)
'===============================================================================
Private Function IsJsonBlank(ByRef rawText As String) As Boolean
    Dim n As Long: n = Len(rawText)
    Dim i As Long, ch As Long
    For i = 1 To n
        ch = AscW(mid$(rawText, i, 1))
        If ch <> 32 And ch <> 9 And ch <> 10 And ch <> 13 Then Exit Function
    Next i
    IsJsonBlank = True
End Function

Private Function ParseJsonIntoArena(ByRef rawJson As Variant) As Boolean
    ClearParseErrorState
    '
    ' Treat empty / whitespace-only string input as an intentional empty document
    Dim isStrIn As Boolean
    Dim rawStr As String
    Dim hasRawStr As Boolean
    If Not IsObject(rawJson) And Not IsArray(rawJson) Then
        isStrIn = (VarType(rawJson) = vbString)
    End If
    If isStrIn Then
        If LenB(rawJson) = 0 Then
            ResetArena
            ParseJsonIntoArena = True
            Exit Function
        End If
        Dim ch1 As Long: ch1 = AscW(Left$(rawJson, 1))
        If ch1 = 32 Or ch1 = 9 Or ch1 = 10 Or ch1 = 13 Then
            rawStr = CStr(rawJson)
            hasRawStr = True
            If IsJsonBlank(rawStr) Then
                ResetArena
                ParseJsonIntoArena = True
                Exit Function
            End If
        End If
    End If
    '
    Dim pr As ParseResult
    pr = LibJSON.Parse(rawJson, maxNestingDepth:=MAX_PARSE_DEPTH)
    If Not pr.IsValid Then
        m_lastError = pr.Error
        m_lastErrorPos = pr.Position
        If isStrIn Then
            If Not hasRawStr Then rawStr = CStr(rawJson)
            ComputeLineColFromPos rawStr, pr.Position, m_lastErrorLine, m_lastErrorCol
        Else
            m_lastErrorLine = 1
            m_lastErrorCol = MaxLng(1, pr.Position)
        End If
        ParseJsonIntoArena = False
        Exit Function
    End If
    '
    ResetArena
    m_rootIdx = ImportVariantIntoNode(pr.Value, -1, vbNullString, 0, True)
    ParseJsonIntoArena = True
End Function

' Parses a standalone JSON fragment directly into the live arena (for Paste JSON)
Private Function ParseJsonFragment(ByRef rawFragment As String) As Long
    ParseJsonFragment = -1
    If IsJsonBlank(rawFragment) Then Exit Function
    Dim pr As ParseResult
    pr = LibJSON.Parse(rawFragment, maxNestingDepth:=MAX_PARSE_DEPTH)
    If Not pr.IsValid Then Exit Function
    ParseJsonFragment = ImportVariantIntoNode(pr.Value, -1, vbNullString, 0, True)
End Function

Private Sub ComputeLineColFromPos(ByRef src As String _
                                , ByVal charPos As Long _
                                , ByRef outLine As Long _
                                , ByRef outCol As Long)
    outLine = 1
    outCol = 1
    Dim n As Long: n = Len(src)
    Dim lim As Long: lim = MinLng(MaxLng(0, charPos - 1), n)
    If lim <= 0 Then Exit Sub
    Dim lastLf As Long
    Dim lfPos As Long: lfPos = InStr(1, src, vbLf, vbBinaryCompare)
    Do While lfPos > 0 And lfPos <= lim
        outLine = outLine + 1
        lastLf = lfPos
        lfPos = InStr(lfPos + 1, src, vbLf, vbBinaryCompare)
    Loop
    outCol = 1 + (lim - lastLf)
    If lim - lastLf <= 256 Then
        Dim i As Long
        For i = lastLf + 1 To lim
            If AscW(mid$(src, i, 1)) = 13 Then outCol = outCol - 1
        Next i
    Else
        Dim crPos As Long: crPos = InStr(lastLf + 1, src, vbCr, vbBinaryCompare)
        Do While crPos > 0 And crPos <= lim
            outCol = outCol - 1
            crPos = InStr(crPos + 1, src, vbCr, vbBinaryCompare)
        Loop
    End If
End Sub

Private Function TryParseJsonNumber(ByVal rawText As String _
                                  , ByRef outNum As Double _
                                  , ByRef outLexeme As String _
                                  , Optional ByRef outIsExactDec As Boolean = False) As Boolean
    outIsExactDec = False
    Dim s As String: s = Trim$(rawText)
    If LenB(s) = 0 Then Exit Function
    Dim pr As ParseResult
    pr = LibJSON.Parse(s)
    If Not pr.IsValid Then Exit Function
    If IsObject(pr.Value) Or IsNull(pr.Value) Or IsEmpty(pr.Value) Then Exit Function
    Dim vt As VbVarType: vt = VarType(pr.Value)
    If vt = vbBoolean Or vt = vbString Then Exit Function
    If Not IsNumeric(pr.Value) Then Exit Function
    outNum = CDbl(pr.Value)
    outIsExactDec = (vt = vbDecimal Or vt = vbCurrency Or vt = VT_LONGLONG)
    outLexeme = LibJSON.Serialize(pr.Value, IndentSpaces:=0, EscapeNonASCII:=False)
    TryParseJsonNumber = True
End Function

Private Function FormatDoubleInvariant(ByVal d As Double) As String
    Dim s As String: s = Str$(d)
    If InStr(1, s, "#", vbBinaryCompare) > 0 Or InStr(1, s, "I", vbTextCompare) > 0 Or InStr(1, s, "N", vbTextCompare) > 0 Then
        FormatDoubleInvariant = "null"
        Exit Function
    End If
    If AscW(s) = 32 Then s = mid$(s, 2)
    If AscW(s) = 46 Then
        s = "0" & s
    ElseIf Len(s) >= 2 Then
        If AscW(s) = 45 And AscW(mid$(s, 2, 1)) = 46 Then s = "-0." & mid$(s, 3)
    End If
    FormatDoubleInvariant = s
End Function

Private Sub ExportNodeIntoVariant(ByVal idx As Long _
                                , ByVal depth As Long _
                                , ByRef outVal As Variant)
    If idx < 0 Or depth > MAX_PARSE_DEPTH Then
        outVal = Null
        Exit Sub
    End If
    Select Case m_nodes(idx).NodeType
        Case jeNull
            outVal = Null
        Case jeBoolean
            outVal = m_nodes(idx).BoolVal
        Case jeNumber
            If m_nodes(idx).IsExactDecimal And LenB(m_nodes(idx).strVal) > 0 Then
                outVal = ParseExactDecimalInvariant(m_nodes(idx).strVal, m_nodes(idx).numVal)
            Else
                outVal = m_nodes(idx).numVal
            End If
        Case jeString
            outVal = m_nodes(idx).strVal
        Case jeObject
            Dim d As New Dictionary
            Dim chO As Long: chO = m_nodes(idx).FirstChildIdx
            Dim vO As Variant
            Do While chO >= 0
                ExportNodeIntoVariant chO, depth + 1, vO
                Dim kName As String: kName = m_nodes(chO).keyName
                If IsObject(vO) Then Set d(kName) = vO Else d(kName) = vO
                chO = m_nodes(chO).NextSibIdx
            Loop
            Set outVal = d
        Case jeArray
            Dim col As New Collection
            Dim chA As Long: chA = m_nodes(idx).FirstChildIdx
            Dim vA As Variant
            Do While chA >= 0
                ExportNodeIntoVariant chA, depth + 1, vA
                col.Add vA
                chA = m_nodes(chA).NextSibIdx
            Loop
            Set outVal = col
    End Select
End Sub

Private Function SerializeNode(ByVal rootNode As Long _
                             , ByVal pretty As Boolean _
                             , ByVal indentSp As Long) As String
    If rootNode < 0 Then Exit Function
    Dim v As Variant
    ExportNodeIntoVariant rootNode, 0, v
    Dim sp As Long
    If pretty Then sp = ClampLng(indentSp, 1, 16) Else sp = 0
    SerializeNode = LibJSON.Serialize(v, IndentSpaces:=sp, EscapeNonASCII:=m_escapeNonASCII)
End Function

Private Function SerializeNodeCanonical(ByVal rootNode As Long) As String
    If rootNode < 0 Then Exit Function
    Dim v As Variant
    ExportNodeIntoVariant rootNode, 0, v
    SerializeNodeCanonical = LibJSON.Serialize(v, IndentSpaces:=0, EscapeNonASCII:=False, sortKeys:=True)
End Function

Private Function ClampVariantToNonNegLng(ByVal v As Variant) As Long
    Dim d As Double: d = CDbl(v)
    If d <= 0# Then
        ClampVariantToNonNegLng = 0
    ElseIf d >= 2147483647# Then
        ClampVariantToNonNegLng = 2147483647
    Else
        ClampVariantToNonNegLng = CLng(Int(d))
    End If
End Function

Private Sub SyncSchemaErrorFromAst()
    If Not m_hasSchema Or m_schemaRootIdx < 0 Or m_rootIdx < 0 Then
        ClearSchemaErrorState
        Exit Sub
    End If
    Dim ePath As String, eMsg As String
    If ValidateAstAgainstSchema(m_rootIdx, m_schemaRootIdx, "$", ePath, eMsg) Then
        ClearSchemaErrorState
    Else
        m_schemaErrorPath = ePath
        m_schemaError = eMsg
    End If
End Sub

Private Sub SyncSchemaValidationAfterChange()
    If m_viewMode = jeViewRaw And m_rawBuilt And m_rawDirty Then
        ValidateRawTextLive
    Else
        SyncSchemaErrorFromAst
    End If
End Sub

Private Sub FinalizeTemplateSchemaNulls()
    Dim i As Long
    For i = 0 To m_schemaCount - 1
        If m_schemaNodes(i).TypeMask = SCHEMA_MASK_NULL Then
            m_schemaNodes(i).TypeMask = SCHEMA_MASK_ALL
        End If
    Next i
End Sub

'===============================================================================
' Arena-Based JSON Schema & Template Engine
'===============================================================================
Private Function IsDictionaryObject(ByVal val As Variant) As Boolean
    If Not IsObject(val) Then Exit Function
    If val Is Nothing Then Exit Function
    If TypeOf val Is Dictionary Then
        IsDictionaryObject = True
    ElseIf StrComp(TypeName(val), "Dictionary", vbBinaryCompare) = 0 Then
        IsDictionaryObject = True
    End If
End Function

Private Sub ResetSchemaArena()
    m_hasSchema = False
    m_schemaRootIdx = -1
    m_schemaCount = 0
    m_schemaCap = 0
    m_schemaIgnoredKeywords = vbNullString
    Erase m_schemaNodes
    ClearSchemaErrorState
    ClearActionErrorState
End Sub

Private Sub ClearSchemaErrorState()
    m_schemaError = vbNullString
    m_schemaErrorPath = vbNullString
End Sub

Private Sub ClearActionErrorState()
    m_lastActionError = vbNullString
    m_lastActionErrorPath = vbNullString
End Sub

Private Sub ReportSchemaValidationError(ByVal errPath As String, ByVal errMsg As String)
    m_lastActionErrorPath = errPath
    m_lastActionError = errMsg
    If m_viewMode = jeViewRaw And m_rawBuilt Then UpdateRawErrorBanner
    RefreshFooter
    RaiseEvent ValidationError(errPath, errMsg)
End Sub

Private Function AllocSchemaNode() As Long
    If m_schemaCount >= m_schemaCap Then
        Dim newCap As Long
        If m_schemaCap = 0 Then newCap = 32 Else newCap = m_schemaCap * 2
        ReDim Preserve m_schemaNodes(0 To newCap - 1)
        m_schemaCap = newCap
    End If
    Dim idx As Long: idx = m_schemaCount
    m_schemaCount = m_schemaCount + 1
    With m_schemaNodes(idx)
        .TypeMask = SCHEMA_MASK_NONE
        .IsInteger = False
        .IsFalseSchema = False
        .propKey = vbNullString
        .IsRequired = False
        .IsReadOnly = False
        .AdditionalPropsMode = sapAllow
        .AdditionalPropsIdx = -1
        .FirstPropIdx = -1
        .LastPropIdx = -1
        .NextPropIdx = -1
        .PropCount = 0
        .RequiredPropCount = 0
        Set .PropMap = Nothing
        .ItemsSchemaIdx = -1
        .HasDefault = False
        .DefaultJson = vbNullString
        .EnumCount = 0
        .HasMin = False
        .MinVal = 0#
        .MinExclusive = False
        .HasMax = False
        .MaxVal = 0#
        .MaxExclusive = False
        .HasMinLen = False
        .MinLen = 0
        .HasMaxLen = False
        .MaxLen = 0
        .HasMinItems = False
        .MinItems = 0
        .HasMaxItems = False
        .MaxItems = 0
    End With
    AllocSchemaNode = idx
End Function

Private Function FindSchemaProp(ByVal objSIdx As Long, ByRef keyName As String) As Long
    FindSchemaProp = -1
    If objSIdx < 0 Or objSIdx >= m_schemaCount Then Exit Function
    If m_schemaNodes(objSIdx).PropCount >= 8 Then
        If m_schemaNodes(objSIdx).PropMap Is Nothing Then
            Dim pm As New Dictionary
            pm.CompareMode = vbBinaryCompare
            Dim curM As Long: curM = m_schemaNodes(objSIdx).FirstPropIdx
            Do While curM >= 0
                pm(m_schemaNodes(curM).propKey) = curM
                curM = m_schemaNodes(curM).NextPropIdx
            Loop
            Set m_schemaNodes(objSIdx).PropMap = pm
        End If
        If m_schemaNodes(objSIdx).PropMap.Exists(keyName) Then
            FindSchemaProp = CLng(m_schemaNodes(objSIdx).PropMap(keyName))
        End If
        Exit Function
    End If
    Dim cur As Long: cur = m_schemaNodes(objSIdx).FirstPropIdx
    Do While cur >= 0
        If StrComp(m_schemaNodes(cur).propKey, keyName, vbBinaryCompare) = 0 Then
            FindSchemaProp = cur
            Exit Function
        End If
        cur = m_schemaNodes(cur).NextPropIdx
    Loop
End Function

Private Sub AppendSchemaProp(ByVal objSIdx As Long, ByVal propSIdx As Long)
    If objSIdx < 0 Or propSIdx < 0 Then Exit Sub
    m_schemaNodes(propSIdx).NextPropIdx = -1
    If m_schemaNodes(objSIdx).FirstPropIdx < 0 Then
        m_schemaNodes(objSIdx).FirstPropIdx = propSIdx
        m_schemaNodes(objSIdx).LastPropIdx = propSIdx
    Else
        m_schemaNodes(m_schemaNodes(objSIdx).LastPropIdx).NextPropIdx = propSIdx
        m_schemaNodes(objSIdx).LastPropIdx = propSIdx
    End If
    m_schemaNodes(objSIdx).PropCount = m_schemaNodes(objSIdx).PropCount + 1
    If m_schemaNodes(propSIdx).IsRequired Then
        m_schemaNodes(objSIdx).RequiredPropCount = m_schemaNodes(objSIdx).RequiredPropCount + 1
    End If
    If Not m_schemaNodes(objSIdx).PropMap Is Nothing Then
        m_schemaNodes(objSIdx).PropMap(m_schemaNodes(propSIdx).propKey) = propSIdx
    End If
End Sub

Private Function NodeTypeToMask(ByVal nt As jeNodeType) As SchemaTypeMask
    Select Case nt
        Case jeNull:    NodeTypeToMask = SCHEMA_MASK_NULL
        Case jeString:  NodeTypeToMask = SCHEMA_MASK_STRING
        Case jeNumber:  NodeTypeToMask = SCHEMA_MASK_NUMBER
        Case jeBoolean: NodeTypeToMask = SCHEMA_MASK_BOOLEAN
        Case jeObject:  NodeTypeToMask = SCHEMA_MASK_OBJECT
        Case jeArray:   NodeTypeToMask = SCHEMA_MASK_ARRAY
        Case Else:      NodeTypeToMask = SCHEMA_MASK_NONE
    End Select
End Function

Private Function IsTypeAllowedBySchema(ByVal sIdx As Long, ByVal nt As jeNodeType) As Boolean
    If sIdx < 0 Or sIdx >= m_schemaCount Then
        IsTypeAllowedBySchema = True
        Exit Function
    End If
    If m_schemaNodes(sIdx).IsFalseSchema Then Exit Function
    Dim m As SchemaTypeMask: m = m_schemaNodes(sIdx).TypeMask
    If m = SCHEMA_MASK_NONE Then
        IsTypeAllowedBySchema = True
    Else
        IsTypeAllowedBySchema = ((m And NodeTypeToMask(nt)) <> 0)
    End If
End Function

Private Function AllowedTypeCount(ByVal sIdx As Long) As Long
    If sIdx < 0 Or sIdx >= m_schemaCount Then
        AllowedTypeCount = 6
        Exit Function
    End If
    If m_schemaNodes(sIdx).IsFalseSchema Then Exit Function
    Dim m As SchemaTypeMask: m = m_schemaNodes(sIdx).TypeMask
    If m = SCHEMA_MASK_NONE Then
        AllowedTypeCount = 6
        Exit Function
    End If
    Dim cnt As Long
    If (m And SCHEMA_MASK_NULL) <> 0 Then cnt = cnt + 1
    If (m And SCHEMA_MASK_STRING) <> 0 Then cnt = cnt + 1
    If (m And SCHEMA_MASK_NUMBER) <> 0 Then cnt = cnt + 1
    If (m And SCHEMA_MASK_BOOLEAN) <> 0 Then cnt = cnt + 1
    If (m And SCHEMA_MASK_OBJECT) <> 0 Then cnt = cnt + 1
    If (m And SCHEMA_MASK_ARRAY) <> 0 Then cnt = cnt + 1
    AllowedTypeCount = cnt
End Function

Private Function DescribeTypeMask(ByVal sIdx As Long) As String
    If sIdx < 0 Or sIdx >= m_schemaCount Then
        DescribeTypeMask = "any"
        Exit Function
    End If
    If m_schemaNodes(sIdx).IsFalseSchema Then
        DescribeTypeMask = "never"
        Exit Function
    End If
    Dim m As SchemaTypeMask: m = m_schemaNodes(sIdx).TypeMask
    If m = SCHEMA_MASK_NONE Or m = SCHEMA_MASK_ALL Then
        DescribeTypeMask = "any"
        Exit Function
    End If
    Dim res As String
    If (m And SCHEMA_MASK_STRING) <> 0 Then res = res & IIf(LenB(res) > 0, "/", vbNullString) & "string"
    If (m And SCHEMA_MASK_NUMBER) <> 0 Then
        res = res & IIf(LenB(res) > 0, "/", vbNullString) & IIf(m_schemaNodes(sIdx).IsInteger, "integer", "number")
    End If
    If (m And SCHEMA_MASK_BOOLEAN) <> 0 Then res = res & IIf(LenB(res) > 0, "/", vbNullString) & "boolean"
    If (m And SCHEMA_MASK_NULL) <> 0 Then res = res & IIf(LenB(res) > 0, "/", vbNullString) & "null"
    If (m And SCHEMA_MASK_OBJECT) <> 0 Then res = res & IIf(LenB(res) > 0, "/", vbNullString) & "object"
    If (m And SCHEMA_MASK_ARRAY) <> 0 Then res = res & IIf(LenB(res) > 0, "/", vbNullString) & "array"
    DescribeTypeMask = res
End Function

Private Function PrimaryNodeTypeFromSchema(ByVal sIdx As Long) As jeNodeType
    If sIdx < 0 Or sIdx >= m_schemaCount Then
        PrimaryNodeTypeFromSchema = jeString
        Exit Function
    End If
    Dim m As SchemaTypeMask: m = m_schemaNodes(sIdx).TypeMask
    If m = SCHEMA_MASK_NONE Then
        If m_schemaNodes(sIdx).PropCount > 0 Then
            PrimaryNodeTypeFromSchema = jeObject
        ElseIf m_schemaNodes(sIdx).ItemsSchemaIdx >= 0 Then
            PrimaryNodeTypeFromSchema = jeArray
        Else
            PrimaryNodeTypeFromSchema = jeString
        End If
        Exit Function
    End If
    If (m And SCHEMA_MASK_STRING) <> 0 Then
        PrimaryNodeTypeFromSchema = jeString
    ElseIf (m And SCHEMA_MASK_NUMBER) <> 0 Then
        PrimaryNodeTypeFromSchema = jeNumber
    ElseIf (m And SCHEMA_MASK_BOOLEAN) <> 0 Then
        PrimaryNodeTypeFromSchema = jeBoolean
    ElseIf (m And SCHEMA_MASK_OBJECT) <> 0 Then
        PrimaryNodeTypeFromSchema = jeObject
    ElseIf (m And SCHEMA_MASK_ARRAY) <> 0 Then
        PrimaryNodeTypeFromSchema = jeArray
    Else
        PrimaryNodeTypeFromSchema = jeNull
    End If
End Function

Private Function ParseSchemaTypeToken(ByVal rawTok As String, ByRef outIsInt As Boolean) As SchemaTypeMask
    Select Case LCase$(Trim$(rawTok))
        Case "null":    ParseSchemaTypeToken = SCHEMA_MASK_NULL
        Case "string":  ParseSchemaTypeToken = SCHEMA_MASK_STRING
        Case "number":  ParseSchemaTypeToken = SCHEMA_MASK_NUMBER
        Case "integer": ParseSchemaTypeToken = SCHEMA_MASK_NUMBER: outIsInt = True
        Case "boolean": ParseSchemaTypeToken = SCHEMA_MASK_BOOLEAN
        Case "object":  ParseSchemaTypeToken = SCHEMA_MASK_OBJECT
        Case "array":   ParseSchemaTypeToken = SCHEMA_MASK_ARRAY
    End Select
End Function

Private Function FormatEnumDisplayVariant(ByVal v As Variant) As String
    If IsNull(v) Or IsEmpty(v) Then
        FormatEnumDisplayVariant = "null"
    ElseIf IsObject(v) Or IsArray(v) Then
        FormatEnumDisplayVariant = LibJSON.Serialize(v, IndentSpaces:=0, EscapeNonASCII:=False)
    ElseIf VarType(v) = vbBoolean Then
        FormatEnumDisplayVariant = IIf(CBool(v), "true", "false")
    ElseIf VarType(v) = vbString Then
        FormatEnumDisplayVariant = CStr(v)
    Else
        FormatEnumDisplayVariant = LibJSON.Serialize(v, IndentSpaces:=0, EscapeNonASCII:=False)
    End If
End Function

Private Function TryReadDictProp(ByVal dobj As Object, ByVal keyName As String, ByRef outVal As Variant) As Boolean
    If dobj Is Nothing Then Exit Function
    If Not dobj.Exists(keyName) Then Exit Function
    If IsObject(dobj(keyName)) Then
        Set outVal = dobj(keyName)
    Else
        outVal = dobj(keyName)
    End If
    TryReadDictProp = True
End Function

Private Function IsNumericScalarVariant(ByVal v As Variant) As Boolean
    If IsObject(v) Or IsArray(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Dim vt As VbVarType: vt = VarType(v)
    IsNumericScalarVariant = (vt = vbByte Or vt = vbInteger Or vt = vbLong Or vt = vbSingle Or vt = vbDouble Or vt = vbCurrency Or vt = vbDecimal Or vt = VT_LONGLONG)
End Function

Private Sub RecordIgnoredSchemaKeyword(ByVal kw As String)
    If LenB(kw) = 0 Then Exit Sub
    If LenB(m_schemaIgnoredKeywords) = 0 Then
        m_schemaIgnoredKeywords = kw
    ElseIf InStr(1, ", " & m_schemaIgnoredKeywords & ", ", ", " & kw & ", ", vbBinaryCompare) = 0 Then
        m_schemaIgnoredKeywords = m_schemaIgnoredKeywords & ", " & kw
    End If
End Sub

Private Function IsSupportedOrMetaSchemaKeyword(ByRef kw As String) As Boolean
    Select Case kw
        Case "type", "readOnly", "minimum", "exclusiveMinimum", "maximum", "exclusiveMaximum" _
           , "minLength", "maxLength", "minItems", "maxItems", "default", "enum" _
           , "properties", "required", "additionalProperties", "items" _
           , "$schema", "$id", "title", "description", "$comment"
            IsSupportedOrMetaSchemaKeyword = True
    End Select
End Function

Private Function CompileJsonSchemaDict(ByVal dobj As Object _
                                     , ByVal propKey As String _
                                     , ByVal depth As Long) As Long
    If dobj Is Nothing Or depth > MAX_PARSE_DEPTH Then
        CompileJsonSchemaDict = -1
        Exit Function
    End If
    Dim sIdx As Long: sIdx = AllocSchemaNode()
    m_schemaNodes(sIdx).propKey = propKey
    '
    ' Track any unsupported schema keywords for host diagnostics
    If dobj.Count > 0 Then
        Dim skKeys As Variant: skKeys = dobj.keys
        Dim ski As Long
        For ski = LBound(skKeys) To UBound(skKeys)
            Dim skName As String: skName = SafeDictKeyToString(skKeys(ski))
            If Not IsSupportedOrMetaSchemaKeyword(skName) Then RecordIgnoredSchemaKeyword skName
        Next ski
    End If
    '
    Dim v As Variant
    ' 1. "type" (string or array of strings)
    If TryReadDictProp(dobj, "type", v) Then
        Dim sawNum As Boolean, sawInt As Boolean, isIntTok As Boolean
        If Not IsObject(v) And Not IsArray(v) Then
            If VarType(v) = vbString Then
                isIntTok = False
                Dim singleMask As SchemaTypeMask: singleMask = ParseSchemaTypeToken(CStr(v), isIntTok)
                If singleMask = SCHEMA_MASK_NONE Then RecordIgnoredSchemaKeyword "type:" & Trim$(CStr(v))
                m_schemaNodes(sIdx).TypeMask = singleMask
                m_schemaNodes(sIdx).IsInteger = isIntTok
            End If
        ElseIf IsObject(v) Then
            If TypeOf v Is VBA.Collection Then
                Dim tItem As Variant
                For Each tItem In v
                    AccumulateSchemaTypeToken sIdx, tItem, sawNum, sawInt
                Next tItem
                m_schemaNodes(sIdx).IsInteger = (sawInt And Not sawNum)
            End If
        ElseIf IsArray(v) Then
            If GetArrayDims(v) = 1 Then
                Dim ti As Long
                For ti = LBound(v) To UBound(v)
                    AccumulateSchemaTypeToken sIdx, v(ti), sawNum, sawInt
                Next ti
                m_schemaNodes(sIdx).IsInteger = (sawInt And Not sawNum)
            End If
        End If
    End If
    '
    ' 2. readOnly
    If TryReadDictProp(dobj, "readOnly", v) Then
        If Not IsObject(v) And Not IsArray(v) Then
            If VarType(v) = vbBoolean Then m_schemaNodes(sIdx).IsReadOnly = CBool(v)
        End If
    End If
    '
    ' 3. Numeric bounds (supports Draft-07 numeric exclusiveMin/Max AND Draft-04 boolean)
    If TryReadDictProp(dobj, "minimum", v) Then
        If IsNumericScalarVariant(v) Then
            m_schemaNodes(sIdx).HasMin = True
            m_schemaNodes(sIdx).MinVal = CDbl(v)
        End If
    End If
    If TryReadDictProp(dobj, "exclusiveMinimum", v) Then
        If IsNumericScalarVariant(v) Then
            Dim exMinD As Double: exMinD = CDbl(v)
            If (Not m_schemaNodes(sIdx).HasMin) Or (exMinD >= m_schemaNodes(sIdx).MinVal) Then
                m_schemaNodes(sIdx).HasMin = True
                m_schemaNodes(sIdx).MinVal = exMinD
                m_schemaNodes(sIdx).MinExclusive = True
            End If
        ElseIf Not IsObject(v) And Not IsArray(v) Then
            If VarType(v) = vbBoolean Then m_schemaNodes(sIdx).MinExclusive = CBool(v)
        End If
    End If
    If TryReadDictProp(dobj, "maximum", v) Then
        If IsNumericScalarVariant(v) Then
            m_schemaNodes(sIdx).HasMax = True
            m_schemaNodes(sIdx).MaxVal = CDbl(v)
        End If
    End If
    If TryReadDictProp(dobj, "exclusiveMaximum", v) Then
        If IsNumericScalarVariant(v) Then
            Dim exMaxD As Double: exMaxD = CDbl(v)
            If (Not m_schemaNodes(sIdx).HasMax) Or (exMaxD <= m_schemaNodes(sIdx).MaxVal) Then
                m_schemaNodes(sIdx).HasMax = True
                m_schemaNodes(sIdx).MaxVal = exMaxD
                m_schemaNodes(sIdx).MaxExclusive = True
            End If
        ElseIf Not IsObject(v) And Not IsArray(v) Then
            If VarType(v) = vbBoolean Then m_schemaNodes(sIdx).MaxExclusive = CBool(v)
        End If
    End If
    '
    ' 4. String & Array length bounds
    If TryReadDictProp(dobj, "minLength", v) Then
        If IsNumericScalarVariant(v) Then
            m_schemaNodes(sIdx).HasMinLen = True
            m_schemaNodes(sIdx).MinLen = ClampVariantToNonNegLng(v)
        End If
    End If
    If TryReadDictProp(dobj, "maxLength", v) Then
        If IsNumericScalarVariant(v) Then
            m_schemaNodes(sIdx).HasMaxLen = True
            m_schemaNodes(sIdx).MaxLen = ClampVariantToNonNegLng(v)
        End If
    End If
    If TryReadDictProp(dobj, "minItems", v) Then
        If IsNumericScalarVariant(v) Then
            m_schemaNodes(sIdx).HasMinItems = True
            m_schemaNodes(sIdx).MinItems = ClampVariantToNonNegLng(v)
        End If
    End If
    If TryReadDictProp(dobj, "maxItems", v) Then
        If IsNumericScalarVariant(v) Then
            m_schemaNodes(sIdx).HasMaxItems = True
            m_schemaNodes(sIdx).MaxItems = ClampVariantToNonNegLng(v)
        End If
    End If
    '
    ' 5. "default"
    If TryReadDictProp(dobj, "default", v) Then
        m_schemaNodes(sIdx).HasDefault = True
        m_schemaNodes(sIdx).DefaultJson = LibJSON.Serialize(v, IndentSpaces:=0, EscapeNonASCII:=False)
    End If
    '
    ' 6. "enum"
    If TryReadDictProp(dobj, "enum", v) Then
        Dim eCnt As Long
        If IsObject(v) Then
            If TypeOf v Is VBA.Collection Then
                eCnt = v.Count
                If eCnt > 0 Then
                    AllocSchemaEnumArrays sIdx, eCnt
                    Dim ei As Long
                    For ei = 1 To eCnt
                        PopulateSchemaEnumEntry sIdx, ei - 1, v(ei)
                    Next ei
                    m_schemaNodes(sIdx).EnumCount = eCnt
                End If
            End If
        ElseIf IsArray(v) Then
            If GetArrayDims(v) = 1 Then
                Dim eLo As Long: eLo = LBound(v)
                Dim eHi As Long: eHi = UBound(v)
                eCnt = eHi - eLo + 1
                If eCnt > 0 Then
                    AllocSchemaEnumArrays sIdx, eCnt
                    Dim ek As Long
                    For ek = eLo To eHi
                        PopulateSchemaEnumEntry sIdx, ek - eLo, v(ek)
                    Next ek
                    m_schemaNodes(sIdx).EnumCount = eCnt
                End If
            End If
        End If
    End If
    '
    ' 7. "properties"
    If TryReadDictProp(dobj, "properties", v) Then
        If IsDictionaryObject(v) Then
            Dim propsDict As Object: Set propsDict = v
            If propsDict.Count > 0 Then
                Dim pKeys As Variant: pKeys = propsDict.keys
                Dim pItems As Variant: pItems = propsDict.Items
                Dim pkIdx As Long
                For pkIdx = LBound(pKeys) To UBound(pKeys)
                    Dim pKeyStr As String: pKeyStr = SafeDictKeyToString(pKeys(pkIdx))
                    If IsDictionaryObject(pItems(pkIdx)) Then
                        Dim childS As Long: childS = CompileJsonSchemaDict(pItems(pkIdx), pKeyStr, depth + 1)
                        If childS >= 0 Then AppendSchemaProp sIdx, childS
                    ElseIf Not IsObject(pItems(pkIdx)) And Not IsArray(pItems(pkIdx)) Then
                        If VarType(pItems(pkIdx)) = vbBoolean Then
                            childS = AllocSchemaNode()
                            m_schemaNodes(childS).propKey = pKeyStr
                            m_schemaNodes(childS).IsFalseSchema = (Not CBool(pItems(pkIdx)))
                            AppendSchemaProp sIdx, childS
                        End If
                    End If
                Next pkIdx
            End If
        End If
    End If
    '
    ' 8. "additionalProperties" (compiled before "required" so required keys inherit it)
    Dim addPropsDict As Object
    Dim addPropsDisallowed As Boolean
    If TryReadDictProp(dobj, "additionalProperties", v) Then
        If IsDictionaryObject(v) Then
            Set addPropsDict = v
            Dim addS As Long: addS = CompileJsonSchemaDict(v, vbNullString, depth + 1)
            If addS >= 0 Then
                m_schemaNodes(sIdx).AdditionalPropsMode = sapSchema
                m_schemaNodes(sIdx).AdditionalPropsIdx = addS
            End If
        ElseIf Not IsObject(v) And Not IsArray(v) Then
            If VarType(v) = vbBoolean Then
                If Not CBool(v) Then
                    m_schemaNodes(sIdx).AdditionalPropsMode = sapDisallow
                    addPropsDisallowed = True
                End If
            End If
        End If
    End If
    '
    ' 9. "required"
    If TryReadDictProp(dobj, "required", v) Then
        If IsObject(v) Then
            If TypeOf v Is VBA.Collection Then
                Dim rItem As Variant
                For Each rItem In v
                    If Not IsObject(rItem) And Not IsArray(rItem) Then
                        If VarType(rItem) = vbString Then MarkSchemaPropRequired sIdx, CStr(rItem), addPropsDict, addPropsDisallowed, depth
                    End If
                Next rItem
            End If
        ElseIf IsArray(v) Then
            If GetArrayDims(v) = 1 Then
                Dim ri As Long
                For ri = LBound(v) To UBound(v)
                    If Not IsObject(v(ri)) And Not IsArray(v(ri)) Then
                        If VarType(v(ri)) = vbString Then MarkSchemaPropRequired sIdx, CStr(v(ri)), addPropsDict, addPropsDisallowed, depth
                    End If
                Next ri
            End If
        End If
    End If
    '
    ' 10. "items"
    If TryReadDictProp(dobj, "items", v) Then
        If IsDictionaryObject(v) Then
            m_schemaNodes(sIdx).ItemsSchemaIdx = CompileJsonSchemaDict(v, vbNullString, depth + 1)
        End If
    End If
    '
    CompileJsonSchemaDict = sIdx
End Function

Private Sub MarkSchemaPropRequired(ByVal objSIdx As Long _
                                 , ByRef reqKey As String _
                                 , ByVal addPropsDict As Object _
                                 , ByVal addPropsDisallowed As Boolean _
                                 , ByVal depth As Long)
    Dim pS As Long: pS = FindSchemaProp(objSIdx, reqKey)
    If pS < 0 Then
        If Not addPropsDict Is Nothing Then
            pS = CompileJsonSchemaDict(addPropsDict, reqKey, depth + 1)
            If pS < 0 Then Exit Sub
        Else
            pS = AllocSchemaNode()
            m_schemaNodes(pS).propKey = reqKey
            If addPropsDisallowed Then m_schemaNodes(pS).IsFalseSchema = True
        End If
        AppendSchemaProp objSIdx, pS
    End If
    If Not m_schemaNodes(pS).IsRequired Then
        m_schemaNodes(pS).IsRequired = True
        m_schemaNodes(objSIdx).RequiredPropCount = m_schemaNodes(objSIdx).RequiredPropCount + 1
    End If
End Sub

Private Function CompileTemplateVariant(ByVal val As Variant _
                                      , ByVal propKey As String _
                                      , ByVal depth As Long _
                                      , ByVal keepDefaults As Boolean) As Long
    If depth > MAX_PARSE_DEPTH Then
        CompileTemplateVariant = -1
        Exit Function
    End If
    Dim sIdx As Long: sIdx = AllocSchemaNode()
    m_schemaNodes(sIdx).propKey = propKey
    '
    If IsDictionaryObject(val) Then
        Dim dobj As Object: Set dobj = val
        m_schemaNodes(sIdx).TypeMask = SCHEMA_MASK_OBJECT
        m_schemaNodes(sIdx).AdditionalPropsMode = sapDisallow
        If dobj.Count > 0 Then
            Dim dKeys As Variant: dKeys = dobj.keys
            Dim dItems As Variant: dItems = dobj.Items
            Dim k As Long
            For k = LBound(dKeys) To UBound(dKeys)
                Dim kStr As String: kStr = SafeDictKeyToString(dKeys(k))
                Dim existingP As Long: existingP = FindSchemaProp(sIdx, kStr)
                If existingP >= 0 Then
                    MergeTemplateSchemaNode existingP, dItems(k), depth + 1, keepDefaults
                Else
                    Dim chS As Long: chS = CompileTemplateVariant(dItems(k), kStr, depth + 1, keepDefaults)
                    If chS >= 0 Then
                        m_schemaNodes(chS).IsRequired = True
                        AppendSchemaProp sIdx, chS
                    End If
                End If
            Next k
        End If
        CompileTemplateVariant = sIdx
        Exit Function
    End If
    '
    If IsObject(val) Then
        If val Is Nothing Then
            m_schemaNodes(sIdx).TypeMask = SCHEMA_MASK_NULL
            If keepDefaults Then
                m_schemaNodes(sIdx).HasDefault = True
                m_schemaNodes(sIdx).DefaultJson = "null"
            End If
            CompileTemplateVariant = sIdx
            Exit Function
        End If
        If TypeOf val Is VBA.Collection Then
            m_schemaNodes(sIdx).TypeMask = SCHEMA_MASK_ARRAY
            Dim cIdx As Long: cIdx = 0
            Dim colIt As Variant
            For Each colIt In val
                If cIdx = 0 Then
                    m_schemaNodes(sIdx).ItemsSchemaIdx = CompileTemplateVariant(colIt, vbNullString, depth + 1, keepDefaults)
                ElseIf m_schemaNodes(sIdx).ItemsSchemaIdx >= 0 Then
                    MergeTemplateSchemaNode m_schemaNodes(sIdx).ItemsSchemaIdx, colIt, depth + 1, keepDefaults
                End If
                cIdx = cIdx + 1
            Next colIt
            CompileTemplateVariant = sIdx
            Exit Function
        End If
        m_schemaNodes(sIdx).TypeMask = SCHEMA_MASK_STRING
        CompileTemplateVariant = sIdx
        Exit Function
    End If
    '
    If IsArray(val) Then
        m_schemaNodes(sIdx).TypeMask = SCHEMA_MASK_ARRAY
        If GetArrayDims(val) = 1 Then
            Dim ai As Long
            For ai = LBound(val, 1) To UBound(val, 1)
                If ai = LBound(val, 1) Then
                    m_schemaNodes(sIdx).ItemsSchemaIdx = CompileTemplateVariant(val(ai), vbNullString, depth + 1, keepDefaults)
                ElseIf m_schemaNodes(sIdx).ItemsSchemaIdx >= 0 Then
                    MergeTemplateSchemaNode m_schemaNodes(sIdx).ItemsSchemaIdx, val(ai), depth + 1, keepDefaults
                End If
            Next ai
        End If
        CompileTemplateVariant = sIdx
        Exit Function
    End If
    '
    Dim vt As VbVarType: vt = VarType(val)
    Select Case vt
        Case vbEmpty, vbNull
            m_schemaNodes(sIdx).TypeMask = SCHEMA_MASK_NULL
            If keepDefaults Then
                m_schemaNodes(sIdx).HasDefault = True
                m_schemaNodes(sIdx).DefaultJson = "null"
            End If
        Case vbBoolean
            m_schemaNodes(sIdx).TypeMask = SCHEMA_MASK_BOOLEAN
            If keepDefaults Then
                m_schemaNodes(sIdx).HasDefault = True
                m_schemaNodes(sIdx).DefaultJson = IIf(CBool(val), "true", "false")
            End If
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, VT_LONGLONG
            Dim numSer As String: numSer = LibJSON.Serialize(val, IndentSpaces:=0, EscapeNonASCII:=False)
            If numSer = "null" Then
                m_schemaNodes(sIdx).TypeMask = SCHEMA_MASK_NUMBER Or SCHEMA_MASK_NULL
            Else
                m_schemaNodes(sIdx).TypeMask = SCHEMA_MASK_NUMBER
                If keepDefaults Then
                    m_schemaNodes(sIdx).HasDefault = True
                    m_schemaNodes(sIdx).DefaultJson = numSer
                End If
            End If
        Case Else
            m_schemaNodes(sIdx).TypeMask = SCHEMA_MASK_STRING
            If keepDefaults Then
                m_schemaNodes(sIdx).HasDefault = True
                m_schemaNodes(sIdx).DefaultJson = LibJSON.Serialize(SafeVariantToString(val), IndentSpaces:=0, EscapeNonASCII:=False)
            End If
    End Select
    CompileTemplateVariant = sIdx
End Function

Private Sub MergeTemplateSchemaNode(ByVal targetSIdx As Long _
                                  , ByVal val As Variant _
                                  , ByVal depth As Long _
                                  , ByVal keepDefaults As Boolean)
    If targetSIdx < 0 Or depth > MAX_PARSE_DEPTH Then Exit Sub
    If IsDictionaryObject(val) Then
        Dim dobj As Object: Set dobj = val
        m_schemaNodes(targetSIdx).TypeMask = m_schemaNodes(targetSIdx).TypeMask Or SCHEMA_MASK_OBJECT
        m_schemaNodes(targetSIdx).AdditionalPropsMode = sapDisallow
        ' Any existing schema prop missing from this object instance becomes optional
        Dim curP As Long: curP = m_schemaNodes(targetSIdx).FirstPropIdx
        Do While curP >= 0
            If Not dobj.Exists(m_schemaNodes(curP).propKey) Then
                If m_schemaNodes(curP).IsRequired Then
                    m_schemaNodes(curP).IsRequired = False
                    m_schemaNodes(targetSIdx).RequiredPropCount = m_schemaNodes(targetSIdx).RequiredPropCount - 1
                End If
            End If
            curP = m_schemaNodes(curP).NextPropIdx
        Loop
        If dobj.Count > 0 Then
            Dim dKeys As Variant: dKeys = dobj.keys
            Dim dItems As Variant: dItems = dobj.Items
            Dim k As Long
            For k = LBound(dKeys) To UBound(dKeys)
                Dim kStr As String: kStr = SafeDictKeyToString(dKeys(k))
                Dim propS As Long: propS = FindSchemaProp(targetSIdx, kStr)
                If propS >= 0 Then
                    MergeTemplateSchemaNode propS, dItems(k), depth + 1, keepDefaults
                Else
                    Dim newP As Long: newP = CompileTemplateVariant(dItems(k), kStr, depth + 1, keepDefaults)
                    If newP >= 0 Then
                        m_schemaNodes(newP).IsRequired = False
                        AppendSchemaProp targetSIdx, newP
                    End If
                End If
            Next k
        End If
    ElseIf IsObject(val) Then
        If val Is Nothing Then
            m_schemaNodes(targetSIdx).TypeMask = m_schemaNodes(targetSIdx).TypeMask Or SCHEMA_MASK_NULL
        ElseIf TypeOf val Is VBA.Collection Then
            m_schemaNodes(targetSIdx).TypeMask = m_schemaNodes(targetSIdx).TypeMask Or SCHEMA_MASK_ARRAY
            Dim colIt As Variant
            For Each colIt In val
                If m_schemaNodes(targetSIdx).ItemsSchemaIdx < 0 Then
                    m_schemaNodes(targetSIdx).ItemsSchemaIdx = CompileTemplateVariant(colIt, vbNullString, depth + 1, keepDefaults)
                Else
                    MergeTemplateSchemaNode m_schemaNodes(targetSIdx).ItemsSchemaIdx, colIt, depth + 1, keepDefaults
                End If
            Next colIt
        Else
            m_schemaNodes(targetSIdx).TypeMask = m_schemaNodes(targetSIdx).TypeMask Or SCHEMA_MASK_STRING
        End If
    ElseIf IsArray(val) Then
        m_schemaNodes(targetSIdx).TypeMask = m_schemaNodes(targetSIdx).TypeMask Or SCHEMA_MASK_ARRAY
        If GetArrayDims(val) = 1 Then
            Dim ai As Long
            For ai = LBound(val, 1) To UBound(val, 1)
                If m_schemaNodes(targetSIdx).ItemsSchemaIdx < 0 Then
                    m_schemaNodes(targetSIdx).ItemsSchemaIdx = CompileTemplateVariant(val(ai), vbNullString, depth + 1, keepDefaults)
                Else
                    MergeTemplateSchemaNode m_schemaNodes(targetSIdx).ItemsSchemaIdx, val(ai), depth + 1, keepDefaults
                End If
            Next ai
        End If
    Else
        Dim vt As VbVarType: vt = VarType(val)
        Select Case vt
            Case vbEmpty, vbNull
                m_schemaNodes(targetSIdx).TypeMask = m_schemaNodes(targetSIdx).TypeMask Or SCHEMA_MASK_NULL
            Case vbBoolean
                m_schemaNodes(targetSIdx).TypeMask = m_schemaNodes(targetSIdx).TypeMask Or SCHEMA_MASK_BOOLEAN
            Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, VT_LONGLONG
                m_schemaNodes(targetSIdx).TypeMask = m_schemaNodes(targetSIdx).TypeMask Or SCHEMA_MASK_NUMBER
            Case Else
                m_schemaNodes(targetSIdx).TypeMask = m_schemaNodes(targetSIdx).TypeMask Or SCHEMA_MASK_STRING
        End Select
    End If
End Sub

Private Sub AccumulateSchemaTypeToken(ByVal sIdx As Long _
                                    , ByRef itemVal As Variant _
                                    , ByRef sawNum As Boolean _
                                    , ByRef sawInt As Boolean)
    If IsObject(itemVal) Or IsArray(itemVal) Then Exit Sub
    If VarType(itemVal) <> vbString Then Exit Sub
    Dim tok As String: tok = CStr(itemVal)
    Dim isIntTok As Boolean
    Dim tokMask As SchemaTypeMask: tokMask = ParseSchemaTypeToken(tok, isIntTok)
    If tokMask = SCHEMA_MASK_NONE Then RecordIgnoredSchemaKeyword "type:" & Trim$(tok)
    m_schemaNodes(sIdx).TypeMask = m_schemaNodes(sIdx).TypeMask Or tokMask
    If LCase$(Trim$(tok)) = "number" Then sawNum = True
    If isIntTok Then sawInt = True
End Sub

Private Sub AllocSchemaEnumArrays(ByVal sIdx As Long, ByVal eCnt As Long)
    ReDim m_schemaNodes(sIdx).EnumJson(0 To eCnt - 1)
    ReDim m_schemaNodes(sIdx).EnumDisplay(0 To eCnt - 1)
    ReDim m_schemaNodes(sIdx).EnumIsNum(0 To eCnt - 1)
    ReDim m_schemaNodes(sIdx).EnumNumVal(0 To eCnt - 1)
    ReDim m_schemaNodes(sIdx).EnumIsDec(0 To eCnt - 1)
End Sub

Private Sub PopulateSchemaEnumEntry(ByVal sIdx As Long, ByVal slotIdx As Long, ByVal itemVal As Variant)
    m_schemaNodes(sIdx).EnumJson(slotIdx) = LibJSON.Serialize(itemVal, IndentSpaces:=0, EscapeNonASCII:=False, sortKeys:=True)
    m_schemaNodes(sIdx).EnumDisplay(slotIdx) = FormatEnumDisplayVariant(itemVal)
    If IsNumericScalarVariant(itemVal) And m_schemaNodes(sIdx).EnumJson(slotIdx) <> "null" Then
        Dim eVt As VbVarType: eVt = VarType(itemVal)
        m_schemaNodes(sIdx).EnumIsNum(slotIdx) = True
        m_schemaNodes(sIdx).EnumNumVal(slotIdx) = CDbl(itemVal)
        m_schemaNodes(sIdx).EnumIsDec(slotIdx) = (eVt = vbDecimal Or eVt = vbCurrency Or eVt = VT_LONGLONG)
    End If
End Sub

Private Function ResolveSchemaForNodeCore(ByVal nodeIdx As Long _
                                        , ByVal stopOnReadOnly As Boolean _
                                        , ByRef outReadOnly As Boolean) As Long
    ResolveSchemaForNodeCore = -1
    outReadOnly = False
    If Not m_hasSchema Or m_schemaRootIdx < 0 Or nodeIdx < 0 Or nodeIdx >= m_nodeCap Then Exit Function
    If Not m_nodes(nodeIdx).Alive Then Exit Function
    If stopOnReadOnly And m_schemaNodes(m_schemaRootIdx).IsReadOnly Then
        outReadOnly = True
        ResolveSchemaForNodeCore = m_schemaRootIdx
        Exit Function
    End If
    If nodeIdx = m_rootIdx Then
        ResolveSchemaForNodeCore = m_schemaRootIdx
        Exit Function
    End If
    '
    ' Single O(D) root-to-node walk collecting node chain, then walking down schema tree
    Dim chain() As Long
    Dim chCnt As Long
    Dim chCap As Long: chCap = 16
    ReDim chain(0 To chCap - 1)
    Dim cur As Long: cur = nodeIdx
    Dim maxWalk As Long: maxWalk = MaxLng(m_nodeCap, MAX_PARSE_DEPTH + 4)
    Do While cur >= 0 And cur <> m_rootIdx And chCnt < maxWalk
        If chCnt >= chCap Then
            chCap = chCap * 2
            ReDim Preserve chain(0 To chCap - 1)
        End If
        chain(chCnt) = cur
        chCnt = chCnt + 1
        cur = m_nodes(cur).parentIdx
    Loop
    If cur <> m_rootIdx Then Exit Function
    '
    Dim sCur As Long: sCur = m_schemaRootIdx
    Dim i As Long
    For i = chCnt - 1 To 0 Step -1
        Dim nd As Long: nd = chain(i)
        Dim pNd As Long: pNd = m_nodes(nd).parentIdx
        If pNd < 0 Then Exit Function
        If m_nodes(pNd).NodeType = jeArray Then
            sCur = m_schemaNodes(sCur).ItemsSchemaIdx
        ElseIf m_nodes(pNd).NodeType = jeObject Then
            Dim pS As Long: pS = FindSchemaProp(sCur, m_nodes(nd).keyName)
            If pS >= 0 Then
                sCur = pS
            ElseIf m_schemaNodes(sCur).AdditionalPropsMode = sapSchema Then
                sCur = m_schemaNodes(sCur).AdditionalPropsIdx
            Else
                sCur = -1
            End If
        Else
            sCur = -1
        End If
        If sCur < 0 Then Exit Function
        If stopOnReadOnly And m_schemaNodes(sCur).IsReadOnly Then
            outReadOnly = True
            ResolveSchemaForNodeCore = sCur
            Exit Function
        End If
    Next i
    ResolveSchemaForNodeCore = sCur
End Function

Private Function ResolveSchemaForNode(ByVal nodeIdx As Long) As Long
    Dim dummyRo As Boolean
    ResolveSchemaForNode = ResolveSchemaForNodeCore(nodeIdx, False, dummyRo)
End Function

Private Function ResolveSchemaForChildKey(ByVal parentNodeIdx As Long, ByRef keyName As String) As Long
    ResolveSchemaForChildKey = -1
    If Not m_hasSchema Or parentNodeIdx < 0 Then Exit Function
    Dim pS As Long: pS = ResolveSchemaForNode(parentNodeIdx)
    If pS < 0 Then Exit Function
    Dim chS As Long: chS = FindSchemaProp(pS, keyName)
    If chS >= 0 Then
        ResolveSchemaForChildKey = chS
    ElseIf m_schemaNodes(pS).AdditionalPropsMode = sapSchema Then
        ResolveSchemaForChildKey = m_schemaNodes(pS).AdditionalPropsIdx
    End If
End Function

Private Function IsNodeReadOnlyBySchema(ByVal nodeIdx As Long) As Boolean
    Dim isRo As Boolean
    ResolveSchemaForNodeCore nodeIdx, True, isRo
    IsNodeReadOnlyBySchema = isRo
End Function

Private Function GetTableObjectItemSchema(ByVal arrNd As Long) As Long
    GetTableObjectItemSchema = -1
    If Not m_hasSchema Or arrNd < 0 Then Exit Function
    If m_nodes(arrNd).NodeType <> jeArray Then Exit Function
    Dim arrS As Long: arrS = ResolveSchemaForNode(arrNd)
    If arrS < 0 Then Exit Function
    Dim itS As Long: itS = m_schemaNodes(arrS).ItemsSchemaIdx
    If itS < 0 Then Exit Function
    If m_schemaNodes(itS).PropCount > 0 And IsTypeAllowedBySchema(itS, jeObject) Then
        GetTableObjectItemSchema = itS
    End If
End Function

Private Function BuildNodeFromSchema(ByVal sIdx As Long _
                                   , ByVal keyName As String _
                                   , ByVal depth As Long) As Long
    If depth > MAX_PARSE_DEPTH Then
        Dim limNd As Long: limNd = AllocNode(jeNull)
        m_nodes(limNd).keyName = keyName
        BuildNodeFromSchema = limNd
        Exit Function
    End If
    If sIdx < 0 Or sIdx >= m_schemaCount Then
        Dim fbNd As Long: fbNd = AllocNode(jeString)
        m_nodes(fbNd).keyName = keyName
        BuildNodeFromSchema = fbNd
        Exit Function
    End If
    '
    ' 1. Explicit "default" takes priority
    If m_schemaNodes(sIdx).HasDefault And LenB(m_schemaNodes(sIdx).DefaultJson) > 0 Then
        Dim defNd As Long: defNd = ParseJsonFragment(m_schemaNodes(sIdx).DefaultJson)
        If defNd >= 0 Then
            m_nodes(defNd).keyName = keyName
            BuildNodeFromSchema = defNd
            Exit Function
        End If
    End If
    '
    ' 2. If enum defined, pick first allowed enum value
    If m_schemaNodes(sIdx).EnumCount > 0 Then
        Dim enNd As Long: enNd = ParseJsonFragment(m_schemaNodes(sIdx).EnumJson(0))
        If enNd >= 0 Then
            m_nodes(enNd).keyName = keyName
            BuildNodeFromSchema = enNd
            Exit Function
        End If
    End If
    '
    ' 3. Instantiate typed default matching schema
    Dim pType As jeNodeType: pType = PrimaryNodeTypeFromSchema(sIdx)
    BuildNodeFromSchema = BuildNodeFromSchemaWithType(sIdx, keyName, pType, depth)
End Function

Private Function BuildNodeFromSchemaWithType(ByVal sIdx As Long _
                                           , ByVal keyName As String _
                                           , ByVal pType As jeNodeType _
                                           , ByVal depth As Long) As Long
    Dim nd As Long: nd = AllocNode(pType)
    m_nodes(nd).keyName = keyName
    If sIdx < 0 Or sIdx >= m_schemaCount Or depth > MAX_PARSE_DEPTH Then
        BuildNodeFromSchemaWithType = nd
        Exit Function
    End If
    Select Case pType
        Case jeString
            If m_schemaNodes(sIdx).HasMinLen And m_schemaNodes(sIdx).MinLen > 0 Then
                m_nodes(nd).strVal = String$(MinLng(m_schemaNodes(sIdx).MinLen, 4096), " ")
            End If
        Case jeNumber
            Dim initD As Double: initD = 0#
            Dim isIntS As Boolean: isIntS = m_schemaNodes(sIdx).IsInteger
            Dim hasLo As Boolean: hasLo = m_schemaNodes(sIdx).HasMin
            Dim loD As Double
            If hasLo Then
                If isIntS Then
                    If m_schemaNodes(sIdx).MinExclusive Then
                        loD = Int(m_schemaNodes(sIdx).MinVal) + 1#
                    ElseIf Int(m_schemaNodes(sIdx).MinVal) = m_schemaNodes(sIdx).MinVal Then
                        loD = m_schemaNodes(sIdx).MinVal
                    Else
                        loD = Int(m_schemaNodes(sIdx).MinVal) + 1#
                    End If
                Else
                    loD = m_schemaNodes(sIdx).MinVal
                End If
            End If
            Dim hasHi As Boolean: hasHi = m_schemaNodes(sIdx).HasMax
            Dim hiD As Double
            If hasHi Then
                If isIntS Then
                    If m_schemaNodes(sIdx).MaxExclusive Then
                        If Int(m_schemaNodes(sIdx).MaxVal) = m_schemaNodes(sIdx).MaxVal Then
                            hiD = m_schemaNodes(sIdx).MaxVal - 1#
                        Else
                            hiD = Int(m_schemaNodes(sIdx).MaxVal)
                        End If
                    Else
                        hiD = Int(m_schemaNodes(sIdx).MaxVal)
                    End If
                Else
                    hiD = m_schemaNodes(sIdx).MaxVal
                End If
            End If
            If hasLo Then
                If isIntS Then
                    If initD < loD Then initD = loD
                ElseIf m_schemaNodes(sIdx).MinExclusive Then
                    If initD <= loD Then
                        If hasHi And ((loD + 1# > hiD) Or (m_schemaNodes(sIdx).MaxExclusive And loD + 1# >= hiD)) Then
                            initD = (loD + hiD) / 2#
                        Else
                            initD = loD + 1#
                        End If
                    End If
                ElseIf initD < loD Then
                    initD = loD
                End If
            End If
            If hasHi Then
                If isIntS Then
                    If initD > hiD Then initD = hiD
                ElseIf m_schemaNodes(sIdx).MaxExclusive Then
                    If initD >= hiD Then
                        If hasLo And ((hiD - 1# < loD) Or (m_schemaNodes(sIdx).MinExclusive And hiD - 1# <= loD)) Then
                            initD = (loD + hiD) / 2#
                        Else
                            initD = hiD - 1#
                        End If
                    End If
                ElseIf initD > hiD Then
                    initD = hiD
                End If
            End If
            m_nodes(nd).numVal = initD
            m_nodes(nd).strVal = FormatDoubleInvariant(initD)
        Case jeBoolean
            m_nodes(nd).BoolVal = False
        Case jeObject
            Dim pCur As Long: pCur = m_schemaNodes(sIdx).FirstPropIdx
            Do While pCur >= 0
                If Not m_schemaNodes(pCur).IsFalseSchema Then
                    Dim chNd As Long: chNd = BuildNodeFromSchema(pCur, m_schemaNodes(pCur).propKey, depth + 1)
                    If chNd >= 0 Then AppendChildNode nd, chNd
                End If
                pCur = m_schemaNodes(pCur).NextPropIdx
            Loop
        Case jeArray
            If m_schemaNodes(sIdx).HasMinItems And m_schemaNodes(sIdx).MinItems > 0 Then
                Dim mi As Long
                For mi = 1 To MinLng(m_schemaNodes(sIdx).MinItems, 256)
                    Dim itNd As Long: itNd = BuildNodeFromSchema(m_schemaNodes(sIdx).ItemsSchemaIdx, vbNullString, depth + 1)
                    If itNd >= 0 Then AppendChildNode nd, itNd
                Next mi
            End If
    End Select
    BuildNodeFromSchemaWithType = nd
End Function

Private Function FormatChildPathSegment(ByVal parentPath As String, ByRef keyName As String) As String
    If IsSimpleIdentifier(keyName) Then
        FormatChildPathSegment = parentPath & "." & keyName
    Else
        FormatChildPathSegment = parentPath & "['" & Replace$(Replace$(keyName, "\", "\\"), "'", "\'") & "']"
    End If
End Function

Private Function MatchesSchemaEnumItem(ByVal sIdx As Long _
                                     , ByVal itemIdx As Long _
                                     , ByRef compactJsonVal As String _
                                     , ByVal isNum As Boolean _
                                     , ByVal numVal As Double _
                                     , ByVal isExactDec As Boolean) As Boolean
    If itemIdx < 0 Or itemIdx >= m_schemaNodes(sIdx).EnumCount Then Exit Function
    If StrComp(m_schemaNodes(sIdx).EnumJson(itemIdx), compactJsonVal, vbBinaryCompare) = 0 Then
        MatchesSchemaEnumItem = True
        Exit Function
    End If
    If isNum Then
        If m_schemaNodes(sIdx).EnumIsNum(itemIdx) Then
            If m_schemaNodes(sIdx).EnumNumVal(itemIdx) = numVal Then
                If isExactDec Or m_schemaNodes(sIdx).EnumIsDec(itemIdx) Then
                    Dim lhsDec As Variant: lhsDec = ParseExactDecimalInvariant(compactJsonVal, numVal)
                    Dim rhsDec As Variant: rhsDec = ParseExactDecimalInvariant(m_schemaNodes(sIdx).EnumJson(itemIdx), m_schemaNodes(sIdx).EnumNumVal(itemIdx))
                    If VarType(lhsDec) = vbDecimal And VarType(rhsDec) <> vbDecimal Then
                        On Error Resume Next
                        rhsDec = CDec(rhsDec)
                        If Err.Number <> 0 Then Err.Clear: On Error GoTo 0: Exit Function
                        On Error GoTo 0
                    ElseIf VarType(rhsDec) = vbDecimal And VarType(lhsDec) <> vbDecimal Then
                        On Error Resume Next
                        lhsDec = CDec(lhsDec)
                        If Err.Number <> 0 Then Err.Clear: On Error GoTo 0: Exit Function
                        On Error GoTo 0
                    End If
                    If lhsDec = rhsDec Then
                        MatchesSchemaEnumItem = True
                    End If
                Else
                    MatchesSchemaEnumItem = True
                End If
            End If
        End If
    End If
End Function

Private Function MatchesSchemaEnumJson(ByVal sIdx As Long _
                                     , ByRef compactJsonVal As String _
                                     , ByVal isNum As Boolean _
                                     , ByVal numVal As Double _
                                     , ByVal isExactDec As Boolean) As Boolean
    Dim i As Long
    For i = 0 To m_schemaNodes(sIdx).EnumCount - 1
        If MatchesSchemaEnumItem(sIdx, i, compactJsonVal, isNum, numVal, isExactDec) Then
            MatchesSchemaEnumJson = True
            Exit Function
        End If
    Next i
End Function

Private Function CheckSchemaNumberConstraints(ByVal sIdx As Long _
                                            , ByVal dVal As Double _
                                            , ByRef rawNumStr As String _
                                            , ByVal isExactDec As Boolean _
                                            , ByRef outErr As String) As Boolean
    If m_schemaNodes(sIdx).IsInteger Then
        Dim isWhole As Boolean
        If isExactDec Then
            If InStr(1, rawNumStr, "e", vbTextCompare) > 0 Then
                isWhole = (Int(dVal) = dVal)
            Else
                Dim dotPos As Long: dotPos = InStr(1, rawNumStr, ".", vbBinaryCompare)
                If dotPos = 0 Then
                    isWhole = True
                Else
                    isWhole = True
                    Dim di As Long
                    For di = dotPos + 1 To Len(rawNumStr)
                        If AscW(mid$(rawNumStr, di, 1)) <> 48 Then
                            isWhole = False
                            Exit For
                        End If
                    Next di
                End If
            End If
        Else
            isWhole = (Int(dVal) = dVal)
        End If
        If Not isWhole Then
            outErr = "Value must be a whole integer"
            Exit Function
        End If
    End If
    If m_schemaNodes(sIdx).HasMin Then
        If m_schemaNodes(sIdx).MinExclusive Then
            If dVal <= m_schemaNodes(sIdx).MinVal Then
                outErr = "Value must be > " & FormatDoubleInvariant(m_schemaNodes(sIdx).MinVal)
                Exit Function
            End If
        ElseIf dVal < m_schemaNodes(sIdx).MinVal Then
            outErr = "Value must be >= " & FormatDoubleInvariant(m_schemaNodes(sIdx).MinVal)
            Exit Function
        End If
    End If
    If m_schemaNodes(sIdx).HasMax Then
        If m_schemaNodes(sIdx).MaxExclusive Then
            If dVal >= m_schemaNodes(sIdx).MaxVal Then
                outErr = "Value must be < " & FormatDoubleInvariant(m_schemaNodes(sIdx).MaxVal)
                Exit Function
            End If
        ElseIf dVal > m_schemaNodes(sIdx).MaxVal Then
            outErr = "Value must be <= " & FormatDoubleInvariant(m_schemaNodes(sIdx).MaxVal)
            Exit Function
        End If
    End If
    CheckSchemaNumberConstraints = True
End Function

Private Function CheckSchemaStringConstraints(ByVal sIdx As Long _
                                            , ByRef strVal As String _
                                            , ByRef outErr As String) As Boolean
    Dim slen As Long: slen = Len(strVal)
    If m_schemaNodes(sIdx).HasMinLen Then
        If slen < m_schemaNodes(sIdx).MinLen Then
            outErr = "Length must be >= " & CStr(m_schemaNodes(sIdx).MinLen)
            Exit Function
        End If
    End If
    If m_schemaNodes(sIdx).HasMaxLen Then
        If slen > m_schemaNodes(sIdx).MaxLen Then
            outErr = "Length must be <= " & CStr(m_schemaNodes(sIdx).MaxLen)
            Exit Function
        End If
    End If
    CheckSchemaStringConstraints = True
End Function

Private Function ValidateAstAgainstSchema(ByVal nodeIdx As Long _
                                        , ByVal sIdx As Long _
                                        , ByVal curPath As String _
                                        , ByRef errPath As String _
                                        , ByRef errMsg As String) As Boolean
    Dim relPath As String
    If ValidateAstAgainstSchemaCore(nodeIdx, sIdx, relPath, errMsg) Then
        ValidateAstAgainstSchema = True
    Else
        errPath = curPath & relPath
    End If
End Function

Private Function ValidateAstAgainstSchemaCore(ByVal nodeIdx As Long _
                                            , ByVal sIdx As Long _
                                            , ByRef errRelPath As String _
                                            , ByRef errMsg As String) As Boolean
    If sIdx < 0 Or sIdx >= m_schemaCount Or nodeIdx < 0 Then
        ValidateAstAgainstSchemaCore = True
        Exit Function
    End If
    If m_schemaNodes(sIdx).IsFalseSchema Then
        errRelPath = vbNullString
        errMsg = "Property is disallowed by schema"
        Exit Function
    End If
    Dim nt As jeNodeType: nt = m_nodes(nodeIdx).NodeType
    If Not IsTypeAllowedBySchema(sIdx, nt) Then
        errRelPath = vbNullString
        errMsg = "Expected " & DescribeTypeMask(sIdx) & ", got " & TypeBadgeText(nt)
        Exit Function
    End If
    '
    If nt = jeNumber Then
        If Not CheckSchemaNumberConstraints(sIdx, m_nodes(nodeIdx).numVal, m_nodes(nodeIdx).strVal, m_nodes(nodeIdx).IsExactDecimal, errMsg) Then
            errRelPath = vbNullString
            Exit Function
        End If
    ElseIf nt = jeString Then
        If Not CheckSchemaStringConstraints(sIdx, m_nodes(nodeIdx).strVal, errMsg) Then
            errRelPath = vbNullString
            Exit Function
        End If
    End If
    '
    If m_schemaNodes(sIdx).EnumCount > 0 Then
        Dim nodeCompact As String
        Select Case nt
            Case jeNull:    nodeCompact = "null"
            Case jeBoolean: nodeCompact = IIf(m_nodes(nodeIdx).BoolVal, "true", "false")
            Case jeNumber:  nodeCompact = m_nodes(nodeIdx).strVal
            Case Else:      nodeCompact = SerializeNodeCanonical(nodeIdx)
        End Select
        If Not MatchesSchemaEnumJson(sIdx, nodeCompact, (nt = jeNumber), m_nodes(nodeIdx).numVal, m_nodes(nodeIdx).IsExactDecimal) Then
            errRelPath = vbNullString
            errMsg = "Value must be one of: " & Join(m_schemaNodes(sIdx).EnumDisplay, ", ")
            Exit Function
        End If
    End If
    '
    If nt = jeArray Then
        If Not CheckSchemaArrayLengthConstraints(sIdx, m_nodes(nodeIdx).ChildCount, errMsg) Then
            errRelPath = vbNullString
            Exit Function
        End If
        If m_schemaNodes(sIdx).ItemsSchemaIdx >= 0 Then
            Dim chA As Long: chA = m_nodes(nodeIdx).FirstChildIdx
            Do While chA >= 0
                If Not ValidateAstAgainstSchemaCore(chA, m_schemaNodes(sIdx).ItemsSchemaIdx, errRelPath, errMsg) Then
                    errRelPath = "[" & CStr(m_nodes(chA).ArrayIndex) & "]" & errRelPath
                    Exit Function
                End If
                chA = m_nodes(chA).NextSibIdx
            Loop
        End If
    ElseIf nt = jeObject Then
        ' Verify every child property first while counting matched required properties (O(P) instead of O(P^2)!)
        Dim reqNeeded As Long: reqNeeded = m_schemaNodes(sIdx).RequiredPropCount
        Dim matchedReq As Long
        Dim chO As Long: chO = m_nodes(nodeIdx).FirstChildIdx
        Do While chO >= 0
            Dim kName As String: kName = m_nodes(chO).keyName
            Dim pS As Long: pS = FindSchemaProp(sIdx, kName)
            If pS >= 0 Then
                If m_schemaNodes(pS).IsRequired Then matchedReq = matchedReq + 1
                If Not ValidateAstAgainstSchemaCore(chO, pS, errRelPath, errMsg) Then
                    errRelPath = FormatChildPathSegment(vbNullString, kName) & errRelPath
                    Exit Function
                End If
            ElseIf m_schemaNodes(sIdx).AdditionalPropsMode = sapDisallow Then
                errRelPath = FormatChildPathSegment(vbNullString, kName)
                errMsg = "Unexpected property '" & kName & "' (schema locks keys)"
                Exit Function
            ElseIf m_schemaNodes(sIdx).AdditionalPropsMode = sapSchema Then
                If Not ValidateAstAgainstSchemaCore(chO, m_schemaNodes(sIdx).AdditionalPropsIdx, errRelPath, errMsg) Then
                    errRelPath = FormatChildPathSegment(vbNullString, kName) & errRelPath
                    Exit Function
                End If
            End If
            chO = m_nodes(chO).NextSibIdx
        Loop
        ' Only scan required properties if any required key was missing!
        If matchedReq < reqNeeded Then
            Dim reqS As Long: reqS = m_schemaNodes(sIdx).FirstPropIdx
            Do While reqS >= 0
                If m_schemaNodes(reqS).IsRequired Then
                    If FindObjectChild(nodeIdx, m_schemaNodes(reqS).propKey) < 0 Then
                        errRelPath = FormatChildPathSegment(vbNullString, m_schemaNodes(reqS).propKey)
                        errMsg = "Missing required property '" & m_schemaNodes(reqS).propKey & "'"
                        Exit Function
                    End If
                End If
                reqS = m_schemaNodes(reqS).NextPropIdx
            Loop
        End If
    End If
    ValidateAstAgainstSchemaCore = True
End Function

Private Function CheckSchemaArrayLengthConstraints(ByVal sIdx As Long _
                                                 , ByVal arrLen As Long _
                                                 , ByRef outErr As String) As Boolean
    If m_schemaNodes(sIdx).HasMinItems And arrLen < m_schemaNodes(sIdx).MinItems Then
        outErr = "Array must have at least " & CStr(m_schemaNodes(sIdx).MinItems) & " item(s)"
        Exit Function
    End If
    If m_schemaNodes(sIdx).HasMaxItems And arrLen > m_schemaNodes(sIdx).MaxItems Then
        outErr = "Array must have at most " & CStr(m_schemaNodes(sIdx).MaxItems) & " item(s)"
        Exit Function
    End If
    CheckSchemaArrayLengthConstraints = True
End Function

Private Function ValidateVariantAgainstSchema(ByVal val As Variant _
                                            , ByVal sIdx As Long _
                                            , ByVal curPath As String _
                                            , ByRef errPath As String _
                                            , ByRef errMsg As String) As Boolean
    Dim relPath As String
    If ValidateVariantAgainstSchemaCore(val, sIdx, relPath, errMsg) Then
        ValidateVariantAgainstSchema = True
    Else
        errPath = curPath & relPath
    End If
End Function

Private Function ValidateVariantAgainstSchemaCore(ByVal val As Variant _
                                                , ByVal sIdx As Long _
                                                , ByRef errRelPath As String _
                                                , ByRef errMsg As String) As Boolean
    If sIdx < 0 Or sIdx >= m_schemaCount Then
        ValidateVariantAgainstSchemaCore = True
        Exit Function
    End If
    If m_schemaNodes(sIdx).IsFalseSchema Then
        errRelPath = vbNullString
        errMsg = "Property is disallowed by schema"
        Exit Function
    End If
    Dim nt As jeNodeType
    Dim numD As Double, numLex As String, isDec As Boolean, strV As String
    If IsDictionaryObject(val) Then
        nt = jeObject
    ElseIf IsObject(val) Then
        If val Is Nothing Then
            nt = jeNull
        ElseIf TypeOf val Is VBA.Collection Then
            nt = jeArray
        Else
            nt = jeString
            strV = SafeVariantToString(val)
        End If
    ElseIf IsArray(val) Then
        nt = jeArray
    Else
        Dim vt As VbVarType: vt = VarType(val)
        Select Case vt
            Case vbEmpty, vbNull: nt = jeNull
            Case vbBoolean: nt = jeBoolean
            Case vbDecimal, vbCurrency, VT_LONGLONG
                nt = jeNumber
                numD = CDbl(val)
                isDec = True
                If m_schemaNodes(sIdx).IsInteger Or m_schemaNodes(sIdx).EnumCount > 0 Then
                    numLex = FormatDecimalVariantInvariant(val)
                End If
            Case vbByte, vbInteger, vbLong
                nt = jeNumber
                numD = CDbl(val)
                If m_schemaNodes(sIdx).EnumCount > 0 Then numLex = CStr(val)
            Case vbSingle, vbDouble
                numD = CDbl(val)
                numLex = FormatDoubleInvariant(numD)
                If numLex = "null" Then nt = jeNull Else nt = jeNumber
            Case Else
                nt = jeString
                strV = SafeVariantToString(val)
        End Select
    End If
    '
    If Not IsTypeAllowedBySchema(sIdx, nt) Then
        errRelPath = vbNullString
        errMsg = "Expected " & DescribeTypeMask(sIdx) & ", got " & TypeBadgeText(nt)
        Exit Function
    End If
    If nt = jeNumber Then
        If Not CheckSchemaNumberConstraints(sIdx, numD, numLex, isDec, errMsg) Then
            errRelPath = vbNullString
            Exit Function
        End If
    ElseIf nt = jeString Then
        If Not CheckSchemaStringConstraints(sIdx, strV, errMsg) Then
            errRelPath = vbNullString
            Exit Function
        End If
    End If
    If m_schemaNodes(sIdx).EnumCount > 0 Then
        Dim valCompact As String
        Select Case nt
            Case jeNull:    valCompact = "null"
            Case jeBoolean: valCompact = IIf(CBool(val), "true", "false")
            Case jeNumber:  valCompact = numLex
            Case Else:      valCompact = LibJSON.Serialize(val, IndentSpaces:=0, EscapeNonASCII:=False, sortKeys:=True)
        End Select
        If Not MatchesSchemaEnumJson(sIdx, valCompact, (nt = jeNumber), numD, isDec) Then
            errRelPath = vbNullString
            errMsg = "Value must be one of: " & Join(m_schemaNodes(sIdx).EnumDisplay, ", ")
            Exit Function
        End If
    End If
    '
    If nt = jeArray Then
        Dim arrLen As Long
        If IsObject(val) Then
            Dim colRef As VBA.Collection: Set colRef = val
            arrLen = colRef.Count
            If Not CheckSchemaArrayLengthConstraints(sIdx, arrLen, errMsg) Then
                errRelPath = vbNullString
                Exit Function
            End If
            If m_schemaNodes(sIdx).ItemsSchemaIdx >= 0 Then
                Dim ci As Long
                For ci = 1 To arrLen
                    If Not ValidateVariantAgainstSchemaCore(colRef(ci), m_schemaNodes(sIdx).ItemsSchemaIdx, errRelPath, errMsg) Then
                        errRelPath = "[" & CStr(ci - 1) & "]" & errRelPath
                        Exit Function
                    End If
                Next ci
            End If
        ElseIf IsArray(val) Then
            If GetArrayDims(val) = 1 Then
                Dim aLo As Long: aLo = LBound(val, 1)
                Dim aHi As Long: aHi = UBound(val, 1)
                arrLen = aHi - aLo + 1
                If Not CheckSchemaArrayLengthConstraints(sIdx, arrLen, errMsg) Then
                    errRelPath = vbNullString
                    Exit Function
                End If
                If m_schemaNodes(sIdx).ItemsSchemaIdx >= 0 Then
                    Dim ai As Long
                    For ai = aLo To aHi
                        If Not ValidateVariantAgainstSchemaCore(val(ai), m_schemaNodes(sIdx).ItemsSchemaIdx, errRelPath, errMsg) Then
                            errRelPath = "[" & CStr(ai - aLo) & "]" & errRelPath
                            Exit Function
                        End If
                    Next ai
                End If
            End If
        End If
    ElseIf nt = jeObject Then
        Dim dobj As Object: Set dobj = val
        Dim reqS As Long: reqS = m_schemaNodes(sIdx).FirstPropIdx
        Do While reqS >= 0
            If m_schemaNodes(reqS).IsRequired Then
                If Not dobj.Exists(m_schemaNodes(reqS).propKey) Then
                    errRelPath = FormatChildPathSegment(vbNullString, m_schemaNodes(reqS).propKey)
                    errMsg = "Missing required property '" & m_schemaNodes(reqS).propKey & "'"
                    Exit Function
                End If
            End If
            reqS = m_schemaNodes(reqS).NextPropIdx
        Loop
        If dobj.Count > 0 Then
            Dim dKeys As Variant: dKeys = dobj.keys
            Dim dItems As Variant: dItems = dobj.Items
            Dim k As Long
            For k = LBound(dKeys) To UBound(dKeys)
                Dim kStr As String: kStr = SafeDictKeyToString(dKeys(k))
                Dim pS As Long: pS = FindSchemaProp(sIdx, kStr)
                If pS >= 0 Then
                    If Not ValidateVariantAgainstSchemaCore(dItems(k), pS, errRelPath, errMsg) Then
                        errRelPath = FormatChildPathSegment(vbNullString, kStr) & errRelPath
                        Exit Function
                    End If
                ElseIf m_schemaNodes(sIdx).AdditionalPropsMode = sapDisallow Then
                    errRelPath = FormatChildPathSegment(vbNullString, kStr)
                    errMsg = "Unexpected property '" & kStr & "' (schema locks keys)"
                    Exit Function
                ElseIf m_schemaNodes(sIdx).AdditionalPropsMode = sapSchema Then
                    If Not ValidateVariantAgainstSchemaCore(dItems(k), m_schemaNodes(sIdx).AdditionalPropsIdx, errRelPath, errMsg) Then
                        errRelPath = FormatChildPathSegment(vbNullString, kStr) & errRelPath
                        Exit Function
                    End If
                End If
            Next k
        End If
    End If
    ValidateVariantAgainstSchemaCore = True
End Function

' Single source of truth for resolving inline scalar edit target type & parsed value
' (shared by ValidateScalarEditAgainstSchema and CoerceUserInputToNode so they never diverge)
Private Function ResolveScalarEditTarget(ByVal sIdx As Long _
                                       , ByVal curType As jeNodeType _
                                       , ByVal inferType As Boolean _
                                       , ByRef rawTxt As String _
                                       , ByRef outType As jeNodeType _
                                       , ByRef outNum As Double _
                                       , ByRef outNumLex As String _
                                       , ByRef outIsDec As Boolean _
                                       , ByRef outBool As Boolean) As Boolean
    Dim trimmed As String: trimmed = Trim$(rawTxt)
    Dim low As String: low = LCase$(trimmed)
    outNum = 0#
    outNumLex = vbNullString
    outIsDec = False
    outBool = False
    '
    Dim curTypeInvalid As Boolean
    If sIdx >= 0 Then curTypeInvalid = Not IsTypeAllowedBySchema(sIdx, curType)
    If inferType Or curType = jeNull Or curTypeInvalid Then
        If low = "null" And IsTypeAllowedBySchema(sIdx, jeNull) Then
            outType = jeNull
        ElseIf LenB(trimmed) = 0 And IsTypeAllowedBySchema(sIdx, jeNull) And ((sIdx < 0) Or Not IsTypeAllowedBySchema(sIdx, jeString)) Then
            outType = jeNull
        ElseIf (low = "true" Or low = "false") And IsTypeAllowedBySchema(sIdx, jeBoolean) Then
            outType = jeBoolean
            outBool = (low = "true")
        Else
            Dim matchedNum As Boolean
            If IsTypeAllowedBySchema(sIdx, jeNumber) Then
                matchedNum = TryParseJsonNumber(trimmed, outNum, outNumLex, outIsDec)
            End If
            If matchedNum Then
                outType = jeNumber
            ElseIf IsTypeAllowedBySchema(sIdx, jeString) Then
                outType = jeString
            Else
                Exit Function
            End If
        End If
    Else
        Select Case curType
            Case jeString
                outType = jeString
            Case jeNumber
                If TryParseJsonNumber(trimmed, outNum, outNumLex, outIsDec) Then
                    outType = jeNumber
                ElseIf (low = "null" Or LenB(low) = 0) And IsTypeAllowedBySchema(sIdx, jeNull) Then
                    outType = jeNull
                Else
                    Exit Function
                End If
            Case jeBoolean
                If low = "true" Or low = "1" Or low = "yes" Then
                    outType = jeBoolean
                    outBool = True
                ElseIf low = "false" Or low = "0" Or low = "no" Then
                    outType = jeBoolean
                    outBool = False
                ElseIf low = "null" And IsTypeAllowedBySchema(sIdx, jeNull) Then
                    outType = jeNull
                ElseIf IsTypeAllowedBySchema(sIdx, jeString) Then
                    outType = jeString
                Else
                    Exit Function
                End If
            Case Else
                outType = curType
        End Select
    End If
    ResolveScalarEditTarget = True
End Function

Private Function ValidateScalarEditAgainstSchema(ByVal sIdx As Long _
                                               , ByVal curType As jeNodeType _
                                               , ByVal inferType As Boolean _
                                               , ByRef rawTxt As String _
                                               , ByRef outErr As String) As Boolean
    If sIdx < 0 Or sIdx >= m_schemaCount Then
        ValidateScalarEditAgainstSchema = True
        Exit Function
    End If
    Dim dVal As Double, numLex As String, isDec As Boolean, bRes As Boolean
    Dim resType As jeNodeType
    Dim resCompact As String
    '
    If Not ResolveScalarEditTarget(sIdx, curType, inferType, rawTxt, resType, dVal, numLex, isDec, bRes) Then
        outErr = "Expected " & DescribeTypeMask(sIdx)
        Exit Function
    End If
    '
    If Not IsTypeAllowedBySchema(sIdx, resType) Then
        outErr = "Expected " & DescribeTypeMask(sIdx) & ", got " & TypeBadgeText(resType)
        Exit Function
    End If
    If resType = jeNumber Then
        If Not CheckSchemaNumberConstraints(sIdx, dVal, numLex, isDec, outErr) Then Exit Function
        resCompact = numLex
    ElseIf resType = jeString Then
        If Not CheckSchemaStringConstraints(sIdx, rawTxt, outErr) Then Exit Function
        resCompact = LibJSON.Serialize(rawTxt, IndentSpaces:=0, EscapeNonASCII:=False)
    ElseIf resType = jeBoolean Then
        resCompact = IIf(bRes, "true", "false")
    ElseIf resType = jeNull Then
        resCompact = "null"
    End If
    '
    If m_schemaNodes(sIdx).EnumCount > 0 Then
        If Not MatchesSchemaEnumJson(sIdx, resCompact, (resType = jeNumber), dVal, isDec) Then
            outErr = "Value must be one of: " & Join(m_schemaNodes(sIdx).EnumDisplay, ", ")
            Exit Function
        End If
    End If
    ValidateScalarEditAgainstSchema = True
End Function

'===============================================================================
' Schema Policy Helpers (Centralized Guards for UI, Menus, Keyboard & Mutations)
'===============================================================================
Private Function CanRenameNodeKey(ByVal nodeIdx As Long) As Boolean
    If m_readOnly Or nodeIdx < 0 Or nodeIdx >= m_nodeCap Then Exit Function
    Dim pIdx As Long: pIdx = m_nodes(nodeIdx).parentIdx
    If pIdx < 0 Then Exit Function
    If m_nodes(pIdx).NodeType <> jeObject Then Exit Function
    If m_hasSchema Then
        If IsNodeReadOnlyBySchema(nodeIdx) Then Exit Function
        Dim pS As Long: pS = ResolveSchemaForNode(pIdx)
        If pS >= 0 Then
            If m_schemaNodes(pS).AdditionalPropsMode = sapDisallow Then Exit Function
            If FindSchemaProp(pS, m_nodes(nodeIdx).keyName) >= 0 Then Exit Function
        End If
    End If
    CanRenameNodeKey = True
End Function

Private Function CanChangeNodeType(ByVal nodeIdx As Long) As Boolean
    If m_readOnly Or nodeIdx < 0 Or nodeIdx >= m_nodeCap Then Exit Function
    If m_hasSchema Then
        If IsNodeReadOnlyBySchema(nodeIdx) Then Exit Function
        Dim sIdx As Long: sIdx = ResolveSchemaForNode(nodeIdx)
        If sIdx >= 0 Then
            If m_schemaNodes(sIdx).EnumCount > 0 Then Exit Function
            ' Allow opening Type Picker if union allows >1 type OR node is currently mistyped (so user can fix it)
            If AllowedTypeCount(sIdx) <= 1 And IsTypeAllowedBySchema(sIdx, m_nodes(nodeIdx).NodeType) Then Exit Function
        End If
    End If
    CanChangeNodeType = True
End Function

Private Function CanEditNodeValue(ByVal nodeIdx As Long) As Boolean
    If m_readOnly Or nodeIdx < 0 Or nodeIdx >= m_nodeCap Then Exit Function
    If m_hasSchema Then
        If IsNodeReadOnlyBySchema(nodeIdx) Then Exit Function
    End If
    CanEditNodeValue = True
End Function

Private Function CanEditSparseCell(ByVal parentNodeIdx As Long, ByRef fieldKey As String) As Boolean
    If m_readOnly Or parentNodeIdx < 0 Or parentNodeIdx >= m_nodeCap Then Exit Function
    If m_nodes(parentNodeIdx).NodeType <> jeObject Then Exit Function
    If m_hasSchema Then
        If IsNodeReadOnlyBySchema(parentNodeIdx) Then Exit Function
        Dim pS As Long: pS = ResolveSchemaForNode(parentNodeIdx)
        If pS >= 0 Then
            Dim chS As Long: chS = FindSchemaProp(pS, fieldKey)
            If chS >= 0 Then
                If m_schemaNodes(chS).IsReadOnly Then Exit Function
            ElseIf m_schemaNodes(pS).AdditionalPropsMode = sapDisallow Then
                Exit Function
            ElseIf m_schemaNodes(pS).AdditionalPropsMode = sapSchema Then
                If m_schemaNodes(m_schemaNodes(pS).AdditionalPropsIdx).IsReadOnly Then Exit Function
            End If
        End If
    End If
    CanEditSparseCell = True
End Function

Private Function FindFirstMissingSchemaProp(ByVal objNd As Long, ByVal objSIdx As Long) As Long
    FindFirstMissingSchemaProp = -1
    If objNd < 0 Or objSIdx < 0 Then Exit Function
    Dim cur As Long: cur = m_schemaNodes(objSIdx).FirstPropIdx
    Do While cur >= 0
        If Not m_schemaNodes(cur).IsReadOnly Then
            If FindObjectChild(objNd, m_schemaNodes(cur).propKey) < 0 Then
                FindFirstMissingSchemaProp = cur
                Exit Function
            End If
        End If
        cur = m_schemaNodes(cur).NextPropIdx
    Loop
End Function

Private Function CanAddChildToContainer(ByVal containerNd As Long) As Boolean
    If m_readOnly Or containerNd < 0 Or containerNd >= m_nodeCap Then Exit Function
    Dim nt As jeNodeType: nt = m_nodes(containerNd).NodeType
    If nt <> jeObject And nt <> jeArray Then Exit Function
    If m_hasSchema Then
        If IsNodeReadOnlyBySchema(containerNd) Then Exit Function
        Dim cS As Long: cS = ResolveSchemaForNode(containerNd)
        If cS >= 0 Then
            If nt = jeArray Then
                If m_schemaNodes(cS).HasMaxItems Then
                    If m_nodes(containerNd).ChildCount >= m_schemaNodes(cS).MaxItems Then Exit Function
                End If
            ElseIf nt = jeObject Then
                If m_schemaNodes(cS).AdditionalPropsMode = sapDisallow Then
                    If FindFirstMissingSchemaProp(containerNd, cS) < 0 Then Exit Function
                ElseIf m_schemaNodes(cS).AdditionalPropsMode = sapSchema Then
                    If m_schemaNodes(m_schemaNodes(cS).AdditionalPropsIdx).IsReadOnly Then
                        If FindFirstMissingSchemaProp(containerNd, cS) < 0 Then Exit Function
                    End If
                End If
            End If
        End If
    End If
    CanAddChildToContainer = True
End Function

Private Function CanDeleteNode(ByVal nodeIdx As Long) As Boolean
    If m_readOnly Or nodeIdx < 0 Or nodeIdx = m_rootIdx Or nodeIdx >= m_nodeCap Then Exit Function
    Dim pIdx As Long: pIdx = m_nodes(nodeIdx).parentIdx
    If pIdx < 0 Then Exit Function
    If m_hasSchema Then
        If IsNodeReadOnlyBySchema(nodeIdx) Then Exit Function
        Dim pS As Long: pS = ResolveSchemaForNode(pIdx)
        If pS >= 0 Then
            If m_nodes(pIdx).NodeType = jeObject Then
                Dim propS As Long: propS = FindSchemaProp(pS, m_nodes(nodeIdx).keyName)
                If propS >= 0 Then
                    If m_schemaNodes(propS).IsRequired Then Exit Function
                End If
            ElseIf m_nodes(pIdx).NodeType = jeArray Then
                If m_schemaNodes(pS).HasMinItems Then
                    If m_nodes(pIdx).ChildCount <= m_schemaNodes(pS).MinItems Then Exit Function
                End If
            End If
        End If
        If SchemaHasAnyReadOnly() Then
            Dim delSubS As Long: delSubS = ResolveSchemaForNode(nodeIdx)
            If delSubS >= 0 Then
                Dim delRoP As String, delRoM As String
                If FindReadOnlyFieldInSubtree(nodeIdx, delSubS, "$", delRoP, delRoM) Then Exit Function
            End If
        End If
    End If
    CanDeleteNode = True
End Function

Private Function CanDuplicateNode(ByVal nodeIdx As Long) As Boolean
    If m_readOnly Or nodeIdx < 0 Or nodeIdx = m_rootIdx Or nodeIdx >= m_nodeCap Then Exit Function
    Dim pIdx As Long: pIdx = m_nodes(nodeIdx).parentIdx
    If pIdx < 0 Then Exit Function
    If m_hasSchema Then
        If IsNodeReadOnlyBySchema(pIdx) Then Exit Function
        Dim pS As Long: pS = ResolveSchemaForNode(pIdx)
        If pS >= 0 Then
            If m_nodes(pIdx).NodeType = jeObject Then
                If m_schemaNodes(pS).AdditionalPropsMode = sapDisallow Then Exit Function
                If m_schemaNodes(pS).AdditionalPropsMode = sapSchema Then
                    If m_schemaNodes(m_schemaNodes(pS).AdditionalPropsIdx).IsReadOnly Then Exit Function
                End If
            ElseIf m_nodes(pIdx).NodeType = jeArray Then
                If m_schemaNodes(pS).HasMaxItems Then
                    If m_nodes(pIdx).ChildCount >= m_schemaNodes(pS).MaxItems Then Exit Function
                End If
            End If
        End If
    End If
    CanDuplicateNode = True
End Function

Private Function CanMoveNode(ByVal nodeIdx As Long) As Boolean
    If m_readOnly Or nodeIdx < 0 Or nodeIdx = m_rootIdx Or nodeIdx >= m_nodeCap Then Exit Function
    Dim pIdx As Long: pIdx = m_nodes(nodeIdx).parentIdx
    If pIdx < 0 Then Exit Function
    If m_hasSchema Then
        If IsNodeReadOnlyBySchema(pIdx) Then Exit Function
    End If
    CanMoveNode = True
End Function

'===============================================================================
' Display Formatters & Type Badge Palette
'===============================================================================
Private Function FormatNodeValuePlain(ByVal idx As Long) As String
    If idx < 0 Then Exit Function
    Select Case m_nodes(idx).NodeType
        Case jeNull:    FormatNodeValuePlain = "null"
        Case jeString:  FormatNodeValuePlain = m_nodes(idx).strVal
        Case jeNumber:  FormatNodeValuePlain = m_nodes(idx).strVal
        Case jeBoolean: FormatNodeValuePlain = IIf(m_nodes(idx).BoolVal, "true", "false")
        Case Else:      FormatNodeValuePlain = SerializeNode(idx, False, 0)
    End Select
End Function

Private Function FormatSingleLineString(ByRef s As String, ByVal maxChars As Long) As String
    Dim res As String
    ' Truncate FIRST so huge multi-KB strings never scan 100k chars on render!
    Dim wasTrunc As Boolean
    If Len(s) > maxChars + 8 Then
        res = Left$(s, maxChars + 8)
        wasTrunc = True
    Else
        res = s
    End If
    If InStr(1, res, vbCr, vbBinaryCompare) > 0 Then res = Replace$(res, vbCr, "\r")
    If InStr(1, res, vbLf, vbBinaryCompare) > 0 Then res = Replace$(res, vbLf, "\n")
    If InStr(1, res, vbTab, vbBinaryCompare) > 0 Then res = Replace$(res, vbTab, "\t")
    If wasTrunc Or Len(res) > maxChars Then res = Left$(res, maxChars - 3) & "..."
    FormatSingleLineString = res
End Function

Private Function BuildCollapsedPreview(ByVal idx As Long, ByVal includeHint As Boolean) As String
    If idx < 0 Then Exit Function
    Dim cnt As Long: cnt = m_nodes(idx).ChildCount
    Dim nt As jeNodeType: nt = m_nodes(idx).NodeType
    Dim hdr As String
    If nt = jeObject Then
        hdr = "{ " & CStr(cnt) & IIf(cnt = 1, " key", " keys") & " }"
        If cnt = 0 Or Not includeHint Then
            BuildCollapsedPreview = hdr
            Exit Function
        End If
        Dim preview As String: preview = vbNullString
        Dim ch As Long: ch = m_nodes(idx).FirstChildIdx
        Dim shown As Long
        Do While ch >= 0 And shown < 3 And Len(preview) < 70
            If shown > 0 Then preview = preview & ", "
            preview = preview & m_nodes(ch).keyName & ": " & ShortValueToken(ch)
            shown = shown + 1
            ch = m_nodes(ch).NextSibIdx
        Loop
        If ch >= 0 Then preview = preview & ", ..."
        BuildCollapsedPreview = hdr & "   " & preview
    ElseIf nt = jeArray Then
        Dim isTbl As Boolean: isTbl = IsArrayOfObjects(idx)
        If isTbl Then
            hdr = "[ " & CStr(cnt) & IIf(cnt = 1, " row", " rows") & " ]"
        Else
            hdr = "[ " & CStr(cnt) & IIf(cnt = 1, " item", " items") & " ]"
        End If
        If includeHint And isTbl Then
            BuildCollapsedPreview = hdr & "   (Double-click -> Table)"
        ElseIf includeHint And cnt > 0 Then
            Dim ap As String: ap = vbNullString
            Dim ach As Long: ach = m_nodes(idx).FirstChildIdx
            Dim ashown As Long
            Do While ach >= 0 And ashown < 4 And Len(ap) < 60
                If ashown > 0 Then ap = ap & ", "
                ap = ap & ShortValueToken(ach)
                ashown = ashown + 1
                ach = m_nodes(ach).NextSibIdx
            Loop
            If ach >= 0 Then ap = ap & ", ..."
            BuildCollapsedPreview = hdr & "   " & ap
        Else
            BuildCollapsedPreview = hdr
        End If
    End If
End Function

Private Function ShortValueToken(ByVal idx As Long) As String
    Select Case m_nodes(idx).NodeType
        Case jeNull:    ShortValueToken = "null"
        Case jeBoolean: ShortValueToken = IIf(m_nodes(idx).BoolVal, "true", "false")
        Case jeNumber:  ShortValueToken = m_nodes(idx).strVal
        Case jeString:  ShortValueToken = """" & FormatSingleLineString(m_nodes(idx).strVal, 18) & """"
        Case jeObject:  ShortValueToken = "{...}"
        Case jeArray:   ShortValueToken = "[" & CStr(m_nodes(idx).ChildCount) & "]"
    End Select
End Function

Private Function FormatNodeValueDisplay(ByVal idx As Long, ByVal inTable As Boolean) As String
    If idx < 0 Then Exit Function
    Select Case m_nodes(idx).NodeType
        Case jeNull:    FormatNodeValueDisplay = "null"
        Case jeBoolean
            If m_nodes(idx).BoolVal Then
                FormatNodeValueDisplay = "[x] true"
            Else
                FormatNodeValueDisplay = "[ ] false"
            End If
        Case jeNumber:  FormatNodeValueDisplay = m_nodes(idx).strVal
        Case jeString
            If inTable Then
                FormatNodeValueDisplay = FormatSingleLineString(m_nodes(idx).strVal, 160)
            Else
                FormatNodeValueDisplay = """" & FormatSingleLineString(m_nodes(idx).strVal, 160) & """"
            End If
        Case jeObject, jeArray
            If inTable Then
                FormatNodeValueDisplay = BuildCollapsedPreview(idx, False)
            Else
                FormatNodeValueDisplay = BuildCollapsedPreview(idx, (Not m_nodes(idx).Expanded))
            End If
    End Select
End Function

Private Function TypeBadgeText(ByVal nt As jeNodeType) As String
    Select Case nt
        Case jeObject:  TypeBadgeText = "{}"
        Case jeArray:   TypeBadgeText = "[]"
        Case jeString:  TypeBadgeText = "str"
        Case jeNumber:  TypeBadgeText = "num"
        Case jeBoolean: TypeBadgeText = "bool"
        Case Else:      TypeBadgeText = "null"
    End Select
End Function

Private Function TypeBadgeForeColor(ByVal nt As jeNodeType) As Long
    Select Case nt
        Case jeObject:  TypeBadgeForeColor = m_clrObj
        Case jeArray:   TypeBadgeForeColor = m_clrArr
        Case jeString:  TypeBadgeForeColor = m_clrStr
        Case jeNumber:  TypeBadgeForeColor = m_clrNum
        Case jeBoolean: TypeBadgeForeColor = m_clrBool
        Case Else:      TypeBadgeForeColor = m_clrNull
    End Select
End Function

Private Function TypeBadgeBackColor(ByVal nt As jeNodeType) As Long
    Select Case nt
        Case jeObject:  TypeBadgeBackColor = RGB(241, 245, 249)
        Case jeArray:   TypeBadgeBackColor = RGB(245, 243, 255)
        Case jeString:  TypeBadgeBackColor = RGB(236, 253, 245)
        Case jeNumber:  TypeBadgeBackColor = RGB(239, 246, 255)
        Case jeBoolean: TypeBadgeBackColor = RGB(255, 247, 237)
        Case Else:      TypeBadgeBackColor = RGB(248, 250, 252)
    End Select
End Function

'===============================================================================
' Projection Engine (Tree View, Search Auto-Expand, Table Schema & Sorting)
'===============================================================================
Private Function GetViewRowCount() As Long
    If m_viewMode = jeViewTable Then
        GetViewRowCount = m_tblRowCount
    ElseIf m_viewMode = jeViewTree Then
        GetViewRowCount = m_treeRowCount
    Else
        GetViewRowCount = 0
    End If
End Function

Private Function GetActiveColCount() As Long
    If m_viewMode = jeViewTable Then
        GetActiveColCount = m_tblColCount
    Else
        GetActiveColCount = 3
    End If
End Function

Private Function GetColLeftPt(ByVal colIdx As Long) As Single
    If m_viewMode = jeViewTable Then
        If colIdx >= 0 And colIdx < m_tblColCount Then GetColLeftPt = m_tblCols(colIdx).LeftPt
    Else
        If colIdx >= 0 And colIdx <= 2 Then GetColLeftPt = m_treeColLeft(colIdx)
    End If
End Function

Private Function GetColWidthPt(ByVal colIdx As Long) As Single
    If m_viewMode = jeViewTable Then
        If colIdx >= 0 And colIdx < m_tblColCount Then GetColWidthPt = m_tblCols(colIdx).widthPt
    Else
        If colIdx >= 0 And colIdx <= 2 Then GetColWidthPt = m_treeColW(colIdx)
    End If
End Function

Private Function GetActiveNodeIndex() As Long
    GetActiveNodeIndex = -1
    If m_rootIdx < 0 Or m_batchDirty Then Exit Function
    If m_viewMode = jeViewTree Then
        If m_activeViewRow >= 0 And m_activeViewRow < m_treeRowCount Then
            GetActiveNodeIndex = m_treeRows(m_activeViewRow).nodeIdx
        End If
    ElseIf m_viewMode = jeViewTable Then
        If m_activeViewRow >= 0 And m_activeViewRow < m_tblRowCount Then
            Dim rowNode As Long: rowNode = m_tblRowNodes(m_activeViewRow)
            If m_tblIsObjectPropTable Or m_tblIsPrimitiveArray Then
                GetActiveNodeIndex = rowNode
            ElseIf m_activeCol > 0 And m_activeCol < m_tblColCount Then
                Dim cellNode As Long: cellNode = FindObjectChild(rowNode, m_tblCols(m_activeCol).keyName)
                If cellNode >= 0 Then
                    GetActiveNodeIndex = cellNode
                Else
                    GetActiveNodeIndex = rowNode
                End If
            Else
                GetActiveNodeIndex = rowNode
            End If
        End If
    Else
        GetActiveNodeIndex = m_rootIdx
    End If
End Function

' Returns the row node in Table mode (for row-level Delete / Duplicate / Move)
' or the active node in Tree mode
Private Function GetActiveStructuralNode() As Long
    If m_viewMode = jeViewTable Then
        If m_activeViewRow >= 0 And m_activeViewRow < m_tblRowCount Then
            GetActiveStructuralNode = m_tblRowNodes(m_activeViewRow)
        Else
            GetActiveStructuralNode = -1
        End If
    Else
        GetActiveStructuralNode = GetActiveNodeIndex()
    End If
End Function

Private Sub ClearParseErrorState()
    m_isValid = True
    m_lastError = vbNullString
    m_lastErrorLine = 0
    m_lastErrorCol = 0
    m_lastErrorPos = 0
End Sub

Private Sub ClearTableViewState()
    ClearTableSortRules
    ClearTableFilters
    m_tblBuiltScopeIdx = -1
End Sub

Private Sub FinalizeLoadedRoot()
    m_scopeNodeIdx = m_rootIdx
    If m_rootIdx >= 0 Then
        ExpandSubtreeToDepth m_rootIdx, 0, 2
        m_activeViewRow = 0
    Else
        m_activeViewRow = -1
    End If
    m_rawDirty = False
    m_bcDirty = True
    If Not (m_viewMode = jeViewRaw And m_rawBuilt) Then
        SyncSchemaErrorFromAst
    End If
    RebuildProjection
    If m_viewMode = jeViewTable Then
        If m_tblIsObjectPropTable Then
            m_activeCol = 2
        Else
            m_activeCol = MinLng(1, MaxLng(0, m_tblColCount - 1))
        End If
    Else
        m_activeCol = 2
    End If
    If m_viewMode = jeViewRaw And m_rawBuilt Then SyncRawTextBoxFromAst
    ResetViewportScroll
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
    RaiseSelectionChanged
End Sub

Private Function FindViewRowForNode(ByVal targetNode As Long) As Long
    FindViewRowForNode = -1
    If targetNode < 0 Then Exit Function
    Dim i As Long
    If m_viewMode = jeViewTree Then
        For i = 0 To m_treeRowCount - 1
            If m_treeRows(i).nodeIdx = targetNode Then
                FindViewRowForNode = i
                Exit Function
            End If
        Next i
    ElseIf m_viewMode = jeViewTable Then
        For i = 0 To m_tblRowCount - 1
            If m_tblRowNodes(i) = targetNode Then
                FindViewRowForNode = i
                Exit Function
            End If
        Next i
        ' In Record Table mode only, check if targetNode is a child property cell of a table row
        If (Not m_tblIsObjectPropTable) And (Not m_tblIsPrimitiveArray) And Not m_tblColMap Is Nothing Then
            Dim pIdx As Long: pIdx = m_nodes(targetNode).parentIdx
            If pIdx >= 0 And m_tblColMap.Exists(m_nodes(targetNode).keyName) Then
                For i = 0 To m_tblRowCount - 1
                    If m_tblRowNodes(i) = pIdx Then
                        FindViewRowForNode = i
                        Exit Function
                    End If
                Next i
            End If
        End If
    End If
End Function

Private Sub RebuildProjection()
    m_treeRowCount = 0
    m_tblRowCount = 0
    m_searchMatchCount = 0
    If m_rootIdx < 0 Then
        m_activeViewRow = -1
        m_tblColCount = 0
        Exit Sub
    End If
    If m_scopeNodeIdx < 0 Or m_scopeNodeIdx >= m_nodeCap Then
        m_scopeNodeIdx = m_rootIdx
    ElseIf Not m_nodes(m_scopeNodeIdx).Alive Then
        m_scopeNodeIdx = m_rootIdx
    End If
    '
    Dim qLower As String: qLower = LCase$(Trim$(m_searchFilter))
    Dim hasSearch As Boolean: hasSearch = (LenB(qLower) > 0)
    '
    If m_viewMode = jeViewTree Then
        If hasSearch Then MarkSearchTree m_scopeNodeIdx, qLower
        AppendTreeProjectionRows m_scopeNodeIdx, 0, hasSearch
        ClampActiveSelection
    ElseIf m_viewMode = jeViewTable Then
        RebuildTableProjection qLower, hasSearch
        ClampActiveSelection
    End If
End Sub

Private Function NodeMatchesTreeSearch(ByVal nodeIdx As Long, ByRef qLower As String) As Boolean
    If nodeIdx < 0 Then Exit Function
    If LenB(m_nodes(nodeIdx).keyName) > 0 Then
        If InStr(1, m_nodes(nodeIdx).keyName, qLower, vbTextCompare) > 0 Then
            NodeMatchesTreeSearch = True
            Exit Function
        End If
    End If
    Select Case m_nodes(nodeIdx).NodeType
        Case jeString, jeNumber
            If InStr(1, m_nodes(nodeIdx).strVal, qLower, vbTextCompare) > 0 Then NodeMatchesTreeSearch = True
        Case jeBoolean
            Dim bTxt As String: bTxt = IIf(m_nodes(nodeIdx).BoolVal, "true", "false")
            If InStr(1, bTxt, qLower, vbBinaryCompare) > 0 Then NodeMatchesTreeSearch = True
        Case jeNull
            If InStr(1, "null", qLower, vbBinaryCompare) > 0 Then NodeMatchesTreeSearch = True
    End Select
End Function

Private Function MarkSearchTree(ByVal nodeIdx As Long, ByRef qLower As String) As Boolean
    If nodeIdx < 0 Then Exit Function
    Dim isSelf As Boolean: isSelf = NodeMatchesTreeSearch(nodeIdx, qLower)
    '
    Dim anyChild As Boolean
    Dim ch As Long: ch = m_nodes(nodeIdx).FirstChildIdx
    Do While ch >= 0
        If MarkSearchTree(ch, qLower) Then anyChild = True
        ch = m_nodes(ch).NextSibIdx
    Loop
    '
    m_nodes(nodeIdx).SearchMatch = isSelf
    m_nodes(nodeIdx).SearchAncestor = anyChild
    If isSelf Then m_searchMatchCount = m_searchMatchCount + 1
    MarkSearchTree = (isSelf Or anyChild)
End Function

Private Sub AppendTreeProjectionRows(ByVal nodeIdx As Long _
                                   , ByVal depth As Long _
                                   , ByVal hasSearch As Boolean _
                                   , Optional ByVal underMatch As Boolean = False)
    If nodeIdx < 0 Or depth > MAX_PARSE_DEPTH Then Exit Sub
    If hasSearch And Not underMatch Then
        If Not m_nodes(nodeIdx).SearchMatch And Not m_nodes(nodeIdx).SearchAncestor Then Exit Sub
    End If
    '
    If m_treeRowCount >= m_treeRowCap Then
        Dim newCap As Long
        If m_treeRowCap = 0 Then newCap = 64 Else newCap = m_treeRowCap * 2
        ReDim Preserve m_treeRows(0 To newCap - 1)
        m_treeRowCap = newCap
    End If
    Dim nt As jeNodeType: nt = m_nodes(nodeIdx).NodeType
    Dim showKids As Boolean
    If nt = jeObject Or nt = jeArray Then
        If hasSearch Then
            showKids = m_nodes(nodeIdx).SearchAncestor Or ((underMatch Or m_nodes(nodeIdx).SearchMatch) And m_nodes(nodeIdx).Expanded)
        Else
            showKids = m_nodes(nodeIdx).Expanded
        End If
    End If
    With m_treeRows(m_treeRowCount)
        .nodeIdx = nodeIdx
        .depth = depth
        .isMatch = (hasSearch And m_nodes(nodeIdx).SearchMatch)
        .IsVisExpanded = showKids
    End With
    m_treeRowCount = m_treeRowCount + 1
    '
    If showKids Then
        Dim ch As Long: ch = m_nodes(nodeIdx).FirstChildIdx
        Do While ch >= 0
            AppendTreeProjectionRows ch, depth + 1, hasSearch, (underMatch Or m_nodes(nodeIdx).SearchMatch)
            ch = m_nodes(ch).NextSibIdx
        Loop
    End If
End Sub

Private Function TableColPersistKey(ByVal colIdx As Long) As String
    If m_tblCols(colIdx).IsIndexCol Then
        TableColPersistKey = vbNullChar & "#"
    Else
        TableColPersistKey = m_tblCols(colIdx).keyName
    End If
End Function

Private Sub RebuildTableProjection(ByRef qLower As String, ByVal hasSearch As Boolean)
    Dim sc As Long: sc = m_scopeNodeIdx
    If sc < 0 Then Exit Sub
    ' Preserve user-resized / AutoFit column widths when rebuilding the same Table scope
    Dim prevWidths As Dictionary
    If m_tblBuiltScopeIdx = sc And m_tblColCount > 0 Then
        Set prevWidths = New Dictionary
        Dim pc As Long
        For pc = 0 To m_tblColCount - 1
            Dim pKey As String: pKey = TableColPersistKey(pc)
            If Not prevWidths.Exists(pKey) Then prevWidths.Add pKey, m_tblCols(pc).widthPt
        Next pc
    End If
    '
    Dim nt As jeNodeType: nt = m_nodes(sc).NodeType
    m_tblIsObjectPropTable = False
    m_tblIsPrimitiveArray = False
    m_tblColsCapped = False
    m_tblColCount = 0
    m_tblRowCount = 0
    Set m_tblColMap = New Dictionary
    '
    Dim itemObjS As Long: itemObjS = GetTableObjectItemSchema(sc)
    If nt = jeArray And (IsArrayOfObjects(sc) Or (m_nodes(sc).ChildCount = 0 And itemObjS >= 0)) Then
        ' JSONGrid-style Record Table: Col 0 = "#", Cols 1..K = schema keys (first) + union of keys across objects
        AddTableCol "#", SnapX(38!), True
        If itemObjS >= 0 Then
            Dim sProp As Long: sProp = m_schemaNodes(itemObjS).FirstPropIdx
            Do While sProp >= 0
                Dim spk As String: spk = m_schemaNodes(sProp).propKey
                If Not m_tblColMap.Exists(spk) Then
                    If m_tblColCount < MAX_TABLE_COLS Then
                        m_tblColMap.Add spk, m_tblColCount
                        AddTableCol spk, SnapX(110!), False
                    End If
                End If
                sProp = m_schemaNodes(sProp).NextPropIdx
            Loop
        End If
        Dim needRowKeyScan As Boolean: needRowKeyScan = True
        If itemObjS >= 0 Then
            If m_schemaNodes(itemObjS).AdditionalPropsMode = sapDisallow And LenB(m_schemaError) = 0 Then
                needRowKeyScan = False
            End If
        End If
        Dim rowNd As Long
        Dim propNd As Long
        If needRowKeyScan And m_tblColCount < MAX_TABLE_COLS Then
            rowNd = m_nodes(sc).FirstChildIdx
            Do While rowNd >= 0 And m_tblColCount < MAX_TABLE_COLS
                If m_nodes(rowNd).NodeType = jeObject Then
                    propNd = m_nodes(rowNd).FirstChildIdx
                    Do While propNd >= 0 And m_tblColCount < MAX_TABLE_COLS
                        Dim pk As String: pk = m_nodes(propNd).keyName
                        If Not m_tblColMap.Exists(pk) Then
                            m_tblColMap.Add pk, m_tblColCount
                            AddTableCol pk, SnapX(110!), False
                        End If
                        propNd = m_nodes(propNd).NextSibIdx
                    Loop
                End If
                rowNd = m_nodes(rowNd).NextSibIdx
            Loop
        End If
        If m_tblColCount = 1 Then
            m_tblColMap.Add "Value", 1
            AddTableCol "Value", SnapX(200!), False
        End If
        m_tblColsCapped = (m_tblColCount >= MAX_TABLE_COLS) And HasUnmappedKey(sc)
        ResolveTableColFilterIndices
        '
        ' Collect matching rows (short-circuit search & col filters!)
        rowNd = m_nodes(sc).FirstChildIdx
        Do While rowNd >= 0
            Dim keepRec As Boolean: keepRec = True
            If hasSearch Then keepRec = RowMatchesTableSearch(rowNd, qLower)
            If keepRec And m_tblColFilterCount > 0 Then keepRec = RowMatchesTableColFilters(rowNd)
            If keepRec Then
                AppendTableRowNode rowNd
                If hasSearch Then m_searchMatchCount = m_searchMatchCount + 1
            End If
            rowNd = m_nodes(rowNd).NextSibIdx
        Loop
    ElseIf nt = jeArray Then
        ' Primitive array -> 2-column table: [#] | [Value]
        m_tblIsPrimitiveArray = True
        AddTableCol "#", SnapX(42!), True
        AddTableCol "Value", SnapX(300!), False
        ResolveTableColFilterIndices
        Dim itemNd As Long: itemNd = m_nodes(sc).FirstChildIdx
        Do While itemNd >= 0
            Dim keepArr As Boolean: keepArr = True
            If hasSearch Then keepArr = NodeMatchesFlatSearch(itemNd, qLower)
            If keepArr And m_tblColFilterCount > 0 Then keepArr = RowMatchesTableColFilters(itemNd)
            If keepArr Then
                AppendTableRowNode itemNd
                If hasSearch Then m_searchMatchCount = m_searchMatchCount + 1
            End If
            itemNd = m_nodes(itemNd).NextSibIdx
        Loop
    ElseIf nt = jeObject Then
        ' Object -> 3-column property table: [Key] | [Type] | [Value]
        m_tblIsObjectPropTable = True
        AddTableCol "Key", SnapX(155!), False
        AddTableCol "Type", SnapX(50!), False
        AddTableCol "Value", SnapX(260!), False
        ResolveTableColFilterIndices
        Dim pNd As Long: pNd = m_nodes(sc).FirstChildIdx
        Do While pNd >= 0
            Dim keepObj As Boolean: keepObj = True
            If hasSearch Then keepObj = NodeMatchesFlatSearch(pNd, qLower)
            If keepObj And m_tblColFilterCount > 0 Then keepObj = RowMatchesTableColFilters(pNd)
            If keepObj Then
                AppendTableRowNode pNd
                If hasSearch Then m_searchMatchCount = m_searchMatchCount + 1
            End If
            pNd = m_nodes(pNd).NextSibIdx
        Loop
    Else
        ' Single root primitive
        m_tblIsPrimitiveArray = True
        AddTableCol "#", SnapX(42!), True
        AddTableCol "Value", SnapX(300!), False
        ResolveTableColFilterIndices
        Dim keepRoot As Boolean: keepRoot = True
        If hasSearch Then keepRoot = NodeMatchesFlatSearch(sc, qLower)
        If keepRoot And m_tblColFilterCount > 0 Then keepRoot = RowMatchesTableColFilters(sc)
        If keepRoot Then
            AppendTableRowNode sc
            If hasSearch Then m_searchMatchCount = m_searchMatchCount + 1
        End If
    End If
    '
    ' Restore preserved widths and ALWAYS compute exact LeftPt offsets (never leave LeftPt = 0!)
    m_tblBuiltScopeIdx = sc
    Dim colX As Single: colX = 0!
    Dim ci As Long
    For ci = 0 To m_tblColCount - 1
        If Not prevWidths Is Nothing Then
            Dim rKey As String: rKey = TableColPersistKey(ci)
            If prevWidths.Exists(rKey) Then
                m_tblCols(ci).widthPt = CSng(prevWidths(rKey))
            End If
        End If
        m_tblCols(ci).LeftPt = colX
        colX = SnapX(colX + m_tblCols(ci).widthPt)
    Next ci
    '
    ' Re-resolve sort rules by key identity (prevents silent shift onto wrong column when sparse keys change)
    If m_tblSortCount > 0 Then
        Dim sRead As Long, sWrite As Long
        For sRead = 0 To m_tblSortCount - 1
            Dim resolvedCol As Long: resolvedCol = ResolveTableColByKey(m_tblSortRules(sRead).colKey, m_tblSortRules(sRead).IsIndexCol)
            If resolvedCol >= 0 And resolvedCol < m_tblColCount Then
                m_tblSortRules(sRead).col = resolvedCol
                If sWrite <> sRead Then m_tblSortRules(sWrite) = m_tblSortRules(sRead)
                sWrite = sWrite + 1
            End If
        Next sRead
        m_tblSortCount = sWrite
        If m_tblSortCount = 0 Then Erase m_tblSortRules
    End If
    If m_tblSortCount > 0 And m_tblRowCount > 1 Then
        SortTableRows
    End If
End Sub

Private Function ResolveTableColByKey(ByRef colKey As String, ByVal isIdxCol As Boolean) As Long
    ResolveTableColByKey = -1
    If isIdxCol Then
        If m_tblColCount > 0 Then
            If m_tblCols(0).IsIndexCol Then ResolveTableColByKey = 0
        End If
        Exit Function
    End If
    If m_tblIsObjectPropTable Then
        If colKey = "Key" Then
            ResolveTableColByKey = 0
        ElseIf colKey = "Type" Then
            ResolveTableColByKey = 1
        ElseIf colKey = "Value" Then
            ResolveTableColByKey = 2
        End If
    ElseIf m_tblIsPrimitiveArray Then
        If colKey = "Value" Then ResolveTableColByKey = 1
    ElseIf Not m_tblColMap Is Nothing Then
        If m_tblColMap.Exists(colKey) Then ResolveTableColByKey = CLng(m_tblColMap(colKey))
    End If
End Function

Private Sub AddTableCol(ByVal keyName As String, ByVal widthPt As Single, ByVal isIdx As Boolean)
    If m_tblColCount >= m_tblColCap Then
        Dim newCap As Long
        If m_tblColCap = 0 Then newCap = 16 Else newCap = m_tblColCap * 2
        ReDim Preserve m_tblCols(0 To newCap - 1)
        m_tblColCap = newCap
    End If
    With m_tblCols(m_tblColCount)
        .keyName = keyName
        .widthPt = widthPt
        .LeftPt = 0!
        .IsIndexCol = isIdx
    End With
    m_tblColCount = m_tblColCount + 1
End Sub

Private Sub AppendTableRowNode(ByVal nodeIdx As Long)
    If m_tblRowCount >= m_tblRowCap Then
        Dim newCap As Long
        If m_tblRowCap = 0 Then newCap = 64 Else newCap = m_tblRowCap * 2
        ReDim Preserve m_tblRowNodes(0 To newCap - 1)
        m_tblRowCap = newCap
    End If
    m_tblRowNodes(m_tblRowCount) = nodeIdx
    m_tblRowCount = m_tblRowCount + 1
End Sub

Private Function RowMatchesTableSearch(ByVal rowNd As Long, ByRef qLower As String) As Boolean
    If m_nodes(rowNd).NodeType <> jeObject Then
        RowMatchesTableSearch = NodeMatchesFlatSearch(rowNd, qLower)
        Exit Function
    End If
    Dim ch As Long: ch = m_nodes(rowNd).FirstChildIdx
    Do While ch >= 0
        If NodeMatchesFlatSearch(ch, qLower) Then
            RowMatchesTableSearch = True
            Exit Function
        End If
        ch = m_nodes(ch).NextSibIdx
    Loop
End Function

Private Function NodeMatchesFlatSearch(ByVal idx As Long _
                                     , ByRef qLower As String _
                                     , Optional ByVal depth As Long = 0) As Boolean
    If idx < 0 Or depth > MAX_PARSE_DEPTH Then Exit Function
    If LenB(m_nodes(idx).keyName) > 0 Then
        If InStr(1, m_nodes(idx).keyName, qLower, vbTextCompare) > 0 Then
            NodeMatchesFlatSearch = True
            Exit Function
        End If
    End If
    Select Case m_nodes(idx).NodeType
        Case jeString, jeNumber
            If InStr(1, m_nodes(idx).strVal, qLower, vbTextCompare) > 0 Then NodeMatchesFlatSearch = True
        Case jeBoolean
            Dim bTxtF As String: bTxtF = IIf(m_nodes(idx).BoolVal, "true", "false")
            If InStr(1, bTxtF, qLower, vbBinaryCompare) > 0 Then NodeMatchesFlatSearch = True
        Case jeNull
            If InStr(1, "null", qLower, vbBinaryCompare) > 0 Then NodeMatchesFlatSearch = True
        Case jeObject, jeArray
            Dim ch As Long: ch = m_nodes(idx).FirstChildIdx
            Do While ch >= 0
                If NodeMatchesFlatSearch(ch, qLower, depth + 1) Then
                    NodeMatchesFlatSearch = True
                    Exit Function
                End If
                ch = m_nodes(ch).NextSibIdx
            Loop
    End Select
End Function

Private Sub ClearTableSortRules()
    m_tblSortCount = 0
    Erase m_tblSortRules
End Sub

Private Sub ClearTableFilters()
    m_tblColFilterCount = 0
    Erase m_tblColFilters
End Sub

Private Function GetTableColFilterIndex(ByVal colKey As String, ByVal isIdxCol As Boolean) As Long
    Dim f As Long
    For f = 0 To m_tblColFilterCount - 1
        If m_tblColFilters(f).IsIndexCol = isIdxCol Then
            If StrComp(m_tblColFilters(f).colKey, colKey, vbBinaryCompare) = 0 Then
                GetTableColFilterIndex = f
                Exit Function
            End If
        End If
    Next f
    GetTableColFilterIndex = -1
End Function

Private Function IsTableColFiltered(ByVal colIdx As Long) As Boolean
    If m_tblColFilterCount <= 0 Or colIdx < 0 Or colIdx >= m_tblColCount Then Exit Function
    IsTableColFiltered = (GetTableColFilterIndex(m_tblCols(colIdx).keyName, m_tblCols(colIdx).IsIndexCol) >= 0)
End Function

Private Function HasAnyActiveFilter() As Boolean
    HasAnyActiveFilter = (m_tblColFilterCount > 0 Or LenB(Trim$(m_searchFilter)) > 0)
End Function

Private Function GetTableCellFilterText(ByVal rowNd As Long _
                                      , ByVal colIdx As Long _
                                      , ByRef outIsBlank As Boolean) As String
    outIsBlank = False
    If rowNd < 0 Or colIdx < 0 Or colIdx >= m_tblColCount Then
        outIsBlank = True
        Exit Function
    End If
    If m_tblCols(colIdx).IsIndexCol Then
        GetTableCellFilterText = CStr(m_nodes(rowNd).ArrayIndex)
        Exit Function
    End If
    If m_tblIsObjectPropTable Then
        If colIdx = 0 Then
            GetTableCellFilterText = m_nodes(rowNd).keyName
            outIsBlank = (LenB(GetTableCellFilterText) = 0)
        ElseIf colIdx = 1 Then
            GetTableCellFilterText = TypeBadgeText(m_nodes(rowNd).NodeType)
        Else
            If m_nodes(rowNd).NodeType = jeNull Then
                outIsBlank = True
            Else
                GetTableCellFilterText = FormatNodeValuePlain(rowNd)
                outIsBlank = (LenB(GetTableCellFilterText) = 0)
            End If
        End If
        Exit Function
    End If
    Dim cellNd As Long
    If m_tblIsPrimitiveArray Then
        cellNd = rowNd
    Else
        cellNd = FindObjectChild(rowNd, m_tblCols(colIdx).keyName)
    End If
    If cellNd < 0 Then
        outIsBlank = True
    ElseIf m_nodes(cellNd).NodeType = jeNull Then
        outIsBlank = True
    Else
        GetTableCellFilterText = FormatNodeValuePlain(cellNd)
        outIsBlank = (LenB(GetTableCellFilterText) = 0)
    End If
End Function

Private Sub ResolveTableColFilterIndices()
    If m_tblColFilterCount <= 0 Then Exit Sub
    Dim f As Long
    For f = 0 To m_tblColFilterCount - 1
        m_tblColFilters(f).colIdx = ResolveTableColByKey(m_tblColFilters(f).colKey, m_tblColFilters(f).IsIndexCol)
    Next f
End Sub

Private Function RowMatchesTableColFilters(ByVal rowNd As Long) As Boolean
    If m_tblColFilterCount <= 0 Then
        RowMatchesTableColFilters = True
        Exit Function
    End If
    Dim f As Long
    For f = 0 To m_tblColFilterCount - 1
        Dim colIdx As Long: colIdx = m_tblColFilters(f).colIdx
        Dim isBlk As Boolean
        Dim cellVal As String
        If colIdx >= 0 Then
            cellVal = GetTableCellFilterText(rowNd, colIdx, isBlk)
        Else
            isBlk = True
            cellVal = vbNullString
        End If
        '
        Dim matched As Boolean
        If m_tblColFilters(f).isBlank Then
            matched = isBlk
        Else
            matched = (Not isBlk) And (StrComp(cellVal, m_tblColFilters(f).matchVal, vbTextCompare) = 0)
        End If
        If m_tblColFilters(f).isExclude Then
            If matched Then Exit Function
        Else
            If Not matched Then Exit Function
        End If
    Next f
    RowMatchesTableColFilters = True
End Function

Private Sub AfterFilterMutation()
    RebuildProjection
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
    RaiseSelectionChanged
End Sub

Private Sub ApplyQuickTableCellFilter(ByVal colIdx As Long _
                                    , ByVal matchVal As String _
                                    , ByVal isBlank As Boolean _
                                    , ByVal isExclude As Boolean)
    If colIdx < 0 Or colIdx >= m_tblColCount Then Exit Sub
    Dim ck As String: ck = m_tblCols(colIdx).keyName
    Dim isIdx As Boolean: isIdx = m_tblCols(colIdx).IsIndexCol
    Dim fIdx As Long: fIdx = GetTableColFilterIndex(ck, isIdx)
    If fIdx < 0 Then
        ReDim Preserve m_tblColFilters(0 To m_tblColFilterCount)
        fIdx = m_tblColFilterCount
        m_tblColFilterCount = m_tblColFilterCount + 1
    End If
    With m_tblColFilters(fIdx)
        .colKey = ck
        .IsIndexCol = isIdx
        .colIdx = colIdx
        .matchVal = matchVal
        .isBlank = isBlank
        .isExclude = isExclude
    End With
    AfterFilterMutation
End Sub

Private Sub ClearSingleTableColFilter(ByVal colIdx As Long)
    If colIdx < 0 Or colIdx >= m_tblColCount Then Exit Sub
    Dim fIdx As Long: fIdx = GetTableColFilterIndex(m_tblCols(colIdx).keyName, m_tblCols(colIdx).IsIndexCol)
    If fIdx < 0 Then Exit Sub
    Dim i As Long
    For i = fIdx To m_tblColFilterCount - 2
        m_tblColFilters(i) = m_tblColFilters(i + 1)
    Next i
    m_tblColFilterCount = m_tblColFilterCount - 1
    If m_tblColFilterCount = 0 Then Erase m_tblColFilters
    AfterFilterMutation
End Sub

Private Sub ClearAllFiltersAction()
    Dim hadColFlt As Boolean: hadColFlt = (m_tblColFilterCount > 0)
    Dim hadSearch As Boolean: hadSearch = (LenB(m_searchFilter) > 0)
    If Not hadColFlt And Not hadSearch Then Exit Sub
    ClearTableFilters
    If hadSearch Then
        m_searchFilter = vbNullString
        SyncSearchBoxText
        RefreshToolbar
    End If
    AfterFilterMutation
End Sub

Private Function GetTableSortRuleIndex(ByVal colIdx As Long) As Long
    Dim s As Long
    For s = 0 To m_tblSortCount - 1
        If m_tblSortRules(s).col = colIdx Then
            GetTableSortRuleIndex = s
            Exit Function
        End If
    Next s
    GetTableSortRuleIndex = -1
End Function

Private Function GetTableSortDirection(ByVal colIdx As Long) As jeSortDirection
    Dim sIdx As Long: sIdx = GetTableSortRuleIndex(colIdx)
    If sIdx >= 0 Then
        GetTableSortDirection = m_tblSortRules(sIdx).Direction
    Else
        GetTableSortDirection = jeSortNone
    End If
End Function

Private Sub ApplyTableSortRule(ByVal colIdx As Long _
                             , ByVal dir As jeSortDirection _
                             , ByVal appendMulti As Boolean)
    If colIdx < 0 Or colIdx >= m_tblColCount Then Exit Sub
    Dim prevActNd As Long: prevActNd = GetActiveNodeIndex()
    Dim existingIdx As Long: existingIdx = GetTableSortRuleIndex(colIdx)
    Dim i As Long
    If appendMulti And m_tblSortCount > 0 Then
        If dir = jeSortNone Then
            If existingIdx >= 0 Then
                For i = existingIdx To m_tblSortCount - 2
                    m_tblSortRules(i) = m_tblSortRules(i + 1)
                Next i
                m_tblSortCount = m_tblSortCount - 1
                If m_tblSortCount = 0 Then Erase m_tblSortRules
            End If
        ElseIf existingIdx >= 0 Then
            m_tblSortRules(existingIdx).Direction = dir
        Else
            ReDim Preserve m_tblSortRules(0 To m_tblSortCount)
            m_tblSortRules(m_tblSortCount).col = colIdx
            m_tblSortRules(m_tblSortCount).colKey = m_tblCols(colIdx).keyName
            m_tblSortRules(m_tblSortCount).IsIndexCol = m_tblCols(colIdx).IsIndexCol
            m_tblSortRules(m_tblSortCount).Direction = dir
            m_tblSortCount = m_tblSortCount + 1
        End If
    Else
        If dir = jeSortNone Then
            ClearTableSortRules
        Else
            ReDim m_tblSortRules(0 To 0)
            m_tblSortRules(0).col = colIdx
            m_tblSortRules(0).colKey = m_tblCols(colIdx).keyName
            m_tblSortRules(0).IsIndexCol = m_tblCols(colIdx).IsIndexCol
            m_tblSortRules(0).Direction = dir
            m_tblSortCount = 1
        End If
    End If
    RebuildProjection
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=False
    If GetActiveNodeIndex() <> prevActNd Then RaiseSelectionChanged
End Sub

Private Sub SortTableRows()
    ' Pre-extract O(K * R) sort keys across all active sort rules so O(R log R) MergeSort
    ' executes zero FindObjectChild walks and stays stable on ties
    Dim n As Long: n = m_tblRowCount
    Dim kCnt As Long: kCnt = m_tblSortCount
    If n <= 1 Or kCnt <= 0 Then Exit Sub
    Dim orderIdx() As Long
    Dim auxIdx() As Long
    Dim sDir() As Long
    Dim sBucket() As Byte
    Dim sNum() As Double
    Dim sStr() As String
    ReDim orderIdx(0 To n - 1)
    ReDim auxIdx(0 To n - 1)
    ReDim sDir(0 To kCnt - 1)
    ReDim sBucket(0 To kCnt - 1, 0 To n - 1)
    ReDim sNum(0 To kCnt - 1, 0 To n - 1)
    ReDim sStr(0 To kCnt - 1, 0 To n - 1)
    '
    Dim i As Long, r As Long, nd As Long, cellNd As Long, bk As TableSortBucket
    For i = 0 To n - 1
        orderIdx(i) = i
    Next i
    '
    For r = 0 To kCnt - 1
        Dim colIdx As Long: colIdx = m_tblSortRules(r).col
        sDir(r) = CLng(m_tblSortRules(r).Direction)
        Dim isIdxCol As Boolean: isIdxCol = m_tblCols(colIdx).IsIndexCol
        Dim colKey As String: colKey = m_tblCols(colIdx).keyName
        For i = 0 To n - 1
            nd = m_tblRowNodes(i)
            If isIdxCol Then
                sBucket(r, i) = CByte(sbNumber)
                sNum(r, i) = CDbl(m_nodes(nd).ArrayIndex)
            ElseIf m_tblIsObjectPropTable And colIdx = 0 Then
                sBucket(r, i) = CByte(sbText)
                sStr(r, i) = LCase$(m_nodes(nd).keyName)
            ElseIf m_tblIsObjectPropTable And colIdx = 1 Then
                sBucket(r, i) = CByte(sbNumber)
                sNum(r, i) = CDbl(m_nodes(nd).NodeType)
            Else
                If m_tblIsObjectPropTable Or m_tblIsPrimitiveArray Then
                    cellNd = nd
                Else
                    cellNd = FindObjectChild(nd, colKey)
                End If
                bk = ClassifyNodeSortBucket(cellNd)
                sBucket(r, i) = CByte(bk)
                If bk = sbNumber Then
                    sNum(r, i) = m_nodes(cellNd).numVal
                ElseIf bk = sbBoolean Then
                    sNum(r, i) = IIf(m_nodes(cellNd).BoolVal, 1#, 0#)
                ElseIf bk = sbText Then
                    sStr(r, i) = LCase$(FormatNodeValuePlain(cellNd))
                End If
            End If
        Next i
    Next r
    '
    MergeSortTableKeys 0, n - 1, kCnt, orderIdx, auxIdx, sDir, sBucket, sNum, sStr
    '
    Dim sortedNodes() As Long
    ReDim sortedNodes(0 To n - 1)
    For i = 0 To n - 1
        sortedNodes(i) = m_tblRowNodes(orderIdx(i))
    Next i
    For i = 0 To n - 1
        m_tblRowNodes(i) = sortedNodes(i)
    Next i
End Sub

Private Sub MergeSortTableKeys(ByVal lo As Long _
                             , ByVal hi As Long _
                             , ByVal ruleCnt As Long _
                             , ByRef orderIdx() As Long _
                             , ByRef auxIdx() As Long _
                             , ByRef sDir() As Long _
                             , ByRef sBucket() As Byte _
                             , ByRef sNum() As Double _
                             , ByRef sStr() As String)
    If hi <= lo Then Exit Sub
    Dim midPt As Long: midPt = lo + (hi - lo) \ 2
    MergeSortTableKeys lo, midPt, ruleCnt, orderIdx, auxIdx, sDir, sBucket, sNum, sStr
    MergeSortTableKeys midPt + 1, hi, ruleCnt, orderIdx, auxIdx, sDir, sBucket, sNum, sStr
    '
    Dim i As Long: i = lo
    Dim j As Long: j = midPt + 1
    Dim k As Long: k = lo
    Do While i <= midPt And j <= hi
        If ComparePreKeyedRows(orderIdx(i), orderIdx(j), ruleCnt, sDir, sBucket, sNum, sStr) <= 0 Then
            auxIdx(k) = orderIdx(i)
            i = i + 1
        Else
            auxIdx(k) = orderIdx(j)
            j = j + 1
        End If
        k = k + 1
    Loop
    Do While i <= midPt
        auxIdx(k) = orderIdx(i)
        i = i + 1
        k = k + 1
    Loop
    Do While j <= hi
        auxIdx(k) = orderIdx(j)
        j = j + 1
        k = k + 1
    Loop
    For k = lo To hi
        orderIdx(k) = auxIdx(k)
    Next k
End Sub

Private Function ComparePreKeyedRows(ByVal idxA As Long _
                                   , ByVal idxB As Long _
                                   , ByVal ruleCnt As Long _
                                   , ByRef sDir() As Long _
                                   , ByRef sBucket() As Byte _
                                   , ByRef sNum() As Double _
                                   , ByRef sStr() As String) As Long
    Dim r As Long
    For r = 0 To ruleCnt - 1
        Dim kA As Byte: kA = sBucket(r, idxA)
        Dim kB As Byte: kB = sBucket(r, idxB)
        ' Blanks / missing / null (sbBlank) always stay pinned to bottom
        If kA = sbBlank And kB = sbBlank Then
            ' Tie on this column -> continue to next sort rule
        ElseIf kA = sbBlank Then
            ComparePreKeyedRows = 1
            Exit Function
        ElseIf kB = sbBlank Then
            ComparePreKeyedRows = -1
            Exit Function
        ElseIf kA <> kB Then
            ComparePreKeyedRows = (CLng(kA) - CLng(kB)) * sDir(r)
            Exit Function
        Else
            Dim cmp As Long: cmp = 0
            If kA = sbNumber Or kA = sbBoolean Then
                If sNum(r, idxA) < sNum(r, idxB) Then
                    cmp = -1
                ElseIf sNum(r, idxA) > sNum(r, idxB) Then
                    cmp = 1
                End If
            Else
                cmp = StrComp(sStr(r, idxA), sStr(r, idxB), vbBinaryCompare)
            End If
            If cmp <> 0 Then
                ComparePreKeyedRows = cmp * sDir(r)
                Exit Function
            End If
        End If
    Next r
End Function

Private Function ClassifyNodeSortBucket(ByVal idx As Long) As TableSortBucket
    If idx < 0 Then
        ClassifyNodeSortBucket = sbBlank
        Exit Function
    End If
    Select Case m_nodes(idx).NodeType
        Case jeNull:    ClassifyNodeSortBucket = sbBlank
        Case jeNumber:  ClassifyNodeSortBucket = sbNumber
        Case jeBoolean: ClassifyNodeSortBucket = sbBoolean
        Case Else:      ClassifyNodeSortBucket = sbText
    End Select
End Function

Private Sub ClampActiveSelection()
    Dim cnt As Long: cnt = GetViewRowCount()
    If cnt <= 0 Then
        m_activeViewRow = -1
        Exit Sub
    End If
    If m_activeViewRow < 0 Then
        m_activeViewRow = 0
    ElseIf m_activeViewRow >= cnt Then
        m_activeViewRow = cnt - 1
    End If
    Dim colCnt As Long: colCnt = GetActiveColCount()
    If m_activeCol < 0 Then
        m_activeCol = 0
    ElseIf m_activeCol >= colCnt Then
        m_activeCol = MaxLng(0, colCnt - 1)
    End If
End Sub

Private Sub SwitchViewMode(ByVal targetMode As jeViewMode, ByVal explicitScope As Long)
    If targetMode <> jeViewTree And targetMode <> jeViewTable And targetMode <> jeViewRaw Then Exit Sub
    CancelActiveEdit True
    CloseAllPopups
    '
    ' If already in Table mode (no explicit drill scope) or Raw mode (already built), keep current state/edits intact
    If targetMode = jeViewTable And m_viewMode = jeViewTable And explicitScope < 0 Then Exit Sub
    If targetMode = jeViewRaw And m_viewMode = jeViewRaw And m_rawBuilt Then Exit Sub
    '
    ' If leaving Raw mode with unapplied edits, validate & parse first
    If m_viewMode = jeViewRaw And targetMode <> jeViewRaw And m_rawDirty And Not m_readOnly And m_allowRawEdit Then
        If Not ApplyRawTextChanges(True) Then Exit Sub
        ' Arena was rebuilt; any pre-call explicitScope index is now stale
        explicitScope = -1
    End If
    '
    Dim prevMode As jeViewMode: prevMode = m_viewMode
    Dim prevScope As Long: prevScope = m_scopeNodeIdx
    Dim prevNode As Long: prevNode = GetActiveNodeIndex()
    '
    If prevMode = jeViewTable And targetMode <> jeViewTable Then
        ClearTableViewState
    End If
    '
    Dim validExplicit As Boolean
    If m_rootIdx >= 0 And explicitScope >= 0 And explicitScope < m_nodeCap Then
        validExplicit = m_nodes(explicitScope).Alive
    End If
    '
    If targetMode = jeViewTable And m_rootIdx >= 0 Then
        If validExplicit Then
            m_scopeNodeIdx = explicitScope
        Else
            m_scopeNodeIdx = ResolveBestTableScope(prevNode)
        End If
        ClearTableViewState
    ElseIf targetMode = jeViewTree Then
        If validExplicit Then
            m_scopeNodeIdx = explicitScope
        Else
            ' Always show full tree from root when switching back to Tree mode
            m_scopeNodeIdx = m_rootIdx
        End If
    End If
    '
    m_viewMode = targetMode
    If m_viewMode = jeViewRaw Then
        EnsureRawChromeBuilt
        SyncRawTextBoxFromAst
    Else
        Dim vr As Long: vr = -1
        If m_viewMode = jeViewTree Then
            Dim focusNode As Long
            If prevMode = jeViewTable And explicitScope < 0 And prevScope >= 0 Then
                ' Returning from Table -> Tree highlights the Table's scope container so
                ' clicking Table right back stays at the exact same level (e.g. root $!)
                focusNode = prevScope
            ElseIf prevNode >= 0 Then
                focusNode = prevNode
            Else
                focusNode = m_scopeNodeIdx
            End If
            If focusNode >= 0 And focusNode < m_nodeCap Then
                If m_nodes(focusNode).Alive Then ExpandAncestorsOf focusNode Else focusNode = -1
            Else
                focusNode = -1
            End If
            RebuildProjection
            If focusNode >= 0 Then vr = FindViewRowForNode(focusNode)
            If vr >= 0 Then
                m_activeViewRow = vr
            Else
                m_activeViewRow = IIf(m_treeRowCount > 0, 0, -1)
            End If
            m_activeCol = 2
        Else
            RebuildProjection
            ' In Table mode: if prevNode is a child row inside this table, highlight it; otherwise start at row 0
            If prevNode >= 0 And prevNode <> m_scopeNodeIdx Then
                vr = FindViewRowForNode(prevNode)
            End If
            If vr >= 0 Then
                m_activeViewRow = vr
            Else
                m_activeViewRow = IIf(m_tblRowCount > 0, 0, -1)
            End If
            If m_tblIsObjectPropTable Then
                m_activeCol = 2
            Else
                m_activeCol = MinLng(1, MaxLng(0, m_tblColCount - 1))
            End If
        End If
    End If
    '
    If (prevMode <> m_viewMode Or prevScope <> m_scopeNodeIdx) Then ResetViewportScroll
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
    If m_viewMode <> jeViewRaw And m_activeViewRow >= 0 And m_updateDepth = 0 And m_isInitialized Then EnsureRowVisible m_activeViewRow
    If prevMode <> m_viewMode Or explicitScope >= 0 Or prevScope <> m_scopeNodeIdx Then
        RaiseEvent ViewModeChanged(m_viewMode, Me.ScopePath)
    End If
    RaiseSelectionChanged
End Sub

Private Function ResolveBestTableScope(ByVal activeNode As Long) As Long
    If m_rootIdx < 0 Then
        ResolveBestTableScope = -1
        Exit Function
    End If
    ' Always respect the exact selected level in Tree mode:
    '   - Container (Object/Array) selected -> open that exact container in Table view
    '   - Leaf scalar selected -> open its direct parent container in Table view
    If activeNode >= 0 And activeNode < m_nodeCap Then
        If m_nodes(activeNode).Alive Then
            Dim nt As jeNodeType: nt = m_nodes(activeNode).NodeType
            If nt = jeObject Or nt = jeArray Then
                ResolveBestTableScope = activeNode
                Exit Function
            ElseIf m_nodes(activeNode).parentIdx >= 0 Then
                ResolveBestTableScope = m_nodes(activeNode).parentIdx
                Exit Function
            End If
        End If
    End If
    If m_scopeNodeIdx >= 0 And m_scopeNodeIdx < m_nodeCap Then
        If m_nodes(m_scopeNodeIdx).Alive Then
            ResolveBestTableScope = m_scopeNodeIdx
            Exit Function
        End If
    End If
    ResolveBestTableScope = m_rootIdx
End Function

Private Function HasUnmappedKey(ByVal arrNd As Long) As Boolean
    If arrNd < 0 Or m_tblColMap Is Nothing Then Exit Function
    Dim rNd As Long: rNd = m_nodes(arrNd).FirstChildIdx
    Do While rNd >= 0
        If m_nodes(rNd).NodeType = jeObject Then
            Dim pNd As Long: pNd = m_nodes(rNd).FirstChildIdx
            Do While pNd >= 0
                If Not m_tblColMap.Exists(m_nodes(pNd).keyName) Then
                    HasUnmappedKey = True
                    Exit Function
                End If
                pNd = m_nodes(pNd).NextSibIdx
            Loop
        End If
        rNd = m_nodes(rNd).NextSibIdx
    Loop
End Function

Private Function CaptureExpandMap() As String
    If m_rootIdx < 0 Then Exit Function
    Dim s As String: s = String$(m_nodeCount, "0")
    Dim pos As Long
    WalkExpandMap m_rootIdx, s, pos, False
    CaptureExpandMap = Left$(s, pos)
End Function

Private Sub WalkExpandMap(ByVal nd As Long, ByRef map As String, ByRef pos As Long, ByVal isRestore As Boolean)
    If nd < 0 Then Exit Sub
    If m_nodes(nd).NodeType <> jeObject And m_nodes(nd).NodeType <> jeArray Then Exit Sub
    pos = pos + 1
    If isRestore Then
        If pos <= Len(map) Then
            m_nodes(nd).Expanded = (mid$(map, pos, 1) = "1")
        End If
    ElseIf m_nodes(nd).Expanded Then
        If pos <= Len(map) Then mid$(map, pos, 1) = "1"
    End If
    Dim ch As Long: ch = m_nodes(nd).FirstChildIdx
    Do While ch >= 0
        WalkExpandMap ch, map, pos, isRestore
        ch = m_nodes(ch).NextSibIdx
    Loop
End Sub

'===============================================================================
' Undo / Redo Snapshot Ring Buffer
'===============================================================================
Private Function CaptureUndoSnapshot() As UndoSnapshot
    Dim snap As UndoSnapshot
    If m_rootIdx >= 0 Then snap.JsonCompact = SerializeNode(m_rootIdx, False, 0)
    snap.SelectedPath = Me.SelectedPath
    snap.ScopePath = Me.ScopePath
    snap.ViewMode = m_viewMode
    snap.ExpandMap = CaptureExpandMap()
    CaptureUndoSnapshot = snap
End Function

Private Sub PushUndoSnapshot()
    If m_suppressUndoPush Then Exit Sub
    If m_updateDepth > 0 Then
        If m_batchUndo Then Exit Sub
        m_batchUndo = True
    End If
    If Not m_undoAlloc Then
        ReDim m_undoRing(0 To MAX_UNDO_STEPS - 1)
        m_undoAlloc = True
    End If
    m_undoRing(m_undoHead) = CaptureUndoSnapshot()
    m_undoHead = (m_undoHead + 1) Mod MAX_UNDO_STEPS
    If m_undoCount < MAX_UNDO_STEPS - 1 Then m_undoCount = m_undoCount + 1
    m_redoCount = 0
End Sub

Private Sub RestoreUndoSnapshot(ByRef snap As UndoSnapshot)
    m_suppressUndoPush = True
    ClearActionErrorState
    Dim prevMode As jeViewMode: prevMode = m_viewMode
    Dim prevScopePath As String: prevScopePath = Me.ScopePath
    Dim sameTableScope As Boolean
    sameTableScope = (prevMode = jeViewTable And snap.ViewMode = jeViewTable And StrComp(prevScopePath, snap.ScopePath, vbBinaryCompare) = 0)
    Dim savedCols() As TableColSpec
    Dim savedColCnt As Long
    If sameTableScope And m_tblColCount > 0 Then
        savedColCnt = m_tblColCount
        ReDim savedCols(0 To savedColCnt - 1)
        Dim ci As Long
        For ci = 0 To savedColCnt - 1
            savedCols(ci) = m_tblCols(ci)
        Next ci
    End If
    Dim savedTreeMinW As Single: savedTreeMinW = m_treeCol2CustomMinW
    Dim ok As Boolean: ok = ParseJsonIntoArena(snap.JsonCompact)
    m_isValid = ok
    If ok Then
        ClearParseErrorState
        m_treeCol2CustomMinW = savedTreeMinW
        m_bcDirty = True
        If StrComp(prevScopePath, snap.ScopePath, vbBinaryCompare) <> 0 Or prevMode <> snap.ViewMode Then
            ClearTableViewState
        End If
        If m_rootIdx >= 0 Then
            If LenB(snap.ExpandMap) > 0 Then
                Dim mapPos As Long
                WalkExpandMap m_rootIdx, snap.ExpandMap, mapPos, True
            Else
                ExpandSubtreeToDepth m_rootIdx, 0, 2
            End If
        End If
        Dim sc As Long: sc = ResolveJsonPath(snap.ScopePath)
        m_scopeNodeIdx = IIf(sc >= 0, sc, m_rootIdx)
        m_viewMode = snap.ViewMode
        If m_viewMode = jeViewRaw Then EnsureRawChromeBuilt
        If Not (m_viewMode = jeViewRaw And m_rawBuilt) Then
            SyncSchemaErrorFromAst
        End If
        Dim sel As Long: sel = ResolveJsonPath(snap.SelectedPath)
        If sel >= 0 Then ExpandAncestorsOf sel
        RebuildProjection
        If savedColCnt > 0 And m_viewMode = jeViewTable And m_tblColCount > 0 Then
            Dim nc As Long, oc As Long
            For nc = 0 To m_tblColCount - 1
                For oc = 0 To savedColCnt - 1
                    If m_tblCols(nc).IsIndexCol = savedCols(oc).IsIndexCol Then
                        If StrComp(m_tblCols(nc).keyName, savedCols(oc).keyName, vbBinaryCompare) = 0 Then
                            m_tblCols(nc).widthPt = savedCols(oc).widthPt
                            Exit For
                        End If
                    End If
                Next oc
            Next nc
        End If
        If sel >= 0 Then
            Dim vr As Long: vr = FindViewRowForNode(sel)
            If vr >= 0 Then
                m_activeViewRow = vr
                If m_viewMode = jeViewTable Then
                    If m_tblIsObjectPropTable Then
                        m_activeCol = 2
                    ElseIf m_tblIsPrimitiveArray Then
                        m_activeCol = 1
                    ElseIf m_nodes(sel).parentIdx = m_tblRowNodes(vr) And Not m_tblColMap Is Nothing Then
                        If m_tblColMap.Exists(m_nodes(sel).keyName) Then
                            m_activeCol = CLng(m_tblColMap(m_nodes(sel).keyName))
                        End If
                    End If
                End If
            End If
        End If
        ClampActiveSelection
        If m_viewMode = jeViewRaw And m_rawBuilt Then SyncRawTextBoxFromAst
        m_rawDirty = False
        Dim viewOrScopeChanged As Boolean
        viewOrScopeChanged = (prevMode <> m_viewMode Or StrComp(prevScopePath, Me.ScopePath, vbBinaryCompare) <> 0)
        If viewOrScopeChanged Then ResetViewportScroll
        InvalidatePoolCaches
        RequestRefresh ProjChanged:=False, LayoutChanged:=True
        If m_viewMode <> jeViewRaw And m_activeViewRow >= 0 And m_updateDepth = 0 And m_isInitialized Then EnsureRowVisible m_activeViewRow
        m_suppressUndoPush = False
        If viewOrScopeChanged Then
            RaiseEvent ViewModeChanged(m_viewMode, Me.ScopePath)
        End If
        RaiseEvent Change
        RaiseSelectionChanged
    Else
        m_suppressUndoPush = False
    End If
End Sub

Private Sub AfterAstMutated(ByVal focusNodeIdx As Long, ByVal structureChanged As Boolean)
    ClearParseErrorState
    ClearActionErrorState
    If m_updateDepth > 0 Then
        m_batchDirty = True
        m_bcDirty = True
        If structureChanged Then m_batchStructChg = True
        Exit Sub
    End If
    m_rawDirty = False
    m_bcDirty = True
    If m_viewMode = jeViewRaw And m_rawBuilt Then
        SyncRawTextBoxFromAst
    Else
        SyncSchemaErrorFromAst
        Dim prevVisRows As Long: prevVisRows = GetViewRowCount()
        RebuildProjection
        If focusNodeIdx >= 0 Then
            Dim vr As Long: vr = FindViewRowForNode(focusNodeIdx)
            If vr >= 0 Then m_activeViewRow = vr
        End If
        ClampActiveSelection
        InvalidatePoolCaches
        Dim layoutChg As Boolean: layoutChg = structureChanged Or (GetViewRowCount() <> prevVisRows)
        RequestRefresh ProjChanged:=False, LayoutChanged:=layoutChg
        If m_activeViewRow >= 0 And m_updateDepth = 0 And m_isInitialized Then EnsureRowVisible m_activeViewRow
    End If
    RaiseEvent Change
    RaiseSelectionChanged
End Sub

'===============================================================================
' Chrome Construction & Control Pooling (64-Bit FM20.DLL Safe)
'===============================================================================
Private Sub ClearControlsSafe(ByVal container As MSForms.Frame)
    If container Is Nothing Then Exit Sub
    Dim i As Long
    On Error Resume Next
    For i = container.Controls.Count - 1 To 0 Step -1
        container.Controls.Remove i
    Next i
    On Error GoTo 0
End Sub

Private Sub BuildChrome()
    ClearControlsSafe m_hostFrame
    Set m_rawFrame = Nothing
    Set m_rawTextBox = Nothing
    Set m_inputBox = Nothing
    m_editState.Active = False
    m_rawBuilt = False
    m_ctxBuilt = False
    m_ctxOpen = False
    m_ctxHoverIdx = -1
    m_typeMenuBuilt = False
    m_typeMenuOpen = False
    m_typeMenuHoverIdx = -1
    m_enumMenuBuilt = False
    m_enumMenuOpen = False
    m_enumMenuHoverIdx = -1
    m_enumMenuLblCap = 0
    Erase m_enumMenuLbls
    m_hoverSearchClear = False
    m_searchClearVisible = False
    m_lastFooterLeft = vbNullString
    m_lastFooterRight = vbNullString
    m_lastFooterRightClr = -1
    m_rawCharLen = 0
    m_measureFontName = vbNullString
    m_measureFontSize = 0!
    m_measureFontBold = False
    m_bcLastTarget = -2
    m_bcLastScope = -2
    m_bcDirty = True
    m_poolCount = 0
    m_headerColCap = 0
    m_vertGridCap = 0
    ResetRectCache m_hoverBandCache
    ResetRectCache m_activeRowCache
    ResetRectCache m_activeCellCache
    Erase m_pool
    Erase m_headerLabels
    Erase m_headerSortLabels
    Erase m_headerDivs
    Erase m_vertGridLines
    '
    With m_hostFrame
        .Caption = vbNullString
        .scrollBars = fmScrollBarsNone
        .BackColor = m_backColor
    End With
    '
    ' Hidden keyboard & clipboard focus sink
    Set m_focusSink = m_hostFrame.Controls.Add(PROG_TEXTBOX, m_ctlPrefix & "Focus", True)
    With m_focusSink
        .Left = -200!
        .Top = -200!
        .Width = 24!
        .Height = 16!
        .TabStop = True
    End With
    '
    ' Hidden text measurement label
    Set m_measureLabel = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "Measure", False)
    With m_measureLabel
        .wordWrap = False
        .AutoSize = True
        SyncLabelFont m_measureLabel, m_fontName, m_fontSize, False, False
    End With
    '
    ' 1. Toolbar Frame + Search Box + Pills
    Set m_toolbarFrame = CreateChildFrame(m_hostFrame, m_ctlPrefix & "ToolFr", m_headerBackColor, fmScrollBarsNone)
    Set m_toolbarBg = m_toolbarFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ToolBg", True)
    InitSolidLabel m_toolbarBg, m_headerBackColor
    Set m_toolbarLine = m_toolbarFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ToolLn", True)
    InitSolidLabel m_toolbarLine, m_gridLineColor
    '
    Set m_searchFrame = CreateChildFrame(m_toolbarFrame, m_ctlPrefix & "SrchFr", RGB(255, 255, 255), fmScrollBarsNone)
    With m_searchFrame
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(203, 213, 225)
    End With
    Set m_searchIcon = m_searchFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "SrchLbl", True)
    With m_searchIcon
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .wordWrap = False
        .Caption = "Search:"
        .ForeColor = m_footerForeColor
        SyncLabelFont m_searchIcon, m_fontName, 8.25!, False, False
    End With
    Set m_searchBox = m_searchFrame.Controls.Add(PROG_TEXTBOX, m_ctlPrefix & "SrchBox", True)
    With m_searchBox
        .BorderStyle = fmBorderStyleNone
        .specialEffect = fmSpecialEffectFlat
        .selectionMargin = False
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(255, 255, 255)
        .ForeColor = m_foreColor
        .TabStop = True
        SyncTextBoxFont m_searchBox, m_fontName, 8.25!
    End With
    Set m_searchClearLbl = m_searchFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "SrchClr", False)
    With m_searchClearLbl
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .wordWrap = False
        .ForeColor = m_footerForeColor
        .Caption = ClearGlyph()
        SyncLabelFont m_searchClearLbl, m_fontName, 6.5!, False, False
    End With
    Set m_searchClearHit = CreateHitOverlay(m_searchFrame, m_ctlPrefix & "SrchClrHit")
    m_searchClearHit.Visible = False
    '
    Dim p As Long
    For p = 0 To TOOL_PILL_COUNT - 1
        Set m_toolPillBg(p) = m_toolbarFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ToolPB_" & p, True)
        With m_toolPillBg(p)
            .BackStyle = fmBackStyleOpaque
            .BorderStyle = fmBorderStyleSingle
            .Caption = vbNullString
        End With
        Set m_toolPillTxt(p) = m_toolbarFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ToolPT_" & p, True)
        With m_toolPillTxt(p)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .TextAlign = fmTextAlignCenter
            .wordWrap = False
            SyncLabelFont m_toolPillTxt(p), m_fontName, 8.25!, False, False
        End With
    Next p
    Set m_toolbarOverlay = CreateHitOverlay(m_toolbarFrame, m_ctlPrefix & "ToolHit")
    '
    ' 2. Interactive Breadcrumb Bar Frame
    Set m_pathFrame = CreateChildFrame(m_hostFrame, m_ctlPrefix & "PathFr", RGB(248, 250, 252), fmScrollBarsNone)
    Set m_pathBg = m_pathFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "PathBg", True)
    InitSolidLabel m_pathBg, RGB(248, 250, 252)
    Set m_pathLine = m_pathFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "PathLn", True)
    InitSolidLabel m_pathLine, m_gridLineColor
    Dim s As Long
    For s = 0 To BREADCRUMB_MAX_SEGS - 1
        Set m_pathSegLbls(s) = m_pathFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "PSeg_" & s, False)
        With m_pathSegLbls(s)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .wordWrap = False
            SyncLabelFont m_pathSegLbls(s), m_fontName, 8.25!, False, False
        End With
        Set m_pathSeps(s) = m_pathFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "PSep_" & s, False)
        With m_pathSeps(s)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .wordWrap = False
            .ForeColor = RGB(148, 163, 184)
            .Caption = ">"
            SyncLabelFont m_pathSeps(s), m_fontName, 8.25!, False, False
        End With
    Next s
    Set m_pathCopyBg = m_pathFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "PCpBg", True)
    With m_pathCopyBg
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(255, 255, 255)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(203, 213, 225)
        .Caption = vbNullString
    End With
    Set m_pathCopyTxt = m_pathFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "PCpTxt", True)
    With m_pathCopyTxt
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .wordWrap = False
        .Caption = "Copy Path"
        .ForeColor = m_headerForeColor
        SyncLabelFont m_pathCopyTxt, m_fontName, 7.75!, False, False
    End With
    Set m_pathOverlay = CreateHitOverlay(m_pathFrame, m_ctlPrefix & "PathHit")
    '
    ' 3. Header Corner Background (covers top-right vertical scrollbar cap cleanly) & Header Frame
    Set m_headerCornerBg = m_hostFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HdrCBg", False)
    InitSolidLabel m_headerCornerBg, m_headerBackColor
    Set m_headerFrame = CreateChildFrame(m_hostFrame, m_ctlPrefix & "HdrFr", m_headerBackColor, fmScrollBarsNone)
    Set m_headerBg = m_headerFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HdrBg", True)
    InitSolidLabel m_headerBg, m_headerBackColor
    Set m_headerLine = m_headerFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HdrLn", True)
    InitSolidLabel m_headerLine, m_gridLineColor
    Set m_headerOverlay = CreateHitOverlay(m_headerFrame, m_ctlPrefix & "HdrHit")
    '
    ' 4. Scrollable Body Frame (Created upfront for EnableMouseScroll registration!)
    Set m_bodyFrame = CreateChildFrame(m_hostFrame, m_ctlPrefix & "BodyFr", m_backColor, fmScrollBarsBoth)
    Set m_hoverBand = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HoverB", False)
    InitSolidLabel m_hoverBand, m_hoverColor
    Set m_activeRowBand = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ActRowB", False)
    InitSolidLabel m_activeRowBand, BlendColor(m_backColor, m_selectionColor, 0.14!)
    Set m_activeCellBox = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "ActCellB", False)
    With m_activeCellBox
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = m_selectionColor
        .Caption = vbNullString
    End With
    Set m_emptyLabel = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "EmptyL", False)
    With m_emptyLabel
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .wordWrap = False
        .ForeColor = m_footerForeColor
        .Caption = "No JSON loaded. Paste or call .LoadJson(...)"
        SyncLabelFont m_emptyLabel, m_fontName, m_fontSize, False, True
    End With
    Set m_bodyOverlay = CreateHitOverlay(m_bodyFrame, m_ctlPrefix & "BodyHit")
    '
    ' 5. Raw JSON Scrollable Shell (Created upfront so EnableMouseScroll hooks m_rawTextBox at Init!)
    BuildRawScrollShell
    '
    ' 6. Footer Frame
    Set m_footerFrame = CreateChildFrame(m_hostFrame, m_ctlPrefix & "FootFr", m_footerBackColor, fmScrollBarsNone)
    Set m_footerBg = m_footerFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FootBg", True)
    InitSolidLabel m_footerBg, m_footerBackColor
    Set m_footerLine = m_footerFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FootLn", True)
    InitSolidLabel m_footerLine, m_gridLineColor
    Set m_footerLeftLbl = m_footerFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FootL", True)
    With m_footerLeftLbl
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .wordWrap = False
        .ForeColor = m_footerForeColor
        SyncLabelFont m_footerLeftLbl, m_fontName, 8!, False, False
    End With
    Set m_footerRightLbl = m_footerFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "FootR", True)
    With m_footerRightLbl
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignRight
        .wordWrap = False
        .ForeColor = m_footerForeColor
        SyncLabelFont m_footerRightLbl, m_fontName, 8!, False, False
    End With
    '
    m_bodyZOrderDirty = True
    m_headerZOrderDirty = True
End Sub

Private Sub BuildRawScrollShell()
    Set m_rawFrame = CreateChildFrame(m_hostFrame, m_ctlPrefix & "RawFr", RGB(255, 255, 255), fmScrollBarsNone)
    m_rawFrame.Visible = False
    Set m_rawTextBox = m_rawFrame.Controls.Add(PROG_TEXTBOX, m_ctlPrefix & "RawTxt", True)
    With m_rawTextBox
        .MultiLine = True
        .EnterKeyBehavior = True
        .TabKeyBehavior = False
        .scrollBars = fmScrollBarsBoth
        .wordWrap = False
        .BorderStyle = fmBorderStyleNone
        .specialEffect = fmSpecialEffectFlat
        .BackColor = RGB(255, 255, 255)
        .ForeColor = m_foreColor
        .Locked = m_readOnly Or (Not m_allowRawEdit)
        SyncTextBoxFont m_rawTextBox, "Consolas", 9!
    End With
End Sub

Private Sub EnsureRawChromeBuilt()
    If m_rawBuilt Or m_hostFrame Is Nothing Then Exit Sub
    If m_rawFrame Is Nothing Or m_rawTextBox Is Nothing Then BuildRawScrollShell
    '
    Set m_rawBarBg = m_rawFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "RawBBg", True)
    InitSolidLabel m_rawBarBg, RGB(248, 250, 252)
    Set m_rawBarLine = m_rawFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "RawBLn", True)
    InitSolidLabel m_rawBarLine, m_gridLineColor
    '
    Dim caps As Variant
    caps = Array("Apply", "Pretty", "Minify", "Copy JSON")
    Dim i As Long
    For i = 0 To rawBtnCount - 1
        Set m_rawBtnBg(i) = m_rawFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "RawBtnB_" & i, True)
        With m_rawBtnBg(i)
            .BackStyle = fmBackStyleOpaque
            .BorderStyle = fmBorderStyleSingle
            .Caption = vbNullString
        End With
        Set m_rawBtnTxt(i) = m_rawFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "RawBtnT_" & i, True)
        With m_rawBtnTxt(i)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .TextAlign = fmTextAlignCenter
            .wordWrap = False
            .Caption = CStr(caps(i))
            SyncLabelFont m_rawBtnTxt(i), m_fontName, 8!, (i = rawBtnApply), False
        End With
    Next i
    '
    Set m_rawErrLbl = m_rawFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "RawErr", True)
    With m_rawErrLbl
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .wordWrap = False
        .ForeColor = RGB(220, 38, 38)
        SyncLabelFont m_rawErrLbl, m_fontName, 8!, True, False
    End With
    Set m_rawBarOverlay = CreateHitOverlay(m_rawFrame, m_ctlPrefix & "RawBHit")
    m_rawTextBox.ZOrder 0
    m_rawBuilt = True
End Sub

Private Function CreateChildFrame(ByVal parentFr As MSForms.Frame _
                                , ByVal ctlName As String _
                                , ByVal bgColor As Long _
                                , ByVal scrollMode As MSForms.fmScrollBars) As MSForms.Frame
    Dim fr As MSForms.Frame
    Set fr = parentFr.Controls.Add(PROG_FRAME, ctlName, True)
    With fr
        .Caption = vbNullString
        .BorderStyle = fmBorderStyleNone
        .specialEffect = fmSpecialEffectFlat
        .BackColor = bgColor
        .scrollBars = scrollMode
        .TabStop = False
    End With
    Set CreateChildFrame = fr
End Function

Private Function CreateHitOverlay(ByVal parentFr As MSForms.Frame, ByVal ctlName As String) As MSForms.Image
    Dim img As MSForms.Image
    Set img = parentFr.Controls.Add(PROG_IMAGE, ctlName, True)
    With img
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .Left = 0!
        .Top = 0!
        .Width = 10!
        .Height = 10!
    End With
    Set CreateHitOverlay = img
End Function

Private Sub InitSolidLabel(ByVal lbl As MSForms.Label, ByVal bgColor As Long)
    With lbl
        .BackStyle = fmBackStyleOpaque
        .BackColor = bgColor
        .BorderStyle = fmBorderStyleNone
        .Caption = vbNullString
    End With
End Sub

Private Sub EnsureHeaderControls(ByVal colCnt As Long)
    If colCnt <= m_headerColCap Then Exit Sub
    Dim oldCap As Long: oldCap = m_headerColCap
    ReDim Preserve m_headerLabels(0 To colCnt - 1)
    ReDim Preserve m_headerSortLabels(0 To colCnt - 1)
    ReDim Preserve m_headerDivs(0 To colCnt - 1)
    Dim c As Long
    For c = oldCap To colCnt - 1
        Set m_headerLabels(c) = m_headerFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HdrL_" & c, False)
        With m_headerLabels(c)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .wordWrap = False
            .ForeColor = m_headerForeColor
            SyncLabelFont m_headerLabels(c), m_fontName, MaxSng(8!, m_fontSize - 0.5!), True, False
        End With
        Set m_headerDivs(c) = m_headerFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HdrD_" & c, False)
        InitSolidLabel m_headerDivs(c), m_gridLineColor
    Next c
    m_headerColCap = colCnt
    m_headerZOrderDirty = True
End Sub

Private Sub EnsureVertGridLines(ByVal colCnt As Long)
    If colCnt <= m_vertGridCap Then Exit Sub
    Dim oldCap As Long: oldCap = m_vertGridCap
    ReDim Preserve m_vertGridLines(0 To colCnt - 1)
    Dim c As Long
    For c = oldCap To colCnt - 1
        Set m_vertGridLines(c) = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "VGrd_" & c, False)
        InitSolidLabel m_vertGridLines(c), m_gridLineColor
    Next c
    m_vertGridCap = colCnt
    m_bodyZOrderDirty = True
End Sub

Private Function ComputeTargetPoolSlots() As Long
    Dim rowCnt As Long: rowCnt = GetViewRowCount()
    If rowCnt <= 0 Or m_bodyInH <= 0! Then
        ComputeTargetPoolSlots = 0
        Exit Function
    End If
    Dim vis As Long: vis = CLng(Int(m_bodyInH / m_rowHeight)) + 4
    If (vis And 1) <> 0 Then vis = vis + 1
    Dim evenRows As Long: evenRows = rowCnt + (rowCnt And 1)
    ComputeTargetPoolSlots = MinLng(vis, MaxLng(2, evenRows))
End Function

Private Sub EnsurePoolCapacity(ByVal needSlots As Long, ByVal needCols As Long)
    If needSlots <= 0 Then Exit Sub
    If needSlots > m_poolCount Then
        Dim oldCnt As Long: oldCnt = m_poolCount
        ReDim Preserve m_pool(0 To needSlots - 1)
        ReDim Preserve m_usedSlotStamp(0 To needSlots - 1)
        Dim s As Long
        For s = oldCnt To needSlots - 1
            m_pool(s).BoundViewRow = -1
            m_pool(s).TopPt = -1!
            m_pool(s).HasVisibleControls = False
            m_pool(s).CellCap = 0
            ResetRectCache m_pool(s).RowBandCache
            ResetRectCache m_pool(s).HLineCache
            ResetRectCache m_pool(s).BadgeBgCache
            ResetCellCache m_pool(s).ChevronCache
            '
            Set m_pool(s).RowBand = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "RB_" & s, False)
            InitSolidLabel m_pool(s).RowBand, m_altRowColor
            Set m_pool(s).HorzLine = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HL_" & s, False)
            InitSolidLabel m_pool(s).HorzLine, m_gridLineColor
            Set m_pool(s).ChevronLbl = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "Chv_" & s, False)
            With m_pool(s).ChevronLbl
                .BackStyle = fmBackStyleTransparent
                .BorderStyle = fmBorderStyleNone
                .TextAlign = fmTextAlignCenter
                .wordWrap = False
                #If Mac Then
                    SyncLabelFont m_pool(s).ChevronLbl, m_fontName, 8!, False, False
                #Else
                    SyncLabelFont m_pool(s).ChevronLbl, "Segoe UI Symbol", 8!, False, False
                #End If
            End With
            Set m_pool(s).ChevronFont = m_pool(s).ChevronLbl.Font
            Set m_pool(s).BadgeBg = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "Bdg_" & s, False)
            With m_pool(s).BadgeBg
                .BackStyle = fmBackStyleOpaque
                .BorderStyle = fmBorderStyleSingle
                .Caption = vbNullString
            End With
        Next s
        m_poolCount = needSlots
        m_bodyZOrderDirty = True
    End If
    '
    Dim i As Long
    For i = 0 To m_poolCount - 1
        EnsureSlotCellControls i, needCols
    Next i
End Sub

Private Sub EnsureSlotCellControls(ByVal slotIdx As Long, ByVal needCols As Long)
    If needCols <= m_pool(slotIdx).CellCap Then Exit Sub
    Dim oldCap As Long: oldCap = m_pool(slotIdx).CellCap
    ReDim Preserve m_pool(slotIdx).Cells(0 To needCols - 1)
    ReDim Preserve m_pool(slotIdx).CellFonts(0 To needCols - 1)
    ReDim Preserve m_pool(slotIdx).CellCache(0 To needCols - 1)
    Dim c As Long
    For c = oldCap To needCols - 1
        Set m_pool(slotIdx).Cells(c) = m_bodyFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "C_" & slotIdx & "_" & c, False)
        With m_pool(slotIdx).Cells(c)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .wordWrap = False
            SyncLabelFont m_pool(slotIdx).Cells(c), m_fontName, m_fontSize, False, False
        End With
        Set m_pool(slotIdx).CellFonts(c) = m_pool(slotIdx).Cells(c).Font
        ResetCellCache m_pool(slotIdx).CellCache(c)
    Next c
    m_pool(slotIdx).CellCap = needCols
    m_bodyZOrderDirty = True
End Sub

Private Sub RebuildBodyZOrderStack()
    If Not m_bodyZOrderDirty Or m_bodyFrame Is Nothing Then Exit Sub
    Dim s As Long, c As Long
    ' Layer 1: Pooled row backgrounds
    For s = 0 To m_poolCount - 1
        If Not m_pool(s).RowBand Is Nothing Then m_pool(s).RowBand.ZOrder 0
    Next s
    ' Layer 2: Global hover & active row bands
    m_hoverBand.ZOrder 0
    m_activeRowBand.ZOrder 0
    ' Layer 3: Gridlines (horizontal + vertical)
    For s = 0 To m_poolCount - 1
        If Not m_pool(s).HorzLine Is Nothing Then m_pool(s).HorzLine.ZOrder 0
    Next s
    For c = 0 To m_vertGridCap - 1
        If Not m_vertGridLines(c) Is Nothing Then m_vertGridLines(c).ZOrder 0
    Next c
    ' Layer 4: Type badge pills
    For s = 0 To m_poolCount - 1
        If Not m_pool(s).BadgeBg Is Nothing Then m_pool(s).BadgeBg.ZOrder 0
    Next s
    ' Layer 5: Chevrons, cell text labels & empty label
    For s = 0 To m_poolCount - 1
        If Not m_pool(s).ChevronLbl Is Nothing Then m_pool(s).ChevronLbl.ZOrder 0
        For c = 0 To m_pool(s).CellCap - 1
            If Not m_pool(s).Cells(c) Is Nothing Then m_pool(s).Cells(c).ZOrder 0
        Next c
    Next s
    m_emptyLabel.ZOrder 0
    ' Layer 6: Active cell focus outline
    m_activeCellBox.ZOrder 0
    ' Layer 7: Stationary hit-test overlay + inline editor on top
    m_bodyOverlay.ZOrder 0
    If Not m_inputBox Is Nothing Then m_inputBox.ZOrder 0
    m_bodyZOrderDirty = False
End Sub

Private Sub InvalidatePoolCaches()
    Dim s As Long
    For s = 0 To m_poolCount - 1
        m_pool(s).BoundViewRow = -1
        m_pool(s).TopPt = -1!
    Next s
    m_renderedFirstRow = -1
    m_renderedLastRow = -1
End Sub

Private Sub ResetCellCache(ByRef cc As PoolCellCache)
    cc.widthPt = -1!
    cc.Visible = False
    cc.Caption = vbNullString
End Sub

Private Sub ResetRectCache(ByRef rc As PoolRectCache)
    rc.widthPt = -1!
    rc.Visible = False
End Sub

'===============================================================================
' Layout Engine (Toolbar, Breadcrumb, Header, Body Scrollbars & Raw Frame)
'===============================================================================
Private Sub UpdateLayout()
    If Not m_isInitialized Or m_hostFrame Is Nothing Then Exit Sub
    Dim hostW As Single: hostW = MaxSng(80!, m_hostFrame.InsideWidth)
    Dim hostH As Single: hostH = MaxSng(60!, m_hostFrame.InsideHeight)
    Dim curTop As Single: curTop = 0!
    '
    ' 1. Toolbar
    If m_showToolbar And m_toolbarItems <> jeToolNone Then
        m_toolbarFrame.Visible = True
        m_toolbarFrame.Left = 0!
        m_toolbarFrame.Top = curTop
        m_toolbarFrame.Width = hostW
        m_toolbarFrame.Height = m_toolbarHeight
        LayoutToolbarControls hostW
        curTop = curTop + m_toolbarHeight
    Else
        m_toolbarFrame.Visible = False
    End If
    '
    ' 2. Interactive Breadcrumb Bar
    If m_showBreadcrumb And m_viewMode <> jeViewRaw Then
        m_pathFrame.Visible = True
        m_pathFrame.Left = 0!
        m_pathFrame.Top = curTop
        m_pathFrame.Width = hostW
        m_pathFrame.Height = m_pathHeight
        LayoutBreadcrumbChrome hostW
        curTop = curTop + m_pathHeight
    Else
        m_pathFrame.Visible = False
    End If
    '
    ' 3. Footer height reservation
    Dim footH As Single
    If m_showFooter Then
        footH = m_footerHeight
        m_footerFrame.Visible = True
        m_footerFrame.Left = 0!
        m_footerFrame.Top = SnapY(MaxSng(curTop, hostH - footH))
        m_footerFrame.Width = hostW
        m_footerFrame.Height = footH
        m_footerBg.Move 0!, 0!, hostW, footH
        m_footerLine.Move 0!, 0!, hostW, m_linePtY
        Dim footTxtTop As Single: footTxtTop = SnapY((footH - 11!) / 2!)
        m_footerLeftLbl.Move SnapX(6!), footTxtTop, MaxSng(40!, hostW * 0.58!), m_cellLabelHeightPt
        m_footerRightLbl.Move SnapX(hostW * 0.58!), footTxtTop, MaxSng(40!, hostW * 0.42! - SnapX(6!)), m_cellLabelHeightPt
    Else
        footH = 0!
        m_footerFrame.Visible = False
    End If
    '
    Dim remH As Single: remH = MaxSng(24!, hostH - curTop - footH)
    '
    ' 4. Raw JSON Mode vs Grid (Tree / Table) Mode
    If m_viewMode = jeViewRaw Then
        EnsureRawChromeBuilt
        m_headerFrame.Visible = False
        m_bodyFrame.Visible = False
        m_rawFrame.Visible = True
        m_rawFrame.Move 0!, curTop, hostW, remH
        LayoutRawFrame hostW, remH
        Exit Sub
    End If
    '
    If Not m_rawFrame Is Nothing Then m_rawFrame.Visible = False
    '
    ' 5. Header Frame
    Dim hdrH As Single
    If m_showHeaders Then
        hdrH = m_headerHeight
        m_headerFrame.Visible = True
        m_headerFrame.Top = curTop
        m_headerFrame.Height = hdrH
        curTop = curTop + hdrH
    Else
        hdrH = 0!
        m_headerFrame.Visible = False
    End If
    '
    ' 6. Body Frame (Evaluate vertical scrollbar FIRST so Tree col 2 stretches flush to exact InsideWidth!)
    Dim bodyH As Single: bodyH = MaxSng(24!, hostH - curTop - footH)
    m_bodyFrame.Visible = True
    m_bodyFrame.Left = 0!
    m_bodyFrame.Top = curTop
    m_bodyFrame.Width = hostW
    m_bodyFrame.Height = bodyH
    '
    SyncColumnsAndGridChrome hostW, hdrH
End Sub

Private Sub SyncColumnsAndGridChrome(ByVal hostW As Single, ByVal hdrH As Single)
    SyncBodyScrollAndColumns
    '
    ' Sync Header Frame width to Body InsideWidth so top-right scrollbar corner stays crisp
    If m_showHeaders Then
        m_headerFrame.Left = 0!
        m_headerFrame.Width = m_bodyInW
        m_headerBg.Move 0!, 0!, MaxSng(m_bodyInW, m_canvasW), hdrH
        m_headerLine.Move 0!, SnapY(hdrH - m_linePtY), MaxSng(m_bodyInW, m_canvasW), m_linePtY
        m_headerFrame.ScrollWidth = MaxSng(m_bodyInW, m_canvasW)
        m_inScrollSync = True
        m_headerFrame.ScrollLeft = m_bodyFrame.ScrollLeft
        m_inScrollSync = False
        EnsureHeaderControls GetActiveColCount()
        m_headerOverlay.Move 0!, 0!, MaxSng(m_bodyInW, m_canvasW), hdrH
        If m_headerZOrderDirty Then
            m_headerOverlay.ZOrder 0
            m_headerZOrderDirty = False
        End If
        If m_bodyInW < hostW - 0.5! Then
            m_headerCornerBg.Visible = True
            m_headerCornerBg.BackColor = m_headerBackColor
            m_headerCornerBg.Move m_bodyInW, m_headerFrame.Top, MaxSng(1!, hostW - m_bodyInW), hdrH
        Else
            m_headerCornerBg.Visible = False
        End If
    Else
        m_headerCornerBg.Visible = False
    End If
    '
    ' Ensure pool & vertical gridlines (SyncOverlayBounds lays out vertical gridlines once)
    Dim colCnt As Long: colCnt = GetActiveColCount()
    EnsureVertGridLines colCnt
    EnsurePoolCapacity ComputeTargetPoolSlots(), colCnt
    SyncOverlayBounds
    RebuildBodyZOrderStack
End Sub

Private Sub LayoutToolbarControls(ByVal hostW As Single)
    Dim h As Single: h = m_toolbarHeight
    m_toolbarBg.Move 0!, 0!, hostW, h
    m_toolbarLine.Move 0!, SnapY(h - m_linePtY), hostW, m_linePtY
    '
    ' Determine pills based on active view mode & toolbar flags
    Dim pillCaps(0 To TOOL_PILL_COUNT - 1) As String
    Dim p As Long
    For p = 0 To TOOL_PILL_COUNT - 1
        m_toolPillVis(p) = False
        m_toolPillAction(p) = tpaNone
    Next p
    '
    Dim idx As Long
    If (m_toolbarItems And jeToolViewSwitch) <> 0 Then
        pillCaps(idx) = "Tree":  m_toolPillAction(idx) = tpaModeTree:  m_toolPillVis(idx) = True: idx = idx + 1
        pillCaps(idx) = "Table": m_toolPillAction(idx) = tpaModeTable: m_toolPillVis(idx) = True: idx = idx + 1
        pillCaps(idx) = "Raw":   m_toolPillAction(idx) = tpaModeRaw:   m_toolPillVis(idx) = True: idx = idx + 1
    End If
    If m_viewMode = jeViewTree Then
        If (m_toolbarItems And jeToolExpandCollapse) <> 0 And idx < TOOL_PILL_COUNT Then
            pillCaps(idx) = "Expand":   m_toolPillAction(idx) = tpaExpand:   m_toolPillVis(idx) = True: idx = idx + 1
        End If
        If (m_toolbarItems And jeToolExpandCollapse) <> 0 And idx < TOOL_PILL_COUNT Then
            pillCaps(idx) = "Collapse": m_toolPillAction(idx) = tpaCollapse: m_toolPillVis(idx) = True: idx = idx + 1
        End If
        If (m_toolbarItems And jeToolAdd) <> 0 And (Not m_readOnly) And idx < TOOL_PILL_COUNT Then
            pillCaps(idx) = "+ Add":    m_toolPillAction(idx) = tpaAdd:      m_toolPillVis(idx) = True: idx = idx + 1
        End If
    ElseIf m_viewMode = jeViewTable Then
        If (m_toolbarItems And jeToolAdd) <> 0 And (Not m_readOnly) And idx < TOOL_PILL_COUNT Then
            pillCaps(idx) = "+ Row":    m_toolPillAction(idx) = tpaAdd:      m_toolPillVis(idx) = True: idx = idx + 1
        End If
        If m_scopeNodeIdx <> m_rootIdx And m_scopeNodeIdx >= 0 And idx < TOOL_PILL_COUNT Then
            pillCaps(idx) = "Up":       m_toolPillAction(idx) = tpaUp:       m_toolPillVis(idx) = True: idx = idx + 1
        End If
        If (m_toolbarItems And jeToolFormat) <> 0 And idx < TOOL_PILL_COUNT Then
            pillCaps(idx) = "AutoFit":  m_toolPillAction(idx) = tpaAutoFit:  m_toolPillVis(idx) = True: idx = idx + 1
        End If
    End If
    '
    ' Right-align pills from right edge (exact CustomListBox vertical centering)
    Dim pillH As Single: pillH = SnapY(ClampSng(m_measuredTextHeight + 7.5!, 19.5!, h - 3!))
    Dim pillTop As Single: pillTop = SnapY((h - pillH) / 2!)
    Dim txtTop As Single: txtTop = SnapY(pillTop + (pillH - 11.25!) / 2!)
    Dim curRight As Single: curRight = SnapX(hostW - 6!)
    Dim gap As Single: gap = SnapX(4!)
    '
    For p = TOOL_PILL_COUNT - 1 To 0 Step -1
        If m_toolPillVis(p) Then
            Dim pw As Single
            pw = SnapX(MaxSng(34!, MeasureTextWidth(pillCaps(p), 8.25!, False) + 12!))
            If curRight - pw < SnapX(80!) And ((m_toolbarItems And jeToolSearch) <> 0) And m_viewMode <> jeViewRaw Then
                m_toolPillVis(p) = False
            Else
                curRight = curRight - pw
                m_toolPillLeft(p) = curRight
                m_toolPillWidth(p) = pw
                m_toolPillBg(p).Visible = True
                m_toolPillBg(p).Move curRight, pillTop, pw, pillH
                m_toolPillTxt(p).Visible = True
                m_toolPillTxt(p).Caption = pillCaps(p)
                m_toolPillTxt(p).Move curRight, txtTop, pw, 18!
                curRight = curRight - gap
                If p = 3 Then curRight = curRight - SnapX(4!) ' extra visual gap after mode segment
            End If
        End If
        If Not m_toolPillVis(p) Then
            m_toolPillBg(p).Visible = False
            m_toolPillTxt(p).Visible = False
        End If
    Next p
    '
    ' Left-side Search Box (matches pillTop & pillH and CustomListBox compact 6.5pt clear X)
    Dim showSrch As Boolean
    showSrch = ((m_toolbarItems And jeToolSearch) <> 0) And (m_viewMode <> jeViewRaw)
    If showSrch Then
        Dim srchW As Single: srchW = SnapX(ClampSng(curRight - SnapX(10!), 70!, 210!))
        m_searchFrame.Visible = True
        m_searchFrame.Move SnapX(6!), pillTop, srchW, pillH
        LayoutSearchBoxInterior
    Else
        m_searchFrame.Visible = False
    End If
    '
    m_toolbarOverlay.Move 0!, 0!, hostW, h
    m_toolbarOverlay.ZOrder 0
    If showSrch Then m_searchFrame.ZOrder 0
End Sub

Private Sub LayoutSearchBoxInterior()
    If m_searchFrame Is Nothing Then Exit Sub
    Dim inW As Single: inW = MaxSng(24!, m_searchFrame.InsideWidth)
    Dim inH As Single: inH = MaxSng(12!, m_searchFrame.InsideHeight)
    Dim lblW As Single: lblW = SnapX(31.5!)
    Dim inLblTop As Single: inLblTop = SnapY(MaxSng(1.5!, (inH - 10.5!) / 2!))
    m_searchIcon.Move SnapX(3.75!), inLblTop, lblW, 12!
    '
    Dim hasTxt As Boolean: hasTxt = (LenB(m_searchFilter) > 0)
    Dim clrW As Single: clrW = SnapX(13.5!)
    Dim clrLeft As Single: clrLeft = SnapX(MaxSng(3.75! + lblW + 12!, inW - clrW))
    Dim inClrTop As Single: inClrTop = SnapY(MaxSng(1.5!, (inH - 9!) / 2!))
    m_searchClearLbl.Move clrLeft, inClrTop, clrW, 10.5!
    m_searchClearHit.Move clrLeft, 0!, clrW, inH
    m_searchClearLbl.Visible = hasTxt
    m_searchClearHit.Visible = hasTxt
    m_searchClearVisible = hasTxt
    '
    Dim tbLeft As Single: tbLeft = SnapX(3.75! + lblW + 1.5!)
    Dim tbRight As Single: tbRight = IIf(hasTxt, clrLeft - 0.75!, inW - 2!)
    Dim tbWidth As Single: tbWidth = MaxSng(14!, tbRight - tbLeft)
    Dim tbTop As Single: tbTop = SnapY(1.5!)
    Dim tbH As Single: tbH = MaxSng(14.25!, SnapY(inH - tbTop))
    m_searchBox.Move tbLeft, tbTop, tbWidth, tbH
    m_searchBox.ZOrder 0
    If hasTxt Then
        m_searchClearLbl.ZOrder 0
        m_searchClearHit.ZOrder 0
    End If
End Sub

Private Sub LayoutBreadcrumbChrome(ByVal hostW As Single)
    Dim h As Single: h = m_pathHeight
    m_pathBg.Move 0!, 0!, hostW, h
    m_pathLine.Move 0!, SnapY(h - m_linePtY), hostW, m_linePtY
    m_pathCopyW = SnapX(52!)
    m_pathCopyLeft = SnapX(hostW - m_pathCopyW - 6!)
    Dim btnH As Single: btnH = SnapY(16!)
    Dim btnTop As Single: btnTop = SnapY((h - btnH) / 2!)
    m_pathCopyBg.Move m_pathCopyLeft, btnTop, m_pathCopyW, btnH
    m_pathCopyTxt.Move m_pathCopyLeft, SnapY(btnTop + (btnH - 10.5!) / 2!), m_pathCopyW, 14!
    m_pathOverlay.Move 0!, 0!, hostW, h
    m_pathOverlay.ZOrder 0
End Sub

Private Sub LayoutRawFrame(ByVal w As Single, ByVal h As Single)
    Dim barH As Single: barH = SnapY(25.5!)
    m_rawBarBg.Move 0!, 0!, w, barH
    m_rawBarLine.Move 0!, SnapY(barH - m_linePtY), w, m_linePtY
    '
    Dim curX As Single: curX = SnapX(6!)
    Dim btnH As Single: btnH = SnapY(18.75!)
    Dim btnTop As Single: btnTop = SnapY((barH - btnH) / 2!)
    Dim txtTop As Single: txtTop = SnapY(btnTop + (btnH - 10.5!) / 2!)
    Dim showFmt As Boolean: showFmt = ((m_toolbarItems And jeToolFormat) <> 0)
    Dim i As Long, bW As Single, btnVis As Boolean
    For i = 0 To rawBtnCount - 1
        btnVis = True
        If (i = rawBtnPretty Or i = rawBtnMinify) And Not showFmt Then btnVis = False
        If btnVis Then
            bW = SnapX(MeasureTextWidth(m_rawBtnTxt(i).Caption, 8!, (i = rawBtnApply)) + 14!)
            m_rawBtnLeft(i) = curX
            m_rawBtnW(i) = bW
            m_rawBtnBg(i).Visible = True
            m_rawBtnTxt(i).Visible = True
            m_rawBtnBg(i).Move curX, btnTop, bW, btnH
            m_rawBtnTxt(i).Move curX, txtTop, bW, 16!
            curX = curX + bW + SnapX(4!)
        Else
            m_rawBtnLeft(i) = -1!
            m_rawBtnW(i) = 0!
            m_rawBtnBg(i).Visible = False
            m_rawBtnTxt(i).Visible = False
        End If
    Next i
    If m_hoverRawBtn >= 0 And m_hoverRawBtn < rawBtnCount Then
        If m_rawBtnW(m_hoverRawBtn) <= 0! Then m_hoverRawBtn = -1
    End If
    m_rawErrLbl.Move curX + SnapX(4!), txtTop, MaxSng(20!, w - curX - SnapX(8!)), 16!
    m_rawBarOverlay.Move 0!, 0!, w, barH
    m_rawBarOverlay.ZOrder 0
    '
    m_rawTextBox.Move 0!, barH, w, MaxSng(20!, h - barH)
    PaintRawActionButtons
End Sub

Private Sub ResetViewportScroll()
    If Not m_isInitialized Or m_bodyFrame Is Nothing Then Exit Sub
    m_inScrollSync = True
    m_bodyFrame.ScrollTop = 0!
    m_bodyFrame.ScrollLeft = 0!
    If Not m_headerFrame Is Nothing Then m_headerFrame.ScrollLeft = 0!
    m_inScrollSync = False
End Sub

Private Function ResolveScrollBarsMode(ByVal needH As Boolean, ByVal needV As Boolean) As MSForms.fmScrollBars
    If needH And needV Then
        ResolveScrollBarsMode = fmScrollBarsBoth
    ElseIf needV Then
        ResolveScrollBarsMode = fmScrollBarsVertical
    ElseIf needH Then
        ResolveScrollBarsMode = fmScrollBarsHorizontal
    Else
        ResolveScrollBarsMode = fmScrollBarsNone
    End If
End Function

Private Sub SyncBodyScrollAndColumns()
    Dim rowCnt As Long: rowCnt = GetViewRowCount()
    Dim rawTotalH As Double: rawTotalH = CDbl(rowCnt) * CDbl(m_rowHeight)
    Dim availH As Single: availH = MaxSng(1!, m_bodyFrame.Height)
    Dim needV As Boolean: needV = (rawTotalH > CDbl(availH) + 0.5)
    Dim prevLeft As Single: prevLeft = m_bodyFrame.ScrollLeft
    Dim prevTop As Single: prevTop = m_bodyFrame.ScrollTop
    '
    ' Pass 1: apply vertical scrollbar bit while preserving horizontal bit so ScrollLeft is not wiped!
    m_inScrollSync = True
    Dim hadH As Boolean: hadH = ((m_bodyFrame.scrollBars And fmScrollBarsHorizontal) <> 0)
    Dim initSb As MSForms.fmScrollBars: initSb = ResolveScrollBarsMode(hadH, needV)
    If m_bodyFrame.scrollBars <> initSb Then m_bodyFrame.scrollBars = initSb
    m_bodyInW = MaxSng(20!, m_bodyFrame.InsideWidth)
    m_bodyInH = MaxSng(1!, m_bodyFrame.InsideHeight)
    m_inScrollSync = False
    '
    ' Compute column geometry against exact m_bodyInW (flush to right edge with 0 gap!)
    ComputeActiveColGeometry m_bodyInW
    '
    ' Pass 2: verify horizontal scrollbar and any perpendicular vertical overflow, preserving scroll position
    UpdateBodyScrollBars prevLeft, prevTop
    ' If vertical scrollbar changed InsideWidth (induced by H-scroll), re-flush Tree col 2
    If m_viewMode = jeViewTree Then
        Dim minTot As Single: minTot = m_treeColW(0) + m_treeColW(1)
        Dim wantC2 As Single: wantC2 = SnapX(MaxSng(MIN_COL_WIDTH_PT, m_bodyInW - minTot))
        If m_treeCol2CustomMinW > wantC2 Then wantC2 = m_treeCol2CustomMinW
        If Abs(m_treeColW(2) - wantC2) > 0.5! And m_bodyInW > minTot + MIN_COL_WIDTH_PT Then
            m_treeColW(2) = wantC2
            m_canvasW = SnapX(m_treeColLeft(2) + m_treeColW(2))
            m_totalColsW = m_canvasW
            m_inScrollSync = True
            m_bodyFrame.ScrollWidth = MaxSng(m_bodyInW, m_canvasW)
            m_inScrollSync = False
        End If
    End If
End Sub

Private Sub ComputeActiveColGeometry(ByVal innerW As Single)
    Dim X As Single: X = 0!
    If m_viewMode = jeViewTree Then
        ' Keep Value column flush with exact body InsideWidth (or wider if AutoFit minimum exceeds it)
        Dim minTot As Single: minTot = m_treeColW(0) + m_treeColW(1)
        Dim fillW As Single: fillW = SnapX(MaxSng(MIN_COL_WIDTH_PT, innerW - minTot))
        If m_treeCol2CustomMinW > fillW Then
            m_treeColW(2) = m_treeCol2CustomMinW
        Else
            m_treeColW(2) = fillW
        End If
        m_treeColLeft(0) = 0!
        m_treeColLeft(1) = SnapX(m_treeColW(0))
        m_treeColLeft(2) = SnapX(m_treeColW(0) + m_treeColW(1))
        m_canvasW = SnapX(m_treeColLeft(2) + m_treeColW(2))
        m_totalColsW = m_canvasW
    ElseIf m_viewMode = jeViewTable Then
        Dim c As Long
        For c = 0 To m_tblColCount - 1
            m_tblCols(c).LeftPt = X
            X = SnapX(X + m_tblCols(c).widthPt)
        Next c
        m_totalColsW = X
        m_canvasW = MaxSng(X, innerW)
    End If
End Sub

Private Function GetActiveBandWidth() As Single
    If m_viewMode = jeViewTable And m_totalColsW > 0! Then
        GetActiveBandWidth = m_totalColsW
    Else
        GetActiveBandWidth = MaxSng(m_bodyInW, m_canvasW)
    End If
End Function

Private Sub UpdateBodyScrollBars(Optional ByVal preserveLeft As Single = -1! _
                               , Optional ByVal preserveTop As Single = -1!)
    Dim rowCnt As Long: rowCnt = GetViewRowCount()
    Dim rawTotalH As Double: rawTotalH = CDbl(rowCnt) * CDbl(m_rowHeight)
    Dim availW As Single: availW = MaxSng(20!, m_bodyFrame.Width)
    Dim availH As Single: availH = MaxSng(1!, m_bodyFrame.Height)
    Dim keepLeft As Single: keepLeft = IIf(preserveLeft >= 0!, preserveLeft, m_bodyFrame.ScrollLeft)
    Dim keepTop As Single: keepTop = IIf(preserveTop >= 0!, preserveTop, m_bodyFrame.ScrollTop)
    '
    ' Two-pass scrollbar calculation without hysteresis (preserve scroll position across transitions)
    Dim needH As Boolean: needH = (m_canvasW > availW + 0.5!)
    Dim needV As Boolean: needV = (rawTotalH > CDbl(availH) + 0.5)
    Dim sbMode As MSForms.fmScrollBars: sbMode = ResolveScrollBarsMode(needH, needV)
    '
    m_inScrollSync = True
    If m_bodyFrame.scrollBars <> sbMode Then m_bodyFrame.scrollBars = sbMode
    m_bodyInW = MaxSng(20!, m_bodyFrame.InsideWidth)
    m_bodyInH = MaxSng(1!, m_bodyFrame.InsideHeight)
    ' Perpendicular overflow verification
    needH = (m_canvasW > m_bodyInW + 0.5!)
    needV = (rawTotalH > CDbl(m_bodyInH) + 0.5)
    sbMode = ResolveScrollBarsMode(needH, needV)
    If m_bodyFrame.scrollBars <> sbMode Then
        m_bodyFrame.scrollBars = sbMode
        m_bodyInW = MaxSng(20!, m_bodyFrame.InsideWidth)
        m_bodyInH = MaxSng(1!, m_bodyFrame.InsideHeight)
    End If
    '
    ' Two-tier vertical scroll ceiling (MAX_SAFE_SCROLL_PT = 9990 pt)
    If rawTotalH > CDbl(MAX_SAFE_SCROLL_PT) Then
        m_scaledScrollMode = True
        m_canvasH = MAX_SAFE_SCROLL_PT
        Dim visRows As Long: visRows = MaxLng(1, CLng(Int(m_bodyInH / m_rowHeight)))
        m_maxTopRow = MaxLng(0, rowCnt - visRows)
        m_maxScrollTop = MaxSng(1!, m_canvasH - m_bodyInH)
    Else
        m_scaledScrollMode = False
        m_canvasH = SnapY(MaxSng(m_bodyInH, CSng(rawTotalH)))
        m_maxTopRow = MaxLng(0, rowCnt - 1)
        m_maxScrollTop = MaxSng(0!, m_canvasH - m_bodyInH)
    End If
    '
    m_bodyFrame.ScrollWidth = MaxSng(m_bodyInW, m_canvasW)
    m_bodyFrame.ScrollHeight = MaxSng(m_bodyInH, m_canvasH)
    Dim wantTop As Single: wantTop = ClampSng(keepTop, 0!, m_maxScrollTop)
    If Abs(m_bodyFrame.ScrollTop - wantTop) > 0.01! Then m_bodyFrame.ScrollTop = wantTop
    Dim maxLeft As Single: maxLeft = MaxSng(0!, m_canvasW - m_bodyInW)
    Dim wantLeft As Single: wantLeft = ClampSng(keepLeft, 0!, maxLeft)
    If Abs(m_bodyFrame.ScrollLeft - wantLeft) > 0.01! Then m_bodyFrame.ScrollLeft = wantLeft
    m_inScrollSync = False
End Sub

Private Sub LayoutVertGridLines(ByVal colCnt As Long)
    Dim c As Long
    Dim lastLineCol As Long
    If m_viewMode = jeViewTable Then
        lastLineCol = colCnt - 1
    Else
        lastLineCol = colCnt - 2
    End If
    Dim fullH As Single: fullH = MaxSng(m_bodyInH, m_canvasH)
    Dim lineH As Single: lineH = fullH
    If m_viewMode = jeViewTable Then
        If m_tblRowCount <= 0 Then
            lastLineCol = -1
        ElseIf Not m_scaledScrollMode Then
            lineH = MinSng(fullH, SnapY(CSng(m_tblRowCount) * m_rowHeight))
        End If
    End If
    For c = 0 To m_vertGridCap - 1
        If c <= lastLineCol Then
            Dim xRight As Single: xRight = SnapX(GetColLeftPt(c) + GetColWidthPt(c) - m_linePtX)
            With m_vertGridLines(c)
                If Not .Visible Then .Visible = True
                .Move xRight, 0!, m_linePtX, lineH
                If .BackColor <> m_gridLineColor Then .BackColor = m_gridLineColor
            End With
        Else
            If m_vertGridLines(c).Visible Then m_vertGridLines(c).Visible = False
        End If
    Next c
End Sub

Private Sub SyncOverlayBounds()
    If m_bodyOverlay Is Nothing Then Exit Sub
    Dim ovW As Single: ovW = MaxSng(m_bodyInW, m_canvasW)
    Dim ovH As Single: ovH = MaxSng(m_bodyInH, m_canvasH)
    m_bodyOverlay.Move 0!, 0!, ovW, ovH
    LayoutVertGridLines GetActiveColCount()
End Sub

' Samples top-8 widest text candidates in pure VBA before measuring (avoids O(R) COM calls!)
Private Sub PushAutoFitCandidate(ByRef topTxt() As String _
                               , ByRef topScore() As Long _
                               , ByRef topExtra() As Single _
                               , ByRef topCnt As Long _
                               , ByVal txt As String _
                               , ByVal score As Long _
                               , ByVal extraPt As Single)
    Const MAX_CAND As Long = 8
    If score <= 0 Then Exit Sub
    If topCnt < MAX_CAND Then
        topTxt(topCnt) = txt
        topScore(topCnt) = score
        topExtra(topCnt) = extraPt
        topCnt = topCnt + 1
    Else
        Dim minIdx As Long: minIdx = 0
        Dim k As Long
        For k = 1 To MAX_CAND - 1
            If topScore(k) < topScore(minIdx) Then minIdx = k
        Next k
        If score > topScore(minIdx) Then
            topTxt(minIdx) = txt
            topScore(minIdx) = score
            topExtra(minIdx) = extraPt
        End If
    End If
End Sub

Private Sub AutoFitActiveColumns(Optional ByVal targetCol As Long = -1)
    Dim colCnt As Long: colCnt = GetActiveColCount()
    If colCnt <= 0 Then Exit Sub
    Dim c As Long, r As Long, k As Long, maxR As Long
    Dim bestW As Single, w As Single, txt As String, extPt As Single
    Dim hdrFontSz As Single: hdrFontSz = MaxSng(8!, m_fontSize - 0.5!)
    Dim rowCnt As Long: rowCnt = GetViewRowCount()
    maxR = MinLng(rowCnt - 1, 250)
    Dim cStart As Long: cStart = IIf(targetCol >= 0 And targetCol < colCnt, targetCol, 0)
    Dim cEnd As Long: cEnd = IIf(targetCol >= 0 And targetCol < colCnt, targetCol, colCnt - 1)
    Dim topTxt(0 To 7) As String
    Dim topScore(0 To 7) As Long
    Dim topExtra(0 To 7) As Single
    Dim topCnt As Long
    '
    If m_viewMode = jeViewTree Then
        For c = cStart To cEnd
            If c = 1 Then
                m_treeColW(1) = SnapX(48!)
            Else
                bestW = MeasureTextWidth(IIf(c = 0, "Key / Node", "Value / Preview"), hdrFontSz, True) + 20!
                topCnt = 0
                For r = 0 To maxR
                    Dim nd As Long: nd = m_treeRows(r).nodeIdx
                    If c = 0 Then
                        txt = GetTreeNodeKeyLabel(nd)
                        extPt = CSng(MinLng(m_treeRows(r).depth, 10)) * INDENT_STEP_PT + CHEVRON_W_PT + 18!
                        PushAutoFitCandidate topTxt, topScore, topExtra, topCnt, txt, Len(txt) + m_treeRows(r).depth * 3, extPt
                    Else
                        txt = FormatNodeValueDisplay(nd, False)
                        PushAutoFitCandidate topTxt, topScore, topExtra, topCnt, txt, Len(txt), 18!
                    End If
                Next r
                If topCnt > 0 And Not m_measureLabel Is Nothing Then
                    EnsureMeasureLabelFont m_fontName, m_fontSize, (c = 0)
                    For k = 0 To topCnt - 1
                        m_measureLabel.Caption = topTxt(k)
                        w = m_measureLabel.Width + topExtra(k)
                        If w > bestW Then bestW = w
                    Next k
                End If
                m_treeColW(c) = SnapX(ClampSng(bestW, 70!, 340!))
                If c = 2 Then m_treeCol2CustomMinW = m_treeColW(2)
            End If
        Next c
    ElseIf m_viewMode = jeViewTable Then
        ' Fast O(R * C) single-pass Record Table AutoFit All using m_tblColMap
        Dim useSinglePass As Boolean
        If targetCol < 0 And (Not m_tblIsObjectPropTable) And (Not m_tblIsPrimitiveArray) And Not m_tblColMap Is Nothing Then
            useSinglePass = (colCnt > 2 And maxR >= 0)
        End If
        If useSinglePass Then
            Dim allTxt() As String
            Dim allScore() As Long
            Dim allCnt() As Long
            ReDim allTxt(0 To colCnt - 1, 0 To 7)
            ReDim allScore(0 To colCnt - 1, 0 To 7)
            ReDim allCnt(0 To colCnt - 1)
            For r = 0 To maxR
                Dim rNd As Long: rNd = m_tblRowNodes(r)
                If m_nodes(rNd).NodeType = jeObject Then
                    Dim chF As Long: chF = m_nodes(rNd).FirstChildIdx
                    Do While chF >= 0
                        Dim ck As String: ck = m_nodes(chF).keyName
                        If m_tblColMap.Exists(ck) Then
                            Dim colI As Long: colI = CLng(m_tblColMap(ck))
                            If colI > 0 And colI < colCnt Then
                                txt = FormatNodeValueDisplay(chF, True)
                                Dim scF As Long: scF = Len(txt)
                                If scF > 0 Then
                                    If allCnt(colI) < 8 Then
                                        allTxt(colI, allCnt(colI)) = txt
                                        allScore(colI, allCnt(colI)) = scF
                                        allCnt(colI) = allCnt(colI) + 1
                                    Else
                                        Dim minSlot As Long: minSlot = 0
                                        For k = 1 To 7
                                            If allScore(colI, k) < allScore(colI, minSlot) Then minSlot = k
                                        Next k
                                        If scF > allScore(colI, minSlot) Then
                                            allTxt(colI, minSlot) = txt
                                            allScore(colI, minSlot) = scF
                                        End If
                                    End If
                                End If
                            End If
                        End If
                        chF = m_nodes(chF).NextSibIdx
                    Loop
                End If
            Next r
            Dim maxArrIdx1 As Long
            If m_scopeNodeIdx >= 0 Then
                maxArrIdx1 = MaxLng(0, m_nodes(m_scopeNodeIdx).ChildCount - 1)
            Else
                maxArrIdx1 = MaxLng(0, rowCnt - 1)
            End If
            For c = 0 To colCnt - 1
                If m_tblCols(c).IsIndexCol Then
                    m_tblCols(c).widthPt = SnapX(MaxSng(38!, MeasureTextWidth("[" & CStr(maxArrIdx1) & "]", m_fontSize, False) + 14!))
                Else
                    bestW = MeasureTextWidth(m_tblCols(c).keyName, hdrFontSz, True) + 22!
                    If allCnt(c) > 0 And Not m_measureLabel Is Nothing Then
                        EnsureMeasureLabelFont m_fontName, m_fontSize, False
                        For k = 0 To allCnt(c) - 1
                            m_measureLabel.Caption = allTxt(c, k)
                            w = m_measureLabel.Width + 18!
                            If w > bestW Then bestW = w
                        Next k
                    End If
                    m_tblCols(c).widthPt = SnapX(ClampSng(bestW, 54!, 260!))
                End If
            Next c
        Else
            Dim maxArrIdx2 As Long
            If m_scopeNodeIdx >= 0 Then
                maxArrIdx2 = MaxLng(0, m_nodes(m_scopeNodeIdx).ChildCount - 1)
            Else
                maxArrIdx2 = MaxLng(0, rowCnt - 1)
            End If
            For c = cStart To cEnd
                If m_tblCols(c).IsIndexCol Then
                    m_tblCols(c).widthPt = SnapX(MaxSng(38!, MeasureTextWidth("[" & CStr(maxArrIdx2) & "]", m_fontSize, False) + 14!))
                Else
                    bestW = MeasureTextWidth(m_tblCols(c).keyName, hdrFontSz, True) + 22!
                    topCnt = 0
                    For r = 0 To maxR
                        Dim cellNd As Long: cellNd = GetTableCellNode(r, c)
                        If m_tblIsObjectPropTable And c = 0 Then
                            txt = m_nodes(m_tblRowNodes(r)).keyName
                        ElseIf m_tblIsObjectPropTable And c = 1 Then
                            txt = TypeBadgeText(m_nodes(m_tblRowNodes(r)).NodeType)
                        ElseIf cellNd >= 0 Then
                            txt = FormatNodeValueDisplay(cellNd, True)
                        Else
                            txt = vbNullString
                        End If
                        PushAutoFitCandidate topTxt, topScore, topExtra, topCnt, txt, Len(txt), 18!
                    Next r
                    If topCnt > 0 And Not m_measureLabel Is Nothing Then
                        EnsureMeasureLabelFont m_fontName, m_fontSize, (m_tblIsObjectPropTable And c = 0)
                        For k = 0 To topCnt - 1
                            m_measureLabel.Caption = topTxt(k)
                            w = m_measureLabel.Width + topExtra(k)
                            If w > bestW Then bestW = w
                        Next k
                    End If
                    m_tblCols(c).widthPt = SnapX(ClampSng(bestW, 54!, 260!))
                End If
            Next c
        End If
    End If
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Sub

'===============================================================================
' Rendering Engine (Toolbar, Breadcrumb, Headers, Virtualized Viewport & Footer)
'===============================================================================
Private Sub RefreshAll()
    If Not m_isInitialized Or m_hostFrame Is Nothing Then Exit Sub
    RefreshToolbar
    If m_viewMode = jeViewRaw Then
        PaintRawActionButtons
        UpdateRawErrorBanner
        RefreshFooter
        Exit Sub
    End If
    RefreshBreadcrumb
    RefreshHeaders
    RefreshViewport True
    RefreshFooter
End Sub

Private Sub RefreshToolbar()
    If Not m_showToolbar Or m_toolbarFrame Is Nothing Then Exit Sub
    Dim p As Long
    For p = 0 To TOOL_PILL_COUNT - 1
        If m_toolPillVis(p) Then PaintToolbarPill p
    Next p
    If m_searchFrame.Visible Then
        Dim wantBd As Long
        If m_isSearchFocused Then wantBd = m_selectionColor Else wantBd = RGB(203, 213, 225)
        If m_searchFrame.BorderColor <> wantBd Then m_searchFrame.BorderColor = wantBd
    End If
End Sub

Private Sub PaintToolbarPill(ByVal idx As Long)
    Dim act As ToolPillAction: act = m_toolPillAction(idx)
    Dim isActive As Boolean
    If act = tpaModeTree And m_viewMode = jeViewTree Then isActive = True
    If act = tpaModeTable And m_viewMode = jeViewTable Then isActive = True
    If act = tpaModeRaw And m_viewMode = jeViewRaw Then isActive = True
    '
    Dim isHover As Boolean: isHover = (m_hoverToolIdx = idx)
    Dim bgClr As Long, bdClr As Long, fgClr As Long
    If isActive Then
        bgClr = m_selectionColor
        bdClr = m_selectionColor
        fgClr = m_selectionForeColor
    ElseIf act = tpaAdd Then
        bgClr = IIf(isHover, RGB(220, 252, 231), RGB(240, 253, 244))
        bdClr = RGB(134, 239, 172)
        fgClr = RGB(21, 128, 61)
    ElseIf isHover Then
        bgClr = m_hoverColor
        bdClr = m_selectionColor
        fgClr = m_selectionColor
    Else
        bgClr = RGB(255, 255, 255)
        bdClr = RGB(203, 213, 225)
        fgClr = m_headerForeColor
    End If
    '
    If m_toolPillBg(idx).BackColor <> bgClr Then m_toolPillBg(idx).BackColor = bgClr
    If m_toolPillBg(idx).BorderColor <> bdClr Then m_toolPillBg(idx).BorderColor = bdClr
    If m_toolPillTxt(idx).ForeColor <> fgClr Then m_toolPillTxt(idx).ForeColor = fgClr
    SetFontBoldSafe m_toolPillTxt(idx).Font, (isActive Or act = tpaAdd)
End Sub

Private Sub RefreshBreadcrumb()
    If Not m_showBreadcrumb Or m_pathFrame Is Nothing Then Exit Sub
    Dim s As Long
    Dim targetIdx As Long: targetIdx = GetActiveNodeIndex()
    If targetIdx < 0 Then targetIdx = m_scopeNodeIdx
    If targetIdx < 0 Then targetIdx = m_rootIdx
    If (Not m_bcDirty) And targetIdx = m_bcLastTarget And m_scopeNodeIdx = m_bcLastScope And Abs(m_pathCopyLeft - m_bcLastCopyLeft) < 0.01! Then
        PaintBreadcrumbColors
        Exit Sub
    End If
    Dim prevSegCount As Long: prevSegCount = m_pathSegCount
    Dim forceSeg As Boolean: forceSeg = m_bcDirty
    m_bcLastTarget = targetIdx
    m_bcLastScope = m_scopeNodeIdx
    m_bcLastCopyLeft = m_pathCopyLeft
    m_bcDirty = False
    If targetIdx < 0 Then
        m_pathSegCount = 0
        For s = 0 To BREADCRUMB_MAX_SEGS - 1
            If m_pathSegLbls(s).Visible Then m_pathSegLbls(s).Visible = False
            If m_pathSeps(s).Visible Then m_pathSeps(s).Visible = False
        Next s
        PaintPathCopyButton
        Exit Sub
    End If
    '
    ' Walk ancestry from targetIdx up to root
    Dim chain() As Long
    Dim chCnt As Long
    Dim chCap As Long: chCap = 16
    ReDim chain(0 To chCap - 1)
    Dim cur As Long: cur = targetIdx
    Do While cur >= 0
        If chCnt >= chCap Then
            chCap = chCap * 2
            ReDim Preserve chain(0 To chCap - 1)
        End If
        chain(chCnt) = cur
        chCnt = chCnt + 1
        cur = m_nodes(cur).parentIdx
    Loop
    '
    ' Keep root + trailing segments up to BREADCRUMB_MAX_SEGS (with prefix cache to skip unchanged ancestors!)
    Dim curX As Single: curX = SnapX(6!)
    Dim maxX As Single: maxX = MaxSng(40!, m_pathCopyLeft - SnapX(8!))
    Dim txtTop As Single: txtTop = SnapY((m_pathHeight - 11!) / 2!)
    Dim sepW As Single: sepW = SnapX(10!)
    Dim segIdx As Long
    Dim i As Long
    Dim sw As Single, canReuse As Boolean
    For i = chCnt - 1 To 0 Step -1
        If segIdx >= BREADCRUMB_MAX_SEGS Then Exit For
        If chCnt > BREADCRUMB_MAX_SEGS And i < chCnt - 1 And i > BREADCRUMB_MAX_SEGS - 2 Then
            ' Skip middle ancestors when path is very deep
        Else
            Dim nd As Long: nd = chain(i)
            Dim cap As String: cap = GetBreadcrumbSegmentCaption(nd)
            Dim isScope As Boolean: isScope = (nd = m_scopeNodeIdx And m_scopeNodeIdx <> m_rootIdx)
            Dim isLeaf As Boolean: isLeaf = (i = 0)
            Dim wantBold As Boolean: wantBold = (isLeaf Or isScope)
            Dim nextSegX As Single: nextSegX = IIf(segIdx > 0, curX + sepW, curX)
            canReuse = False
            If (Not forceSeg) And segIdx < prevSegCount Then
                If m_pathSegs(segIdx).Caption = cap And m_pathSegs(segIdx).isBold = wantBold And Abs(m_pathSegs(segIdx).LeftPt - nextSegX) < 0.01! Then
                    canReuse = True
                    sw = m_pathSegs(segIdx).widthPt
                End If
            End If
            If Not canReuse Then
                sw = SnapX(ClampSng(MeasureTextWidth(cap, 8.25!, wantBold) + 4!, 12!, 120!))
            End If
            If segIdx > 0 Then
                If nextSegX + sw > maxX Then Exit For
            End If
            '
            If Not canReuse Then
                If segIdx > 0 Then
                    If Not m_pathSeps(segIdx).Visible Then m_pathSeps(segIdx).Visible = True
                    m_pathSeps(segIdx).Move curX, txtTop, sepW, m_cellLabelHeightPt
                Else
                    If m_pathSeps(0).Visible Then m_pathSeps(0).Visible = False
                End If
                With m_pathSegLbls(segIdx)
                    If Not .Visible Then .Visible = True
                    If .Caption <> cap Then .Caption = cap
                    .Move nextSegX, txtTop, sw, m_cellLabelHeightPt
                End With
                SetFontBoldSafe m_pathSegLbls(segIdx).Font, wantBold
            End If
            m_pathSegs(segIdx).nodeIdx = nd
            m_pathSegs(segIdx).Caption = cap
            m_pathSegs(segIdx).LeftPt = nextSegX
            m_pathSegs(segIdx).widthPt = sw
            m_pathSegs(segIdx).isBold = wantBold
            curX = nextSegX + sw + SnapX(2!)
            segIdx = segIdx + 1
        End If
    Next i
    m_pathSegCount = segIdx
    For s = segIdx To BREADCRUMB_MAX_SEGS - 1
        If m_pathSegLbls(s).Visible Then m_pathSegLbls(s).Visible = False
        If m_pathSeps(s).Visible Then m_pathSeps(s).Visible = False
    Next s
    PaintBreadcrumbColors
End Sub

Private Sub PaintBreadcrumbColors()
    If Not m_showBreadcrumb Or m_pathFrame Is Nothing Then Exit Sub
    Dim s As Long, nd As Long, wantClr As Long
    For s = 0 To m_pathSegCount - 1
        nd = m_pathSegs(s).nodeIdx
        If m_hoverPathSeg = s Then
            wantClr = m_selectionColor
        ElseIf nd = m_scopeNodeIdx And m_scopeNodeIdx <> m_rootIdx Then
            wantClr = m_clrArr
        ElseIf s = m_pathSegCount - 1 Then
            wantClr = m_foreColor
        Else
            wantClr = m_footerForeColor
        End If
        If m_pathSegLbls(s).ForeColor <> wantClr Then m_pathSegLbls(s).ForeColor = wantClr
    Next s
    PaintPathCopyButton
End Sub

Private Sub PaintPathCopyButton()
    If m_pathCopyBg Is Nothing Then Exit Sub
    Dim bgClr As Long, bdClr As Long, fgClr As Long
    If m_hoverPathCopy Then
        bgClr = m_hoverColor
        bdClr = m_selectionColor
        fgClr = m_selectionColor
    Else
        bgClr = RGB(255, 255, 255)
        bdClr = RGB(203, 213, 225)
        fgClr = m_headerForeColor
    End If
    If m_pathCopyBg.BackColor <> bgClr Then m_pathCopyBg.BackColor = bgClr
    If m_pathCopyBg.BorderColor <> bdClr Then m_pathCopyBg.BorderColor = bdClr
    If m_pathCopyTxt.ForeColor <> fgClr Then m_pathCopyTxt.ForeColor = fgClr
End Sub

Private Function GetBreadcrumbSegmentCaption(ByVal nd As Long) As String
    If nd = m_rootIdx Then
        GetBreadcrumbSegmentCaption = "$"
        Exit Function
    End If
    Dim pIdx As Long: pIdx = m_nodes(nd).parentIdx
    If pIdx >= 0 Then
        If m_nodes(pIdx).NodeType = jeArray Then
            GetBreadcrumbSegmentCaption = "[" & CStr(m_nodes(nd).ArrayIndex) & "]"
            Exit Function
        End If
    End If
    Dim k As String: k = m_nodes(nd).keyName
    If Len(k) > 20 Then k = Left$(k, 17) & "..."
    GetBreadcrumbSegmentCaption = k
End Function

Private Sub RefreshHeaders()
    If Not m_showHeaders Or m_headerFrame Is Nothing Then Exit Sub
    Dim colCnt As Long: colCnt = GetActiveColCount()
    EnsureHeaderControls colCnt
    Dim c As Long
    Dim txtTop As Single: txtTop = SnapY((m_headerHeight - 11.5!) / 2!)
    Dim hdrFontSz As Single: hdrFontSz = MaxSng(8!, m_fontSize - 0.5!)
    Dim sortW As Single: sortW = SnapX(IIf(m_tblSortCount > 1, 13.5!, 8.25!))
    Dim sortTop As Single: sortTop = SnapY(txtTop + 1.5!)
    For c = 0 To m_headerColCap - 1
        If c < colCnt Then
            Dim colL As Single: colL = GetColLeftPt(c)
            Dim colW As Single: colW = GetColWidthPt(c)
            Dim cap As String
            Dim sRuleIdx As Long: sRuleIdx = -1
            Dim isFilteredCol As Boolean
            If m_viewMode = jeViewTree Then
                Select Case c
                    Case 0: cap = "Key / Node"
                    Case 1: cap = "Type"
                    Case 2: cap = "Value / Preview"
                End Select
            Else
                cap = m_tblCols(c).keyName
                sRuleIdx = GetTableSortRuleIndex(c)
                isFilteredCol = IsTableColFiltered(c)
                If isFilteredCol Then cap = cap & " " & ChrW$(UNICODE_FILTER_DOT)
            End If
            Dim isSortedCol As Boolean: isSortedCol = (sRuleIdx >= 0)
            Dim wantHdrFg As Long: wantHdrFg = IIf(isSortedCol Or isFilteredCol, m_selectionColor, m_headerForeColor)
            Dim isHdrCenter As Boolean
            If m_viewMode = jeViewTree Then
                isHdrCenter = (c = 1)
            ElseIf c >= 0 And c < m_tblColCount Then
                isHdrCenter = m_tblCols(c).IsIndexCol
            End If
            Dim wantHdrAlign As MSForms.fmTextAlign: wantHdrAlign = IIf(isHdrCenter, fmTextAlignCenter, fmTextAlignLeft)
            With m_headerLabels(c)
                If Not .Visible Then .Visible = True
                If .Caption <> cap Then .Caption = cap
                If .ForeColor <> wantHdrFg Then .ForeColor = wantHdrFg
                If .TextAlign <> wantHdrAlign Then .TextAlign = wantHdrAlign
            End With
            Dim usableLeft As Single: usableLeft = SnapX(colL + 4.5!)
            Dim usableW As Single: usableW = MaxSng(8!, colW - 9!)
            Dim usableRight As Single: usableRight = usableLeft + usableW
            If isSortedCol Then
                If m_headerSortLabels(c) Is Nothing Then
                    Set m_headerSortLabels(c) = m_headerFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "HdrSrt_" & c, False)
                    With m_headerSortLabels(c)
                        .BackStyle = fmBackStyleTransparent
                        .BorderStyle = fmBorderStyleNone
                        .wordWrap = False
                        .TextAlign = fmTextAlignLeft
                        SyncLabelFont m_headerSortLabels(c), m_fontName, MaxSng(5.5!, m_fontSize - 3!), False, False
                    End With
                    m_headerZOrderDirty = True
                End If
                Dim arrow As String: arrow = SortGlyph(m_tblSortRules(sRuleIdx).Direction)
                If m_tblSortCount > 1 Then arrow = arrow & CStr(sRuleIdx + 1)
                Dim tw As Single: tw = MeasureTextWidth(cap, hdrFontSz, True)
                Dim sortLeft As Single
                If isHdrCenter Then
                    Dim shiftL As Single: shiftL = SnapX(sortW / 2!)
                    m_headerLabels(c).Move SnapX(MaxSng(colL + 1.5!, usableLeft - shiftL)), txtTop, usableW, m_cellLabelHeightPt
                    sortLeft = SnapX(ClampSng(usableLeft + (usableW + tw - sortW) / 2! + 1.5! _
                                            , usableLeft, MaxSng(usableLeft, usableRight - sortW)))
                Else
                    Dim availW As Single: availW = MaxSng(4!, usableW - sortW - 0.75!)
                    m_headerLabels(c).Move usableLeft, txtTop, availW, m_cellLabelHeightPt
                    sortLeft = SnapX(ClampSng(usableLeft + tw + 2.25! _
                                            , usableLeft, MaxSng(usableLeft, usableRight - sortW)))
                End If
                With m_headerSortLabels(c)
                    If .Caption <> arrow Then .Caption = arrow
                    If .ForeColor <> m_selectionColor Then .ForeColor = m_selectionColor
                    .Move sortLeft, sortTop, sortW, m_cellLabelHeightPt
                    If Not .Visible Then .Visible = True
                End With
            Else
                m_headerLabels(c).Move usableLeft, txtTop, usableW, m_cellLabelHeightPt
                If Not m_headerSortLabels(c) Is Nothing Then
                    If m_headerSortLabels(c).Visible Then m_headerSortLabels(c).Visible = False
                End If
            End If
            '
            If c < colCnt - 1 Or (m_viewMode = jeViewTable And c = colCnt - 1) Then
                With m_headerDivs(c)
                    If Not .Visible Then .Visible = True
                    .Move SnapX(colL + colW - m_linePtX), SnapY(3!), m_linePtX, SnapY(m_headerHeight - 6!)
                    If .BackColor <> m_gridLineColor Then .BackColor = m_gridLineColor
                End With
            Else
                If m_headerDivs(c).Visible Then m_headerDivs(c).Visible = False
            End If
        Else
            If m_headerLabels(c).Visible Then m_headerLabels(c).Visible = False
            If m_headerDivs(c).Visible Then m_headerDivs(c).Visible = False
            If Not m_headerSortLabels(c) Is Nothing Then
                If m_headerSortLabels(c).Visible Then m_headerSortLabels(c).Visible = False
            End If
        End If
    Next c
    If m_headerZOrderDirty Then
        m_headerOverlay.ZOrder 0
        m_headerZOrderDirty = False
    End If
End Sub

Private Sub RefreshFooter()
    If Not m_showFooter Or m_footerFrame Is Nothing Then Exit Sub
    Dim leftTxt As String
    Dim rightTxt As String
    '
    Dim rawLen As Long
    If m_viewMode = jeViewRaw Then
        rawLen = m_rawCharLen
        leftTxt = "Raw JSON (" & CStr(rawLen) & " chars)"
        If m_rawDirty Then leftTxt = leftTxt & "  *Unsaved (Click Apply)"
    ElseIf m_rootIdx < 0 Then
        leftTxt = "Empty"
    ElseIf m_viewMode = jeViewTree Then
        leftTxt = CStr(m_treeRowCount) & " visible | " & CStr(m_nodeCount) & " nodes"
        If LenB(Trim$(m_searchFilter)) > 0 Then
            leftTxt = leftTxt & " | " & CStr(m_searchMatchCount) & IIf(m_searchMatchCount = 1, " match", " matches")
        End If
    ElseIf m_viewMode = jeViewTable Then
        Dim dataColCnt As Long
        If m_tblIsObjectPropTable Then
            dataColCnt = m_tblColCount
        Else
            dataColCnt = MaxLng(0, m_tblColCount - 1)
        End If
        leftTxt = "Table: " & CStr(m_tblRowCount) & IIf(m_tblRowCount = 1, " row", " rows") & " x " & CStr(dataColCnt) & IIf(m_tblColsCapped And (Not m_tblIsObjectPropTable) And (Not m_tblIsPrimitiveArray), " cols (more keys not shown)", " cols")
        If m_tblColFilterCount > 0 Then
            leftTxt = leftTxt & " | " & CStr(m_tblColFilterCount) & IIf(m_tblColFilterCount = 1, " filter", " filters")
        End If
        If LenB(Trim$(m_searchFilter)) > 0 Then
            leftTxt = leftTxt & " | Search"
        End If
    End If
    '
    Dim wantRClr As Long
    If Not m_isValid Then
        rightTxt = "Invalid JSON (Ln " & CStr(m_lastErrorLine) & ", Col " & CStr(m_lastErrorCol) & ")"
        wantRClr = RGB(220, 38, 38)
    ElseIf LenB(m_lastActionError) > 0 Then
        Dim aErrShow As String: aErrShow = m_lastActionError
        If Len(aErrShow) > 64 Then aErrShow = Left$(aErrShow, 61) & "..."
        rightTxt = "Blocked: " & aErrShow
        wantRClr = RGB(220, 38, 38)
    ElseIf LenB(m_schemaError) > 0 Then
        Dim sErrShow As String: sErrShow = m_schemaError
        If Len(sErrShow) > 64 Then sErrShow = Left$(sErrShow, 61) & "..."
        rightTxt = "Schema: " & sErrShow
        wantRClr = RGB(220, 38, 38)
    ElseIf m_viewMode = jeViewRaw And m_rawDirty And rawLen > RAW_LIVE_VALIDATE_MAX_CHARS Then
        rightTxt = "Modified (unvalidated)"
        wantRClr = RGB(180, 83, 9)
    Else
        Dim actNd As Long: actNd = GetActiveNodeIndex()
        If actNd >= 0 And m_viewMode <> jeViewRaw Then
            rightTxt = UCase$(TypeBadgeText(m_nodes(actNd).NodeType)) & "  |  Valid JSON"
        Else
            rightTxt = "Valid JSON"
        End If
        If m_hasSchema Then rightTxt = rightTxt & "  |  Schema"
        If m_readOnly Then rightTxt = rightTxt & " (Read-Only)"
        wantRClr = m_footerForeColor
    End If
    '
    If m_lastFooterLeft <> leftTxt Then
        m_footerLeftLbl.Caption = leftTxt
        m_lastFooterLeft = leftTxt
    End If
    If m_lastFooterRight <> rightTxt Then
        m_footerRightLbl.Caption = rightTxt
        m_lastFooterRight = rightTxt
    End If
    If m_lastFooterRightClr <> wantRClr Then
        m_footerRightLbl.ForeColor = wantRClr
        m_lastFooterRightClr = wantRClr
    End If
End Sub

Private Sub RefreshViewport(ByVal forceRepaint As Boolean)
    If Not m_isInitialized Or m_bodyFrame Is Nothing Then Exit Sub
    If m_viewMode = jeViewRaw Then Exit Sub
    Dim curTop As Single: curTop = m_bodyFrame.ScrollTop
    Dim curLeft As Single: curLeft = m_bodyFrame.ScrollLeft
    If forceRepaint Then
        m_renderedFirstRow = -1
        m_renderedLastRow = -1
    End If
    RenderAtScrollTarget curLeft, curTop, forceRepaint
End Sub

Private Sub RenderAtScrollTarget(ByVal targetLeft As Single _
                               , ByVal targetTop As Single _
                               , ByVal forceRepaint As Boolean)
    Dim rowCnt As Long: rowCnt = GetViewRowCount()
    Dim s As Long
    If rowCnt <= 0 Then
        For s = 0 To m_poolCount - 1
            HidePoolSlot s
        Next s
        ApplyRectCached m_hoverBand, m_hoverBandCache, False, 0!, 0!, 0!, 0!, m_hoverColor, fmBorderStyleNone, 0
        ApplyRectCached m_activeRowBand, m_activeRowCache, False, 0!, 0!, 0!, 0!, m_hoverColor, fmBorderStyleNone, 0
        ApplyRectCached m_activeCellBox, m_activeCellCache, False, 0!, 0!, 0!, 0!, m_backColor, fmBorderStyleSingle, m_selectionColor
        If Not m_emptyLabel.Visible Then m_emptyLabel.Visible = True
        Dim empMsg As String
        If m_rootIdx < 0 Then
            empMsg = "No JSON data loaded."
        ElseIf m_viewMode = jeViewTable And m_tblColFilterCount > 0 Then
            empMsg = "No rows match active filter(s). Press Esc or right-click to clear."
        ElseIf LenB(Trim$(m_searchFilter)) > 0 Then
            empMsg = "No matching JSON nodes for """ & m_searchFilter & """"
        Else
            empMsg = "Empty container (right-click or press Ins to add)."
        End If
        If m_emptyLabel.Caption <> empMsg Then m_emptyLabel.Caption = empMsg
        m_emptyLabel.Move SnapX(targetLeft + 12!), SnapY(targetTop + MaxSng(16!, (m_bodyInH - 20!) / 2!)), MaxSng(60!, m_bodyInW - 24!), m_cellLabelHeightPt
        Exit Sub
    End If
    If m_emptyLabel.Visible Then m_emptyLabel.Visible = False
    '
    Dim firstRow As Long
    If m_scaledScrollMode And m_maxScrollTop > 0! Then
        firstRow = ClampLng(CLng(Int((CDbl(targetTop) / CDbl(m_maxScrollTop)) * CDbl(m_maxTopRow) + 0.0001)), 0, m_maxTopRow)
    Else
        firstRow = ClampLng(CLng(Int(CDbl(targetTop) / CDbl(m_rowHeight))), 0, MaxLng(0, rowCnt - 1))
    End If
    Dim visCap As Long: visCap = CLng(Int(m_bodyInH / m_rowHeight)) + 2
    Dim lastRow As Long: lastRow = MinLng(rowCnt - 1, firstRow + visCap)
    '
    ' Tier-1 micro-scroll early exit (0 COM calls when visible row range unchanged)
    If (Not forceRepaint) And (Not m_scaledScrollMode) And firstRow = m_renderedFirstRow And lastRow = m_renderedLastRow Then
        Exit Sub
    End If
    '
    Dim colCnt As Long: colCnt = GetActiveColCount()
    Dim needSlots As Long: needSlots = ComputeTargetPoolSlots()
    Dim needGrowPool As Boolean: needGrowPool = (needSlots > m_poolCount)
    If Not needGrowPool And m_poolCount > 0 Then
        If colCnt > m_pool(0).CellCap Then needGrowPool = True
    End If
    If needGrowPool Then
        EnsurePoolCapacity needSlots, colCnt
    End If
    If m_poolCount <= 0 Then Exit Sub
    '
    m_renderStamp = m_renderStamp + 1
    Dim vRow As Long, slotIdx As Long, rTop As Single
    For vRow = firstRow To lastRow
        slotIdx = vRow Mod m_poolCount
        m_usedSlotStamp(slotIdx) = m_renderStamp
        rTop = GetRowTopPt(vRow, firstRow, targetTop)
        If m_viewMode = jeViewTree Then
            RenderTreeSlot slotIdx, vRow, rTop, forceRepaint
        Else
            RenderTableSlot slotIdx, vRow, rTop, forceRepaint
        End If
    Next vRow
    '
    For s = 0 To m_poolCount - 1
        If m_usedSlotStamp(s) <> m_renderStamp Then HidePoolSlot s
    Next s
    '
    m_renderedFirstRow = firstRow
    m_renderedLastRow = lastRow
    UpdateBodyOverlays firstRow, lastRow, targetTop
    If m_bodyZOrderDirty Then RebuildBodyZOrderStack
End Sub

Private Function GetRowTopPt(ByVal vRow As Long, ByVal firstRow As Long, ByVal targetTop As Single) As Single
    If m_scaledScrollMode Then
        GetRowTopPt = SnapY(targetTop + CSng(vRow - firstRow) * m_rowHeight)
    Else
        GetRowTopPt = SnapY(CSng(vRow) * m_rowHeight)
    End If
End Function

Private Sub RenderTreeSlot(ByVal s As Long _
                         , ByVal vRow As Long _
                         , ByVal rowTop As Single _
                         , ByVal forceRepaint As Boolean)
    If (Not forceRepaint) And m_pool(s).BoundViewRow = vRow And Abs(m_pool(s).TopPt - rowTop) < 0.01! Then
        Exit Sub
    End If
    Dim nd As Long: nd = m_treeRows(vRow).nodeIdx
    Dim depth As Long: depth = m_treeRows(vRow).depth
    Dim isMatch As Boolean: isMatch = m_treeRows(vRow).isMatch
    Dim nt As jeNodeType: nt = m_nodes(nd).NodeType
    Dim bandW As Single: bandW = MaxSng(m_bodyInW, m_canvasW)
    '
    ' Row background (search match highlight OR alternating odd row tint)
    Dim showBg As Boolean
    Dim bgClr As Long
    If isMatch Then
        showBg = True
        bgClr = m_clrMatchBg
    ElseIf (vRow And 1) = 1 Then
        showBg = True
        bgClr = m_altRowColor
    End If
    ApplyRectCached m_pool(s).RowBand, m_pool(s).RowBandCache, showBg, 0!, rowTop, bandW, m_rowHeight, bgClr, fmBorderStyleNone, 0
    '
    ' Horizontal row divider line
    ApplyRectCached m_pool(s).HorzLine, m_pool(s).HLineCache, True, 0!, SnapY(rowTop + m_rowHeight - m_linePtY), bandW, m_linePtY, m_gridLineColor, fmBorderStyleNone, 0
    '
    Dim txtTop As Single: txtTop = SnapY(rowTop + (m_rowHeight - m_measuredTextHeight) / 2!)
    Dim maxCol0X As Single: maxCol0X = MaxSng(8!, m_treeColW(0) - 3!)
    Dim rawIndentX As Single: rawIndentX = SnapX(4! + CSng(MinLng(depth, 10)) * INDENT_STEP_PT)
    Dim indentX As Single: indentX = SnapX(MinSng(rawIndentX, MaxSng(2!, maxCol0X - CHEVRON_W_PT)))
    '
    ' Disclosure chevron (only for Object / Array; clamped inside Col 0!)
    Dim hasChv As Boolean: hasChv = (nt = jeObject Or nt = jeArray) And (indentX + CHEVRON_W_PT <= m_treeColW(0) - 1!)
    If hasChv Then
        Dim chvGlyph As String
        If m_treeRows(vRow).IsVisExpanded Then chvGlyph = ChevronDownGlyph() Else chvGlyph = ChevronRightGlyph()
        ApplyCellCached m_pool(s).ChevronLbl, m_pool(s).ChevronFont, m_pool(s).ChevronCache _
            , True, indentX, SnapY(rowTop + (m_rowHeight - 10.5!) / 2!), CHEVRON_W_PT, m_cellLabelHeightPt _
            , chvGlyph, m_footerForeColor, False, False, fmTextAlignCenter, 8!
    Else
        ApplyCellCached m_pool(s).ChevronLbl, m_pool(s).ChevronFont, m_pool(s).ChevronCache _
            , False, 0!, 0!, 0!, m_cellLabelHeightPt, vbNullString, m_footerForeColor, False, False, fmTextAlignCenter, 8!
    End If
    '
    ' Col 0: Key / Index Label (clamped strictly inside Col 0 so deep nesting never bleeds into Col 1)
    Dim keyL As Single: keyL = SnapX(indentX + CHEVRON_W_PT + 1.5!)
    Dim keyW As Single: keyW = m_treeColW(0) - keyL - 3!
    Dim keyCap As String: keyCap = GetTreeNodeKeyLabel(nd)
    Dim keyClr As Long: keyClr = m_clrKey
    Dim keyBold As Boolean: keyBold = (nt = jeObject Or nt = jeArray Or nd = m_rootIdx)
    If m_nodes(nd).parentIdx >= 0 Then
        If m_nodes(m_nodes(nd).parentIdx).NodeType = jeArray Then keyClr = m_clrIndex
    End If
    If keyW >= 6! Then
        ApplyCellCached m_pool(s).Cells(0), m_pool(s).CellFonts(0), m_pool(s).CellCache(0) _
            , True, keyL, txtTop, keyW, m_cellLabelHeightPt, keyCap, keyClr, keyBold, False, fmTextAlignLeft
    Else
        ApplyCellCached m_pool(s).Cells(0), m_pool(s).CellFonts(0), m_pool(s).CellCache(0) _
            , False, 0!, 0!, 0!, m_cellLabelHeightPt, vbNullString, keyClr, keyBold, False, fmTextAlignLeft
    End If
    '
    ' Col 1: Color-Coded Type Badge Pill (8pt bold, vertically centered)
    Dim bdgL As Single: bdgL = SnapX(m_treeColLeft(1) + 5!)
    Dim bdgW As Single: bdgW = MaxSng(24!, SnapX(m_treeColW(1) - 10!))
    Dim bdgH As Single: bdgH = SnapY(MinSng(14.25!, m_rowHeight - 4!))
    Dim bdgTop As Single: bdgTop = SnapY(rowTop + (m_rowHeight - bdgH) / 2!)
    Dim bdgTxtTop As Single: bdgTxtTop = SnapY(bdgTop + (bdgH - 10.5!) / 2!)
    Dim bdgFg As Long: bdgFg = TypeBadgeForeColor(nt)
    Dim bdgBg As Long: bdgBg = TypeBadgeBackColor(nt)
    ApplyRectCached m_pool(s).BadgeBg, m_pool(s).BadgeBgCache, True, bdgL, bdgTop, bdgW, bdgH, bdgBg, fmBorderStyleSingle, BlendColor(bdgBg, bdgFg, 0.35!)
    ApplyCellCached m_pool(s).Cells(1), m_pool(s).CellFonts(1), m_pool(s).CellCache(1) _
        , True, bdgL, bdgTxtTop, bdgW, m_cellLabelHeightPt, TypeBadgeText(nt), bdgFg, True, False, fmTextAlignCenter, 8!
    '
    ' Col 2: Syntax-Colored Value / Collapsed Preview
    Dim valL As Single: valL = SnapX(m_treeColLeft(2) + 5!)
    Dim valW As Single: valW = MaxSng(20!, m_treeColW(2) - 9!)
    Dim valCap As String: valCap = FormatNodeValueDisplay(nd, False)
    Dim valClr As Long: valClr = TypeBadgeForeColor(nt)
    Dim valBold As Boolean: valBold = (nt = jeBoolean)
    Dim valItalic As Boolean: valItalic = (nt = jeNull)
    ApplyCellCached m_pool(s).Cells(2), m_pool(s).CellFonts(2), m_pool(s).CellCache(2) _
        , True, valL, txtTop, valW, m_cellLabelHeightPt, valCap, valClr, valBold, valItalic, fmTextAlignLeft
    '
    ' Hide any surplus columns left over from Table mode
    Dim c As Long
    For c = 3 To m_pool(s).CellCap - 1
        ApplyCellCached m_pool(s).Cells(c), m_pool(s).CellFonts(c), m_pool(s).CellCache(c) _
            , False, 0!, 0!, 0!, m_cellLabelHeightPt, vbNullString, m_foreColor, False, False, fmTextAlignLeft
    Next c
    '
    m_pool(s).BoundViewRow = vRow
    m_pool(s).TopPt = rowTop
    m_pool(s).HasVisibleControls = True
End Sub

Private Sub RenderTableSlot(ByVal s As Long _
                          , ByVal vRow As Long _
                          , ByVal rowTop As Single _
                          , ByVal forceRepaint As Boolean)
    If (Not forceRepaint) And m_pool(s).BoundViewRow = vRow And Abs(m_pool(s).TopPt - rowTop) < 0.01! Then
        Exit Sub
    End If
    Dim rowNd As Long: rowNd = m_tblRowNodes(vRow)
    Dim bandW As Single: bandW = GetActiveBandWidth()
    '
    ' Zebra row background & horizontal line
    Dim showBg As Boolean: showBg = ((vRow And 1) = 1)
    ApplyRectCached m_pool(s).RowBand, m_pool(s).RowBandCache, showBg, 0!, rowTop, bandW, m_rowHeight, m_altRowColor, fmBorderStyleNone, 0
    ApplyRectCached m_pool(s).HorzLine, m_pool(s).HLineCache, True, 0!, SnapY(rowTop + m_rowHeight - m_linePtY), bandW, m_linePtY, m_gridLineColor, fmBorderStyleNone, 0
    ' Hide Tree-specific chevron & badge pill (unless object prop table col 1)
    ApplyCellCached m_pool(s).ChevronLbl, m_pool(s).ChevronFont, m_pool(s).ChevronCache _
        , False, 0!, 0!, 0!, m_cellLabelHeightPt, vbNullString, m_footerForeColor, False, False, fmTextAlignCenter, 8!
    If m_tblIsObjectPropTable Then
        Dim pNt As jeNodeType: pNt = m_nodes(rowNd).NodeType
        Dim bL As Single: bL = SnapX(m_tblCols(1).LeftPt + 5!)
        Dim bW As Single: bW = MaxSng(24!, SnapX(m_tblCols(1).widthPt - 10!))
        Dim bH As Single: bH = SnapY(MinSng(14.25!, m_rowHeight - 4!))
        Dim bT As Single: bT = SnapY(rowTop + (m_rowHeight - bH) / 2!)
        ApplyRectCached m_pool(s).BadgeBg, m_pool(s).BadgeBgCache, True, bL, bT, bW, bH, TypeBadgeBackColor(pNt), fmBorderStyleSingle, BlendColor(TypeBadgeBackColor(pNt), TypeBadgeForeColor(pNt), 0.35!)
    Else
        ApplyRectCached m_pool(s).BadgeBg, m_pool(s).BadgeBgCache, False, 0!, 0!, 0!, 0!, m_backColor, fmBorderStyleNone, 0
    End If
    '
    ' Single-pass O(Cols) row child lookup for Record Tables (eliminates O(Cols^2) FindObjectChild scans!)
    Dim useRowMap As Boolean
    useRowMap = (Not m_tblIsObjectPropTable) And (Not m_tblIsPrimitiveArray) And (m_tblColCount > 1)
    If useRowMap Then
        ReDim m_tblRowCells(0 To m_tblColCount - 1)
        Dim ci As Long
        For ci = 0 To m_tblColCount - 1
            m_tblRowCells(ci) = -1
        Next ci
        If m_nodes(rowNd).NodeType = jeObject And Not m_tblColMap Is Nothing Then
            Dim chCell As Long: chCell = m_nodes(rowNd).FirstChildIdx
            Do While chCell >= 0
                Dim ck As String: ck = m_nodes(chCell).keyName
                If m_tblColMap.Exists(ck) Then
                    Dim mapIdx As Long: mapIdx = CLng(m_tblColMap(ck))
                    If mapIdx >= 1 And mapIdx < m_tblColCount Then
                        If m_tblRowCells(mapIdx) < 0 Then m_tblRowCells(mapIdx) = chCell
                    End If
                End If
                chCell = m_nodes(chCell).NextSibIdx
            Loop
        End If
    End If
    '
    Dim txtTop As Single: txtTop = SnapY(rowTop + (m_rowHeight - m_measuredTextHeight) / 2!)
    Dim c As Long
    For c = 0 To m_pool(s).CellCap - 1
        If c < m_tblColCount Then
            Dim colL As Single: colL = m_tblCols(c).LeftPt
            Dim colW As Single: colW = m_tblCols(c).widthPt
            Dim cap As String, fg As Long, isB As Boolean, isI As Boolean, aln As MSForms.fmTextAlign
            aln = fmTextAlignLeft
            isB = False
            isI = False
            fg = m_foreColor
            '
            If m_tblCols(c).IsIndexCol Then
                cap = "[" & CStr(m_nodes(rowNd).ArrayIndex) & "]"
                fg = m_clrIndex
                aln = fmTextAlignCenter
            ElseIf m_tblIsObjectPropTable Then
                If c = 0 Then
                    cap = m_nodes(rowNd).keyName
                    fg = m_clrKey
                    isB = True
                ElseIf c = 1 Then
                    cap = TypeBadgeText(m_nodes(rowNd).NodeType)
                    fg = TypeBadgeForeColor(m_nodes(rowNd).NodeType)
                    isB = True
                    aln = fmTextAlignCenter
                Else
                    cap = FormatNodeValueDisplay(rowNd, True)
                    fg = TypeBadgeForeColor(m_nodes(rowNd).NodeType)
                    isB = (m_nodes(rowNd).NodeType = jeBoolean Or m_nodes(rowNd).NodeType = jeObject Or m_nodes(rowNd).NodeType = jeArray)
                    isI = (m_nodes(rowNd).NodeType = jeNull)
                End If
            Else
                Dim cellNd As Long
                If useRowMap Then
                    cellNd = m_tblRowCells(c)
                Else
                    cellNd = GetTableCellNode(vRow, c)
                End If
                If cellNd < 0 Then
                    cap = "-"
                    fg = RGB(203, 213, 225)
                    isI = True
                Else
                    Dim cntType As jeNodeType: cntType = m_nodes(cellNd).NodeType
                    cap = FormatNodeValueDisplay(cellNd, True)
                    fg = TypeBadgeForeColor(cntType)
                    isB = (cntType = jeBoolean Or cntType = jeObject Or cntType = jeArray)
                    isI = (cntType = jeNull)
                    If cntType = jeNumber Then aln = fmTextAlignRight
                End If
            End If
            If m_tblIsObjectPropTable And c = 1 Then
                Dim pBdgH As Single: pBdgH = SnapY(MinSng(14.25!, m_rowHeight - 4!))
                Dim pBdgTop As Single: pBdgTop = SnapY(rowTop + (m_rowHeight - pBdgH) / 2!)
                ApplyCellCached m_pool(s).Cells(c), m_pool(s).CellFonts(c), m_pool(s).CellCache(c) _
                    , True, SnapX(colL + 5!), SnapY(pBdgTop + (pBdgH - 10.5!) / 2!), MaxSng(24!, colW - 10!), m_cellLabelHeightPt, cap, fg, True, False, fmTextAlignCenter, 8!
            Else
                ApplyCellCached m_pool(s).Cells(c), m_pool(s).CellFonts(c), m_pool(s).CellCache(c) _
                    , True, SnapX(colL + 4.5!), txtTop, MaxSng(8!, colW - 9!), m_cellLabelHeightPt, cap, fg, isB, isI, aln
            End If
        Else
            ApplyCellCached m_pool(s).Cells(c), m_pool(s).CellFonts(c), m_pool(s).CellCache(c) _
                , False, 0!, 0!, 0!, m_cellLabelHeightPt, vbNullString, m_foreColor, False, False, fmTextAlignLeft
        End If
    Next c
    '
    m_pool(s).BoundViewRow = vRow
    m_pool(s).TopPt = rowTop
    m_pool(s).HasVisibleControls = True
End Sub

Private Sub HidePoolSlot(ByVal s As Long)
    If Not m_pool(s).HasVisibleControls Then Exit Sub
    ApplyRectCached m_pool(s).RowBand, m_pool(s).RowBandCache, False, 0!, 0!, 0!, 0!, m_altRowColor, fmBorderStyleNone, 0
    ApplyRectCached m_pool(s).HorzLine, m_pool(s).HLineCache, False, 0!, 0!, 0!, 0!, m_gridLineColor, fmBorderStyleNone, 0
    ApplyRectCached m_pool(s).BadgeBg, m_pool(s).BadgeBgCache, False, 0!, 0!, 0!, 0!, m_backColor, fmBorderStyleNone, 0
    ApplyCellCached m_pool(s).ChevronLbl, m_pool(s).ChevronFont, m_pool(s).ChevronCache, False, 0!, 0!, 0!, m_cellLabelHeightPt, vbNullString, m_footerForeColor, False, False, fmTextAlignCenter, 8!
    Dim c As Long
    For c = 0 To m_pool(s).CellCap - 1
        ApplyCellCached m_pool(s).Cells(c), m_pool(s).CellFonts(c), m_pool(s).CellCache(c), False, 0!, 0!, 0!, m_cellLabelHeightPt, vbNullString, m_foreColor, False, False, fmTextAlignLeft
    Next c
    m_pool(s).BoundViewRow = -1
    m_pool(s).HasVisibleControls = False
End Sub

Private Sub UpdateBodyOverlays(ByVal firstRow As Long, ByVal lastRow As Long, ByVal targetTop As Single)
    Dim bandW As Single: bandW = GetActiveBandWidth()
    ' Hover row highlight
    If firstRow >= 0 And m_hoverViewRow >= firstRow And m_hoverViewRow <= lastRow And m_hoverViewRow <> m_activeViewRow Then
        Dim hTop As Single: hTop = GetRowTopPt(m_hoverViewRow, firstRow, targetTop)
        ApplyRectCached m_hoverBand, m_hoverBandCache, True, 0!, hTop, bandW, m_rowHeight, m_hoverColor, fmBorderStyleNone, 0
    Else
        ApplyRectCached m_hoverBand, m_hoverBandCache, False, 0!, 0!, 0!, 0!, m_hoverColor, fmBorderStyleNone, 0
    End If
    ' Active row highlight + active cell outline
    If firstRow >= 0 And m_activeViewRow >= firstRow And m_activeViewRow <= lastRow Then
        Dim aTop As Single: aTop = GetRowTopPt(m_activeViewRow, firstRow, targetTop)
        Dim actBg As Long: actBg = BlendColor(m_backColor, m_selectionColor, 0.12!)
        ApplyRectCached m_activeRowBand, m_activeRowCache, True, 0!, aTop, bandW, m_rowHeight, actBg, fmBorderStyleNone, 0
        '
        Dim cL As Single: cL = GetColLeftPt(m_activeCol)
        Dim cw As Single: cw = GetColWidthPt(m_activeCol)
        If cw > 4! Then
            ApplyRectCached m_activeCellBox, m_activeCellCache, True, cL, aTop, cw, m_rowHeight, m_backColor, fmBorderStyleSingle, m_selectionColor
        Else
            ApplyRectCached m_activeCellBox, m_activeCellCache, False, 0!, 0!, 0!, 0!, m_backColor, fmBorderStyleSingle, m_selectionColor
        End If
    Else
        ApplyRectCached m_activeRowBand, m_activeRowCache, False, 0!, 0!, 0!, 0!, m_hoverColor, fmBorderStyleNone, 0
        ApplyRectCached m_activeCellBox, m_activeCellCache, False, 0!, 0!, 0!, 0!, m_backColor, fmBorderStyleSingle, m_selectionColor
    End If
End Sub

Private Sub ApplyRectCached(ByVal lbl As MSForms.Label _
                          , ByRef rc As PoolRectCache _
                          , ByVal vis As Boolean _
                          , ByVal lPt As Single _
                          , ByVal tPt As Single _
                          , ByVal wPt As Single _
                          , ByVal hPt As Single _
                          , ByVal bgClr As Long _
                          , ByVal bdStyle As MSForms.fmBorderStyle _
                          , ByVal bdClr As Long)
    If Not vis Then
        If rc.Visible Or rc.widthPt = -1! Then
            If lbl.Visible Then lbl.Visible = False
            rc.Visible = False
            If rc.widthPt < 0! Then rc.widthPt = -2!
        End If
        Exit Sub
    End If
    Dim cold As Boolean: cold = (rc.widthPt < 0!)
    If cold Or Abs(rc.LeftPt - lPt) > 0.01! Or Abs(rc.TopPt - tPt) > 0.01! Or Abs(rc.widthPt - wPt) > 0.01! Or Abs(rc.HeightPt - hPt) > 0.01! Then
        lbl.Move lPt, tPt, MaxSng(0.5!, wPt), MaxSng(0.5!, hPt)
        rc.LeftPt = lPt
        rc.TopPt = tPt
        rc.widthPt = wPt
        rc.HeightPt = hPt
    End If
    If cold Or rc.BackColor <> bgClr Then
        If lbl.BackStyle = fmBackStyleOpaque Then lbl.BackColor = bgClr
        rc.BackColor = bgClr
    End If
    If cold Or rc.BorderStyle <> bdStyle Then
        lbl.BorderStyle = bdStyle
        rc.BorderStyle = bdStyle
    End If
    If bdStyle = fmBorderStyleSingle Then
        If cold Or rc.BorderColor <> bdClr Then
            lbl.BorderColor = bdClr
            rc.BorderColor = bdClr
        End If
    End If
    If cold Or Not rc.Visible Then
        lbl.Visible = True
        rc.Visible = True
    End If
End Sub

Private Sub ApplyCellCached(ByVal lbl As MSForms.Label _
                          , ByVal fnt As MSForms.NewFont _
                          , ByRef cc As PoolCellCache _
                          , ByVal vis As Boolean _
                          , ByVal lPt As Single _
                          , ByVal tPt As Single _
                          , ByVal wPt As Single _
                          , ByVal hPt As Single _
                          , ByRef cap As String _
                          , ByVal fgClr As Long _
                          , ByVal isBold As Boolean _
                          , ByVal isItalic As Boolean _
                          , ByVal aln As MSForms.fmTextAlign _
                          , Optional ByVal fontSzPt As Single = -1!)
    If Not vis Then
        If cc.Visible Or cc.widthPt = -1! Then
            If lbl.Visible Then lbl.Visible = False
            cc.Visible = False
            If cc.widthPt < 0! Then cc.widthPt = -2!
        End If
        Exit Sub
    End If
    Dim cold As Boolean: cold = (cc.widthPt < 0!)
    If cold Or Abs(cc.LeftPt - lPt) > 0.01! Or Abs(cc.TopPt - tPt) > 0.01! Or Abs(cc.widthPt - wPt) > 0.01! Or Abs(cc.HeightPt - hPt) > 0.01! Then
        lbl.Move lPt, tPt, MaxSng(4!, wPt), hPt
        cc.LeftPt = lPt
        cc.TopPt = tPt
        cc.widthPt = wPt
        cc.HeightPt = hPt
    End If
    If cold Or cc.Caption <> cap Then
        lbl.Caption = cap
        cc.Caption = cap
    End If
    If cold Or cc.ForeColor <> fgClr Then
        lbl.ForeColor = fgClr
        cc.ForeColor = fgClr
    End If
    If cold Or cc.Align <> aln Then
        lbl.TextAlign = aln
        cc.Align = aln
    End If
    Dim wantSz As Single
    If fontSzPt > 0! Then wantSz = fontSzPt Else wantSz = m_fontSize
    If cold Or Abs(cc.FontSize - wantSz) > 0.05! Then
        If Abs(fnt.Size - wantSz) > 0.05! Then fnt.Size = wantSz
        cc.FontSize = wantSz
    End If
    If cold Or cc.Bold <> isBold Then
        SetFontBoldSafe fnt, isBold
        cc.Bold = isBold
    End If
    If cold Or cc.Italic <> isItalic Then
        SetFontItalicSafe fnt, isItalic
        cc.Italic = isItalic
    End If
    If cold Or Not cc.Visible Then
        lbl.Visible = True
        cc.Visible = True
    End If
End Sub

Private Function GetTreeNodeKeyLabel(ByVal nd As Long) As String
    If nd = m_rootIdx Then
        If m_nodes(nd).NodeType = jeObject Then
            GetTreeNodeKeyLabel = "$ (root object)"
        ElseIf m_nodes(nd).NodeType = jeArray Then
            GetTreeNodeKeyLabel = "$ (root array)"
        Else
            GetTreeNodeKeyLabel = "$ (root)"
        End If
        Exit Function
    End If
    Dim pIdx As Long: pIdx = m_nodes(nd).parentIdx
    If pIdx >= 0 Then
        If m_nodes(pIdx).NodeType = jeArray Then
            GetTreeNodeKeyLabel = "[" & CStr(m_nodes(nd).ArrayIndex) & "]"
            Exit Function
        End If
    End If
    GetTreeNodeKeyLabel = m_nodes(nd).keyName
End Function

Private Function GetTableCellNode(ByVal vRow As Long, ByVal colIdx As Long) As Long
    GetTableCellNode = -1
    If vRow < 0 Or vRow >= m_tblRowCount Then Exit Function
    Dim rowNd As Long: rowNd = m_tblRowNodes(vRow)
    If m_tblIsObjectPropTable Or m_tblIsPrimitiveArray Then
        GetTableCellNode = rowNd
    ElseIf colIdx > 0 And colIdx < m_tblColCount Then
        GetTableCellNode = FindObjectChild(rowNd, m_tblCols(colIdx).keyName)
    End If
End Function

Private Function HitTestViewRow(ByVal yCanvas As Single) As Long
    HitTestViewRow = -1
    Dim rowCnt As Long: rowCnt = GetViewRowCount()
    If rowCnt <= 0 Or yCanvas < 0! Then Exit Function
    Dim r As Long
    If m_scaledScrollMode Then
        Dim relRow As Long: relRow = CLng(Int((yCanvas - m_bodyFrame.ScrollTop) / m_rowHeight))
        r = m_renderedFirstRow + relRow
    Else
        r = CLng(Int(yCanvas / m_rowHeight))
    End If
    If r >= 0 And r < rowCnt Then HitTestViewRow = r
End Function

Private Function HitTestCol(ByVal xCanvas As Single) As Long
    HitTestCol = -1
    Dim colCnt As Long: colCnt = GetActiveColCount()
    Dim c As Long
    For c = 0 To colCnt - 1
        Dim lPt As Single: lPt = GetColLeftPt(c)
        Dim wPt As Single: wPt = GetColWidthPt(c)
        If xCanvas >= lPt And xCanvas < lPt + wPt Then
            HitTestCol = c
            Exit Function
        End If
    Next c
End Function

Private Function HitTestHeaderDivider(ByVal xCanvas As Single) As Long
    HitTestHeaderDivider = -1
    Dim colCnt As Long: colCnt = GetActiveColCount()
    Dim lastDiv As Long
    If m_viewMode = jeViewTable Then
        lastDiv = colCnt - 1
    Else
        lastDiv = colCnt - 2
    End If
    Dim c As Long
    For c = 0 To lastDiv
        Dim rightX As Single: rightX = GetColLeftPt(c) + GetColWidthPt(c)
        If Abs(xCanvas - rightX) <= RESIZE_GRIP_PT Then
            HitTestHeaderDivider = c
            Exit Function
        End If
    Next c
End Function

Private Sub EnsureRowVisible(ByVal vRow As Long)
    If Not m_isInitialized Or m_bodyFrame Is Nothing Or m_viewMode = jeViewRaw Then Exit Sub
    Dim rowCnt As Long: rowCnt = GetViewRowCount()
    If vRow < 0 Or vRow >= rowCnt Then Exit Sub
    Dim visRows As Long: visRows = MaxLng(1, CLng(Int(m_bodyInH / m_rowHeight)))
    Dim curTop As Single: curTop = m_bodyFrame.ScrollTop
    Dim targetTop As Single: targetTop = curTop
    '
    Dim needScroll As Boolean
    If m_scaledScrollMode Then
        Dim rawScaledTop As Double
        If vRow < m_renderedFirstRow Then
            rawScaledTop = (CDbl(vRow) / CDbl(MaxLng(1, m_maxTopRow))) * CDbl(m_maxScrollTop)
            If m_pxToPtY > 0! Then
                targetTop = CSng(CLng(Int(rawScaledTop / CDbl(m_pxToPtY))) * CDbl(m_pxToPtY))
            Else
                targetTop = CSng(rawScaledTop)
            End If
            needScroll = True
        ElseIf vRow >= m_renderedFirstRow + visRows Then
            Dim newFirst As Long: newFirst = MinLng(m_maxTopRow, vRow - visRows + 1)
            rawScaledTop = (CDbl(newFirst) / CDbl(MaxLng(1, m_maxTopRow))) * CDbl(m_maxScrollTop)
            If m_pxToPtY > 0! Then
                targetTop = CSng(CLng(Int(rawScaledTop / CDbl(m_pxToPtY) + 0.9999)) * CDbl(m_pxToPtY))
                Dim maxRowTop As Single
                maxRowTop = CSng(CLng(Int(((CDbl(vRow) / CDbl(MaxLng(1, m_maxTopRow))) * CDbl(m_maxScrollTop)) / CDbl(m_pxToPtY))) * CDbl(m_pxToPtY))
                If targetTop > maxRowTop Then targetTop = maxRowTop
            Else
                targetTop = CSng(rawScaledTop)
            End If
            needScroll = True
        End If
    Else
        Dim rowTop As Single: rowTop = CSng(vRow) * m_rowHeight
        If rowTop < curTop Then
            targetTop = rowTop
        ElseIf rowTop + m_rowHeight > curTop + m_bodyInH Then
            targetTop = MaxSng(0!, rowTop + m_rowHeight - m_bodyInH)
        End If
    End If
    targetTop = ClampSng(targetTop, 0!, m_maxScrollTop)
    If needScroll Or Abs(targetTop - curTop) > 0.0001! Then
        m_inScrollSync = True
        m_bodyFrame.ScrollTop = targetTop
        Dim actualTop As Single: actualTop = m_bodyFrame.ScrollTop
        m_inScrollSync = False
        RenderAtScrollTarget m_bodyFrame.ScrollLeft, actualTop, False
    End If
End Sub

'===============================================================================
' Raw JSON View Sync, Formatting & Validation
'===============================================================================
Private Sub SyncRawTextBoxFromAst(Optional ByVal forceCompact As Boolean = False)
    If Not m_rawBuilt Then Exit Sub
    m_suppressRawChange = True
    If m_rootIdx >= 0 Then
        Dim rawOut As String
        If forceCompact Then
            rawOut = CompactJson()
        Else
            rawOut = SerializeNode(m_rootIdx, (m_indentSpaces > 0), MaxLng(0, m_indentSpaces))
        End If
        ' Escape Unicode line/paragraph separators so MSForms TextBox does not convert them to raw newlines
        If InStr(1, rawOut, ChrW$(&H2028), vbBinaryCompare) > 0 Then rawOut = Replace$(rawOut, ChrW$(&H2028), "\u2028")
        If InStr(1, rawOut, ChrW$(&H2029), vbBinaryCompare) > 0 Then rawOut = Replace$(rawOut, ChrW$(&H2029), "\u2029")
        m_rawTextBox.Value = rawOut
        m_rawCharLen = Len(rawOut)
    Else
        m_rawTextBox.Value = vbNullString
        m_rawCharLen = 0
    End If
    m_suppressRawChange = False
    m_rawDirty = False
    ClearParseErrorState
    SyncSchemaErrorFromAst
    UpdateRawErrorBanner
    PaintRawActionButtons
    RefreshFooter
End Sub

Private Sub FormatRawView(ByVal wantPretty As Boolean)
    If m_viewMode <> jeViewRaw Or Not m_rawBuilt Then Exit Sub
    If m_rawDirty Then
        If m_readOnly Or Not m_allowRawEdit Then Exit Sub
        If Not ApplyRawTextChanges(True) Then Exit Sub
    End If
    If wantPretty Then m_indentSpaces = MaxLng(2, m_indentSpaces)
    SyncRawTextBoxFromAst (Not wantPretty)
End Sub

Private Function SchemaHasAnyReadOnly() As Boolean
    Dim i As Long
    For i = 0 To m_schemaCount - 1
        If m_schemaNodes(i).IsReadOnly Then
            SchemaHasAnyReadOnly = True
            Exit Function
        End If
    Next i
End Function

Private Function FindReadOnlyFieldInSubtree(ByVal oldNodeIdx As Long _
                                               , ByVal sIdx As Long _
                                               , ByVal curPath As String _
                                               , ByRef errPath As String _
                                               , ByRef errMsg As String) As Boolean
    If oldNodeIdx < 0 Or sIdx < 0 Or sIdx >= m_schemaCount Then Exit Function
    If m_schemaNodes(sIdx).IsReadOnly Then
        errPath = curPath
        errMsg = "Cannot delete or replace read-only field"
        FindReadOnlyFieldInSubtree = True
        Exit Function
    End If
    Dim nt As jeNodeType: nt = m_nodes(oldNodeIdx).NodeType
    If nt = jeObject Then
        Dim chO As Long: chO = m_nodes(oldNodeIdx).FirstChildIdx
        Do While chO >= 0
            Dim kO As String: kO = m_nodes(chO).keyName
            Dim chS As Long: chS = FindSchemaProp(sIdx, kO)
            If chS < 0 And m_schemaNodes(sIdx).AdditionalPropsMode = sapSchema Then chS = m_schemaNodes(sIdx).AdditionalPropsIdx
            If chS >= 0 Then
                If FindReadOnlyFieldInSubtree(chO, chS, FormatChildPathSegment(curPath, kO), errPath, errMsg) Then
                    FindReadOnlyFieldInSubtree = True
                    Exit Function
                End If
            End If
            chO = m_nodes(chO).NextSibIdx
        Loop
    ElseIf nt = jeArray And m_schemaNodes(sIdx).ItemsSchemaIdx >= 0 Then
        Dim chA As Long: chA = m_nodes(oldNodeIdx).FirstChildIdx
        Do While chA >= 0
            If FindReadOnlyFieldInSubtree(chA, m_schemaNodes(sIdx).ItemsSchemaIdx, curPath & "[" & CStr(m_nodes(chA).ArrayIndex) & "]", errPath, errMsg) Then
                FindReadOnlyFieldInSubtree = True
                Exit Function
            End If
            chA = m_nodes(chA).NextSibIdx
        Loop
    End If
End Function

Private Function CheckRawVariantReadOnlyPreserved(ByVal oldNodeIdx As Long _
                                                , ByVal newVal As Variant _
                                                , ByVal sIdx As Long _
                                                , ByVal curPath As String _
                                                , ByRef errPath As String _
                                                , ByRef errMsg As String) As Boolean
    If sIdx < 0 Or sIdx >= m_schemaCount Then
        CheckRawVariantReadOnlyPreserved = True
        Exit Function
    End If
    If m_schemaNodes(sIdx).IsReadOnly Then
        If oldNodeIdx < 0 Then
            errPath = curPath
            errMsg = "Cannot add read-only field in Raw view"
            Exit Function
        End If
        Dim oldCan As String: oldCan = SerializeNodeCanonical(oldNodeIdx)
        Dim newCan As String: newCan = LibJSON.Serialize(newVal, IndentSpaces:=0, EscapeNonASCII:=False, sortKeys:=True)
        If StrComp(oldCan, newCan, vbBinaryCompare) <> 0 Then
            errPath = curPath
            errMsg = "Property is read-only and cannot be modified"
            Exit Function
        End If
        CheckRawVariantReadOnlyPreserved = True
        Exit Function
    End If
    '
    If IsDictionaryObject(newVal) Then
        Dim dobj As Object: Set dobj = newVal
        Dim hasOldObj As Boolean
        If oldNodeIdx >= 0 Then
            If m_nodes(oldNodeIdx).NodeType = jeObject Then
                hasOldObj = True
            ElseIf FindReadOnlyFieldInSubtree(oldNodeIdx, sIdx, curPath, errPath, errMsg) Then
                Exit Function
            End If
        End If
        Dim matchedOld As Long
        If hasOldObj Then
            Dim oldCh As Long: oldCh = m_nodes(oldNodeIdx).FirstChildIdx
            Do While oldCh >= 0
                Dim oKey As String: oKey = m_nodes(oldCh).keyName
                Dim inNew As Boolean: inNew = dobj.Exists(oKey)
                If inNew Then matchedOld = matchedOld + 1
                Dim oS As Long: oS = FindSchemaProp(sIdx, oKey)
                If oS < 0 And m_schemaNodes(sIdx).AdditionalPropsMode = sapSchema Then oS = m_schemaNodes(sIdx).AdditionalPropsIdx
                If oS >= 0 Then
                    Dim oPath As String: oPath = FormatChildPathSegment(curPath, oKey)
                    If inNew Then
                        If Not CheckRawVariantReadOnlyPreserved(oldCh, dobj(oKey), oS, oPath, errPath, errMsg) Then Exit Function
                    ElseIf FindReadOnlyFieldInSubtree(oldCh, oS, oPath, errPath, errMsg) Then
                        Exit Function
                    End If
                End If
                oldCh = m_nodes(oldCh).NextSibIdx
            Loop
        End If
        If dobj.Count > 0 And ((Not hasOldObj) Or matchedOld < dobj.Count) Then
            Dim dKeys As Variant: dKeys = dobj.keys
            Dim dItems As Variant: dItems = dobj.Items
            Dim k As Long
            For k = LBound(dKeys) To UBound(dKeys)
                Dim nKey As String: nKey = SafeDictKeyToString(dKeys(k))
                Dim nS As Long: nS = FindSchemaProp(sIdx, nKey)
                If nS < 0 And m_schemaNodes(sIdx).AdditionalPropsMode = sapSchema Then nS = m_schemaNodes(sIdx).AdditionalPropsIdx
                If nS >= 0 Then
                    Dim existedOld As Boolean
                    If hasOldObj Then existedOld = (FindObjectChild(oldNodeIdx, nKey) >= 0)
                    If Not existedOld Then
                        If Not CheckRawVariantReadOnlyPreserved(-1, dItems(k), nS, FormatChildPathSegment(curPath, nKey), errPath, errMsg) Then Exit Function
                    End If
                End If
            Next k
        End If
    ElseIf IsObject(newVal) Then
        Dim isNewCol As Boolean
        If Not newVal Is Nothing Then isNewCol = (TypeOf newVal Is VBA.Collection)
        If isNewCol And m_schemaNodes(sIdx).ItemsSchemaIdx >= 0 Then
            Dim colV As VBA.Collection: Set colV = newVal
            Dim itS As Long: itS = m_schemaNodes(sIdx).ItemsSchemaIdx
            Dim oldArrCh As Long: oldArrCh = -1
            If oldNodeIdx >= 0 Then
                If m_nodes(oldNodeIdx).NodeType = jeArray Then
                    oldArrCh = m_nodes(oldNodeIdx).FirstChildIdx
                ElseIf FindReadOnlyFieldInSubtree(oldNodeIdx, sIdx, curPath, errPath, errMsg) Then
                    Exit Function
                End If
            End If
            Dim ci As Long
            For ci = 1 To colV.Count
                If Not CheckRawVariantReadOnlyPreserved(oldArrCh, colV(ci), itS, curPath & "[" & CStr(ci - 1) & "]", errPath, errMsg) Then Exit Function
                If oldArrCh >= 0 Then oldArrCh = m_nodes(oldArrCh).NextSibIdx
            Next ci
            Do While oldArrCh >= 0
                If FindReadOnlyFieldInSubtree(oldArrCh, itS, curPath & "[" & CStr(m_nodes(oldArrCh).ArrayIndex) & "]", errPath, errMsg) Then
                    Exit Function
                End If
                oldArrCh = m_nodes(oldArrCh).NextSibIdx
            Loop
        ElseIf oldNodeIdx >= 0 Then
            If FindReadOnlyFieldInSubtree(oldNodeIdx, sIdx, curPath, errPath, errMsg) Then Exit Function
        End If
    ElseIf oldNodeIdx >= 0 Then
        If FindReadOnlyFieldInSubtree(oldNodeIdx, sIdx, curPath, errPath, errMsg) Then Exit Function
    End If
    CheckRawVariantReadOnlyPreserved = True
End Function

Private Function ValidateRawParsedValueSchema(ByVal parsedVal As Variant _
                                            , ByRef errPath As String _
                                            , ByRef errMsg As String) As Boolean
    If Not m_hasSchema Or m_schemaRootIdx < 0 Then
        ValidateRawParsedValueSchema = True
        Exit Function
    End If
    If Not ValidateVariantAgainstSchema(parsedVal, m_schemaRootIdx, "$", errPath, errMsg) Then Exit Function
    If SchemaHasAnyReadOnly() Then
        If Not CheckRawVariantReadOnlyPreserved(m_rootIdx, parsedVal, m_schemaRootIdx, "$", errPath, errMsg) Then Exit Function
    End If
    ValidateRawParsedValueSchema = True
End Function

Private Function ApplyRawTextChanges(ByVal showErrFocus As Boolean) As Boolean
    If m_readOnly Or (Not m_allowRawEdit) Or (Not m_rawBuilt) Then Exit Function
    If (Not m_rawDirty) And m_isValid And LenB(m_schemaError) = 0 Then
        PaintRawActionButtons
        ApplyRawTextChanges = True
        Exit Function
    End If
    Dim rawText As String: rawText = m_rawTextBox.Value
    m_rawCharLen = Len(rawText)
    ' Validate via LibJSON FIRST before pushing Undo snapshot so invalid edits preserve Redo stack!
    Dim isEmptyIn As Boolean: isEmptyIn = IsJsonBlank(rawText)
    If Not isEmptyIn Then
        Dim prChk As ParseResult
        prChk = LibJSON.Parse(rawText, maxNestingDepth:=MAX_PARSE_DEPTH)
        If Not prChk.IsValid Then
            ClearSchemaErrorState
            m_isValid = False
            m_lastError = prChk.Error
            m_lastErrorPos = prChk.Position
            ComputeLineColFromPos rawText, prChk.Position, m_lastErrorLine, m_lastErrorCol
            UpdateRawErrorBanner
            PaintRawActionButtons
            RefreshFooter
            RaiseEvent ParseError(m_lastError, m_lastErrorLine, m_lastErrorCol)
            If showErrFocus And m_lastErrorPos > 0 Then
                On Error Resume Next
                m_rawTextBox.SetFocus
                m_rawTextBox.SelStart = MaxLng(0, m_lastErrorPos - 1)
                m_rawTextBox.SelLength = 1
                On Error GoTo 0
            End If
            Exit Function
        End If
        Dim rawSchPath As String, rawSchErr As String
        If Not ValidateRawParsedValueSchema(prChk.Value, rawSchPath, rawSchErr) Then
            ClearParseErrorState
            ReportSchemaValidationError rawSchPath, rawSchErr
            PaintRawActionButtons
            Exit Function
        End If
        PushUndoSnapshot
        ResetArena
        m_rootIdx = ImportVariantIntoNode(prChk.Value, -1, vbNullString, 0)
    Else
        If m_hasSchema And m_schemaRootIdx >= 0 Then
            ClearParseErrorState
            ReportSchemaValidationError "$", "Document cannot be empty under active schema"
            PaintRawActionButtons
            Exit Function
        End If
        PushUndoSnapshot
        ResetArena
    End If
    '
    ClearParseErrorState
    ClearSchemaErrorState
    ClearActionErrorState
    ClearTableViewState
    m_scopeNodeIdx = m_rootIdx
    If m_rootIdx >= 0 Then ExpandSubtreeToDepth m_rootIdx, 0, 2
    m_rawDirty = False
    UpdateRawErrorBanner
    PaintRawActionButtons
    RefreshFooter
    RaiseEvent Change
    ApplyRawTextChanges = True
End Function

Private Sub ValidateRawTextLive()
    If Not m_rawBuilt Then Exit Sub
    Dim rawText As String: rawText = m_rawTextBox.Value
    m_rawCharLen = Len(rawText)
    If IsJsonBlank(rawText) Then
        ClearParseErrorState
        If m_hasSchema And m_schemaRootIdx >= 0 Then
            m_schemaErrorPath = "$"
            m_schemaError = "Document cannot be empty under active schema"
        Else
            ClearSchemaErrorState
        End If
        Exit Sub
    End If
    If Len(rawText) > RAW_LIVE_VALIDATE_MAX_CHARS Then
        ' Skip per-keystroke parse on very large payloads; clear stale error
        ClearParseErrorState
        ClearSchemaErrorState
        Exit Sub
    End If
    Dim prChk As ParseResult
    prChk = LibJSON.Parse(rawText, maxNestingDepth:=MAX_PARSE_DEPTH)
    If prChk.IsValid Then
        ClearParseErrorState
        Dim liveSchPath As String, liveSchErr As String
        If ValidateRawParsedValueSchema(prChk.Value, liveSchPath, liveSchErr) Then
            ClearSchemaErrorState
            ClearActionErrorState
        Else
            m_schemaErrorPath = liveSchPath
            m_schemaError = liveSchErr
        End If
    Else
        ClearSchemaErrorState
        m_isValid = False
        m_lastError = prChk.Error
        m_lastErrorPos = prChk.Position
        ComputeLineColFromPos rawText, prChk.Position, m_lastErrorLine, m_lastErrorCol
    End If
End Sub

Private Sub UpdateRawErrorBanner()
    If Not m_rawBuilt Then Exit Sub
    Dim wantCap As String
    Dim wantClr As Long
    If Not m_isValid And LenB(m_lastError) > 0 Then
        wantCap = "Error (Ln " & CStr(m_lastErrorLine) & ", Col " & CStr(m_lastErrorCol) & "): " & m_lastError
        wantClr = RGB(220, 38, 38)
    ElseIf LenB(m_lastActionError) > 0 Then
        wantCap = "Schema Error (" & m_lastActionErrorPath & "): " & m_lastActionError
        wantClr = RGB(220, 38, 38)
    ElseIf LenB(m_schemaError) > 0 Then
        wantCap = "Schema Error (" & m_schemaErrorPath & "): " & m_schemaError
        wantClr = RGB(220, 38, 38)
    ElseIf m_rawDirty Then
        If m_rawCharLen <= RAW_LIVE_VALIDATE_MAX_CHARS Then
            wantCap = "Valid JSON - click Apply (Ctrl+Enter) to commit"
            wantClr = RGB(21, 128, 61)
        Else
            wantCap = "Modified - click Apply (or switch tab) to validate"
            wantClr = RGB(180, 83, 9)
        End If
    Else
        wantCap = IIf(m_hasSchema, "Valid JSON (Schema OK)", "Valid JSON")
        wantClr = RGB(21, 128, 61)
    End If
    If m_rawErrLbl.Caption <> wantCap Then m_rawErrLbl.Caption = wantCap
    If m_rawErrLbl.ForeColor <> wantClr Then m_rawErrLbl.ForeColor = wantClr
End Sub

Private Sub PaintRawActionButtons()
    If Not m_rawBuilt Then Exit Sub
    Dim i As Long, bgClr As Long, bdClr As Long, fgClr As Long
    For i = 0 To rawBtnCount - 1
        Dim isHov As Boolean: isHov = (m_hoverRawBtn = i)
        If i = rawBtnApply And m_rawDirty Then
            bgClr = m_selectionColor
            bdClr = m_selectionColor
            fgClr = m_selectionForeColor
        ElseIf isHov Then
            bgClr = m_hoverColor
            bdClr = m_selectionColor
            fgClr = m_selectionColor
        Else
            bgClr = RGB(255, 255, 255)
            bdClr = RGB(203, 213, 225)
            fgClr = m_headerForeColor
        End If
        If m_rawBtnBg(i).BackColor <> bgClr Then m_rawBtnBg(i).BackColor = bgClr
        If m_rawBtnBg(i).BorderColor <> bdClr Then m_rawBtnBg(i).BorderColor = bdClr
        If m_rawBtnTxt(i).ForeColor <> fgClr Then m_rawBtnTxt(i).ForeColor = fgClr
    Next i
End Sub

'===============================================================================
' Inline Cell / Key / Value Editor (Hosted Inside m_bodyFrame for HWND Z-Order)
'===============================================================================
Private Function TryHandleNonTextNodeEdit(ByVal targetNode As Long _
                                          , ByVal isTypedChar As Boolean _
                                          , ByVal allowTreeToggle As Boolean) As Boolean
    Dim nt As jeNodeType: nt = m_nodes(targetNode).NodeType
    If nt = jeObject Or nt = jeArray Then
        ' Containers expand/collapse or drill into Table on Enter/DblClick (allowed in ReadOnly!)
        If Not isTypedChar Then
            If IsArrayOfObjects(targetNode) Or GetTableObjectItemSchema(targetNode) >= 0 Then
                DrillToNode targetNode, True
            ElseIf allowTreeToggle Then
                ToggleNodeExpand targetNode
            Else
                DrillToNode targetNode, False
            End If
        End If
        TryHandleNonTextNodeEdit = True
        Exit Function
    End If
    If Not CanEditNodeValue(targetNode) Then
        TryHandleNonTextNodeEdit = True
        Exit Function
    End If
    If m_hasSchema And Not isTypedChar Then
        Dim enumS As Long: enumS = ResolveSchemaForNode(targetNode)
        If enumS >= 0 Then
            If m_schemaNodes(enumS).EnumCount > 0 Then
                OpenEnumPickerForActiveCell targetNode, -1, vbNullString, False, enumS
                TryHandleNonTextNodeEdit = True
                Exit Function
            End If
        End If
    End If
    If nt = jeBoolean And Not isTypedChar Then
        ToggleBooleanNode targetNode
        TryHandleNonTextNodeEdit = True
    End If
End Function

Private Sub BeginEditActiveCell(Optional ByVal seedChar As String = vbNullString _
                              , Optional ByVal forceKeyEdit As Boolean = False)
    If Not m_isInitialized Or m_viewMode = jeViewRaw Then Exit Sub
    If m_activeViewRow < 0 Or m_activeViewRow >= GetViewRowCount() Then Exit Sub
    CloseAllPopups
    '
    Dim targetNode As Long
    Dim parentNode As Long: parentNode = -1
    Dim fieldKey As String: fieldKey = vbNullString
    Dim isSparse As Boolean
    Dim isKeyEdit As Boolean
    Dim editCol As Long: editCol = m_activeCol
    Dim isTypedChar As Boolean: isTypedChar = (LenB(seedChar) > 0)
    '
    If m_viewMode = jeViewTree Then
        targetNode = m_treeRows(m_activeViewRow).nodeIdx
        If forceKeyEdit Or editCol = 0 Then
            ' Rename keys of children inside an Object (respecting schema!); otherwise toggle expand on containers
            If Not CanRenameNodeKey(targetNode) Then
                If (Not isTypedChar) And (m_nodes(targetNode).NodeType = jeObject Or m_nodes(targetNode).NodeType = jeArray) Then
                    ToggleNodeExpand targetNode
                End If
                Exit Sub
            End If
            isKeyEdit = True
            editCol = 0
        ElseIf editCol = 1 Then
            ' Clicking/F2 on Type column opens Type Picker popup (not on typed char, ReadOnly, or locked schema type)
            If (Not isTypedChar) And CanChangeNodeType(targetNode) Then OpenTypePickerForActiveCell
            Exit Sub
        Else
            If TryHandleNonTextNodeEdit(targetNode, isTypedChar, True) Then Exit Sub
            editCol = 2
        End If
    Else
        ' Table Mode
        If editCol < 0 Or editCol >= m_tblColCount Then Exit Sub
        Dim rowNd As Long: rowNd = m_tblRowNodes(m_activeViewRow)
        If m_tblCols(editCol).IsIndexCol Then Exit Sub
        If m_tblIsObjectPropTable Then
            targetNode = rowNd
            If editCol = 0 Then
                If Not CanRenameNodeKey(targetNode) Then Exit Sub
                isKeyEdit = True
            ElseIf editCol = 1 Then
                If (Not isTypedChar) And CanChangeNodeType(targetNode) Then OpenTypePickerForActiveCell
                Exit Sub
            Else
                If TryHandleNonTextNodeEdit(targetNode, isTypedChar, False) Then Exit Sub
            End If
        ElseIf m_tblIsPrimitiveArray Then
            targetNode = rowNd
            If TryHandleNonTextNodeEdit(targetNode, isTypedChar, False) Then Exit Sub
        Else
            parentNode = rowNd
            fieldKey = m_tblCols(editCol).keyName
            targetNode = FindObjectChild(rowNd, fieldKey)
            If targetNode >= 0 Then
                If TryHandleNonTextNodeEdit(targetNode, isTypedChar, False) Then Exit Sub
            Else
                If Not CanEditSparseCell(rowNd, fieldKey) Then Exit Sub
                If m_hasSchema And Not isTypedChar Then
                    Dim spEnumS As Long: spEnumS = ResolveSchemaForChildKey(rowNd, fieldKey)
                    If spEnumS >= 0 Then
                        If m_schemaNodes(spEnumS).EnumCount > 0 Then
                            OpenEnumPickerForActiveCell -1, rowNd, fieldKey, True, spEnumS
                            Exit Sub
                        End If
                    End If
                End If
                isSparse = True
            End If
        End If
    End If
    If m_readOnly Then Exit Sub
    '
    ' Fire BeforeEdit event so host can cancel if desired
    Dim jPath As String
    If targetNode >= 0 Then
        jPath = GetNodeJsonPath(targetNode)
    ElseIf parentNode >= 0 Then
        jPath = FormatChildPathSegment(GetNodeJsonPath(parentNode), fieldKey)
    End If
    Dim cancelEd As Boolean
    RaiseEvent BeforeEdit(jPath, isKeyEdit, cancelEd)
    If cancelEd Then Exit Sub
    '
    EnsureRowVisible m_activeViewRow
    EnsureColVisible editCol
    '
    Dim initText As String
    If isTypedChar Then
        initText = seedChar
    ElseIf isKeyEdit Then
        initText = m_nodes(targetNode).keyName
    ElseIf targetNode >= 0 Then
        If m_nodes(targetNode).NodeType = jeNull Then
            initText = "null"
        Else
            initText = FormatNodeValuePlain(targetNode)
        End If
    End If
    '
    m_editState.Active = True
    m_editState.nodeIdx = targetNode
    m_editState.parentNodeIdx = parentNode
    m_editState.fieldKey = fieldKey
    m_editState.IsSparseCell = isSparse
    m_editState.isKeyEdit = isKeyEdit
    '
    Dim rTop As Single: rTop = GetRowTopPt(m_activeViewRow, m_renderedFirstRow, m_bodyFrame.ScrollTop)
    Dim boxL As Single: boxL = GetColLeftPt(editCol)
    Dim boxW As Single: boxW = GetColWidthPt(editCol)
    If m_viewMode = jeViewTree And editCol = 0 Then
        Dim col0Right As Single: col0Right = boxL + boxW
        Dim maxInd As Single: maxInd = MaxSng(0!, boxW - 32!)
        Dim indOff As Single
        indOff = MinSng(SnapX(4! + CSng(MinLng(m_treeRows(m_activeViewRow).depth, 10)) * INDENT_STEP_PT + CHEVRON_W_PT), maxInd)
        boxL = boxL + indOff
        boxW = MaxSng(32!, col0Right - boxL)
    End If
    OpenInputBoxAt boxL, rTop, boxW, m_rowHeight, initText, (Not isTypedChar)
    m_editState.IsSeeded = isTypedChar
    m_editState.OrigText = initText
    m_editState.BoxText = m_inputBox.Value
    If Replace$(Replace$(m_editState.BoxText, vbCrLf, vbLf), vbCr, vbLf) _
        <> Replace$(Replace$(initText, vbCrLf, vbLf), vbCr, vbLf) Then
        m_editState.Active = False
        DestroyInputBox
        ReportSchemaValidationError jPath, "This text contains characters the edit box cannot hold"
    End If
End Sub

Private Sub OpenInputBoxAt(ByVal lPt As Single _
                         , ByVal tPt As Single _
                         , ByVal wPt As Single _
                         , ByVal hPt As Single _
                         , ByVal initText As String _
                         , ByVal selectAll As Boolean)
    DestroyInputBox
    m_openingInputBox = True
    Set m_inputBox = m_bodyFrame.Controls.Add(PROG_TEXTBOX, m_ctlPrefix & "EditBox", True)
    Dim boxH As Single: boxH = MaxSng(hPt, MaxSng(14.25!, m_measuredTextHeight + 5.25!))
    With m_inputBox
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = m_selectionColor
        .specialEffect = fmSpecialEffectFlat
        .selectionMargin = False
        .BackStyle = fmBackStyleOpaque
        .BackColor = RGB(255, 255, 255)
        .ForeColor = m_foreColor
        .Left = SnapX(lPt)
        .Top = SnapY(tPt)
        .Width = SnapX(MaxSng(32!, wPt))
        .Height = SnapY(boxH)
        SyncTextBoxFont m_inputBox, m_fontName, m_fontSize
        .Value = initText
        .ZOrder 0
    End With
    On Error Resume Next
    m_bodyFrame.SetFocus
    m_inputBox.SetFocus
    If selectAll Then
        m_inputBox.SelStart = 0
        m_inputBox.SelLength = Len(initText)
    Else
        m_inputBox.SelStart = Len(initText)
        m_inputBox.SelLength = 0
    End If
    On Error GoTo 0
    m_openingInputBox = False
End Sub

Private Sub CommitActiveEdit()
    If Not m_editState.Active Or m_inputBox Is Nothing Then Exit Sub
    Dim rawTxt As String: rawTxt = m_inputBox.Value
    Dim st As EditModeState: st = m_editState
    m_editState.Active = False
    DestroyInputBox
    '
    If Not st.IsSeeded Then
        If rawTxt = st.BoxText Then Exit Sub
        If InStr(1, st.OrigText, vbLf, vbBinaryCompare) > 0 _
            And InStr(1, st.OrigText, vbCr, vbBinaryCompare) = 0 Then
            rawTxt = Replace$(rawTxt, vbCrLf, vbLf)
        End If
    End If
    '
    If st.isKeyEdit Then
        Dim newKey As String: newKey = rawTxt
        If LenB(newKey) = 0 Or st.nodeIdx < 0 Then Exit Sub
        If Not CanRenameNodeKey(st.nodeIdx) Then Exit Sub
        Dim oldKey As String: oldKey = m_nodes(st.nodeIdx).keyName
        If newKey = oldKey Then Exit Sub
        Dim pObj As Long: pObj = m_nodes(st.nodeIdx).parentIdx
        If pObj >= 0 Then
            Dim dup As Long: dup = FindObjectChild(pObj, newKey)
            If dup >= 0 And dup <> st.nodeIdx Then
                newKey = MakeUniqueKey(pObj, newKey)
            End If
            If m_hasSchema Then
                Dim renErrP As String, renErrM As String
                Dim hasAnyRo As Boolean: hasAnyRo = SchemaHasAnyReadOnly()
                If hasAnyRo Then
                    Dim renOldS As Long: renOldS = ResolveSchemaForNode(st.nodeIdx)
                    If renOldS >= 0 Then
                        If FindReadOnlyFieldInSubtree(st.nodeIdx, renOldS, GetNodeJsonPath(st.nodeIdx), renErrP, renErrM) Then
                            ReportSchemaValidationError renErrP, "Cannot rename key containing read-only field"
                            Exit Sub
                        End If
                    End If
                End If
                Dim renTgtS As Long: renTgtS = ResolveSchemaForChildKey(pObj, newKey)
                If renTgtS >= 0 Then
                    Dim renTgtPath As String: renTgtPath = FormatChildPathSegment(GetNodeJsonPath(pObj), newKey)
                    If m_schemaNodes(renTgtS).IsReadOnly Then
                        ReportSchemaValidationError renTgtPath, "Property '" & newKey & "' is read-only"
                        Exit Sub
                    End If
                    If hasAnyRo Then
                        If FindReadOnlyFieldInSubtree(st.nodeIdx, renTgtS, renTgtPath, renErrP, renErrM) Then
                            ReportSchemaValidationError renErrP, "Cannot create read-only field via rename"
                            Exit Sub
                        End If
                    End If
                    If Not ValidateAstAgainstSchema(st.nodeIdx, renTgtS, renTgtPath, renErrP, renErrM) Then
                        ReportSchemaValidationError renErrP, renErrM
                        Exit Sub
                    End If
                End If
            End If
        End If
        PushUndoSnapshot
        m_nodes(st.nodeIdx).keyName = newKey
        Dim keyEvPath As String: keyEvPath = GetNodeJsonPath(st.nodeIdx)
        Dim keyEvType As jeNodeType: keyEvType = m_nodes(st.nodeIdx).NodeType
        AfterAstMutated st.nodeIdx, (m_viewMode = jeViewTable)
        RaiseEvent NodeEdited(keyEvPath, oldKey, newKey, keyEvType)
        Exit Sub
    End If
    '
    ' Value edit (either existing node or creating missing sparse key in Table mode)
    Dim targetNd As Long: targetNd = st.nodeIdx
    Dim oldVal As String
    Dim oldType As jeNodeType
    If targetNd >= 0 Then
        If Not CanEditNodeValue(targetNd) Then Exit Sub
        oldType = m_nodes(targetNd).NodeType
        oldVal = FormatNodeValuePlain(targetNd)
        If oldType = jeString And rawTxt = oldVal Then Exit Sub
        If (oldType = jeNumber Or oldType = jeBoolean Or oldType = jeNull) And LCase$(Trim$(rawTxt)) = LCase$(oldVal) Then Exit Sub
    ElseIf LenB(Trim$(rawTxt)) = 0 Then
        ' Missing sparse Table cell left blank -> no-op (preserve Undo/Redo stack)
        Exit Sub
    ElseIf (Not st.IsSparseCell) Or st.parentNodeIdx < 0 Then
        Exit Sub
    ElseIf Not CanEditSparseCell(st.parentNodeIdx, st.fieldKey) Then
        Exit Sub
    End If
    '
    ' Resolve target type & check for coerced no-op BEFORE pushing Undo snapshot
    Dim editSchIdx As Long: editSchIdx = -1
    If m_hasSchema Then
        If targetNd >= 0 Then
            editSchIdx = ResolveSchemaForNode(targetNd)
        Else
            editSchIdx = ResolveSchemaForChildKey(st.parentNodeIdx, st.fieldKey)
        End If
        If editSchIdx >= 0 Then
            Dim schValErr As String
            If Not ValidateScalarEditAgainstSchema(editSchIdx, IIf(targetNd >= 0, oldType, jeNull), (targetNd < 0), rawTxt, schValErr) Then
                Dim errP As String
                If targetNd >= 0 Then
                    errP = GetNodeJsonPath(targetNd)
                Else
                    errP = FormatChildPathSegment(GetNodeJsonPath(st.parentNodeIdx), st.fieldKey)
                End If
                ReportSchemaValidationError errP, schValErr
                Exit Sub
            End If
        End If
    End If
    '
    Dim resT As jeNodeType, resD As Double, resLex As String, resDec As Boolean, resB As Boolean
    If Not ResolveScalarEditTarget(editSchIdx, IIf(targetNd >= 0, oldType, jeNull), (targetNd < 0), rawTxt, resT, resD, resLex, resDec, resB) Then
        If targetNd >= 0 Then
            ReportSchemaValidationError GetNodeJsonPath(targetNd) _
                , "Not a valid JSON " & IIf(oldType = jeNumber, "number", "value") & ": " & rawTxt
        ElseIf st.parentNodeIdx >= 0 Then
            ReportSchemaValidationError FormatChildPathSegment(GetNodeJsonPath(st.parentNodeIdx), st.fieldKey) _
                , "Not a valid JSON value: " & rawTxt
        End If
        Exit Sub
    End If
    If targetNd >= 0 And resT = oldType Then
        Select Case resT
            Case jeNull
                Exit Sub
            Case jeBoolean
                If m_nodes(targetNd).BoolVal = resB Then Exit Sub
            Case jeNumber
                If m_nodes(targetNd).strVal = resLex And m_nodes(targetNd).IsExactDecimal = resDec Then Exit Sub
            Case jeString
                If m_nodes(targetNd).strVal = rawTxt Then Exit Sub
        End Select
    End If
    '
    PushUndoSnapshot
    Dim structChg As Boolean
    If targetNd < 0 And st.IsSparseCell And st.parentNodeIdx >= 0 Then
        targetNd = AllocNode(jeString)
        m_nodes(targetNd).keyName = st.fieldKey
        AppendChildNode st.parentNodeIdx, targetNd
        structChg = True
    End If
    If targetNd < 0 Then Exit Sub
    If m_nodes(targetNd).NodeType <> resT Then ConvertNodeType targetNd, resT
    Select Case resT
        Case jeBoolean
            m_nodes(targetNd).BoolVal = resB
        Case jeNumber
            m_nodes(targetNd).numVal = resD
            m_nodes(targetNd).IsExactDecimal = resDec
            m_nodes(targetNd).strVal = resLex
        Case jeString
            m_nodes(targetNd).strVal = rawTxt
    End Select
    '
    Dim evPath As String: evPath = GetNodeJsonPath(targetNd)
    Dim evType As jeNodeType: evType = m_nodes(targetNd).NodeType
    Dim newVal As String: newVal = FormatNodeValuePlain(targetNd)
    AfterAstMutated targetNd, structChg
    RaiseEvent NodeEdited(evPath, oldVal, newVal, evType)
End Sub

Private Sub CoerceUserInputToNode(ByVal idx As Long _
                                , ByRef rawTxt As String _
                                , ByVal inferType As Boolean _
                                , Optional ByVal schemaIdx As Long = -1)
    Dim resType As jeNodeType
    Dim dVal As Double, numLex As String, isDecU As Boolean, bVal As Boolean
    If Not ResolveScalarEditTarget(schemaIdx, m_nodes(idx).NodeType, inferType, rawTxt, resType, dVal, numLex, isDecU, bVal) Then
        Exit Sub
    End If
    '
    If m_nodes(idx).NodeType <> resType Then
        ConvertNodeType idx, resType
    End If
    Select Case resType
        Case jeNull
            ' Already reset by ConvertNodeType (or already jeNull)
        Case jeBoolean
            m_nodes(idx).BoolVal = bVal
        Case jeNumber
            m_nodes(idx).numVal = dVal
            m_nodes(idx).IsExactDecimal = isDecU
            m_nodes(idx).strVal = numLex
        Case jeString
            m_nodes(idx).strVal = rawTxt
    End Select
End Sub

Private Sub CancelActiveEdit(ByVal commitFirst As Boolean)
    If Not m_editState.Active Then Exit Sub
    If commitFirst Then
        CommitActiveEdit
    Else
        m_editState.Active = False
        DestroyInputBox
    End If
End Sub

Private Sub DestroyInputBox()
    If m_inputBox Is Nothing Then Exit Sub
    On Error Resume Next
    Dim boxName As String: boxName = m_inputBox.Name
    Set m_inputBox = Nothing
    m_bodyFrame.Controls.Remove boxName
    On Error GoTo 0
End Sub

Private Sub ToggleBooleanNode(ByVal idx As Long)
    If Not CanEditNodeValue(idx) Then Exit Sub
    If m_nodes(idx).NodeType <> jeBoolean Then Exit Sub
    Dim jPath As String: jPath = GetNodeJsonPath(idx)
    If m_hasSchema Then
        Dim bS As Long: bS = ResolveSchemaForNode(idx)
        If bS >= 0 Then
            If m_schemaNodes(bS).EnumCount > 0 Then
                Dim wantB As String: wantB = IIf(Not m_nodes(idx).BoolVal, "true", "false")
                If Not MatchesSchemaEnumJson(bS, wantB, False, 0#, False) Then
                    ReportSchemaValidationError jPath, "Value must be one of: " & Join(m_schemaNodes(bS).EnumDisplay, ", ")
                    Exit Sub
                End If
            End If
        End If
    End If
    Dim cancelEd As Boolean
    RaiseEvent BeforeEdit(jPath, False, cancelEd)
    If cancelEd Then Exit Sub
    PushUndoSnapshot
    Dim oldVal As String: oldVal = IIf(m_nodes(idx).BoolVal, "true", "false")
    m_nodes(idx).BoolVal = Not m_nodes(idx).BoolVal
    Dim newVal As String: newVal = IIf(m_nodes(idx).BoolVal, "true", "false")
    AfterAstMutated idx, False
    RaiseEvent NodeEdited(jPath, oldVal, newVal, jeBoolean)
End Sub

Private Sub ToggleNodeExpand(ByVal idx As Long)
    If idx < 0 Then Exit Sub
    Dim nt As jeNodeType: nt = m_nodes(idx).NodeType
    If nt <> jeObject And nt <> jeArray Then Exit Sub
    m_nodes(idx).Expanded = Not m_nodes(idx).Expanded
    RebuildProjection
    Dim vr As Long: vr = FindViewRowForNode(idx)
    If vr >= 0 Then m_activeViewRow = vr
    InvalidatePoolCaches
    RequestRefresh ProjChanged:=False, LayoutChanged:=True
End Sub

Private Sub DrillToNode(ByVal idx As Long, ByVal openAsTable As Boolean)
    If idx < 0 Then Exit Sub
    Dim nt As jeNodeType: nt = m_nodes(idx).NodeType
    If nt <> jeObject And nt <> jeArray Then Exit Sub
    m_nodes(idx).Expanded = True
    SwitchViewMode IIf(openAsTable, jeViewTable, jeViewTree), idx
End Sub

'===============================================================================
' Structural Editing Actions (Add, Duplicate, Delete, Move, Sort, Copy/Paste)
'===============================================================================
Private Function FindColumnSample(ByVal arrNd As Long, ByRef colKey As String) As Long
    FindColumnSample = -1
    Dim r As Long: r = m_nodes(arrNd).FirstChildIdx
    Do While r >= 0
        If m_nodes(r).NodeType = jeObject Then
            Dim f As Long: f = FindObjectChild(r, colKey)
            If f >= 0 Then
                FindColumnSample = f
                If m_nodes(f).NodeType <> jeNull Then Exit Function
            End If
        End If
        r = m_nodes(r).NextSibIdx
    Loop
End Function

Private Function SubtreeHeight(ByVal nd As Long) As Long
    If nd < 0 Then Exit Function
    Dim h As Long, best As Long
    Dim ch As Long: ch = m_nodes(nd).FirstChildIdx
    Do While ch >= 0
        h = 1 + SubtreeHeight(ch)
        If h > best Then best = h
        ch = m_nodes(ch).NextSibIdx
    Loop
    SubtreeHeight = best
End Function

Private Function CreateDefaultChildNode(ByVal containerNd As Long _
                                      , Optional ByVal useTableColsTemplate As Boolean = False) As Long
    Dim chNd As Long: chNd = -1
    Dim contS As Long: contS = ResolveSchemaForNode(containerNd)
    If m_nodes(containerNd).NodeType = jeArray Then
        If contS >= 0 Then
            If m_schemaNodes(contS).ItemsSchemaIdx >= 0 Then
                chNd = BuildNodeFromSchema(m_schemaNodes(contS).ItemsSchemaIdx, vbNullString, 0)
            End If
        End If
        If chNd < 0 And useTableColsTemplate And IsArrayOfObjects(containerNd) Then
            chNd = AllocNode(jeObject)
            Dim c As Long
            For c = 1 To m_tblColCount - 1
                Dim smp As Long: smp = FindColumnSample(containerNd, m_tblCols(c).keyName)
                If smp >= 0 Then
                    Dim fld As Long
                    fld = AllocNode(IIf(m_nodes(smp).NodeType = jeString, jeString, jeNull))
                    m_nodes(fld).keyName = m_tblCols(c).keyName
                    AppendChildNode chNd, fld
                End If
            Next c
        End If
    ElseIf m_nodes(containerNd).NodeType = jeObject And contS >= 0 Then
        Dim missS As Long: missS = FindFirstMissingSchemaProp(containerNd, contS)
        If missS >= 0 Then
            chNd = BuildNodeFromSchema(missS, m_schemaNodes(missS).propKey, 0)
        ElseIf m_schemaNodes(contS).AdditionalPropsMode = sapSchema Then
            chNd = BuildNodeFromSchema(m_schemaNodes(contS).AdditionalPropsIdx, MakeUniqueKey(containerNd, "newKey", contS), 0)
        End If
    End If
    If chNd < 0 Then
        Dim newT As jeNodeType: newT = jeString
        If m_nodes(containerNd).NodeType = jeArray Then
            Dim arrSmp As Long: arrSmp = m_nodes(containerNd).FirstChildIdx
            Do While arrSmp >= 0
                If m_nodes(arrSmp).NodeType <> jeNull Then Exit Do
                arrSmp = m_nodes(arrSmp).NextSibIdx
            Loop
            If arrSmp >= 0 Then
                If m_nodes(arrSmp).NodeType <> jeString Then newT = jeNull
            ElseIf m_nodes(containerNd).FirstChildIdx >= 0 Then
                newT = jeNull
            End If
        End If
        chNd = AllocNode(newT)
        If m_nodes(containerNd).NodeType = jeObject Then
            m_nodes(chNd).keyName = MakeUniqueKey(containerNd, "newKey", contS)
        End If
        m_nodes(chNd).strVal = vbNullString
    End If
    CreateDefaultChildNode = chNd
End Function

Private Sub BeginInlineEditForNewTreeNode(ByVal parentNd As Long, ByVal newNd As Long)
    If GetActiveNodeIndex() <> newNd Then Exit Sub
    If m_nodes(parentNd).NodeType = jeObject And CanRenameNodeKey(newNd) Then
        m_activeCol = 0
        If m_isInitialized And Not m_bodyFrame Is Nothing Then UpdateBodyOverlays m_renderedFirstRow, m_renderedLastRow, m_bodyFrame.ScrollTop
        BeginEditActiveCell vbNullString, True
    ElseIf m_nodes(newNd).NodeType <> jeObject And m_nodes(newNd).NodeType <> jeArray And m_nodes(newNd).NodeType <> jeBoolean And CanEditNodeValue(newNd) Then
        m_activeCol = 2
        If m_isInitialized And Not m_bodyFrame Is Nothing Then UpdateBodyOverlays m_renderedFirstRow, m_renderedLastRow, m_bodyFrame.ScrollTop
        BeginEditActiveCell vbNullString, False
    End If
End Sub

Private Function ValidateNewSubtreeForSchema(ByVal fragNd As Long _
                                           , ByVal schIdx As Long _
                                           , ByVal targetPath As String _
                                           , ByVal roErrMsg As String _
                                           , Optional ByVal checkReadOnlyFirst As Boolean = False) As Boolean
    If schIdx < 0 Or schIdx >= m_schemaCount Then
        ValidateNewSubtreeForSchema = True
        Exit Function
    End If
    Dim errP As String, errM As String
    If checkReadOnlyFirst And SchemaHasAnyReadOnly() Then
        If FindReadOnlyFieldInSubtree(fragNd, schIdx, targetPath, errP, errM) Then
            FreeSubtree fragNd
            ReportSchemaValidationError errP, roErrMsg
            Exit Function
        End If
    End If
    If Not ValidateAstAgainstSchema(fragNd, schIdx, targetPath, errP, errM) Then
        FreeSubtree fragNd
        ReportSchemaValidationError errP, errM
        Exit Function
    End If
    If (Not checkReadOnlyFirst) And SchemaHasAnyReadOnly() Then
        If FindReadOnlyFieldInSubtree(fragNd, schIdx, targetPath, errP, errM) Then
            FreeSubtree fragNd
            ReportSchemaValidationError errP, roErrMsg
            Exit Function
        End If
    End If
    ValidateNewSubtreeForSchema = True
End Function

Private Sub ReplaceNodeInPlace(ByVal oldNd As Long, ByVal newNd As Long)
    Dim prevScopeP As String: prevScopeP = Me.ScopePath
    Dim keepKey As String: keepKey = m_nodes(oldNd).keyName
    Dim pIdx As Long: pIdx = m_nodes(oldNd).parentIdx
    Dim newT As jeNodeType: newT = m_nodes(newNd).NodeType
    If newT = jeObject Or newT = jeArray Then m_nodes(newNd).Expanded = True
    If pIdx < 0 Then
        FreeSubtree m_rootIdx
        m_rootIdx = newNd
        m_scopeNodeIdx = newNd
        m_nodes(newNd).Expanded = True
        ClearTableViewState
    Else
        Dim wasScope As Boolean: wasScope = (oldNd = m_scopeNodeIdx)
        Dim wasUnderScope As Boolean: wasUnderScope = IsNodeAncestorOrSame(oldNd, m_scopeNodeIdx)
        m_nodes(newNd).keyName = keepKey
        InsertSiblingAfter oldNd, newNd
        DetachNode oldNd
        FreeSubtree oldNd
        If wasUnderScope Then
            ClearTableViewState
            If wasScope And (newT = jeObject Or newT = jeArray) Then
                m_scopeNodeIdx = newNd
            Else
                m_scopeNodeIdx = m_rootIdx
            End If
        End If
    End If
    AfterAstMutated newNd, True
    If StrComp(prevScopeP, Me.ScopePath, vbBinaryCompare) <> 0 Then
        RaiseEvent ViewModeChanged(m_viewMode, Me.ScopePath)
    End If
End Sub

Private Sub AddNewChildOrRow(Optional ByVal explicitContainerNd As Long = -1)
    If m_readOnly Then Exit Sub
    CancelActiveEdit True
    CloseAllPopups
    '
    ' If completely empty, bootstrap root object (or schema-driven root!)
    If m_rootIdx < 0 Then
        PushUndoSnapshot
        If m_hasSchema And m_schemaRootIdx >= 0 Then
            m_rootIdx = BuildNodeFromSchema(m_schemaRootIdx, vbNullString, 0)
            m_nodes(m_rootIdx).Expanded = True
            m_scopeNodeIdx = m_rootIdx
            AfterAstMutated m_rootIdx, True
        Else
            m_rootIdx = AllocNode(jeObject)
            m_nodes(m_rootIdx).Expanded = True
            m_scopeNodeIdx = m_rootIdx
            Dim firstCh As Long: firstCh = AllocNode(jeString)
            m_nodes(firstCh).keyName = "key"
            m_nodes(firstCh).strVal = "value"
            AppendChildNode m_rootIdx, firstCh
            AfterAstMutated firstCh, True
        End If
        Exit Sub
    End If
    '
    ' Table Mode: append a new row matching table / active schema
    If m_viewMode = jeViewTable Then
        Dim sc As Long: sc = m_scopeNodeIdx
        If sc < 0 Then Exit Sub
        If m_nodes(sc).NodeType <> jeArray And m_nodes(sc).NodeType <> jeObject Then Exit Sub
        If Not CanAddChildToContainer(sc) Then
            ReportSchemaValidationError GetNodeJsonPath(sc), "Cannot add item (blocked by active schema)"
            Exit Sub
        End If
        PushUndoSnapshot
        Dim newItem As Long: newItem = CreateDefaultChildNode(sc, True)
        AppendChildNode sc, newItem
        If HasAnyActiveFilter() Then
            ClearTableFilters
            m_searchFilter = vbNullString
            SyncSearchBoxText
        End If
        AfterAstMutated newItem, True
        Exit Sub
    End If
    '
    ' Tree Mode: add child inside selected container (or explicit container from empty-area context menu)
    Dim containerNd As Long: containerNd = explicitContainerNd
    If containerNd < 0 Then
        Dim actNd As Long: actNd = GetActiveNodeIndex()
        If actNd < 0 Then
            If m_scopeNodeIdx >= 0 And m_scopeNodeIdx < m_nodeCap Then
                If m_nodes(m_scopeNodeIdx).Alive Then actNd = m_scopeNodeIdx
            End If
            If actNd < 0 Then actNd = m_rootIdx
        End If
        containerNd = actNd
        If m_nodes(actNd).NodeType <> jeObject And m_nodes(actNd).NodeType <> jeArray Then
            containerNd = m_nodes(actNd).parentIdx
        End If
    End If
    If containerNd < 0 Then Exit Sub
    If Not CanAddChildToContainer(containerNd) Then
        ReportSchemaValidationError GetNodeJsonPath(containerNd), "Cannot add child (blocked by active schema)"
        Exit Sub
    End If
    '
    PushUndoSnapshot
    Dim chNd As Long: chNd = CreateDefaultChildNode(containerNd, False)
    AppendChildNode containerNd, chNd
    m_nodes(containerNd).Expanded = True
    If m_nodes(chNd).NodeType = jeObject Or m_nodes(chNd).NodeType = jeArray Then m_nodes(chNd).Expanded = True
    If HasAnyActiveFilter() Then
        ClearTableFilters
        m_searchFilter = vbNullString
        SyncSearchBoxText
    End If
    AfterAstMutated chNd, True
    BeginInlineEditForNewTreeNode containerNd, chNd
End Sub

Private Sub AddSiblingForNode(ByVal refNd As Long)
    If m_readOnly Or refNd < 0 Then Exit Sub
    CloseAllPopups
    Dim pIdx As Long: pIdx = m_nodes(refNd).parentIdx
    If pIdx < 0 Then
        AddNewChildOrRow
        Exit Sub
    End If
    If Not CanAddChildToContainer(pIdx) Then
        ReportSchemaValidationError GetNodeJsonPath(pIdx), "Cannot add sibling (blocked by active schema)"
        Exit Sub
    End If
    PushUndoSnapshot
    Dim sib As Long: sib = CreateDefaultChildNode(pIdx, False)
    InsertSiblingAfter refNd, sib
    AfterAstMutated sib, True
    BeginInlineEditForNewTreeNode pIdx, sib
End Sub

Private Sub DuplicateNodeAction(ByVal srcNd As Long)
    If Not CanDuplicateNode(srcNd) Then Exit Sub
    CloseAllPopups
    Dim pIdx As Long: pIdx = m_nodes(srcNd).parentIdx
    If pIdx < 0 Then Exit Sub
    Dim cloneNd As Long: cloneNd = DuplicateNodeSubtree(srcNd, 0)
    If cloneNd < 0 Then Exit Sub
    Dim newDupKey As String
    If m_nodes(pIdx).NodeType = jeObject Then
        newDupKey = MakeUniqueKey(pIdx, m_nodes(srcNd).keyName & "_copy")
        m_nodes(cloneNd).keyName = newDupKey
        If m_hasSchema Then
            Dim dupTgtS As Long: dupTgtS = ResolveSchemaForChildKey(pIdx, newDupKey)
            If dupTgtS >= 0 Then
                Dim dupPath As String: dupPath = FormatChildPathSegment(GetNodeJsonPath(pIdx), newDupKey)
                If m_schemaNodes(dupTgtS).IsReadOnly Then
                    FreeSubtree cloneNd
                    ReportSchemaValidationError dupPath, "Property '" & newDupKey & "' is read-only"
                    Exit Sub
                End If
                If Not ValidateNewSubtreeForSchema(cloneNd, dupTgtS, dupPath, "Cannot create read-only field via duplicate", True) Then Exit Sub
            End If
        End If
    ElseIf m_nodes(pIdx).NodeType = jeArray And m_hasSchema Then
        Dim dupArrS As Long: dupArrS = ResolveSchemaForNode(pIdx)
        If dupArrS >= 0 Then
            Dim dupItS As Long: dupItS = m_schemaNodes(dupArrS).ItemsSchemaIdx
            If dupItS >= 0 Then
                Dim dupArrPath As String: dupArrPath = GetNodeJsonPath(pIdx) & "[" & CStr(m_nodes(pIdx).ChildCount) & "]"
                If m_schemaNodes(dupItS).IsReadOnly Then
                    FreeSubtree cloneNd
                    ReportSchemaValidationError dupArrPath, "Array items are read-only"
                    Exit Sub
                End If
                If Not ValidateNewSubtreeForSchema(cloneNd, dupItS, dupArrPath, "Cannot create read-only field via duplicate", True) Then Exit Sub
            End If
        End If
    End If
    PushUndoSnapshot
    InsertSiblingAfter srcNd, cloneNd
    AfterAstMutated cloneNd, True
End Sub

Private Sub DeleteNodeAction(ByVal targetNd As Long)
    If Not CanDeleteNode(targetNd) Then Exit Sub
    CloseAllPopups
    Dim cancelDel As Boolean
    RaiseEvent BeforeEdit(GetNodeJsonPath(targetNd), False, cancelDel)
    If cancelDel Then Exit Sub
    PushUndoSnapshot
    Dim prevScopePath As String: prevScopePath = Me.ScopePath
    Dim nextSel As Long: nextSel = FindNeighborAfterDelete(targetNd)
    If IsNodeAncestorOrSame(targetNd, m_scopeNodeIdx) Then
        m_scopeNodeIdx = m_rootIdx
        ClearTableViewState
    End If
    DetachNode targetNd
    FreeSubtree targetNd
    AfterAstMutated nextSel, True
    If StrComp(prevScopePath, Me.ScopePath, vbBinaryCompare) <> 0 Then
        RaiseEvent ViewModeChanged(m_viewMode, Me.ScopePath)
    End If
End Sub

Private Sub MoveNodeAction(ByVal targetNd As Long, ByVal moveUp As Boolean)
    If Not CanMoveNode(targetNd) Then Exit Sub
    CloseAllPopups
    ' Moving rows while a Table column sort or filter/search is active would swap hidden rows or re-sort back
    If m_viewMode = jeViewTable And m_tblSortCount > 0 Then Exit Sub
    If HasAnyActiveFilter() Then Exit Sub
    ' Check move eligibility BEFORE pushing Undo snapshot so Redo stack is preserved!
    If moveUp And m_nodes(targetNd).PrevSibIdx < 0 Then Exit Sub
    If (Not moveUp) And m_nodes(targetNd).NextSibIdx < 0 Then Exit Sub
    PushUndoSnapshot
    If moveUp Then MoveNodeUp targetNd Else MoveNodeDown targetNd
    AfterAstMutated targetNd, False
End Sub

Private Sub SortObjectKeysAction(ByVal objNd As Long, ByVal ascending As Boolean)
    If m_readOnly Or objNd < 0 Then Exit Sub
    If m_hasSchema And IsNodeReadOnlyBySchema(objNd) Then Exit Sub
    CloseAllPopups
    If m_nodes(objNd).NodeType <> jeObject Or m_nodes(objNd).ChildCount <= 1 Then Exit Sub
    PushUndoSnapshot
    SortObjectChildren objNd, ascending
    AfterAstMutated objNd, False
End Sub

Private Sub PasteJsonFromClipboard(ByVal asChild As Boolean, Optional ByVal explicitTargetNd As Long = -1)
    If m_readOnly Then Exit Sub
    CloseAllPopups
    Dim rawClip As String: rawClip = ReadClipboardTextNative()
    If IsJsonBlank(rawClip) Then Exit Sub
    '
    Dim pErrPath As String, pErrMsg As String
    ' If empty editor, parse fragment into root (validating against schema if active!)
    If m_rootIdx < 0 Then
        Dim emptyFrag As Long: emptyFrag = ParseJsonFragment(rawClip)
        If emptyFrag < 0 Then Exit Sub
        If m_hasSchema And m_schemaRootIdx >= 0 Then
            If Not ValidateNewSubtreeForSchema(emptyFrag, m_schemaRootIdx, "$", "Cannot paste read-only field") Then Exit Sub
        End If
        PushUndoSnapshot
        m_rootIdx = emptyFrag
        m_scopeNodeIdx = emptyFrag
        ExpandSubtreeToDepth m_rootIdx, 0, 2
        AfterAstMutated m_rootIdx, True
        Exit Sub
    End If
    '
    ' Handle pasting directly onto a missing sparse cell (-) in Record Table mode (unless explicit container target)
    If explicitTargetNd < 0 And m_viewMode = jeViewTable And (Not m_tblIsObjectPropTable) And (Not m_tblIsPrimitiveArray) Then
        If m_activeViewRow >= 0 And m_activeViewRow < m_tblRowCount And m_activeCol > 0 And m_activeCol < m_tblColCount Then
            If GetTableCellNode(m_activeViewRow, m_activeCol) < 0 Then
                Dim spRowNd As Long: spRowNd = m_tblRowNodes(m_activeViewRow)
                Dim spKey As String: spKey = m_tblCols(m_activeCol).keyName
                If Not CanEditSparseCell(spRowNd, spKey) Then Exit Sub
                Dim spSchIdx As Long: spSchIdx = ResolveSchemaForChildKey(spRowNd, spKey)
                Dim spPath As String: spPath = FormatChildPathSegment(GetNodeJsonPath(spRowNd), spKey)
                Dim spFrag As Long: spFrag = ParseJsonFragment(rawClip)
                Dim cancelSp As Boolean
                RaiseEvent BeforeEdit(spPath, False, cancelSp)
                If cancelSp Then
                    If spFrag >= 0 Then FreeSubtree spFrag
                    Exit Sub
                End If
                If spFrag >= 0 Then
                    If GetNodeDepth(spRowNd) + 1 + SubtreeHeight(spFrag) > MAX_PARSE_DEPTH Then
                        FreeSubtree spFrag
                        ReportSchemaValidationError spPath, "Paste would nest deeper than " & CStr(MAX_PARSE_DEPTH) & " levels"
                        Exit Sub
                    End If
                    If Not ValidateNewSubtreeForSchema(spFrag, spSchIdx, spPath, "Cannot paste read-only field") Then Exit Sub
                    Dim spEvNew As String: spEvNew = FormatNodeValuePlain(spFrag)
                    Dim spEvType As jeNodeType: spEvType = m_nodes(spFrag).NodeType
                    PushUndoSnapshot
                    m_nodes(spFrag).keyName = spKey
                    AppendChildNode spRowNd, spFrag
                    AfterAstMutated spFrag, True
                    RaiseEvent NodeEdited(spPath, vbNullString, spEvNew, spEvType)
                Else
                    If spSchIdx >= 0 Then
                        If Not ValidateScalarEditAgainstSchema(spSchIdx, jeNull, True, rawClip, pErrMsg) Then
                            ReportSchemaValidationError spPath, pErrMsg
                            Exit Sub
                        End If
                    End If
                    PushUndoSnapshot
                    Dim spNew As Long: spNew = AllocNode(jeString)
                    m_nodes(spNew).keyName = spKey
                    AppendChildNode spRowNd, spNew
                    CoerceUserInputToNode spNew, rawClip, True, spSchIdx
                    spEvNew = FormatNodeValuePlain(spNew)
                    spEvType = m_nodes(spNew).NodeType
                    AfterAstMutated spNew, True
                    RaiseEvent NodeEdited(spPath, vbNullString, spEvNew, spEvType)
                End If
                Exit Sub
            End If
        End If
    End If
    '
    Dim targetNd As Long: targetNd = explicitTargetNd
    If targetNd < 0 Then targetNd = GetActiveNodeIndex()
    If targetNd < 0 Then
        If m_scopeNodeIdx >= 0 And m_scopeNodeIdx < m_nodeCap Then
            If m_nodes(m_scopeNodeIdx).Alive Then targetNd = m_scopeNodeIdx
        End If
        If targetNd < 0 Then targetNd = m_rootIdx
    End If
    Dim frag As Long: frag = ParseJsonFragment(rawClip)
    Dim isReplacePaste As Boolean
    isReplacePaste = Not (asChild And (m_nodes(targetNd).NodeType = jeObject Or m_nodes(targetNd).NodeType = jeArray))
    ' Keep plain scalar values as text when replacing an existing string node
    If frag >= 0 And isReplacePaste And m_nodes(targetNd).NodeType = jeString Then
        Select Case m_nodes(frag).NodeType
            Case jeNumber, jeBoolean, jeNull
                FreeSubtree frag
                frag = -1
        End Select
    End If
    Dim pasteEvPath As String, pasteEvOld As String, cancelPaste As Boolean
    Dim willReplacePaste As Boolean
    willReplacePaste = isReplacePaste And (frag >= 0 Or (m_nodes(targetNd).NodeType <> jeObject And m_nodes(targetNd).NodeType <> jeArray))
    If willReplacePaste And CanEditNodeValue(targetNd) Then
        pasteEvPath = GetNodeJsonPath(targetNd)
        pasteEvOld = FormatNodeValuePlain(targetNd)
        RaiseEvent BeforeEdit(pasteEvPath, False, cancelPaste)
        If cancelPaste Then
            If frag >= 0 Then FreeSubtree frag
            Exit Sub
        End If
    End If
    If frag < 0 Then
        ' Not valid JSON -> if target is a scalar, replace its value cleanly with clipboard text (respecting schema!)
        If m_nodes(targetNd).NodeType <> jeObject And m_nodes(targetNd).NodeType <> jeArray Then
            If Not CanEditNodeValue(targetNd) Then Exit Sub
            Dim rawTgtS As Long: rawTgtS = ResolveSchemaForNode(targetNd)
            If rawTgtS >= 0 Then
                If Not ValidateScalarEditAgainstSchema(rawTgtS, m_nodes(targetNd).NodeType, False, rawClip, pErrMsg) Then
                    ReportSchemaValidationError GetNodeJsonPath(targetNd), pErrMsg
                    Exit Sub
                End If
            End If
            PushUndoSnapshot
            CoerceUserInputToNode targetNd, rawClip, False, rawTgtS
            Dim pasteEvNew As String: pasteEvNew = FormatNodeValuePlain(targetNd)
            Dim pasteEvType As jeNodeType: pasteEvType = m_nodes(targetNd).NodeType
            AfterAstMutated targetNd, False
            RaiseEvent NodeEdited(pasteEvPath, pasteEvOld, pasteEvNew, pasteEvType)
        End If
        Exit Sub
    End If
    '
    If asChild And (m_nodes(targetNd).NodeType = jeObject Or m_nodes(targetNd).NodeType = jeArray) Then
        If GetNodeDepth(targetNd) + 1 + SubtreeHeight(frag) > MAX_PARSE_DEPTH Then
            FreeSubtree frag
            ReportSchemaValidationError GetNodeJsonPath(targetNd), "Paste would nest deeper than " & CStr(MAX_PARSE_DEPTH) & " levels"
            Exit Sub
        End If
        If Not CanAddChildToContainer(targetNd) Then
            FreeSubtree frag
            ReportSchemaValidationError GetNodeJsonPath(targetNd), "Cannot paste child (blocked by active schema)"
            Exit Sub
        End If
        Dim childKeyPaste As String
        Dim hasChildKeyPaste As Boolean
        If m_hasSchema Then
            Dim parentS As Long: parentS = ResolveSchemaForNode(targetNd)
            If parentS >= 0 Then
                If m_nodes(targetNd).NodeType = jeArray Then
                    If m_schemaNodes(parentS).ItemsSchemaIdx >= 0 Then
                        Dim arrPastePath As String: arrPastePath = GetNodeJsonPath(targetNd) & "[" & CStr(m_nodes(targetNd).ChildCount) & "]"
                        If Not ValidateNewSubtreeForSchema(frag, m_schemaNodes(parentS).ItemsSchemaIdx, arrPastePath, "Cannot paste read-only field") Then Exit Sub
                    End If
                ElseIf m_nodes(targetNd).NodeType = jeObject Then
                    Dim addBlocked As Boolean
                    If m_schemaNodes(parentS).AdditionalPropsMode = sapDisallow Then
                        addBlocked = True
                    ElseIf m_schemaNodes(parentS).AdditionalPropsMode = sapSchema Then
                        addBlocked = m_schemaNodes(m_schemaNodes(parentS).AdditionalPropsIdx).IsReadOnly
                    End If
                    If addBlocked Then
                        Dim missPasteS As Long: missPasteS = FindFirstMissingSchemaProp(targetNd, parentS)
                        If missPasteS < 0 Then
                            FreeSubtree frag
                            ReportSchemaValidationError GetNodeJsonPath(targetNd), "Object keys are locked by active schema"
                            Exit Sub
                        End If
                        childKeyPaste = m_schemaNodes(missPasteS).propKey
                        hasChildKeyPaste = True
                        Dim missPastePath As String: missPastePath = FormatChildPathSegment(GetNodeJsonPath(targetNd), childKeyPaste)
                        If Not ValidateNewSubtreeForSchema(frag, missPasteS, missPastePath, "Cannot paste read-only field") Then Exit Sub
                    Else
                        childKeyPaste = MakeUniqueKey(targetNd, "pasted", parentS)
                        hasChildKeyPaste = True
                        If m_schemaNodes(parentS).AdditionalPropsMode = sapSchema Then
                            Dim addPastePath As String: addPastePath = FormatChildPathSegment(GetNodeJsonPath(targetNd), childKeyPaste)
                            If Not ValidateNewSubtreeForSchema(frag, m_schemaNodes(parentS).AdditionalPropsIdx, addPastePath, "Cannot paste read-only field") Then Exit Sub
                        End If
                    End If
                End If
            End If
        End If
        PushUndoSnapshot
        If m_nodes(targetNd).NodeType = jeObject Then
            If Not hasChildKeyPaste Then childKeyPaste = MakeUniqueKey(targetNd, "pasted")
            m_nodes(frag).keyName = childKeyPaste
        End If
        AppendChildNode targetNd, frag
        m_nodes(targetNd).Expanded = True
        AfterAstMutated frag, True
    Else
        ' Replace targetNd value in-place (preserving KeyName if inside Object, validating schema!)
        If Not CanEditNodeValue(targetNd) Then
            FreeSubtree frag
            Exit Sub
        End If
        If GetNodeDepth(targetNd) + SubtreeHeight(frag) > MAX_PARSE_DEPTH Then
            FreeSubtree frag
            ReportSchemaValidationError pasteEvPath, "Paste would nest deeper than " & CStr(MAX_PARSE_DEPTH) & " levels"
            Exit Sub
        End If
        If m_hasSchema Then
            Dim repS As Long: repS = ResolveSchemaForNode(targetNd)
            If repS >= 0 Then
                Dim repPath As String: repPath = GetNodeJsonPath(targetNd)
                If Not ValidateAstAgainstSchema(frag, repS, repPath, pErrPath, pErrMsg) Then
                    FreeSubtree frag
                    ReportSchemaValidationError pErrPath, pErrMsg
                    Exit Sub
                End If
                If SchemaHasAnyReadOnly() Then
                    Dim fragVar As Variant
                    ExportNodeIntoVariant frag, 0, fragVar
                    If Not CheckRawVariantReadOnlyPreserved(targetNd, fragVar, repS, repPath, pErrPath, pErrMsg) Then
                        FreeSubtree frag
                        ReportSchemaValidationError pErrPath, pErrMsg
                        Exit Sub
                    End If
                End If
            End If
        End If
        pasteEvNew = FormatNodeValuePlain(frag)
        pasteEvType = m_nodes(frag).NodeType
        PushUndoSnapshot
        ReplaceNodeInPlace targetNd, frag
        RaiseEvent NodeEdited(pasteEvPath, pasteEvOld, pasteEvNew, pasteEvType)
    End If
End Sub

Private Sub CopyActiveNodeValue()
    If m_viewMode = jeViewTable And (Not m_tblIsObjectPropTable) And (Not m_tblIsPrimitiveArray) Then
        If m_activeViewRow >= 0 And m_activeViewRow < m_tblRowCount And m_activeCol > 0 And m_activeCol < m_tblColCount Then
            If GetTableCellNode(m_activeViewRow, m_activeCol) < 0 Then Exit Sub
        End If
    End If
    Dim nd As Long: nd = GetActiveNodeIndex()
    If nd < 0 Then Exit Sub
    If m_nodes(nd).NodeType = jeObject Or m_nodes(nd).NodeType = jeArray Then
        PutClipboardTextNative SerializeNode(nd, True, MaxLng(2, m_indentSpaces))
    Else
        PutClipboardTextNative FormatNodeValuePlain(nd)
    End If
End Sub

Private Sub CopyActiveSubtreeJson()
    Dim nd As Long: nd = GetActiveNodeIndex()
    If nd < 0 Then Exit Sub
    PutClipboardTextNative SerializeNode(nd, True, MaxLng(2, m_indentSpaces))
End Sub

Private Sub CopyActiveJsonPath()
    Dim p As String: p = Me.SelectedPath
    If LenB(p) = 0 And m_rootIdx >= 0 Then p = Me.ScopePath
    If LenB(p) > 0 Then PutClipboardTextNative p
End Sub

'===============================================================================
' Lazy Type Picker Popup (Click Any Type Badge -> Convert Type Safely)
'===============================================================================
Private Sub InitPopupFrame(ByVal frm As MSForms.Frame)
    With frm
        .Caption = vbNullString
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = RGB(148, 163, 184)
        .specialEffect = fmSpecialEffectFlat
        .BackColor = RGB(255, 255, 255)
        .scrollBars = fmScrollBarsNone
        .TabStop = False
    End With
End Sub

Private Sub ConfigurePopupVertScroll(ByVal frm As MSForms.Frame, ByVal totalContentH As Single)
    If totalContentH > frm.InsideHeight + 0.5! Then
        frm.scrollBars = fmScrollBarsVertical
        frm.ScrollHeight = totalContentH
    Else
        frm.scrollBars = fmScrollBarsNone
        frm.ScrollHeight = 0!
    End If
    frm.ScrollTop = 0!
End Sub

Private Sub EnsurePopupItemVisible(ByVal frm As MSForms.Frame, ByVal itemTop As Single, ByVal itemH As Single)
    If frm.scrollBars = fmScrollBarsNone Then Exit Sub
    Dim inH As Single: inH = frm.InsideHeight
    Dim curTop As Single: curTop = frm.ScrollTop
    Dim maxTop As Single: maxTop = MaxSng(0!, frm.ScrollHeight - inH)
    If itemTop < curTop Then
        frm.ScrollTop = ClampSng(itemTop, 0!, maxTop)
    ElseIf itemTop + itemH > curTop + inH Then
        frm.ScrollTop = ClampSng(itemTop + itemH - inH, 0!, maxTop)
    End If
End Sub

Private Sub BuildTypeMenuChrome()
    If m_typeMenuBuilt Or m_hostFrame Is Nothing Then Exit Sub
    Set m_typeMenuFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "TypePop", False)
    InitPopupFrame m_typeMenuFrame
    Set m_typeMenuHoverBand = m_typeMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "TypeHov", False)
    InitSolidLabel m_typeMenuHoverBand, m_hoverColor
    '
    Dim names(0 To TYPE_MENU_ITEMS - 1) As String
    names(0) = "String"
    names(1) = "Number"
    names(2) = "Boolean"
    names(3) = "Null"
    names(4) = "Object { }"
    names(5) = "Array [ ]"
    '
    Dim i As Long
    Dim rowH As Single: rowH = SnapY(19.5!)
    For i = 0 To TYPE_MENU_ITEMS - 1
        Dim curT As jeNodeType: curT = TypeMenuIndexToNodeType(i)
        Dim tTop As Single: tTop = SnapY(3! + CSng(i) * rowH)
        Set m_typeMenuBadgeBg(i) = m_typeMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "TMB_" & i, True)
        With m_typeMenuBadgeBg(i)
            .BackStyle = fmBackStyleOpaque
            .BackColor = TypeBadgeBackColor(curT)
            .BorderStyle = fmBorderStyleSingle
            .BorderColor = BlendColor(TypeBadgeBackColor(curT), TypeBadgeForeColor(curT), 0.35!)
            .Caption = vbNullString
            .Move SnapX(6!), SnapY(tTop + 3!), SnapX(28!), SnapY(13.5!)
        End With
        Set m_typeMenuBadgeTxt(i) = m_typeMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "TMT_" & i, True)
        With m_typeMenuBadgeTxt(i)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .TextAlign = fmTextAlignCenter
            .wordWrap = False
            .Caption = TypeBadgeText(curT)
            .ForeColor = TypeBadgeForeColor(curT)
            SyncLabelFont m_typeMenuBadgeTxt(i), m_fontName, 8!, True, False
            .Move SnapX(6!), SnapY(tTop + 4!), SnapX(28!), m_cellLabelHeightPt
        End With
        Set m_typeMenuLbls(i) = m_typeMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "TML_" & i, True)
        With m_typeMenuLbls(i)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .wordWrap = False
            .Caption = names(i)
            .ForeColor = m_foreColor
            SyncLabelFont m_typeMenuLbls(i), m_fontName, 8.5!, False, False
            .Move SnapX(40!), SnapY(tTop + 3.5!), SnapX(78!), m_cellLabelHeightPt
        End With
    Next i
    Set m_typeMenuOverlay = CreateHitOverlay(m_typeMenuFrame, m_ctlPrefix & "TypeHit")
    m_typeMenuBuilt = True
End Sub

Private Sub OpenTypePickerForActiveCell()
    If m_readOnly Or m_activeViewRow < 0 Then Exit Sub
    Dim nd As Long: nd = GetActiveNodeIndex()
    If nd < 0 Then Exit Sub
    EnsureRowVisible m_activeViewRow
    EnsureColVisible m_activeCol
    Dim rTop As Single: rTop = GetRowTopPt(m_activeViewRow, m_renderedFirstRow, m_bodyFrame.ScrollTop)
    Dim hostX As Single: hostX = m_bodyFrame.Left + GetColLeftPt(m_activeCol) - m_bodyFrame.ScrollLeft
    Dim hostY As Single: hostY = m_bodyFrame.Top + (rTop - m_bodyFrame.ScrollTop) + m_rowHeight
    OpenTypePickerAt nd, hostX, hostY
End Sub

Private Function TypeMenuIndexToNodeType(ByVal itemIdx As Long) As jeNodeType
    Select Case itemIdx
        Case 0: TypeMenuIndexToNodeType = jeString
        Case 1: TypeMenuIndexToNodeType = jeNumber
        Case 2: TypeMenuIndexToNodeType = jeBoolean
        Case 3: TypeMenuIndexToNodeType = jeNull
        Case 4: TypeMenuIndexToNodeType = jeObject
        Case Else: TypeMenuIndexToNodeType = jeArray
    End Select
End Function

Private Sub OpenTypePickerAt(ByVal nodeIdx As Long, ByVal hostX As Single, ByVal hostY As Single)
    If Not CanChangeNodeType(nodeIdx) Then Exit Sub
    CloseContextMenu
    CloseEnumMenu
    BuildTypeMenuChrome
    m_typeMenuNodeIdx = nodeIdx
    m_typeMenuHoverIdx = -1
    '
    Dim schIdx As Long: schIdx = ResolveSchemaForNode(nodeIdx)
    Dim ti As Long
    For ti = 0 To TYPE_MENU_ITEMS - 1
        Dim tCand As jeNodeType: tCand = TypeMenuIndexToNodeType(ti)
        Dim isOk As Boolean: isOk = IsTypeAllowedBySchema(schIdx, tCand)
        m_typeMenuAllowed(ti) = isOk
        m_typeMenuLbls(ti).ForeColor = IIf(isOk, m_foreColor, RGB(148, 163, 184))
    Next ti
    '
    Dim popW As Single: popW = SnapX(126!)
    Dim rowH As Single: rowH = SnapY(19.5!)
    Dim padY As Single: padY = SnapY(3!)
    Dim popH As Single: popH = SnapY(padY * 2! + CSng(TYPE_MENU_ITEMS) * rowH)
    Dim maxX As Single: maxX = MaxSng(2!, m_hostFrame.InsideWidth - popW - 4!)
    Dim maxY As Single: maxY = MaxSng(2!, m_hostFrame.InsideHeight - popH - 4!)
    Dim px As Single: px = ClampSng(hostX, 2!, maxX)
    Dim py As Single: py = hostY
    If py > maxY Then py = hostY - popH - m_rowHeight
    py = ClampSng(py, 2!, maxY)
    '
    m_typeMenuFrame.Move SnapX(px), SnapY(py), popW, popH
    m_typeMenuOverlay.Move 0!, 0!, popW, popH
    m_typeMenuHoverBand.Visible = False
    m_typeMenuOverlay.ZOrder 0
    m_typeMenuFrame.Visible = True
    m_typeMenuFrame.ZOrder 0
    m_typeMenuOpen = True
End Sub

Private Sub SetTypeMenuHoverIdx(ByVal newIdx As Long)
    If newIdx < 0 Or newIdx >= TYPE_MENU_ITEMS Then
        newIdx = -1
    ElseIf Not m_typeMenuAllowed(newIdx) Then
        newIdx = -1
    End If
    If newIdx = m_typeMenuHoverIdx Then Exit Sub
    m_typeMenuHoverIdx = newIdx
    If Not m_typeMenuBuilt Or m_typeMenuHoverBand Is Nothing Then Exit Sub
    If newIdx >= 0 Then
        Dim rowH As Single: rowH = SnapY(19.5!)
        Dim padY As Single: padY = SnapY(3!)
        m_typeMenuHoverBand.Move SnapX(2!), SnapY(padY + CSng(newIdx) * rowH), m_typeMenuFrame.InsideWidth - SnapX(4!), rowH
        m_typeMenuHoverBand.Visible = True
    Else
        m_typeMenuHoverBand.Visible = False
    End If
End Sub

Private Sub MoveTypeMenuHoverStep(ByVal stepDir As Long)
    Dim tries As Long
    Dim idx As Long: idx = m_typeMenuHoverIdx
    For tries = 1 To TYPE_MENU_ITEMS
        If idx < 0 Then
            idx = IIf(stepDir > 0, 0, TYPE_MENU_ITEMS - 1)
        Else
            idx = (idx + stepDir + TYPE_MENU_ITEMS) Mod TYPE_MENU_ITEMS
        End If
        If m_typeMenuAllowed(idx) Then
            SetTypeMenuHoverIdx idx
            Exit Sub
        End If
    Next tries
End Sub

Private Sub CloseTypeMenu()
    If Not m_typeMenuOpen Then Exit Sub
    m_typeMenuOpen = False
    m_typeMenuHoverIdx = -1
    If Not m_typeMenuHoverBand Is Nothing Then m_typeMenuHoverBand.Visible = False
    If Not m_typeMenuFrame Is Nothing Then m_typeMenuFrame.Visible = False
End Sub

Private Sub ExecuteTypePick(ByVal itemIdx As Long)
    Dim nd As Long: nd = m_typeMenuNodeIdx
    CloseTypeMenu
    If Not CanChangeNodeType(nd) Or itemIdx < 0 Or itemIdx >= TYPE_MENU_ITEMS Then Exit Sub
    If Not m_nodes(nd).Alive Then Exit Sub
    If Not m_typeMenuAllowed(itemIdx) Then Exit Sub
    Dim newT As jeNodeType: newT = TypeMenuIndexToNodeType(itemIdx)
    If m_nodes(nd).NodeType = newT Then Exit Sub
    Dim cancelEd As Boolean
    RaiseEvent BeforeEdit(GetNodeJsonPath(nd), False, cancelEd)
    If cancelEd Then Exit Sub
    '
    ' When a schema is active, build & validate candidate before mutating/pushing Undo
    Dim candNd As Long: candNd = -1
    If m_hasSchema Then
        Dim tpSchIdx As Long: tpSchIdx = ResolveSchemaForNode(nd)
        If tpSchIdx >= 0 Then
            Dim tpPath As String: tpPath = GetNodeJsonPath(nd)
            Dim tpErrP As String, tpErrM As String
            Dim tpHasRo As Boolean: tpHasRo = SchemaHasAnyReadOnly()
            If tpHasRo Then
                If FindReadOnlyFieldInSubtree(nd, tpSchIdx, tpPath, tpErrP, tpErrM) Then
                    ReportSchemaValidationError tpErrP, "Cannot change type of container holding read-only field"
                    Exit Sub
                End If
            End If
            candNd = DuplicateNodeSubtree(nd, 0)
            Dim candValid As Boolean
            If candNd >= 0 Then
                ConvertNodeType candNd, newT
                candValid = ValidateAstAgainstSchema(candNd, tpSchIdx, tpPath, tpErrP, tpErrM)
            End If
            If Not candValid Then
                If candNd >= 0 Then FreeSubtree candNd
                candNd = BuildNodeFromSchemaWithType(tpSchIdx, m_nodes(nd).keyName, newT, 0)
                If Not ValidateAstAgainstSchema(candNd, tpSchIdx, tpPath, tpErrP, tpErrM) Then
                    FreeSubtree candNd
                    ReportSchemaValidationError tpErrP, tpErrM
                    Exit Sub
                End If
            End If
            If tpHasRo Then
                If FindReadOnlyFieldInSubtree(candNd, tpSchIdx, tpPath, tpErrP, tpErrM) Then
                    FreeSubtree candNd
                    ReportSchemaValidationError tpErrP, "Cannot create read-only field via type change"
                    Exit Sub
                End If
            End If
        End If
    End If
    '
    PushUndoSnapshot
    Dim tpEvPath As String: tpEvPath = GetNodeJsonPath(nd)
    Dim oldV As String: oldV = FormatNodeValuePlain(nd)
    Dim newV As String
    If candNd >= 0 Then
        newV = FormatNodeValuePlain(candNd)
        ReplaceNodeInPlace nd, candNd
    Else
        Dim prevScopePath As String: prevScopePath = Me.ScopePath
        If IsNodeAncestorOrSame(nd, m_scopeNodeIdx) Then
            ClearTableViewState
            If newT <> jeObject And newT <> jeArray Then m_scopeNodeIdx = m_rootIdx
        End If
        ConvertNodeType nd, newT
        newV = FormatNodeValuePlain(nd)
        AfterAstMutated nd, True
        If StrComp(prevScopePath, Me.ScopePath, vbBinaryCompare) <> 0 Then
            RaiseEvent ViewModeChanged(m_viewMode, Me.ScopePath)
        End If
    End If
    RaiseEvent NodeEdited(tpEvPath, oldV, newV, newT)
End Sub

'===============================================================================
' Lazy Enum Picker Popup (Schema-Driven Allowed Values Dropdown)
'===============================================================================
Private Sub BuildEnumMenuChrome()
    If m_enumMenuBuilt Or m_hostFrame Is Nothing Then Exit Sub
    Set m_enumMenuFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "EnumPop", False)
    InitPopupFrame m_enumMenuFrame
    Set m_enumMenuHoverBand = m_enumMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "EnumHov", False)
    InitSolidLabel m_enumMenuHoverBand, m_hoverColor
    Set m_enumMenuOverlay = CreateHitOverlay(m_enumMenuFrame, m_ctlPrefix & "EnumHit")
    m_enumMenuLblCap = 0
    m_enumMenuBuilt = True
End Sub

Private Sub EnsureEnumMenuLabels(ByVal needCnt As Long)
    If needCnt <= m_enumMenuLblCap Or Not m_enumMenuBuilt Or m_enumMenuFrame Is Nothing Then Exit Sub
    Dim oldCap As Long: oldCap = m_enumMenuLblCap
    Dim newCap As Long: newCap = MinLng(MaxLng(needCnt, oldCap * 2), ENUM_MENU_MAX_ITEMS)
    If newCap < 16 Then newCap = 16
    If newCap > ENUM_MENU_MAX_ITEMS Then newCap = ENUM_MENU_MAX_ITEMS
    If newCap <= oldCap Then Exit Sub
    ReDim Preserve m_enumMenuLbls(0 To newCap - 1)
    Dim i As Long
    For i = oldCap To newCap - 1
        Set m_enumMenuLbls(i) = m_enumMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "EnumL_" & i, False)
        With m_enumMenuLbls(i)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .wordWrap = False
            .ForeColor = m_foreColor
            SyncLabelFont m_enumMenuLbls(i), m_fontName, 8.5!, False, False
        End With
    Next i
    m_enumMenuLblCap = newCap
End Sub

Private Sub OpenEnumPickerForActiveCell(ByVal nodeIdx As Long _
                                      , ByVal parentIdx As Long _
                                      , ByVal fieldKey As String _
                                      , ByVal isSparse As Boolean _
                                      , ByVal schemaIdx As Long)
    If m_readOnly Or m_activeViewRow < 0 Or schemaIdx < 0 Then Exit Sub
    If m_schemaNodes(schemaIdx).EnumCount <= 0 Then Exit Sub
    EnsureRowVisible m_activeViewRow
    EnsureColVisible m_activeCol
    Dim rTop As Single: rTop = GetRowTopPt(m_activeViewRow, m_renderedFirstRow, m_bodyFrame.ScrollTop)
    Dim hostX As Single: hostX = m_bodyFrame.Left + GetColLeftPt(m_activeCol) - m_bodyFrame.ScrollLeft
    Dim hostY As Single: hostY = m_bodyFrame.Top + (rTop - m_bodyFrame.ScrollTop) + m_rowHeight
    OpenEnumPickerAt nodeIdx, parentIdx, fieldKey, isSparse, schemaIdx, hostX, hostY
End Sub

Private Sub OpenEnumPickerAt(ByVal nodeIdx As Long _
                           , ByVal parentIdx As Long _
                           , ByVal fieldKey As String _
                           , ByVal isSparse As Boolean _
                           , ByVal schemaIdx As Long _
                           , ByVal hostX As Single _
                           , ByVal hostY As Single)
    If m_readOnly Or schemaIdx < 0 Or m_hostFrame Is Nothing Then Exit Sub
    Dim cnt As Long: cnt = MinLng(m_schemaNodes(schemaIdx).EnumCount, ENUM_MENU_MAX_ITEMS)
    If cnt <= 0 Then Exit Sub
    CloseContextMenu
    CloseTypeMenu
    BuildEnumMenuChrome
    EnsureEnumMenuLabels cnt
    '
    m_enumMenuNodeIdx = nodeIdx
    m_enumMenuParentIdx = parentIdx
    m_enumMenuFieldKey = fieldKey
    m_enumMenuIsSparse = isSparse
    m_enumMenuSchemaIdx = schemaIdx
    m_enumMenuItemCount = cnt
    m_enumMenuHoverIdx = -1
    '
    Dim curCompact As String
    Dim curIsNum As Boolean, curNumVal As Double, curIsDec As Boolean
    If nodeIdx >= 0 And nodeIdx < m_nodeCap Then
        If m_nodes(nodeIdx).Alive Then
            curCompact = SerializeNodeCanonical(nodeIdx)
            curIsNum = (m_nodes(nodeIdx).NodeType = jeNumber)
            curNumVal = m_nodes(nodeIdx).numVal
            curIsDec = m_nodes(nodeIdx).IsExactDecimal
        End If
    End If
    '
    Dim itemH As Single: itemH = SnapY(18.75!)
    Dim maxCapW As Single: maxCapW = 96!
    Dim i As Long, cw As Single
    For i = 0 To cnt - 1
        cw = MeasureTextWidth(m_schemaNodes(schemaIdx).EnumDisplay(i), 8.5!, False)
        If cw > maxCapW Then maxCapW = cw
        If maxCapW >= 236! Then Exit For
    Next i
    '
    Dim hostInW As Single: hostInW = m_hostFrame.InsideWidth
    Dim hostInH As Single: hostInH = m_hostFrame.InsideHeight
    Dim maxFitW As Single: maxFitW = MaxSng(80!, hostInW - 4!)
    Dim popW As Single: popW = SnapX(ClampSng(maxCapW + 24!, MinSng(112!, maxFitW), MinSng(260!, maxFitW)))
    Dim totalContentH As Single: totalContentH = SnapY(6! + CSng(cnt) * itemH)
    Dim maxFitH As Single: maxFitH = MaxSng(SnapY(32!), MinSng(SnapY(200!), hostInH - 4!))
    Dim popH As Single: popH = SnapY(MinSng(totalContentH + 2!, maxFitH))
    '
    Dim px As Single: px = SnapX(ClampSng(hostX, 2!, MaxSng(2!, hostInW - popW - 2!)))
    Dim maxY As Single: maxY = MaxSng(2!, hostInH - popH - 2!)
    Dim py As Single: py = hostY
    If py > maxY Then py = hostY - popH - m_rowHeight
    py = SnapY(ClampSng(py, 2!, maxY))
    '
    m_enumMenuFrame.BackColor = RGB(255, 255, 255)
    m_enumMenuFrame.Move px, py, popW, popH
    ConfigurePopupVertScroll m_enumMenuFrame, totalContentH
    '
    Dim inW As Single: inW = MaxSng(48!, m_enumMenuFrame.InsideWidth)
    Dim txtOffY As Single: txtOffY = SnapY(MaxSng(1.5!, (itemH - 11.25!) / 2!))
    Dim initSel As Long: initSel = -1
    For i = 0 To m_enumMenuLblCap - 1
        If i < cnt Then
            Dim isCur As Boolean
            If LenB(curCompact) > 0 Then
                isCur = MatchesSchemaEnumItem(schemaIdx, i, curCompact, curIsNum, curNumVal, curIsDec)
            Else
                isCur = False
            End If
            If isCur And initSel < 0 Then initSel = i
            With m_enumMenuLbls(i)
                .Visible = True
                .Caption = m_schemaNodes(schemaIdx).EnumDisplay(i)
                .ForeColor = IIf(isCur, m_selectionColor, m_foreColor)
                SetFontBoldSafe .Font, isCur
                .Move SnapX(8!), SnapY(3! + CSng(i) * itemH + txtOffY), MaxSng(24!, inW - SnapX(14!)), m_cellLabelHeightPt
            End With
        Else
            m_enumMenuLbls(i).Visible = False
        End If
    Next i
    '
    m_enumMenuHoverBand.Visible = False
    m_enumMenuOverlay.Move 0!, 0!, inW, MaxSng(m_enumMenuFrame.InsideHeight, totalContentH)
    m_enumMenuOverlay.ZOrder 0
    m_enumMenuFrame.Visible = True
    m_enumMenuFrame.ZOrder 0
    m_enumMenuOpen = True
    If initSel >= 0 Then SetEnumMenuHoverIdx initSel, True
End Sub

Private Sub SetEnumMenuHoverIdx(ByVal newIdx As Long, Optional ByVal ensureVisible As Boolean = False)
    If newIdx < 0 Or newIdx >= m_enumMenuItemCount Then newIdx = -1
    If newIdx = m_enumMenuHoverIdx Then Exit Sub
    m_enumMenuHoverIdx = newIdx
    If Not m_enumMenuBuilt Or m_enumMenuHoverBand Is Nothing Then Exit Sub
    If newIdx >= 0 Then
        Dim itemH As Single: itemH = SnapY(18.75!)
        Dim inW As Single: inW = MaxSng(48!, m_enumMenuFrame.InsideWidth)
        Dim iTop As Single: iTop = SnapY(3! + CSng(newIdx) * itemH)
        m_enumMenuHoverBand.Move SnapX(2!), iTop, MaxSng(20!, inW - SnapX(4!)), itemH
        If Not m_enumMenuHoverBand.Visible Then m_enumMenuHoverBand.Visible = True
        If ensureVisible Then EnsurePopupItemVisible m_enumMenuFrame, iTop, itemH
    Else
        If m_enumMenuHoverBand.Visible Then m_enumMenuHoverBand.Visible = False
    End If
End Sub

Private Sub MoveEnumMenuHoverStep(ByVal stepDir As Long)
    If m_enumMenuItemCount <= 0 Then Exit Sub
    Dim nextIdx As Long
    If m_enumMenuHoverIdx < 0 Then
        nextIdx = IIf(stepDir > 0, 0, m_enumMenuItemCount - 1)
    Else
        nextIdx = (m_enumMenuHoverIdx + stepDir + m_enumMenuItemCount) Mod m_enumMenuItemCount
    End If
    SetEnumMenuHoverIdx nextIdx, True
End Sub

Private Sub CloseEnumMenu()
    If Not m_enumMenuOpen Then Exit Sub
    m_enumMenuOpen = False
    m_enumMenuHoverIdx = -1
    If Not m_enumMenuHoverBand Is Nothing Then m_enumMenuHoverBand.Visible = False
    If Not m_enumMenuFrame Is Nothing Then m_enumMenuFrame.Visible = False
End Sub

Private Sub ExecuteEnumPick(ByVal itemIdx As Long)
    Dim nd As Long: nd = m_enumMenuNodeIdx
    Dim pNd As Long: pNd = m_enumMenuParentIdx
    Dim fKey As String: fKey = m_enumMenuFieldKey
    Dim isSp As Boolean: isSp = m_enumMenuIsSparse
    Dim sIdx As Long: sIdx = m_enumMenuSchemaIdx
    CloseEnumMenu
    If m_readOnly Or sIdx < 0 Or sIdx >= m_schemaCount Then Exit Sub
    If itemIdx < 0 Or itemIdx >= m_schemaNodes(sIdx).EnumCount Then Exit Sub
    '
    Dim chosenJson As String: chosenJson = m_schemaNodes(sIdx).EnumJson(itemIdx)
    Dim jPath As String
    Dim oldVal As String
    If isSp Then
        If Not CanEditSparseCell(pNd, fKey) Then Exit Sub
        jPath = FormatChildPathSegment(GetNodeJsonPath(pNd), fKey)
    Else
        If nd < 0 Or nd >= m_nodeCap Then Exit Sub
        If Not m_nodes(nd).Alive Or Not CanEditNodeValue(nd) Then Exit Sub
        jPath = GetNodeJsonPath(nd)
        oldVal = FormatNodeValuePlain(nd)
        Dim curCan As String: curCan = SerializeNodeCanonical(nd)
        If MatchesSchemaEnumItem(sIdx, itemIdx, curCan, (m_nodes(nd).NodeType = jeNumber), m_nodes(nd).numVal, m_nodes(nd).IsExactDecimal) Then Exit Sub
    End If
    '
    Dim cancelEd As Boolean
    RaiseEvent BeforeEdit(jPath, False, cancelEd)
    If cancelEd Then Exit Sub
    '
    Dim frag As Long: frag = ParseJsonFragment(chosenJson)
    If frag < 0 Then Exit Sub
    Dim epEvNew As String: epEvNew = FormatNodeValuePlain(frag)
    Dim epEvType As jeNodeType: epEvType = m_nodes(frag).NodeType
    PushUndoSnapshot
    Dim focusNd As Long: focusNd = frag
    If isSp Then
        m_nodes(frag).keyName = fKey
        AppendChildNode pNd, frag
        AfterAstMutated focusNd, True
    Else
        ReplaceNodeInPlace nd, frag
    End If
    RaiseEvent NodeEdited(jPath, oldVal, epEvNew, epEvType)
End Sub

'===============================================================================
' Lazy Right-Click Context Menu (0 Controls Allocated Until First Right-Click)
'===============================================================================
Private Sub BuildContextMenuChrome()
    If m_ctxBuilt Or m_hostFrame Is Nothing Then Exit Sub
    Set m_ctxMenuFrame = m_hostFrame.Controls.Add(PROG_FRAME, m_ctlPrefix & "CtxMenu", False)
    InitPopupFrame m_ctxMenuFrame
    Set m_ctxHoverBand = m_ctxMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "CtxHov", False)
    InitSolidLabel m_ctxHoverBand, m_hoverColor
    '
    Dim i As Long
    For i = 0 To CTX_MENU_MAX_ITEMS - 1
        Set m_ctxSepLines(i) = m_ctxMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "CtxSep_" & i, False)
        InitSolidLabel m_ctxSepLines(i), m_gridLineColor
        Set m_ctxItemLbls(i) = m_ctxMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "CtxItm_" & i, False)
        With m_ctxItemLbls(i)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .wordWrap = False
            SyncLabelFont m_ctxItemLbls(i), m_fontName, 8.25!, False, False
        End With
        Set m_ctxShortLbls(i) = m_ctxMenuFrame.Controls.Add(PROG_LABEL, m_ctlPrefix & "CtxSh_" & i, False)
        With m_ctxShortLbls(i)
            .BackStyle = fmBackStyleTransparent
            .BorderStyle = fmBorderStyleNone
            .TextAlign = fmTextAlignRight
            .wordWrap = False
            .ForeColor = m_footerForeColor
            SyncLabelFont m_ctxShortLbls(i), m_fontName, 7.75!, False, False
        End With
    Next i
    Set m_ctxMenuOverlay = CreateHitOverlay(m_ctxMenuFrame, m_ctlPrefix & "CtxHit")
    m_ctxBuilt = True
End Sub

Private Sub AddCtxItem(ByVal actKey As String _
                     , ByVal cap As String _
                     , ByVal shortTxt As String _
                     , Optional ByVal beginGrp As Boolean = False _
                     , Optional ByVal isEnabled As Boolean = True)
    If m_ctxItemCount >= CTX_MENU_MAX_ITEMS Then Exit Sub
    With m_ctxItems(m_ctxItemCount)
        .ActionKey = actKey
        .Caption = cap
        .ShortcutText = shortTxt
        .BeginGroup = (beginGrp And m_ctxItemCount > 0)
        .Enabled = isEnabled
    End With
    m_ctxItemCount = m_ctxItemCount + 1
End Sub

Private Function FormatFilterPreviewText(ByVal rawText As String, ByVal isBlank As Boolean) As String
    If isBlank Or LenB(rawText) = 0 Then
        FormatFilterPreviewText = "(Blanks)"
    ElseIf Len(rawText) > 20 Then
        FormatFilterPreviewText = """" & Left$(rawText, 18) & "..."""
    Else
        FormatFilterPreviewText = """" & rawText & """"
    End If
End Function

Private Sub AppendSmartFilterClearCtxItems(ByVal hitCol As Long, ByRef grpPending As Boolean)
    Dim thisColFlt As Boolean
    Dim tblFltCnt As Long
    If m_viewMode = jeViewTable Then
        tblFltCnt = m_tblColFilterCount
        If hitCol >= 0 And hitCol < m_tblColCount Then
            thisColFlt = IsTableColFiltered(hitCol)
        End If
    End If
    Dim hasSearch As Boolean: hasSearch = (LenB(Trim$(m_searchFilter)) > 0)
    Dim otherColCnt As Long: otherColCnt = tblFltCnt - IIf(thisColFlt, 1, 0)
    Dim totalFlts As Long: totalFlts = tblFltCnt + IIf(hasSearch, 1, 0)
    '
    If thisColFlt And (otherColCnt > 0 Or hasSearch) Then
        AddCtxItem "flt_clr_col", "Clear Column Filter", vbNullString, grpPending, True
        grpPending = False
        AddCtxItem "flt_clr", "Clear All Filters", "Esc", False, True
    ElseIf thisColFlt Then
        AddCtxItem "flt_clr_col", "Clear Filter", "Esc", grpPending, True
        grpPending = False
    ElseIf totalFlts > 1 Then
        AddCtxItem "flt_clr", "Clear All Filters", "Esc", grpPending, True
        grpPending = False
    ElseIf totalFlts = 1 Then
        AddCtxItem "flt_clr", "Clear Filter", "Esc", grpPending, True
        grpPending = False
    End If
End Sub

Private Function PrepareContextMenu(ByVal isHeader As Boolean _
                                    , ByVal targetRow As Long _
                                    , ByVal targetCol As Long _
                                    , ByVal targetNode As Long _
                                    , ByVal targetPath As String) As Boolean
    If Not m_enableContextMenu Or m_hostFrame Is Nothing Then Exit Function
    CloseTypeMenu
    CloseEnumMenu
    CancelActiveEdit True
    BuildContextMenuChrome
    m_ctxItemCount = 0
    m_ctxHoverIdx = -1
    m_ctxIsHeader = isHeader
    m_ctxTargetRow = targetRow
    m_ctxTargetCol = targetCol
    m_ctxTargetNode = targetNode
    m_ctxTargetPath = targetPath
    PrepareContextMenu = True
End Function

Private Sub OpenHeaderContextMenu(ByVal hitCol As Long, ByVal hostX As Single, ByVal hostY As Single)
    Dim scNd As Long: scNd = IIf(m_scopeNodeIdx >= 0, m_scopeNodeIdx, m_rootIdx)
    If Not PrepareContextMenu(True, -1, hitCol, scNd, Me.ScopePath) Then Exit Sub
    '
    Dim fltGrp As Boolean: fltGrp = True
    If m_viewMode = jeViewTable Then
        If hitCol >= 0 And hitCol < m_tblColCount Then
            AddCtxItem "sort_asc", "Sort Ascending", vbNullString, False, True
            AddCtxItem "sort_desc", "Sort Descending", vbNullString, False, True
            Dim sRuleIdx As Long: sRuleIdx = GetTableSortRuleIndex(hitCol)
            If m_tblSortCount > 0 And sRuleIdx < 0 Then
                AddCtxItem "sort_add_asc", "Add to Multi-Sort (Asc)", "Shift+Click", False, True
            ElseIf m_tblSortCount > 1 And sRuleIdx >= 0 Then
                AddCtxItem "sort_rem_col", "Remove Column Sort", vbNullString, False, True
            End If
        End If
        If m_tblSortCount > 0 Then
            AddCtxItem "sort_clr", IIf(m_tblSortCount > 1, "Clear All Sorts", "Clear Sort"), vbNullString, False, True
        End If
        '
        AppendSmartFilterClearCtxItems hitCol, fltGrp
        '
        Dim fitGrp As Boolean: fitGrp = True
        If hitCol >= 0 And hitCol < m_tblColCount Then
            AddCtxItem "autofit_col", "AutoFit Column", vbNullString, fitGrp, True
            fitGrp = False
        End If
        AddCtxItem "autofit_all", "AutoFit All Columns", vbNullString, fitGrp, True
        '
        If hitCol >= 0 And hitCol < m_tblColCount And m_tblRowCount > 0 Then
            AddCtxItem "copy_col", "Copy Column Values", vbNullString, True, True
        End If
    ElseIf m_viewMode = jeViewTree Then
        If hitCol >= 0 And hitCol <= 2 Then
            AddCtxItem "autofit_col", "AutoFit Column", vbNullString, False, True
        End If
        AddCtxItem "autofit_all", "AutoFit All Columns", vbNullString, False, True
        '
        AddCtxItem "exp_all", "Expand All", vbNullString, True, (m_rootIdx >= 0)
        AddCtxItem "col_all", "Collapse All", vbNullString, False, (m_rootIdx >= 0)
        If m_rootIdx >= 0 Then
            If m_nodes(m_rootIdx).NodeType = jeObject And m_nodes(m_rootIdx).ChildCount > 1 And Not m_readOnly And Not IsNodeReadOnlyBySchema(m_rootIdx) Then
                AddCtxItem "sort_root_asc", "Sort Root Keys A -> Z", vbNullString, True, True
                AddCtxItem "sort_root_desc", "Sort Root Keys Z -> A", vbNullString, False, True
            End If
        End If
        '
        AppendSmartFilterClearCtxItems -1, fltGrp
    End If
    '
    If Me.CanUndo Or Me.CanRedo Then
        AddCtxItem "undo", "Undo", "Ctrl+Z", True, Me.CanUndo
        AddCtxItem "redo", "Redo", "Ctrl+Y", False, Me.CanRedo
    End If
    '
    ShowContextMenuAtHostPos hostX, hostY
End Sub

Private Sub OpenBreadcrumbContextMenu(ByVal hostX As Single, ByVal hostY As Single)
    Dim scNd As Long: scNd = IIf(m_scopeNodeIdx >= 0, m_scopeNodeIdx, m_rootIdx)
    If Not PrepareContextMenu(False, m_activeViewRow, m_activeCol, scNd, Me.SelectedPath) Then Exit Sub
    '
    AddCtxItem "copy_path", "Copy JSONPath", "Ctrl+Shift+P", False, (m_rootIdx >= 0)
    AddCtxItem "copy_scope_json", "Copy Scope JSON", vbNullString, False, (m_ctxTargetNode >= 0)
    If m_viewMode = jeViewTree And m_rootIdx >= 0 Then
        AddCtxItem "switch_table", "Open in Table View", "Ctrl+T", True, True
    ElseIf m_viewMode = jeViewTable And m_rootIdx >= 0 Then
        AddCtxItem "switch_tree", "Open in Tree View", "Ctrl+T", True, True
    End If
    If m_scopeNodeIdx <> m_rootIdx And m_scopeNodeIdx >= 0 Then
        AddCtxItem "nav_up", "Navigate Up One Level", "Alt+Left", True, True
        AddCtxItem "nav_root", "Go to Root ($)", vbNullString, False, True
    End If
    Dim fltGrp As Boolean: fltGrp = True
    AppendSmartFilterClearCtxItems -1, fltGrp
    '
    ShowContextMenuAtHostPos hostX, hostY
End Sub

Private Sub OpenContextMenuAt(ByVal hostX As Single _
                            , ByVal hostY As Single _
                            , Optional ByVal IsEmptyArea As Boolean = False)
    If IsEmptyArea Then
        Dim scNd As Long: scNd = IIf(m_scopeNodeIdx >= 0, m_scopeNodeIdx, m_rootIdx)
        If Not PrepareContextMenu(False, -1, -1, scNd, Me.ScopePath) Then Exit Sub
        '
        Dim empFltGrp As Boolean: empFltGrp = False
        AppendSmartFilterClearCtxItems -1, empFltGrp
        If m_viewMode = jeViewTable And m_tblSortCount > 0 Then
            AddCtxItem "sort_clr", IIf(m_tblSortCount > 1, "Clear All Sorts", "Clear Sort"), vbNullString, (m_ctxItemCount > 0), True
        End If
        If Not m_readOnly Then
            Dim addCap As String
            If m_viewMode = jeViewTable Then
                addCap = IIf(m_tblIsObjectPropTable, "Add Property", "Append Row")
            Else
                addCap = "Add Child Property"
            End If
            Dim canAddEmpty As Boolean: canAddEmpty = (m_rootIdx < 0) Or CanAddChildToContainer(scNd)
            AddCtxItem "add_child", addCap, "Ins", (m_ctxItemCount > 0), canAddEmpty
            AddCtxItem "paste_json", "Paste JSON", "Ctrl+V", False, canAddEmpty
        End If
        If m_viewMode = jeViewTree And m_rootIdx >= 0 Then
            AddCtxItem "exp_all", "Expand All", vbNullString, (m_ctxItemCount > 0), True
            AddCtxItem "col_all", "Collapse All", vbNullString, False, True
        End If
        AddCtxItem "undo", "Undo", "Ctrl+Z", (m_ctxItemCount > 0), Me.CanUndo
        AddCtxItem "redo", "Redo", "Ctrl+Y", False, Me.CanRedo
        ShowContextMenuAtHostPos hostX, hostY
        Exit Sub
    End If
    '
    If Not PrepareContextMenu(False, m_activeViewRow, m_activeCol, GetActiveNodeIndex(), Me.SelectedPath) Then Exit Sub
    '
    Dim nd As Long: nd = m_ctxTargetNode
    Dim hasNd As Boolean: hasNd = (nd >= 0)
    Dim isCont As Boolean, isObj As Boolean, isArr As Boolean, isObjChild As Boolean, isNotRoot As Boolean
    If hasNd Then
        Dim nt As jeNodeType: nt = m_nodes(nd).NodeType
        isObj = (nt = jeObject)
        isArr = (nt = jeArray)
        isCont = (isObj Or isArr)
        isNotRoot = (nd <> m_rootIdx)
        If m_nodes(nd).parentIdx >= 0 Then
            isObjChild = (m_nodes(m_nodes(nd).parentIdx).NodeType = jeObject)
        End If
    End If
    '
    If m_viewMode = jeViewTable And m_ctxTargetRow >= 0 And m_ctxTargetRow < m_tblRowCount Then
        Dim rowNd As Long: rowNd = m_tblRowNodes(m_ctxTargetRow)
        Dim cellNd As Long: cellNd = GetTableCellNode(m_ctxTargetRow, m_ctxTargetCol)
        Dim isRecordTbl As Boolean: isRecordTbl = (Not m_tblIsObjectPropTable) And (Not m_tblIsPrimitiveArray)
        Dim cellIsCont As Boolean
        If cellNd >= 0 Then
            cellIsCont = (m_nodes(cellNd).NodeType = jeObject Or m_nodes(cellNd).NodeType = jeArray)
        End If
        Dim isIdxCol As Boolean
        If m_ctxTargetCol >= 0 And m_ctxTargetCol < m_tblColCount Then
            isIdxCol = m_tblCols(m_ctxTargetCol).IsIndexCol
        End If
        '
        ' Edit & Drill-Down
        If (Not isIdxCol) And (Not cellIsCont) Then
            Dim canEdTblCell As Boolean
            If cellNd >= 0 Then
                canEdTblCell = CanEditNodeValue(cellNd)
            ElseIf isRecordTbl And m_ctxTargetCol > 0 And m_ctxTargetCol < m_tblColCount Then
                canEdTblCell = CanEditSparseCell(rowNd, m_tblCols(m_ctxTargetCol).keyName)
            End If
            AddCtxItem "edit_val", "Edit Cell", "F2", False, canEdTblCell
        End If
        If m_tblIsObjectPropTable And m_ctxTargetCol = 0 Then
            AddCtxItem "edit_key", "Rename Key", vbNullString, False, CanRenameNodeKey(rowNd)
        End If
        If cellNd >= 0 And Not isIdxCol Then
            AddCtxItem "change_type", "Change Type...", vbNullString, False, CanChangeNodeType(cellNd)
        End If
        If cellIsCont And cellNd >= 0 Then
            AddCtxItem "open_table", "Drill Into Table", "Enter", False, True
        End If
        If m_scopeNodeIdx <> m_rootIdx And m_scopeNodeIdx >= 0 Then
            AddCtxItem "nav_up", "Navigate Up One Level", "Alt+Left", False, True
        End If
        '
        ' Quick Value Filtering (matching CustomListBox!)
        Dim tFltGrp As Boolean: tFltGrp = True
        If m_ctxTargetCol >= 0 And m_ctxTargetCol < m_tblColCount And Not isIdxCol Then
            Dim fBlk As Boolean
            Dim fTxt As String: fTxt = GetTableCellFilterText(rowNd, m_ctxTargetCol, fBlk)
            Dim fPrev As String: fPrev = FormatFilterPreviewText(fTxt, fBlk)
            AddCtxItem "flt_eq", "Filter to " & fPrev, vbNullString, tFltGrp, True
            tFltGrp = False
            AddCtxItem "flt_ne", "Exclude " & fPrev, vbNullString, False, True
        End If
        AppendSmartFilterClearCtxItems m_ctxTargetCol, tFltGrp
        If m_tblSortCount > 0 Then
            AddCtxItem "sort_clr", IIf(m_tblSortCount > 1, "Clear All Sorts", "Clear Sort"), vbNullString, tFltGrp, True
        End If
        '
        ' Row / Property Structure
        Dim rowNotRoot As Boolean: rowNotRoot = (rowNd >= 0 And rowNd <> m_rootIdx)
        AddCtxItem "add_child", IIf(m_tblIsObjectPropTable, "Add Property", "Append Row"), "Ins", True, CanAddChildToContainer(m_scopeNodeIdx)
        If rowNotRoot Then
            Dim canMoveTbl As Boolean: canMoveTbl = CanMoveNode(rowNd) And (m_tblSortCount = 0) And (Not HasAnyActiveFilter())
            AddCtxItem "dup_row", IIf(m_tblIsObjectPropTable, "Duplicate Property", "Duplicate Row"), "Ctrl+D", False, CanDuplicateNode(rowNd)
            AddCtxItem "move_row_up", "Move Up", "Alt+Up", False, canMoveTbl And (m_nodes(rowNd).PrevSibIdx >= 0)
            AddCtxItem "move_row_down", "Move Down", "Alt+Down", False, canMoveTbl And (m_nodes(rowNd).NextSibIdx >= 0)
            AddCtxItem "del_row", IIf(m_tblIsObjectPropTable, "Delete Property", "Delete Row"), "Del", False, CanDeleteNode(rowNd)
        End If
        '
        ' Clipboard
        AddCtxItem "copy_val", "Copy Value", "Ctrl+C", True, (Not (isRecordTbl And (Not isIdxCol) And cellNd < 0))
        If isRecordTbl Then
            AddCtxItem "copy_row_json", "Copy Row as JSON", vbNullString, False, True
        Else
            AddCtxItem "copy_json", "Copy Subtree JSON", vbNullString, False, True
        End If
        AddCtxItem "copy_path", "Copy JSONPath", "Ctrl+Shift+P", False, True
        Dim canPasteTbl As Boolean
        If cellIsCont And Not isIdxCol Then
            canPasteTbl = CanAddChildToContainer(cellNd)
        ElseIf cellNd >= 0 Then
            canPasteTbl = CanEditNodeValue(cellNd)
        ElseIf isRecordTbl And m_ctxTargetCol > 0 And m_ctxTargetCol < m_tblColCount Then
            canPasteTbl = CanEditSparseCell(rowNd, m_tblCols(m_ctxTargetCol).keyName)
        Else
            canPasteTbl = CanEditNodeValue(rowNd)
        End If
        AddCtxItem IIf(isIdxCol, "paste_replace", "paste_json"), IIf(cellIsCont And Not isIdxCol, "Paste JSON as Child", "Paste Replace"), "Ctrl+V", False, canPasteTbl
    ElseIf hasNd Then
        ' Tree View Node Context Menu
        If Not isCont Then
            AddCtxItem "edit_val", "Edit Value", "F2", False, CanEditNodeValue(nd)
        End If
        If isObjChild Then
            AddCtxItem "edit_key", "Rename Key", vbNullString, False, CanRenameNodeKey(nd)
        End If
        AddCtxItem "change_type", "Change Type...", vbNullString, False, CanChangeNodeType(nd)
        If isCont Then
            AddCtxItem "open_table", "Open in Table View", "Ctrl+T", False, True
        ElseIf m_nodes(nd).parentIdx >= 0 Then
            AddCtxItem "open_parent_table", "Open Parent in Table View", "Ctrl+T", False, True
        End If
        If m_scopeNodeIdx <> m_rootIdx And m_scopeNodeIdx >= 0 Then
            AddCtxItem "nav_up", "Navigate Up One Level", "Alt+Left", False, True
        End If
        '
        ' Quick Search Filter in Tree View
        Dim treeFltGrp As Boolean: treeFltGrp = True
        Dim treeSeed As String
        If Not isCont Then
            treeSeed = FormatNodeValuePlain(nd)
        ElseIf LenB(m_nodes(nd).keyName) > 0 Then
            treeSeed = m_nodes(nd).keyName
        End If
        If LenB(treeSeed) > 0 Then
            AddCtxItem "flt_tree_val", "Filter Tree to " & FormatFilterPreviewText(treeSeed, False), vbNullString, treeFltGrp, True
            treeFltGrp = False
        End If
        AppendSmartFilterClearCtxItems -1, treeFltGrp
        '
        ' Structural Actions
        If isCont Then
            AddCtxItem "add_child", IIf(isObj, "Add Child Property", "Append Array Item"), "Ins", True, CanAddChildToContainer(nd)
        Else
            AddCtxItem "add_sibling", "Add Sibling", "Ins", True, isNotRoot And CanAddChildToContainer(m_nodes(nd).parentIdx)
        End If
        If isNotRoot Then
            Dim canMoveTree As Boolean: canMoveTree = CanMoveNode(nd) And (Not HasAnyActiveFilter())
            AddCtxItem "dup_node", "Duplicate Node", "Ctrl+D", False, CanDuplicateNode(nd)
            AddCtxItem "move_up", "Move Up", "Alt+Up", False, canMoveTree And (m_nodes(nd).PrevSibIdx >= 0)
            AddCtxItem "move_down", "Move Down", "Alt+Down", False, canMoveTree And (m_nodes(nd).NextSibIdx >= 0)
        End If
        If isObj And m_nodes(nd).ChildCount > 1 Then
            Dim canSortK As Boolean: canSortK = (Not m_readOnly) And (Not IsNodeReadOnlyBySchema(nd))
            AddCtxItem "sort_keys", "Sort Keys A -> Z", vbNullString, False, canSortK
            AddCtxItem "sort_keys_desc", "Sort Keys Z -> A", vbNullString, False, canSortK
        End If
        If isNotRoot Then
            AddCtxItem "del_node", "Delete Node", "Del", False, CanDeleteNode(nd)
        End If
        '
        ' Clipboard
        AddCtxItem "copy_val", "Copy Value", "Ctrl+C", True, True
        AddCtxItem "copy_json", "Copy Subtree JSON", vbNullString, False, True
        AddCtxItem "copy_compact", "Copy Compact JSON", vbNullString, False, True
        AddCtxItem "copy_path", "Copy JSONPath", "Ctrl+Shift+P", False, True
        AddCtxItem "paste_json", IIf(isCont, "Paste JSON as Child", "Paste Replace"), "Ctrl+V", False, IIf(isCont, CanAddChildToContainer(nd), CanEditNodeValue(nd))
        '
        If isCont Then
            AddCtxItem "exp_sub", "Expand Subtree", vbNullString, True, True
            AddCtxItem "col_sub", "Collapse Subtree", vbNullString, False, True
        End If
    End If
    AddCtxItem "undo", "Undo", "Ctrl+Z", True, Me.CanUndo
    AddCtxItem "redo", "Redo", "Ctrl+Y", False, Me.CanRedo
    '
    ShowContextMenuAtHostPos hostX, hostY
End Sub

Private Sub ShowContextMenuAtHostPos(ByVal hostX As Single, ByVal hostY As Single)
    Dim cancelMenu As Boolean
    RaiseEvent BeforeContextMenu(m_ctxIsHeader, m_ctxTargetPath, m_ctxTargetCol, cancelMenu)
    If cancelMenu Or m_ctxItemCount <= 0 Then
        m_ctxItemCount = 0
        Exit Sub
    End If
    '
    ' Dynamically measure captions + shortcuts (never clip long captions!)
    Dim itemH As Single: itemH = SnapY(17.25!)
    Dim grpPad As Single: grpPad = SnapY(5.25!)
    Dim curY As Single: curY = SnapY(2.5!)
    Dim maxCapW As Single: maxCapW = 92!
    Dim maxShortW As Single: maxShortW = 0!
    Dim i As Long, cw As Single, sw As Single
    For i = 0 To m_ctxItemCount - 1
        If m_ctxItems(i).BeginGroup And i > 0 Then curY = SnapY(curY + grpPad)
        m_ctxItems(i).TopPt = curY
        m_ctxItems(i).HeightPt = itemH
        curY = SnapY(curY + itemH)
        '
        cw = MeasureTextWidth(m_ctxItems(i).Caption, 8.25!, False)
        If cw > maxCapW Then maxCapW = cw
    Next i
    For i = 0 To m_ctxItemCount - 1
        If LenB(m_ctxItems(i).ShortcutText) > 0 Then
            sw = MeasureTextWidth(m_ctxItems(i).ShortcutText, 7.75!, False)
            If sw > maxShortW Then maxShortW = sw
        End If
    Next i
    '
    Dim hostInW As Single: hostInW = m_hostFrame.InsideWidth
    Dim hostInH As Single: hostInH = m_hostFrame.InsideHeight
    Dim shortAllowance As Single: shortAllowance = IIf(maxShortW > 0!, maxShortW + 16!, 0!)
    Dim rawMenuW As Single: rawMenuW = SnapX(maxCapW + shortAllowance + 22!)
    Dim maxFitW As Single: maxFitW = MaxSng(80!, hostInW - 4!)
    Dim menuW As Single: menuW = SnapX(ClampSng(rawMenuW, MinSng(132!, maxFitW), MinSng(260!, maxFitW)))
    Dim totalContentH As Single: totalContentH = SnapY(curY + 2.5!)
    Dim maxFitH As Single: maxFitH = MaxSng(SnapY(32!), hostInH - 4!)
    Dim menuH As Single: menuH = SnapY(MinSng(totalContentH + 2!, maxFitH))
    '
    Dim menuLeft As Single: menuLeft = SnapX(ClampSng(hostX, 2!, MaxSng(2!, hostInW - menuW - 2!)))
    Dim maxMenuTop As Single: maxMenuTop = MaxSng(2!, hostInH - menuH - 2!)
    Dim menuTop As Single
    If hostY >= 2! And hostY + menuH <= hostInH - 2! Then
        menuTop = SnapY(hostY)
    ElseIf hostY <= hostInH - 2! And hostY - menuH >= 2! Then
        menuTop = SnapY(hostY - menuH)
    Else
        menuTop = SnapY(ClampSng(hostY, 2!, maxMenuTop))
    End If
    '
    m_ctxMenuFrame.BackColor = RGB(255, 255, 255)
    m_ctxMenuFrame.Move menuLeft, menuTop, menuW, menuH
    ConfigurePopupVertScroll m_ctxMenuFrame, totalContentH
    '
    Dim inW As Single: inW = MaxSng(48!, m_ctxMenuFrame.InsideWidth)
    Dim shColW As Single: shColW = IIf(maxShortW > 0!, SnapX(MaxSng(26!, maxShortW + 6!)), 0!)
    Dim txtOffY As Single: txtOffY = SnapY(MaxSng(1.5!, (itemH - 11.25!) / 2!))
    For i = 0 To CTX_MENU_MAX_ITEMS - 1
        If i < m_ctxItemCount Then
            If m_ctxItems(i).BeginGroup And i > 0 Then
                m_ctxSepLines(i).Visible = True
                m_ctxSepLines(i).Move SnapX(6!), SnapY(m_ctxItems(i).TopPt - grpPad / 2!), MaxSng(12!, inW - SnapX(12!)), m_linePtY
            Else
                m_ctxSepLines(i).Visible = False
            End If
            Dim hasSh As Boolean: hasSh = (LenB(m_ctxItems(i).ShortcutText) > 0)
            Dim shW As Single: shW = IIf(hasSh, MinSng(shColW, MaxSng(24!, inW * 0.45!)), 0!)
            Dim capW As Single: capW = MaxSng(24!, inW - SnapX(16!) - shW)
            With m_ctxItemLbls(i)
                .Visible = True
                .Caption = m_ctxItems(i).Caption
                .ForeColor = IIf(m_ctxItems(i).Enabled, m_foreColor, RGB(148, 163, 184))
                .Move SnapX(8!), SnapY(m_ctxItems(i).TopPt + txtOffY), capW, m_cellLabelHeightPt
            End With
            If hasSh Then
                With m_ctxShortLbls(i)
                    .Visible = True
                    .Caption = m_ctxItems(i).ShortcutText
                    .ForeColor = IIf(m_ctxItems(i).Enabled, m_footerForeColor, RGB(190, 200, 212))
                    .Move SnapX(inW - shW - SnapX(6!)), SnapY(m_ctxItems(i).TopPt + txtOffY + 0.5!), shW, m_cellLabelHeightPt
                End With
            Else
                m_ctxShortLbls(i).Visible = False
            End If
        Else
            m_ctxSepLines(i).Visible = False
            m_ctxItemLbls(i).Visible = False
            m_ctxShortLbls(i).Visible = False
        End If
    Next i
    '
    m_ctxHoverIdx = -1
    m_ctxHoverBand.Visible = False
    m_ctxMenuOverlay.Move 0!, 0!, inW, MaxSng(m_ctxMenuFrame.InsideHeight, totalContentH)
    m_ctxMenuOverlay.ZOrder 0
    m_ctxMenuFrame.Visible = True
    m_ctxMenuFrame.ZOrder 0
    m_ctxOpen = True
End Sub

Private Sub SetContextMenuHoverIdx(ByVal newIdx As Long, Optional ByVal ensureVisible As Boolean = False)
    If newIdx = m_ctxHoverIdx Then Exit Sub
    m_ctxHoverIdx = newIdx
    If Not m_ctxBuilt Or m_ctxHoverBand Is Nothing Then Exit Sub
    If newIdx < 0 Or newIdx >= m_ctxItemCount Then
        If m_ctxHoverBand.Visible Then m_ctxHoverBand.Visible = False
    Else
        Dim inW As Single: inW = MaxSng(48!, m_ctxMenuFrame.InsideWidth)
        m_ctxHoverBand.Move SnapX(2!), m_ctxItems(newIdx).TopPt, MaxSng(20!, inW - SnapX(4!)), m_ctxItems(newIdx).HeightPt
        If Not m_ctxHoverBand.Visible Then m_ctxHoverBand.Visible = True
        If ensureVisible Then EnsurePopupItemVisible m_ctxMenuFrame, m_ctxItems(newIdx).TopPt, m_ctxItems(newIdx).HeightPt
    End If
End Sub

Private Sub MoveContextMenuHoverStep(ByVal stepDir As Long)
    If m_ctxItemCount <= 0 Then Exit Sub
    Dim tries As Long
    Dim idx As Long: idx = m_ctxHoverIdx
    For tries = 1 To m_ctxItemCount
        If idx < 0 Then
            idx = IIf(stepDir > 0, 0, m_ctxItemCount - 1)
        Else
            idx = (idx + stepDir + m_ctxItemCount) Mod m_ctxItemCount
        End If
        If m_ctxItems(idx).Enabled Then
            SetContextMenuHoverIdx idx, True
            Exit Sub
        End If
    Next tries
End Sub

Private Sub CopyTableColumnValues(ByVal colIdx As Long)
    If m_viewMode <> jeViewTable Or colIdx < 0 Or colIdx >= m_tblColCount Or m_tblRowCount <= 0 Then Exit Sub
    Dim lines() As String
    ReDim lines(0 To m_tblRowCount - 1)
    Dim r As Long, isBlk As Boolean
    For r = 0 To m_tblRowCount - 1
        lines(r) = GetTableCellFilterText(m_tblRowNodes(r), colIdx, isBlk)
    Next r
    PutClipboardTextNative Join(lines, vbCrLf)
End Sub

Private Sub CloseContextMenu()
    If Not m_ctxOpen Then Exit Sub
    m_ctxOpen = False
    m_ctxHoverIdx = -1
    If Not m_ctxHoverBand Is Nothing Then m_ctxHoverBand.Visible = False
    If Not m_ctxMenuFrame Is Nothing Then m_ctxMenuFrame.Visible = False
End Sub

Private Sub CloseAllPopups()
    CloseContextMenu
    CloseTypeMenu
    CloseEnumMenu
End Sub

Private Sub ExecuteContextMenuAction(ByVal actKey As String)
    Dim nd As Long: nd = m_ctxTargetNode
    Dim vRow As Long: vRow = m_ctxTargetRow
    Dim colIdx As Long: colIdx = m_ctxTargetCol
    Dim tgtPath As String: tgtPath = m_ctxTargetPath
    Dim popX As Single: popX = m_ctxMenuFrame.Left
    Dim popY As Single: popY = m_ctxMenuFrame.Top
    Dim rowNd As Long: rowNd = -1
    If m_viewMode = jeViewTable And vRow >= 0 And vRow < m_tblRowCount Then
        rowNd = m_tblRowNodes(vRow)
    End If
    CloseContextMenu
    '
    Select Case actKey
        Case "edit_val"
            If m_viewMode = jeViewTree Or (m_viewMode = jeViewTable And m_tblIsObjectPropTable) Then
                m_activeCol = 2
                UpdateBodyOverlays m_renderedFirstRow, m_renderedLastRow, m_bodyFrame.ScrollTop
            End If
            BeginEditActiveCell vbNullString, False
        Case "edit_key"
            If m_viewMode = jeViewTree Or (m_viewMode = jeViewTable And m_tblIsObjectPropTable) Then
                m_activeCol = 0
                UpdateBodyOverlays m_renderedFirstRow, m_renderedLastRow, m_bodyFrame.ScrollTop
            End If
            BeginEditActiveCell vbNullString, True
        Case "change_type": OpenTypePickerAt nd, popX, popY
        Case "open_table":        DrillToNode nd, True
        Case "open_parent_table"
            If nd >= 0 Then
                If m_nodes(nd).parentIdx >= 0 Then DrillToNode m_nodes(nd).parentIdx, True
            End If
        Case "switch_table": SwitchViewMode jeViewTable, -1
        Case "switch_tree":  SwitchViewMode jeViewTree, -1
        Case "nav_up":       NavigateUp
        Case "nav_root"
            If m_rootIdx >= 0 Then
                SwitchViewMode IIf(m_viewMode = jeViewTable And (IsArrayOfObjects(m_rootIdx) Or GetTableObjectItemSchema(m_rootIdx) >= 0), jeViewTable, jeViewTree), m_rootIdx
            End If
        Case "sort_asc"
            If colIdx >= 0 And colIdx < m_tblColCount Then ApplyTableSortRule colIdx, jeSortAscending, False
        Case "sort_desc"
            If colIdx >= 0 And colIdx < m_tblColCount Then ApplyTableSortRule colIdx, jeSortDescending, False
        Case "sort_add_asc"
            If colIdx >= 0 And colIdx < m_tblColCount Then ApplyTableSortRule colIdx, jeSortAscending, True
        Case "sort_rem_col"
            If colIdx >= 0 And colIdx < m_tblColCount Then ApplyTableSortRule colIdx, jeSortNone, True
        Case "sort_clr": ClearSort
        Case "flt_eq"
            If rowNd >= 0 And colIdx >= 0 And colIdx < m_tblColCount Then
                Dim eqBlk As Boolean
                Dim eqVal As String: eqVal = GetTableCellFilterText(rowNd, colIdx, eqBlk)
                ApplyQuickTableCellFilter colIdx, eqVal, eqBlk, False
            End If
        Case "flt_ne"
            If rowNd >= 0 And colIdx >= 0 And colIdx < m_tblColCount Then
                Dim neBlk As Boolean
                Dim neVal As String: neVal = GetTableCellFilterText(rowNd, colIdx, neBlk)
                ApplyQuickTableCellFilter colIdx, neVal, neBlk, True
            End If
        Case "flt_tree_val"
            If nd >= 0 Then
                Dim tSeed As String
                If m_nodes(nd).NodeType = jeObject Or m_nodes(nd).NodeType = jeArray Then
                    tSeed = m_nodes(nd).keyName
                Else
                    tSeed = FormatNodeValuePlain(nd)
                End If
                If LenB(tSeed) > 0 Then
                    m_searchFilter = tSeed
                    SyncSearchBoxText
                    ApplySearchFilterLive
                End If
            End If
        Case "flt_clr_col"
            If colIdx >= 0 And colIdx < m_tblColCount Then ClearSingleTableColFilter colIdx
        Case "flt_clr":      ClearAllFiltersAction
        Case "autofit_col":  AutoFitActiveColumns colIdx
        Case "autofit_all":  AutoFitActiveColumns -1
        Case "copy_col":     CopyTableColumnValues colIdx
        Case "add_child":    AddNewChildOrRow IIf(vRow < 0 And m_viewMode = jeViewTree And nd >= 0, nd, -1)
        Case "add_sibling":  AddSiblingForNode nd
        Case "dup_node":     DuplicateNodeAction nd
        Case "dup_row":      If rowNd >= 0 Then DuplicateNodeAction rowNd
        Case "move_up":      MoveNodeAction nd, True
        Case "move_down":    MoveNodeAction nd, False
        Case "move_row_up":  If rowNd >= 0 Then MoveNodeAction rowNd, True
        Case "move_row_down": If rowNd >= 0 Then MoveNodeAction rowNd, False
        Case "sort_keys":    SortObjectKeysAction nd, True
        Case "sort_keys_desc": SortObjectKeysAction nd, False
        Case "sort_root_asc":  If m_rootIdx >= 0 Then SortObjectKeysAction m_rootIdx, True
        Case "sort_root_desc": If m_rootIdx >= 0 Then SortObjectKeysAction m_rootIdx, False
        Case "del_node":     DeleteNodeAction nd
        Case "del_row":      If rowNd >= 0 Then DeleteNodeAction rowNd
        Case "copy_val":     CopyActiveNodeValue
        Case "copy_json":    CopyActiveSubtreeJson
        Case "copy_compact"
            If nd >= 0 Then PutClipboardTextNative SerializeNode(nd, False, 0)
        Case "copy_row_json"
            If rowNd >= 0 Then PutClipboardTextNative SerializeNode(rowNd, True, MaxLng(2, m_indentSpaces))
        Case "copy_scope_json"
            If nd >= 0 Then PutClipboardTextNative SerializeNode(nd, True, MaxLng(2, m_indentSpaces))
        Case "copy_path":     CopyActiveJsonPath
        Case "paste_json":    PasteJsonFromClipboard True, IIf(vRow < 0, nd, -1)
        Case "paste_replace": PasteJsonFromClipboard False
        Case "exp_sub"
            If nd >= 0 Then SetSubtreeExpanded nd, True: RequestRefresh True, True
        Case "col_sub"
            If nd >= 0 Then SetSubtreeExpanded nd, False: RequestRefresh True, True
        Case "exp_all":      ExpandAll
        Case "col_all":      CollapseAll
        Case "undo":         Undo
        Case "redo":         Redo
        Case Else
            RaiseEvent ContextMenuClick(actKey, tgtPath, colIdx)
    End Select
    If Not m_editState.Active Then FocusGrid
End Sub

'===============================================================================
' Frame Zoom Locks (Prevent Ctrl+Wheel Per-Pane Zoom Desync)
'===============================================================================
Private Sub m_hostFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_toolbarFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_searchFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_pathFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_headerFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_bodyFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_rawFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_footerFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_ctxMenuFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_typeMenuFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

Private Sub m_enumMenuFrame_Zoom(ByRef Percent As Integer)
    Percent = 100
End Sub

'===============================================================================
' Body Scroll, Mouse & Selection Event Sinks
'===============================================================================
Private Sub m_bodyFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction _
                             , ByVal ActionY As MSForms.fmScrollAction _
                             , ByVal RequestDx As Single _
                             , ByVal RequestDy As Single _
                             , ByVal ActualDx As MSForms.ReturnSingle _
                             , ByVal ActualDy As MSForms.ReturnSingle)
    If m_openingInputBox Then
        ActualDx.Value = 0!
        ActualDy.Value = 0!
        Exit Sub
    End If
    If m_inScrollSync Then Exit Sub
    If m_editState.Active Then CancelActiveEdit True
    CloseAllPopups
    '
    Dim curLeft As Single: curLeft = m_bodyFrame.ScrollLeft
    Dim curTop As Single: curTop = m_bodyFrame.ScrollTop
    Dim dy As Single: dy = ActualDy.Value
    '
    ' Tier-2 proportional wheel dampening (handles EnableMouseScroll ActionY = PropertyChange)
    If m_scaledScrollMode And m_maxTopRow > 0 And Abs(dy) > 0.005! Then
        If ActionY = fmScrollActionLineDown Or ActionY = fmScrollActionLineUp _
            Or (ActionY = fmScrollActionPropertyChange And Abs(dy) < m_maxScrollTop * 0.45!) Then
            Dim scaleF As Double: scaleF = CDbl(m_maxScrollTop) / (CDbl(m_maxTopRow) * CDbl(m_rowHeight))
            Dim scaled As Double: scaled = CDbl(dy) * scaleF + m_tier2ScrollCarry
            Dim stepPt As Single: stepPt = SnapY(CSng(scaled))
            m_tier2ScrollCarry = scaled - CDbl(stepPt)
            If Abs(stepPt) < 0.005! Then
                ActualDy.Value = 0!
                dy = 0!
            Else
                ActualDy.Value = stepPt
                dy = stepPt
            End If
        End If
    End If
    '
    Dim nextLeft As Single: nextLeft = ClampSng(curLeft + ActualDx.Value, 0!, MaxSng(0!, m_canvasW - m_bodyInW))
    Dim nextTop As Single: nextTop = ClampSng(curTop + dy, 0!, m_maxScrollTop)
    '
    ' Pure horizontal scroll fast path (1 COM write for header sync)
    If Abs(nextTop - curTop) < 0.005! Then
        If m_showHeaders And Not m_headerFrame Is Nothing Then
            m_inScrollSync = True
            m_headerFrame.ScrollLeft = nextLeft
            m_inScrollSync = False
        End If
        Exit Sub
    End If
    '
    RenderAtScrollTarget nextLeft, nextTop, False
    If m_showHeaders And Not m_headerFrame Is Nothing Then
        If Abs(nextLeft - curLeft) > 0.005! Then
            m_inScrollSync = True
            m_headerFrame.ScrollLeft = nextLeft
            m_inScrollSync = False
        End If
    End If
End Sub

Private Sub m_bodyOverlay_MouseDown(ByVal Button As Integer _
                                  , ByVal Shift As Integer _
                                  , ByVal X As Single _
                                  , ByVal Y As Single)
    CloseAllPopups
    If m_editState.Active Then CancelActiveEdit True
    m_lastDownValidCell = False
    FocusGrid
    '
    Dim vRow As Long: vRow = HitTestViewRow(Y)
    Dim colIdx As Long: colIdx = HitTestCol(X)
    If vRow < 0 Or (m_viewMode = jeViewTable And colIdx < 0) Then
        If Button = 2 Then
            Dim empHostX As Single: empHostX = m_bodyFrame.Left + (X - m_bodyFrame.ScrollLeft)
            Dim empHostY As Single: empHostY = m_bodyFrame.Top + (Y - m_bodyFrame.ScrollTop)
            OpenContextMenuAt empHostX, empHostY, True
        End If
        Exit Sub
    End If
    If Button <> 1 And Button <> 2 Then Exit Sub
    If colIdx < 0 Then colIdx = 0
    '
    Dim prevRow As Long: prevRow = m_activeViewRow
    Dim prevCol As Long: prevCol = m_activeCol
    m_activeViewRow = vRow
    m_activeCol = colIdx
    '
    Dim selChanged As Boolean: selChanged = (prevRow <> vRow Or prevCol <> colIdx)
    '
    ' Right-click -> select row/cell and open Context Menu
    If Button = 2 Then
        SyncSelectionChrome selChanged
        Dim hostX As Single: hostX = m_bodyFrame.Left + (X - m_bodyFrame.ScrollLeft)
        Dim hostY As Single: hostY = m_bodyFrame.Top + (Y - m_bodyFrame.ScrollTop)
        OpenContextMenuAt hostX, hostY
        Exit Sub
    End If
    '
    If m_viewMode = jeViewTree Then
        Dim nd As Long: nd = m_treeRows(vRow).nodeIdx
        Dim nt As jeNodeType: nt = m_nodes(nd).NodeType
        ' Click on disclosure chevron toggles expand/collapse immediately
        If colIdx = 0 And (nt = jeObject Or nt = jeArray) Then
            Dim maxChvX As Single: maxChvX = MaxSng(8!, m_treeColW(0) - 3!)
            Dim chvL As Single: chvL = SnapX(MinSng(4! + CSng(MinLng(m_treeRows(vRow).depth, 10)) * INDENT_STEP_PT, MaxSng(2!, maxChvX - CHEVRON_W_PT)))
            If X >= chvL - 2! And X <= chvL + CHEVRON_W_PT + 3! Then
                ToggleNodeExpand nd
                RaiseSelectionChanged
                Exit Sub
            End If
        End If
        ' Single click on Type badge opens Type Picker directly (when allowed by schema!)
        If colIdx = 1 And CanChangeNodeType(nd) Then
            SyncSelectionChrome selChanged
            OpenTypePickerForActiveCell
            Exit Sub
        End If
        ' Single click on Boolean value checkbox area toggles immediately!
        If colIdx = 2 And nt = jeBoolean And CanEditNodeValue(nd) Then
            Dim valStart As Single: valStart = m_treeColLeft(2) + 4!
            If X >= valStart And X <= valStart + 20! Then
                SyncSelectionChrome selChanged
                ToggleBooleanNode nd
                Exit Sub
            End If
        End If
    ElseIf m_viewMode = jeViewTable Then
        ' Single click on Type badge in object-property table opens Type Picker (when allowed by schema!)
        If m_tblIsObjectPropTable And colIdx = 1 And CanChangeNodeType(m_tblRowNodes(vRow)) Then
            SyncSelectionChrome selChanged
            OpenTypePickerForActiveCell
            Exit Sub
        End If
        ' Single click on Boolean checkbox area toggles immediately (never on Object-Prop Col 0 Key or Col 1 Type!)
        Dim tCellNd As Long: tCellNd = GetTableCellNode(vRow, colIdx)
        If tCellNd >= 0 And CanEditNodeValue(tCellNd) And Not (m_tblIsObjectPropTable And colIdx <> 2) Then
            If m_nodes(tCellNd).NodeType = jeBoolean And Not m_tblCols(colIdx).IsIndexCol Then
                Dim tStart As Single: tStart = m_tblCols(colIdx).LeftPt + 4!
                If X >= tStart And X <= tStart + 20! Then
                    SyncSelectionChrome selChanged
                    ToggleBooleanNode tCellNd
                    Exit Sub
                End If
            End If
        End If
    End If
    '
    m_lastDownValidCell = True
    SyncSelectionChrome selChanged
End Sub

Private Sub m_bodyOverlay_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel.Value = True
    If Not m_lastDownValidCell Or m_activeViewRow < 0 Then Exit Sub
    If m_editState.Active Then CancelActiveEdit True
    BeginEditActiveCell vbNullString, (m_viewMode = jeViewTree And m_activeCol = 0)
End Sub

Private Sub m_bodyOverlay_MouseMove(ByVal Button As Integer _
                                  , ByVal Shift As Integer _
                                  , ByVal X As Single _
                                  , ByVal Y As Single)
    ClearCrossBarHover hzBody
    Dim vx As Single: vx = X - m_bodyFrame.ScrollLeft
    Dim vy As Single: vy = Y - m_bodyFrame.ScrollTop
    If Abs(vx - m_lastMouseViewX) < 0.25! And Abs(vy - m_lastMouseViewY) < 0.25! Then Exit Sub
    m_lastMouseViewX = vx
    m_lastMouseViewY = vy
    '
    Dim hr As Long: hr = HitTestViewRow(Y)
    If m_viewMode = jeViewTable And m_totalColsW > 0! And X >= m_totalColsW Then hr = -1
    If hr <> m_hoverViewRow Then
        m_hoverViewRow = hr
        UpdateBodyOverlays m_renderedFirstRow, m_renderedLastRow, m_bodyFrame.ScrollTop
    End If
End Sub

Private Sub ClearCrossBarHover(ByVal activeZone As HoverZone)
    If activeZone <> hzToolbar And m_hoverToolIdx >= 0 Then
        Dim prevT As Long: prevT = m_hoverToolIdx
        m_hoverToolIdx = -1
        If prevT < TOOL_PILL_COUNT Then
            If m_toolPillVis(prevT) Then PaintToolbarPill prevT
        End If
    End If
    If activeZone <> hzBreadcrumb And (m_hoverPathSeg >= 0 Or m_hoverPathCopy) Then
        m_hoverPathSeg = -1
        m_hoverPathCopy = False
        PaintBreadcrumbColors
    End If
    If activeZone <> hzBody And m_hoverViewRow >= 0 Then
        m_hoverViewRow = -1
        UpdateBodyOverlays m_renderedFirstRow, m_renderedLastRow, m_bodyFrame.ScrollTop
    End If
    If activeZone <> hzSearchClear And m_hoverSearchClear Then
        m_hoverSearchClear = False
        If Not m_searchClearLbl Is Nothing Then m_searchClearLbl.ForeColor = m_footerForeColor
    End If
    If activeZone <> hzRawBar And m_hoverRawBtn >= 0 Then
        m_hoverRawBtn = -1
        PaintRawActionButtons
    End If
    If activeZone <> hzCtxMenu And m_ctxHoverIdx >= 0 Then
        SetContextMenuHoverIdx -1
    End If
    If activeZone <> hzTypeMenu And m_typeMenuHoverIdx >= 0 Then
        SetTypeMenuHoverIdx -1
    End If
    If activeZone <> hzEnumMenu And m_enumMenuHoverIdx >= 0 Then
        SetEnumMenuHoverIdx -1
    End If
End Sub

'===============================================================================
' Header Resize, AutoFit & Table Column Sort Event Sinks
'===============================================================================
Private Sub m_headerOverlay_MouseDown(ByVal Button As Integer _
                                    , ByVal Shift As Integer _
                                    , ByVal X As Single _
                                    , ByVal Y As Single)
    CloseAllPopups
    If m_editState.Active Then CancelActiveEdit True
    If Button = 2 Then
        m_isResizingCol = False
        m_resizeColIdx = -1
        FocusGrid
        Dim rCol As Long: rCol = HitTestCol(X)
        Dim hdrHostX As Single: hdrHostX = m_headerFrame.Left + (X - m_headerFrame.ScrollLeft)
        Dim hdrHostY As Single: hdrHostY = m_headerFrame.Top + Y
        OpenHeaderContextMenu rCol, hdrHostX, hdrHostY
        Exit Sub
    End If
    If Button <> 1 Then
        m_isResizingCol = False
        m_resizeColIdx = -1
        Exit Sub
    End If
    FocusGrid
    '
    Dim divCol As Long: divCol = HitTestHeaderDivider(X)
    m_lastHdrDownOnDiv = (divCol >= 0)
    If divCol >= 0 Then
        m_lastHdrDownCol = divCol
        m_isResizingCol = True
        m_resizeColIdx = divCol
        m_resizeStartX = X - m_headerFrame.ScrollLeft
        m_resizeOrigW = GetColWidthPt(divCol)
        Exit Sub
    End If
    '
    ' Clicking a Table column header cycles Sort Ascending -> Descending -> None
    ' Holding Shift appends / updates a multi-column sort rule (matching CustomListBox)
    If m_viewMode = jeViewTable Then
        Dim hc As Long: hc = HitTestCol(X)
        m_lastHdrDownCol = hc
        m_lastHdrDownShift = Shift
        If hc >= 0 And hc < m_tblColCount Then
            CycleTableHeaderSort hc, (((Shift And 1) <> 0) Or IsShiftDown())
        End If
    End If
End Sub

Private Sub CycleTableHeaderSort(ByVal colIdx As Long, ByVal appendMulti As Boolean)
    If colIdx < 0 Or colIdx >= m_tblColCount Then Exit Sub
    Dim curDir As jeSortDirection: curDir = GetTableSortDirection(colIdx)
    Dim nextDir As jeSortDirection
    Select Case curDir
        Case jeSortNone:       nextDir = jeSortAscending
        Case jeSortAscending:  nextDir = jeSortDescending
        Case jeSortDescending: nextDir = jeSortNone
    End Select
    ApplyTableSortRule colIdx, nextDir, appendMulti
End Sub

Private Sub m_headerOverlay_MouseMove(ByVal Button As Integer _
                                    , ByVal Shift As Integer _
                                    , ByVal X As Single _
                                    , ByVal Y As Single)
    ClearCrossBarHover hzHeader
    If m_isResizingCol And (Button And 1) = 0 Then
        m_isResizingCol = False
        m_resizeColIdx = -1
    End If
    If m_isResizingCol Then
        Dim curViewX As Single: curViewX = X - m_headerFrame.ScrollLeft
        Dim newW As Single: newW = SnapX(MaxSng(MIN_COL_WIDTH_PT, m_resizeOrigW + (curViewX - m_resizeStartX)))
        Dim didResize As Boolean
        If m_viewMode = jeViewTree Then
            If m_resizeColIdx >= 0 And m_resizeColIdx <= 2 Then
                If Abs(m_treeColW(m_resizeColIdx) - newW) >= 1! Then
                    m_treeColW(m_resizeColIdx) = newW
                    didResize = True
                End If
            End If
        ElseIf m_viewMode = jeViewTable Then
            If m_resizeColIdx >= 0 And m_resizeColIdx < m_tblColCount Then
                If Abs(m_tblCols(m_resizeColIdx).widthPt - newW) >= 1! Then
                    m_tblCols(m_resizeColIdx).widthPt = newW
                    didResize = True
                End If
            End If
        End If
        If didResize Then
            SyncColumnsAndGridChrome m_hostFrame.InsideWidth, IIf(m_showHeaders, m_headerHeight, 0!)
            RefreshHeaders
            RefreshViewport True
        End If
    Else
        Dim divCol As Long: divCol = HitTestHeaderDivider(X)
        If divCol >= 0 Then
            If m_headerOverlay.MousePointer <> fmMousePointerSizeWE Then
                m_headerOverlay.MousePointer = fmMousePointerSizeWE
            End If
        Else
            If m_headerOverlay.MousePointer <> fmMousePointerDefault Then
                m_headerOverlay.MousePointer = fmMousePointerDefault
            End If
        End If
    End If
End Sub

Private Sub m_headerOverlay_MouseUp(ByVal Button As Integer _
                                  , ByVal Shift As Integer _
                                  , ByVal X As Single _
                                  , ByVal Y As Single)
    m_isResizingCol = False
    m_resizeColIdx = -1
End Sub

Private Sub m_headerOverlay_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel.Value = True
    m_isResizingCol = False
    If m_lastHdrDownOnDiv Then
        AutoFitActiveColumns m_lastHdrDownCol
    ElseIf m_viewMode = jeViewTable And m_lastHdrDownCol >= 0 Then
        CycleTableHeaderSort m_lastHdrDownCol, (((m_lastHdrDownShift And 1) <> 0) Or IsShiftDown())
    End If
End Sub

'===============================================================================
' Toolbar, Search, Breadcrumb & Raw Action Event Sinks
'===============================================================================
Private Function HitTestToolbarPill(ByVal X As Single) As Long
    HitTestToolbarPill = -1
    Dim p As Long
    For p = 0 To TOOL_PILL_COUNT - 1
        If m_toolPillVis(p) Then
            If X >= m_toolPillLeft(p) And X <= m_toolPillLeft(p) + m_toolPillWidth(p) Then
                HitTestToolbarPill = p
                Exit Function
            End If
        End If
    Next p
End Function

Private Sub m_toolbarOverlay_MouseMove(ByVal Button As Integer _
                                     , ByVal Shift As Integer _
                                     , ByVal X As Single _
                                     , ByVal Y As Single)
    ClearCrossBarHover hzToolbar
    Dim hp As Long: hp = HitTestToolbarPill(X)
    If hp <> m_hoverToolIdx Then
        Dim prev As Long: prev = m_hoverToolIdx
        m_hoverToolIdx = hp
        If prev >= 0 And prev < TOOL_PILL_COUNT Then
            If m_toolPillVis(prev) Then PaintToolbarPill prev
        End If
        If hp >= 0 And hp < TOOL_PILL_COUNT Then PaintToolbarPill hp
    End If
End Sub

Private Sub m_toolbarOverlay_MouseDown(ByVal Button As Integer _
                                     , ByVal Shift As Integer _
                                     , ByVal X As Single _
                                     , ByVal Y As Single)
    CloseAllPopups
    If m_editState.Active Then CancelActiveEdit True
    If Button <> 1 Then Exit Sub
    Dim hp As Long: hp = HitTestToolbarPill(X)
    If hp < 0 Then Exit Sub
    Select Case m_toolPillAction(hp)
        Case tpaModeTree:  SwitchViewMode jeViewTree, -1
        Case tpaModeTable: SwitchViewMode jeViewTable, -1
        Case tpaModeRaw:   SwitchViewMode jeViewRaw, -1
        Case tpaExpand:    ExpandAll
        Case tpaCollapse:  CollapseAll
        Case tpaAdd:       AddNewChildOrRow
        Case tpaUp:        NavigateUp
        Case tpaAutoFit:   AutoFitActiveColumns
    End Select
    If Not m_editState.Active And m_viewMode <> jeViewRaw Then FocusGrid
End Sub

Private Sub m_searchBox_Change()
    If m_suppressSearchEvent Then Exit Sub
    m_searchFilter = m_searchBox.Value
    ApplySearchFilterLive
End Sub

Private Sub m_searchBox_MouseDown(ByVal Button As Integer _
                                , ByVal Shift As Integer _
                                , ByVal X As Single _
                                , ByVal Y As Single)
    CloseAllPopups
    If m_editState.Active Then CancelActiveEdit True
    If Not m_isSearchFocused Then
        m_isSearchFocused = True
        RefreshToolbar
    End If
End Sub

Private Sub m_searchBox_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode.Value = vbKeyEscape Then
        KeyCode.Value = 0
        If LenB(m_searchFilter) > 0 Then
            m_searchFilter = vbNullString
            SyncSearchBoxText
            ApplySearchFilterLive
        End If
        FocusGrid
    ElseIf KeyCode.Value = vbKeyReturn Or KeyCode.Value = vbKeyDown Then
        KeyCode.Value = 0
        FocusGrid
    End If
End Sub

Private Sub m_searchClearHit_MouseMove(ByVal Button As Integer _
                                     , ByVal Shift As Integer _
                                     , ByVal X As Single _
                                     , ByVal Y As Single)
    ClearCrossBarHover hzSearchClear
    If Not m_hoverSearchClear Then
        m_hoverSearchClear = True
        m_searchClearLbl.ForeColor = RGB(220, 38, 38)
    End If
End Sub

Private Sub m_searchClearHit_MouseDown(ByVal Button As Integer _
                                     , ByVal Shift As Integer _
                                     , ByVal X As Single _
                                     , ByVal Y As Single)
    CloseAllPopups
    If Button <> 1 Then Exit Sub
    m_hoverSearchClear = False
    m_searchClearLbl.ForeColor = m_footerForeColor
    m_searchFilter = vbNullString
    SyncSearchBoxText
    ApplySearchFilterLive
    FocusGrid
End Sub

Private Sub ApplySearchFilterLive()
    CloseAllPopups
    CancelActiveEdit True
    If m_updateDepth > 0 Then
        RequestRefresh ProjChanged:=True, LayoutChanged:=True
        Exit Sub
    End If
    Dim prevActNd As Long: prevActNd = GetActiveNodeIndex()
    RebuildProjection
    If m_isInitialized Then
        Dim wantClr As Boolean: wantClr = (LenB(m_searchFilter) > 0)
        If wantClr <> m_searchClearVisible Then LayoutSearchBoxInterior
        If m_viewMode <> jeViewRaw Then
            Dim hostW As Single: hostW = MaxSng(80!, m_hostFrame.InsideWidth)
            SyncColumnsAndGridChrome hostW, IIf(m_showHeaders, m_headerHeight, 0!)
            RefreshHeaders
            RefreshViewport True
            RefreshBreadcrumb
            RefreshFooter
        End If
    End If
    If m_viewMode <> jeViewRaw And GetActiveNodeIndex() <> prevActNd Then RaiseSelectionChanged
End Sub

Private Sub SyncSearchBoxText()
    If m_searchBox Is Nothing Then Exit Sub
    m_suppressSearchEvent = True
    If m_searchBox.Value <> m_searchFilter Then m_searchBox.Value = m_searchFilter
    m_suppressSearchEvent = False
End Sub

Private Sub m_pathOverlay_MouseMove(ByVal Button As Integer _
                                  , ByVal Shift As Integer _
                                  , ByVal X As Single _
                                  , ByVal Y As Single)
    ClearCrossBarHover hzBreadcrumb
    Dim overCopy As Boolean: overCopy = (X >= m_pathCopyLeft And X <= m_pathCopyLeft + m_pathCopyW)
    Dim segHit As Long: segHit = -1
    If Not overCopy Then
        Dim s As Long
        For s = 0 To m_pathSegCount - 1
            If X >= m_pathSegs(s).LeftPt And X <= m_pathSegs(s).LeftPt + m_pathSegs(s).widthPt Then
                segHit = s
                Exit For
            End If
        Next s
    End If
    If overCopy <> m_hoverPathCopy Or segHit <> m_hoverPathSeg Then
        m_hoverPathCopy = overCopy
        m_hoverPathSeg = segHit
        PaintBreadcrumbColors
    End If
End Sub

Private Sub m_pathOverlay_MouseDown(ByVal Button As Integer _
                                  , ByVal Shift As Integer _
                                  , ByVal X As Single _
                                  , ByVal Y As Single)
    CloseAllPopups
    If m_editState.Active Then CancelActiveEdit True
    If Button = 2 Then
        FocusGrid
        OpenBreadcrumbContextMenu m_pathFrame.Left + X, m_pathFrame.Top + Y
        Exit Sub
    End If
    If Button <> 1 Then Exit Sub
    If X >= m_pathCopyLeft And X <= m_pathCopyLeft + m_pathCopyW Then
        CopyActiveJsonPath
        FocusGrid
        Exit Sub
    End If
    Dim s As Long
    For s = 0 To m_pathSegCount - 1
        If X >= m_pathSegs(s).LeftPt And X <= m_pathSegs(s).LeftPt + m_pathSegs(s).widthPt Then
            Dim targetNd As Long: targetNd = m_pathSegs(s).nodeIdx
            If m_viewMode = jeViewTable Then
                If targetNd = m_rootIdx Then
                    SwitchViewMode IIf(IsArrayOfObjects(m_rootIdx) Or GetTableObjectItemSchema(m_rootIdx) >= 0, jeViewTable, jeViewTree), m_rootIdx
                ElseIf IsArrayOfObjects(targetNd) Or GetTableObjectItemSchema(targetNd) >= 0 Then
                    DrillToNode targetNd, True
                Else
                    DrillToNode targetNd, False
                End If
            Else
                Dim treeScopeReset As Boolean
                If Not IsNodeAncestorOrSame(m_scopeNodeIdx, targetNd) Then
                    If m_scopeNodeIdx <> m_rootIdx Then treeScopeReset = True
                    m_scopeNodeIdx = m_rootIdx
                End If
                ExpandAncestorsOf targetNd
                RebuildProjection
                Dim vr As Long: vr = FindViewRowForNode(targetNd)
                If vr >= 0 Then m_activeViewRow = vr Else ClampActiveSelection
                InvalidatePoolCaches
                RequestRefresh ProjChanged:=False, LayoutChanged:=True
                If m_activeViewRow >= 0 Then EnsureRowVisible m_activeViewRow
                If treeScopeReset Then RaiseEvent ViewModeChanged(m_viewMode, Me.ScopePath)
                RaiseSelectionChanged
            End If
            If Not m_editState.Active And m_viewMode <> jeViewRaw Then FocusGrid
            Exit Sub
        End If
    Next s
    FocusGrid
End Sub

Private Sub m_rawBarOverlay_MouseMove(ByVal Button As Integer _
                                    , ByVal Shift As Integer _
                                    , ByVal X As Single _
                                    , ByVal Y As Single)
    ClearCrossBarHover hzRawBar
    Dim hit As Long: hit = -1
    Dim i As Long
    For i = 0 To rawBtnCount - 1
        If m_rawBtnW(i) > 0! And X >= m_rawBtnLeft(i) And X <= m_rawBtnLeft(i) + m_rawBtnW(i) Then
            hit = i
            Exit For
        End If
    Next i
    If hit <> m_hoverRawBtn Then
        m_hoverRawBtn = hit
        PaintRawActionButtons
    End If
End Sub

Private Sub m_rawBarOverlay_MouseDown(ByVal Button As Integer _
                                    , ByVal Shift As Integer _
                                    , ByVal X As Single _
                                    , ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    Dim i As Long
    For i = 0 To rawBtnCount - 1
        If m_rawBtnW(i) > 0! And X >= m_rawBtnLeft(i) And X <= m_rawBtnLeft(i) + m_rawBtnW(i) Then
            Select Case i
                Case rawBtnApply
                    If Not m_readOnly And m_allowRawEdit Then ApplyRawTextChanges True
                Case rawBtnPretty
                    FormatRawView True
                Case rawBtnMinify
                    FormatRawView False
                Case rawBtnCopy
                    PutClipboardTextNative m_rawTextBox.Value
            End Select
            PaintRawActionButtons
            Exit Sub
        End If
    Next i
End Sub

Private Sub m_rawTextBox_Change()
    If m_suppressRawChange Then Exit Sub
    Dim wasDirty As Boolean: wasDirty = m_rawDirty
    m_rawDirty = True
    ValidateRawTextLive
    UpdateRawErrorBanner
    If Not wasDirty Then PaintRawActionButtons
    RefreshFooter
End Sub

Private Sub m_rawTextBox_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If (Shift And 6) = 2 And KeyCode.Value = vbKeyReturn Then
        KeyCode.Value = 0
        If Not m_readOnly And m_allowRawEdit Then ApplyRawTextChanges True
    ElseIf (Shift And 6) = 2 And KeyCode.Value = vbKeyA Then
        KeyCode.Value = 0
        m_rawTextBox.SelStart = 0
        m_rawTextBox.SelLength = m_rawTextBox.TextLength
    End If
End Sub

'===============================================================================
' Popup Menus & Inline Editor Event Sinks
'===============================================================================
Private Sub m_ctxMenuOverlay_MouseMove(ByVal Button As Integer _
                                     , ByVal Shift As Integer _
                                     , ByVal X As Single _
                                     , ByVal Y As Single)
    ClearCrossBarHover hzCtxMenu
    Dim hit As Long: hit = -1
    Dim i As Long
    For i = 0 To m_ctxItemCount - 1
        If Y >= m_ctxItems(i).TopPt And Y < m_ctxItems(i).TopPt + m_ctxItems(i).HeightPt Then
            If m_ctxItems(i).Enabled Then hit = i
            Exit For
        End If
    Next i
    If hit <> m_ctxHoverIdx Then
        SetContextMenuHoverIdx hit
    End If
End Sub

Private Sub m_ctxMenuOverlay_MouseDown(ByVal Button As Integer _
                                     , ByVal Shift As Integer _
                                     , ByVal X As Single _
                                     , ByVal Y As Single)
    If Button <> 1 Then
        CloseContextMenu
        FocusGrid
        Exit Sub
    End If
    Dim i As Long
    For i = 0 To m_ctxItemCount - 1
        If Y >= m_ctxItems(i).TopPt And Y < m_ctxItems(i).TopPt + m_ctxItems(i).HeightPt Then
            If m_ctxItems(i).Enabled Then
                ExecuteContextMenuAction m_ctxItems(i).ActionKey
            Else
                FocusGrid
            End If
            Exit Sub
        End If
    Next i
    CloseContextMenu
    FocusGrid
End Sub

Private Sub m_typeMenuOverlay_MouseMove(ByVal Button As Integer _
                                      , ByVal Shift As Integer _
                                      , ByVal X As Single _
                                      , ByVal Y As Single)
    ClearCrossBarHover hzTypeMenu
    Dim idx As Long: idx = CLng(Int((Y - SnapY(3!)) / SnapY(19.5!)))
    SetTypeMenuHoverIdx idx
End Sub

Private Sub m_typeMenuOverlay_MouseDown(ByVal Button As Integer _
                                      , ByVal Shift As Integer _
                                      , ByVal X As Single _
                                      , ByVal Y As Single)
    If Button <> 1 Then
        CloseTypeMenu
        FocusGrid
        Exit Sub
    End If
    Dim idx As Long: idx = CLng(Int((Y - SnapY(3!)) / SnapY(19.5!)))
    If idx >= 0 And idx < TYPE_MENU_ITEMS Then
        If m_typeMenuAllowed(idx) Then ExecuteTypePick idx Else FocusGrid
    Else
        CloseTypeMenu
    End If
    If Not m_typeMenuOpen Then FocusGrid
End Sub

Private Sub m_enumMenuOverlay_MouseMove(ByVal Button As Integer _
                                      , ByVal Shift As Integer _
                                      , ByVal X As Single _
                                      , ByVal Y As Single)
    ClearCrossBarHover hzEnumMenu
    Dim idx As Long: idx = CLng(Int((Y - 3!) / SnapY(18.75!)))
    SetEnumMenuHoverIdx idx
End Sub

Private Sub m_enumMenuOverlay_MouseDown(ByVal Button As Integer _
                                      , ByVal Shift As Integer _
                                      , ByVal X As Single _
                                      , ByVal Y As Single)
    If Button <> 1 Then
        CloseEnumMenu
        FocusGrid
        Exit Sub
    End If
    Dim idx As Long: idx = CLng(Int((Y - 3!) / SnapY(18.75!)))
    If idx >= 0 And idx < m_enumMenuItemCount Then
        ExecuteEnumPick idx
    Else
        CloseEnumMenu
    End If
    FocusGrid
End Sub

Private Sub m_inputBox_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode.Value = vbKeyReturn Then
        KeyCode.Value = 0
        CommitActiveEdit
        FocusGrid
    ElseIf KeyCode.Value = vbKeyEscape Then
        KeyCode.Value = 0
        CancelActiveEdit False
        FocusGrid
    ElseIf KeyCode.Value = vbKeyTab Then
        KeyCode.Value = 0
        Dim wasKey As Boolean: wasKey = m_editState.isKeyEdit
        Dim isBackTab As Boolean: isBackTab = ((Shift And 1) <> 0)
        CommitActiveEdit
        FocusGrid
        If m_viewMode = jeViewTree And m_activeViewRow >= 0 Then
            Dim tabNd As Long: tabNd = GetActiveNodeIndex()
            If wasKey And Not isBackTab Then
                m_activeCol = 2
                EnsureColVisible 2
                SyncSelectionChrome True
                If tabNd >= 0 Then
                    Dim tabNt As jeNodeType: tabNt = m_nodes(tabNd).NodeType
                    Dim tabSch As Long: tabSch = ResolveSchemaForNode(tabNd)
                    Dim tabIsEnum As Boolean
                    If tabSch >= 0 Then tabIsEnum = (m_schemaNodes(tabSch).EnumCount > 0)
                    If tabNt <> jeObject And tabNt <> jeArray And tabNt <> jeBoolean And Not tabIsEnum And CanEditNodeValue(tabNd) Then
                        BeginEditActiveCell vbNullString, False
                    End If
                End If
            ElseIf (Not wasKey) And isBackTab And tabNd >= 0 Then
                If CanRenameNodeKey(tabNd) Then
                    m_activeCol = 0
                    EnsureColVisible 0
                    SyncSelectionChrome True
                    BeginEditActiveCell vbNullString, True
                End If
            End If
        ElseIf m_viewMode = jeViewTable And m_activeViewRow >= 0 Then
            Dim nextC As Long
            If m_tblIsObjectPropTable Then
                ' Skip non-text Type badge column (col 1): jump cleanly between Key (0) <-> Value (2)
                If isBackTab Then nextC = 0 Else nextC = 2
            Else
                Dim stepC As Long: stepC = IIf(isBackTab, -1, 1)
                nextC = ClampLng(m_activeCol + stepC, 1, MaxLng(1, m_tblColCount - 1))
            End If
            If nextC <> m_activeCol Then
                m_activeCol = nextC
                EnsureColVisible nextC
                SyncSelectionChrome True
                Dim nextCellNd As Long: nextCellNd = GetTableCellNode(m_activeViewRow, nextC)
                Dim skipAutoEdit As Boolean
                If m_tblIsObjectPropTable And nextC = 0 Then
                    If nextCellNd >= 0 Then skipAutoEdit = (Not CanRenameNodeKey(nextCellNd))
                ElseIf nextCellNd >= 0 Then
                    Dim nxtNt As jeNodeType: nxtNt = m_nodes(nextCellNd).NodeType
                    Dim nxtSch As Long: nxtSch = ResolveSchemaForNode(nextCellNd)
                    Dim nxtIsEnum As Boolean
                    If nxtSch >= 0 Then nxtIsEnum = (m_schemaNodes(nxtSch).EnumCount > 0)
                    skipAutoEdit = (nxtNt = jeObject Or nxtNt = jeArray Or nxtNt = jeBoolean Or nxtIsEnum Or Not CanEditNodeValue(nextCellNd))
                Else
                    Dim spKeyTab As String: spKeyTab = m_tblCols(nextC).keyName
                    Dim spRowTab As Long: spRowTab = m_tblRowNodes(m_activeViewRow)
                    Dim spSchTab As Long: spSchTab = ResolveSchemaForChildKey(spRowTab, spKeyTab)
                    Dim spEnumTab As Boolean
                    If spSchTab >= 0 Then spEnumTab = (m_schemaNodes(spSchTab).EnumCount > 0)
                    skipAutoEdit = spEnumTab Or (Not CanEditSparseCell(spRowTab, spKeyTab))
                End If
                If Not skipAutoEdit Then
                    BeginEditActiveCell vbNullString, (m_tblIsObjectPropTable And nextC = 0)
                End If
            End If
        End If
    End If
End Sub

Private Function HandleOpenPopupKeyDown(ByVal KeyCode As MSForms.ReturnInteger) As Boolean
    If Not (m_ctxOpen Or m_typeMenuOpen Or m_enumMenuOpen) Then Exit Function
    HandleOpenPopupKeyDown = True
    Select Case KeyCode.Value
        Case vbKeyEscape
            KeyCode.Value = 0
            CloseAllPopups
        Case vbKeyDown
            KeyCode.Value = 0
            If m_ctxOpen Then
                MoveContextMenuHoverStep 1
            ElseIf m_typeMenuOpen Then
                MoveTypeMenuHoverStep 1
            Else
                MoveEnumMenuHoverStep 1
            End If
        Case vbKeyUp
            KeyCode.Value = 0
            If m_ctxOpen Then
                MoveContextMenuHoverStep -1
            ElseIf m_typeMenuOpen Then
                MoveTypeMenuHoverStep -1
            Else
                MoveEnumMenuHoverStep -1
            End If
        Case vbKeyReturn
            KeyCode.Value = 0
            If m_ctxOpen Then
                If m_ctxHoverIdx >= 0 And m_ctxHoverIdx < m_ctxItemCount Then
                    If m_ctxItems(m_ctxHoverIdx).Enabled Then ExecuteContextMenuAction m_ctxItems(m_ctxHoverIdx).ActionKey
                Else
                    CloseContextMenu
                End If
            ElseIf m_typeMenuOpen Then
                If m_typeMenuHoverIdx >= 0 And m_typeMenuHoverIdx < TYPE_MENU_ITEMS Then
                    If m_typeMenuAllowed(m_typeMenuHoverIdx) Then ExecuteTypePick m_typeMenuHoverIdx
                Else
                    CloseTypeMenu
                End If
            Else
                If m_enumMenuHoverIdx >= 0 And m_enumMenuHoverIdx < m_enumMenuItemCount Then
                    ExecuteEnumPick m_enumMenuHoverIdx
                Else
                    CloseEnumMenu
                End If
            End If
        Case vbKeySpace
            KeyCode.Value = 0
            If m_typeMenuOpen Then
                If m_typeMenuHoverIdx >= 0 And m_typeMenuHoverIdx < TYPE_MENU_ITEMS Then
                    If m_typeMenuAllowed(m_typeMenuHoverIdx) Then ExecuteTypePick m_typeMenuHoverIdx
                Else
                    CloseTypeMenu
                End If
            ElseIf m_enumMenuOpen Then
                If m_enumMenuHoverIdx >= 0 And m_enumMenuHoverIdx < m_enumMenuItemCount Then
                    ExecuteEnumPick m_enumMenuHoverIdx
                Else
                    CloseEnumMenu
                End If
            Else
                CloseContextMenu
            End If
        Case vbKeyShift, vbKeyControl, vbKeyMenu
            ' Ignore standalone modifier keys (prevents Shift+F10 auto-repeat from dismissing menu)
        Case Else
            KeyCode.Value = 0
            CloseAllPopups
    End Select
End Function

'===============================================================================
' Keyboard Navigation & Shortcuts (Hosted via Hidden m_focusSink)
'===============================================================================
Private Sub m_focusSink_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    RaiseEvent KeyDown(KeyCode, Shift)
    If KeyCode.Value = 0 Then Exit Sub
    '
    Dim isCtrl As Boolean: isCtrl = ((Shift And 2) <> 0)
    Dim isShift As Boolean: isShift = ((Shift And 1) <> 0)
    Dim isAlt As Boolean: isAlt = ((Shift And 4) <> 0)
    '
    If HandleOpenPopupKeyDown(KeyCode) Then Exit Sub
    '
    ' Escape clears active filters & search (even when 0 rows visible!)
    If KeyCode.Value = vbKeyEscape Then
        KeyCode.Value = 0
        If HasAnyActiveFilter() Then ClearAllFiltersAction
        Exit Sub
    End If
    '
    ' Never execute Tree/Table grid mutations when Raw JSON view is active
    If m_viewMode = jeViewRaw Then
        If isCtrl And Not isAlt And KeyCode.Value = vbKeyT Then
            KeyCode.Value = 0
            SwitchViewMode jeViewTree, -1
        End If
        Exit Sub
    End If
    '
    ' Global Ctrl / Alt shortcuts (exclude Ctrl+Alt = AltGr on international layouts!)
    If isCtrl And Not isAlt Then
        Select Case KeyCode.Value
            Case vbKeyF
                KeyCode.Value = 0
                CloseAllPopups
                If m_showToolbar And Not m_searchBox Is Nothing And Not m_searchFrame Is Nothing Then
                    If m_searchFrame.Visible Then
                        m_isSearchFocused = True
                        RefreshToolbar
                        On Error Resume Next
                        m_searchBox.SetFocus
                        m_searchBox.SelStart = 0
                        m_searchBox.SelLength = m_searchBox.TextLength
                        On Error GoTo 0
                    End If
                End If
                Exit Sub
            Case vbKeyZ
                KeyCode.Value = 0
                If isShift Then Redo Else Undo
                Exit Sub
            Case vbKeyY
                KeyCode.Value = 0
                Redo
                Exit Sub
            Case vbKeyC, vbKeyInsert
                KeyCode.Value = 0
                CopyActiveNodeValue
                Exit Sub
            Case vbKeyP
                If isShift Then
                    KeyCode.Value = 0
                    CopyActiveJsonPath
                    Exit Sub
                End If
            Case vbKeyV
                KeyCode.Value = 0
                Dim pasteAsChild As Boolean: pasteAsChild = True
                If m_viewMode = jeViewTable And m_activeCol >= 0 And m_activeCol < m_tblColCount Then
                    If m_tblCols(m_activeCol).IsIndexCol Then pasteAsChild = False
                End If
                PasteJsonFromClipboard pasteAsChild
                Exit Sub
            Case vbKeyD
                KeyCode.Value = 0
                DuplicateNodeAction GetActiveStructuralNode()
                Exit Sub
            Case vbKeyT
                KeyCode.Value = 0
                If m_viewMode = jeViewTree Then
                    SwitchViewMode jeViewTable, -1
                Else
                    SwitchViewMode jeViewTree, -1
                End If
                Exit Sub
        End Select
    End If
    '
    If isAlt And Not isCtrl Then
        Select Case KeyCode.Value
            Case vbKeyUp
                KeyCode.Value = 0
                MoveNodeAction GetActiveStructuralNode(), True
                Exit Sub
            Case vbKeyDown
                KeyCode.Value = 0
                MoveNodeAction GetActiveStructuralNode(), False
                Exit Sub
            Case vbKeyLeft
                KeyCode.Value = 0
                NavigateUp
                Exit Sub
        End Select
    End If
    '
    ' Insert (plain = Add, Shift+Insert = Paste) and Shift+F10/Apps work even when 0 rows visible!
    If KeyCode.Value = vbKeyInsert Then
        KeyCode.Value = 0
        If isShift And Not isCtrl And Not isAlt Then
            Dim shiftPasteChild As Boolean: shiftPasteChild = True
            If m_viewMode = jeViewTable And m_activeCol >= 0 And m_activeCol < m_tblColCount Then
                If m_tblCols(m_activeCol).IsIndexCol Then shiftPasteChild = False
            End If
            PasteJsonFromClipboard shiftPasteChild
        ElseIf Not isCtrl And Not isShift And Not isAlt Then
            AddNewChildOrRow
        End If
        Exit Sub
    End If
    Dim rowCnt As Long: rowCnt = GetViewRowCount()
    If (KeyCode.Value = VK_APPS Or (KeyCode.Value = vbKeyF10 And isShift)) Then
        KeyCode.Value = 0
        If rowCnt <= 0 Or m_activeViewRow < 0 Then
            OpenContextMenuAt m_bodyFrame.Left + 12!, m_bodyFrame.Top + 12!, True
        Else
            EnsureRowVisible m_activeViewRow
            EnsureColVisible m_activeCol
            Dim kbTop As Single: kbTop = GetRowTopPt(m_activeViewRow, m_renderedFirstRow, m_bodyFrame.ScrollTop)
            Dim kbHostX As Single: kbHostX = m_bodyFrame.Left + GetColLeftPt(m_activeCol) - m_bodyFrame.ScrollLeft + 8!
            Dim kbHostY As Single: kbHostY = m_bodyFrame.Top + (kbTop - m_bodyFrame.ScrollTop) + m_rowHeight
            OpenContextMenuAt kbHostX, kbHostY
        End If
        Exit Sub
    End If
    If rowCnt <= 0 Then Exit Sub
    Dim colCnt As Long: colCnt = GetActiveColCount()
    Dim visRows As Long: visRows = MaxLng(1, CLng(Int(m_bodyInH / m_rowHeight)))
    Dim actNd As Long: actNd = GetActiveNodeIndex()
    '
    Select Case KeyCode.Value
        Case vbKeyUp
            KeyCode.Value = 0
            If m_activeViewRow > 0 Then MoveSelectionTo m_activeViewRow - 1, m_activeCol
        Case vbKeyDown
            KeyCode.Value = 0
            If m_activeViewRow < rowCnt - 1 Then MoveSelectionTo m_activeViewRow + 1, m_activeCol
        Case vbKeyPageUp
            KeyCode.Value = 0
            MoveSelectionTo MaxLng(0, m_activeViewRow - visRows), m_activeCol
        Case vbKeyPageDown
            KeyCode.Value = 0
            MoveSelectionTo MinLng(rowCnt - 1, m_activeViewRow + visRows), m_activeCol
        Case vbKeyHome
            KeyCode.Value = 0
            MoveSelectionTo 0, m_activeCol
        Case vbKeyEnd
            KeyCode.Value = 0
            MoveSelectionTo rowCnt - 1, m_activeCol
        Case vbKeyRight
            KeyCode.Value = 0
            If m_viewMode = jeViewTree And m_activeCol = 0 And actNd >= 0 Then
                If (m_nodes(actNd).NodeType = jeObject Or m_nodes(actNd).NodeType = jeArray) And Not m_nodes(actNd).Expanded Then
                    ToggleNodeExpand actNd
                    Exit Sub
                End If
            End If
            If m_activeCol < colCnt - 1 Then MoveSelectionTo m_activeViewRow, m_activeCol + 1
        Case vbKeyLeft
            KeyCode.Value = 0
            If m_viewMode = jeViewTree And m_activeCol = 0 And actNd >= 0 Then
                If (m_nodes(actNd).NodeType = jeObject Or m_nodes(actNd).NodeType = jeArray) And m_nodes(actNd).Expanded Then
                    ToggleNodeExpand actNd
                    Exit Sub
                ElseIf m_nodes(actNd).parentIdx >= 0 Then
                    Dim pRow As Long: pRow = FindViewRowForNode(m_nodes(actNd).parentIdx)
                    If pRow >= 0 Then MoveSelectionTo pRow, 0
                    Exit Sub
                End If
            End If
            If m_activeCol > 0 Then MoveSelectionTo m_activeViewRow, m_activeCol - 1
        Case vbKeyF2
            KeyCode.Value = 0
            BeginEditActiveCell vbNullString, False
        Case vbKeyReturn
            KeyCode.Value = 0
            BeginEditActiveCell vbNullString, False
        Case vbKeySpace
            KeyCode.Value = 0
            If actNd >= 0 Then
                If m_nodes(actNd).NodeType = jeBoolean Then
                    ToggleBooleanNode actNd
                ElseIf m_viewMode = jeViewTree And (m_nodes(actNd).NodeType = jeObject Or m_nodes(actNd).NodeType = jeArray) Then
                    ToggleNodeExpand actNd
                End If
            End If
        Case vbKeyDelete
            KeyCode.Value = 0
            DeleteNodeAction GetActiveStructuralNode()
    End Select
End Sub

Private Sub m_focusSink_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If m_ctxOpen Or m_typeMenuOpen Or m_enumMenuOpen Or m_readOnly Or m_viewMode = jeViewRaw Then
        KeyAscii.Value = 0
        Exit Sub
    End If
    Dim code As Long: code = CLng(KeyAscii.Value) And &HFFFF&
    KeyAscii.Value = 0
    If code >= 33 And code <> 127 Then
        BeginEditActiveCell ChrW$(code), False
    End If
End Sub

Private Sub SyncSelectionChrome(ByVal didChange As Boolean)
    If didChange Then ClearActionErrorState
    UpdateBodyOverlays m_renderedFirstRow, m_renderedLastRow, m_bodyFrame.ScrollTop
    RefreshBreadcrumb
    RefreshFooter
    If didChange Then RaiseSelectionChanged
End Sub

Private Sub MoveSelectionTo(ByVal newRow As Long, ByVal newCol As Long)
    Dim rowCnt As Long: rowCnt = GetViewRowCount()
    If rowCnt <= 0 Then Exit Sub
    Dim nextR As Long: nextR = ClampLng(newRow, 0, rowCnt - 1)
    Dim nextC As Long: nextC = ClampLng(newCol, 0, MaxLng(0, GetActiveColCount() - 1))
    Dim changed As Boolean: changed = (nextR <> m_activeViewRow Or nextC <> m_activeCol)
    m_activeViewRow = nextR
    m_activeCol = nextC
    EnsureRowVisible m_activeViewRow
    EnsureColVisible m_activeCol
    If Not changed Then Exit Sub
    SyncSelectionChrome True
End Sub

Private Sub EnsureColVisible(ByVal colIdx As Long)
    If Not m_isInitialized Or m_bodyFrame Is Nothing Or m_viewMode = jeViewRaw Then Exit Sub
    If colIdx < 0 Or colIdx >= GetActiveColCount() Then Exit Sub
    Dim colL As Single: colL = GetColLeftPt(colIdx)
    Dim colR As Single: colR = colL + GetColWidthPt(colIdx)
    Dim curLeft As Single: curLeft = m_bodyFrame.ScrollLeft
    Dim nextLeft As Single: nextLeft = curLeft
    If colL < curLeft Then
        nextLeft = colL
    ElseIf colR > curLeft + m_bodyInW Then
        nextLeft = MinSng(colL, MaxSng(0!, colR - m_bodyInW))
    End If
    nextLeft = ClampSng(nextLeft, 0!, MaxSng(0!, m_canvasW - m_bodyInW))
    If Abs(nextLeft - curLeft) > 0.1! Then
        m_inScrollSync = True
        m_bodyFrame.ScrollLeft = nextLeft
        If m_showHeaders And Not m_headerFrame Is Nothing Then m_headerFrame.ScrollLeft = nextLeft
        m_inScrollSync = False
    End If
End Sub

Private Sub FocusGrid()
    If m_isSearchFocused Then
        m_isSearchFocused = False
        RefreshToolbar
    End If
    If m_focusSink Is Nothing Then Exit Sub
    On Error Resume Next
    m_focusSink.SetFocus
    On Error GoTo 0
End Sub

Private Sub RaiseSelectionChanged()
    Dim nd As Long: nd = GetActiveNodeIndex()
    If nd >= 0 Then
        RaiseEvent SelectionChanged(GetNodeJsonPath(nd), m_nodes(nd).NodeType)
    End If
End Sub

'===============================================================================
' Native Clipboard Read/Write (Zero External Dependencies)
'===============================================================================
Private Sub PutClipboardTextNative(ByRef textVal As String)
    Dim copiedOk As Boolean
    If LenB(textVal) > 0 And Not m_focusSink Is Nothing Then
        On Error Resume Next
        m_focusSink.MultiLine = True
        m_focusSink.Value = textVal
        m_focusSink.SelStart = 0
        m_focusSink.SelLength = m_focusSink.TextLength
        m_focusSink.Copy
        copiedOk = (Err.Number = 0)
        Err.Clear
        m_focusSink.Value = vbNullString
        m_focusSink.MultiLine = False
        On Error GoTo 0
    End If
    If Not copiedOk Then
        On Error Resume Next
        Dim dobj As New MSForms.DataObject
        dobj.SetText textVal
        dobj.PutInClipboard
        On Error GoTo 0
    End If
End Sub

Private Function ReadClipboardTextNative() As String
    Dim res As String
    If Not m_focusSink Is Nothing Then
        On Error Resume Next
        m_focusSink.MultiLine = True
        m_focusSink.Value = vbNullString
        m_focusSink.Paste
        If Err.Number = 0 Then res = m_focusSink.Value
        Err.Clear
        m_focusSink.Value = vbNullString
        m_focusSink.MultiLine = False
        On Error GoTo 0
    End If
    If LenB(res) = 0 Then
        On Error Resume Next
        Dim dobj As New MSForms.DataObject
        dobj.GetFromClipboard
        If Err.Number = 0 Then res = dobj.GetText
        Err.Clear
        On Error GoTo 0
    End If
    ReadClipboardTextNative = res
End Function

'===============================================================================
' 64-Bit FM20.DLL Safe Font, DPI, Color & Math Helpers
'===============================================================================
' Uses Weight (VT_I2: 400/700) and late-bound VT_I4 (0&/-1&) to bypass 64-bit
' FM20.DLL's broken VT_BOOL stack-VARIANT upper-word check on MSForms.NewFont!
Private Sub SetFontBoldSafe(ByVal fnt As MSForms.NewFont, ByVal wantBold As Boolean)
    If fnt Is Nothing Then Exit Sub
    Dim wantW As Integer: wantW = IIf(wantBold, 700, 400)
    If fnt.Weight <> wantW Then fnt.Weight = wantW
End Sub

Private Sub SetFontItalicSafe(ByVal fntObj As Object, ByVal wantItalic As Boolean)
    If fntObj Is Nothing Then Exit Sub
    If CBool(fntObj.Italic) <> wantItalic Then fntObj.Italic = CLng(wantItalic)
End Sub

Private Sub SyncLabelFont(ByVal lbl As MSForms.Label _
                        , ByVal fName As String _
                        , ByVal fSize As Single _
                        , ByVal isBold As Boolean _
                        , ByVal isItalic As Boolean)
    If lbl Is Nothing Then Exit Sub
    Dim fnt As MSForms.NewFont: Set fnt = lbl.Font
    If fnt.Name <> fName Then fnt.Name = fName
    If Abs(fnt.Size - fSize) > 0.05! Then fnt.Size = fSize
    SetFontBoldSafe fnt, isBold
    SetFontItalicSafe fnt, isItalic
End Sub

Private Sub SyncTextBoxFont(ByVal tb As MSForms.TextBox, ByVal fName As String, ByVal fSize As Single)
    If tb Is Nothing Then Exit Sub
    Dim fnt As MSForms.NewFont: Set fnt = tb.Font
    If fnt.Name <> fName Then fnt.Name = fName
    If Abs(fnt.Size - fSize) > 0.05! Then fnt.Size = fSize
    SetFontBoldSafe fnt, False
    SetFontItalicSafe fnt, False
End Sub

Private Sub EnsureMeasureLabelFont(ByVal fName As String, ByVal fSize As Single, ByVal isBold As Boolean)
    If m_measureLabel Is Nothing Then Exit Sub
    If m_measureFontName = fName And Abs(m_measureFontSize - fSize) <= 0.05! And m_measureFontBold = isBold Then Exit Sub
    SyncLabelFont m_measureLabel, fName, fSize, isBold, False
    m_measureFontName = fName
    m_measureFontSize = fSize
    m_measureFontBold = isBold
End Sub

Private Sub SyncAllFonts()
    If Not m_isInitialized Then Exit Sub
    Dim s As Long, c As Long
    For s = 0 To m_poolCount - 1
        For c = 0 To m_pool(s).CellCap - 1
            SyncLabelFont m_pool(s).Cells(c), m_fontName, m_fontSize, False, False
            ResetCellCache m_pool(s).CellCache(c)
        Next c
    Next s
    For c = 0 To m_headerColCap - 1
        SyncLabelFont m_headerLabels(c), m_fontName, MaxSng(8!, m_fontSize - 0.5!), True, False
        If Not m_headerSortLabels(c) Is Nothing Then
            SyncLabelFont m_headerSortLabels(c), m_fontName, MaxSng(5.5!, m_fontSize - 3!), False, False
        End If
    Next c
    For c = 0 To BREADCRUMB_MAX_SEGS - 1
        If Not m_pathSegLbls(c) Is Nothing Then
            SyncLabelFont m_pathSegLbls(c), m_fontName, 8.25!, False, False
        End If
    Next c
    m_bcDirty = True
    If m_ctxBuilt Then
        For c = 0 To CTX_MENU_MAX_ITEMS - 1
            If Not m_ctxItemLbls(c) Is Nothing Then SyncLabelFont m_ctxItemLbls(c), m_fontName, 8.25!, False, False
            If Not m_ctxShortLbls(c) Is Nothing Then SyncLabelFont m_ctxShortLbls(c), m_fontName, 7.75!, False, False
        Next c
    End If
    If Not m_emptyLabel Is Nothing Then
        SyncLabelFont m_emptyLabel, m_fontName, m_fontSize, False, True
    End If
    If m_typeMenuBuilt Then
        For c = 0 To TYPE_MENU_ITEMS - 1
            If Not m_typeMenuLbls(c) Is Nothing Then SyncLabelFont m_typeMenuLbls(c), m_fontName, 8.5!, False, False
            If Not m_typeMenuBadgeTxt(c) Is Nothing Then SyncLabelFont m_typeMenuBadgeTxt(c), m_fontName, 8!, True, False
        Next c
    End If
    If m_enumMenuBuilt And m_enumMenuLblCap > 0 Then
        For c = 0 To m_enumMenuLblCap - 1
            If Not m_enumMenuLbls(c) Is Nothing Then SyncLabelFont m_enumMenuLbls(c), m_fontName, 8.5!, False, False
        Next c
    End If
End Sub

Private Function IsShiftDown() As Boolean
    #If Mac = 0 Then
        IsShiftDown = (GetKeyState(vbKeyShift) < 0)
    #End If
End Function

Private Sub RecalcMetricsFromFont()
    If m_measureLabel Is Nothing Then
        m_measuredTextHeight = SnapY(m_fontSize * 1.35!)
    Else
        EnsureMeasureLabelFont m_fontName, m_fontSize, False
        m_measureLabel.Caption = "Agjpqy"
        m_measuredTextHeight = SnapY(MaxSng(10.5!, m_measureLabel.Height))
    End If
    ' Multiple of 18 pt (>= 36 pt = 1270 HIMETRIC) eliminates IFont::SetRatio drift across all DPIs!
    m_cellLabelHeightPt = CSng(MaxLng(2, CLng(Int((m_measuredTextHeight + m_linePtY + 17.99!) / 18!)))) * 18!
    If Not m_customRowHeight Then
        m_rowHeight = SnapY(MaxSng(18!, m_measuredTextHeight + 7.5!))
    End If
End Sub

Private Function MeasureTextWidth(ByVal txt As String, ByVal fSize As Single, ByVal isBold As Boolean) As Single
    If LenB(txt) = 0 Then Exit Function
    If m_measureLabel Is Nothing Then
        MeasureTextWidth = CSng(Len(txt)) * (fSize * 0.58!)
        Exit Function
    End If
    EnsureMeasureLabelFont m_fontName, fSize, isBold
    m_measureLabel.Caption = txt
    MeasureTextWidth = m_measureLabel.Width
End Function

Private Function ChevronDownGlyph() As String
    #If Mac Then
        ChevronDownGlyph = "v"
    #Else
        ChevronDownGlyph = ChrW$(UNICODE_CHEVRON_DOWN)
    #End If
End Function

Private Function ChevronRightGlyph() As String
    #If Mac Then
        ChevronRightGlyph = ">"
    #Else
        ChevronRightGlyph = ChrW$(UNICODE_CHEVRON_RIGHT)
    #End If
End Function

Private Function SortGlyph(ByVal dir As jeSortDirection) As String
    #If Mac Then
        If dir = jeSortAscending Then SortGlyph = "^" Else SortGlyph = "v"
    #Else
        If dir = jeSortAscending Then
            SortGlyph = ChrW$(UNICODE_SORT_UP)
        Else
            SortGlyph = ChrW$(UNICODE_SORT_DOWN)
        End If
    #End If
End Function

Private Function ClearGlyph() As String
    #If Mac Then
        ClearGlyph = "x"
    #Else
        ClearGlyph = ChrW$(UNICODE_MULTIPLY_X)
    #End If
End Function

Private Sub InitDPI()
    Dim ppiX As Long: ppiX = 96
    Dim ppiY As Long: ppiY = 96
    #If Mac = 0 Then
        #If VBA7 Then
            Dim hDC As LongPtr
        #Else
            Dim hDC As Long
        #End If
        hDC = GetDC(0)
        If hDC <> 0 Then
            Dim dx As Long: dx = GetDeviceCaps(hDC, LOGPIXELSX)
            Dim dy As Long: dy = GetDeviceCaps(hDC, LOGPIXELSY)
            ReleaseDC 0, hDC
            If dx > 0 Then ppiX = dx
            If dy > 0 Then ppiY = dy
        End If
    #End If
    m_pxToPtX = 72! / CSng(ppiX)
    m_pxToPtY = 72! / CSng(ppiY)
    m_ptToPxX = CDbl(ppiX) / 72#
    m_ptToPxY = CDbl(ppiY) / 72#
    ' Exact 1-device-pixel HIMETRIC line thickness ((HIMETRIC * DPI) >= 2540) across 100%..300% DPI!
    m_linePtX = CSng(CDbl(Int(2540# / CDbl(ppiX)) + 1) * 72# / 2540# + 0.005)
    m_linePtY = CSng(CDbl(Int(2540# / CDbl(ppiY)) + 1) * 72# / 2540# + 0.005)
End Sub

Private Function SnapX(ByVal pts As Single) As Single
    SnapX = CSng(CLng(CDbl(pts) * m_ptToPxX)) * m_pxToPtX
End Function

Private Function SnapY(ByVal pts As Single) As Single
    SnapY = CSng(CLng(CDbl(pts) * m_ptToPxY)) * m_pxToPtY
End Function

Private Function ResolveNativeColor(ByVal col As Long) As Long
    If (col And &H80000000) <> 0 Then
        Select Case (col And &HFF&)
            Case 5:  ResolveNativeColor = RGB(255, 255, 255)
            Case 8:  ResolveNativeColor = RGB(0, 0, 0)
            Case 13: ResolveNativeColor = RGB(0, 120, 215)
            Case 15: ResolveNativeColor = RGB(240, 240, 240)
            Case Else: ResolveNativeColor = RGB(240, 240, 240)
        End Select
    Else
        ResolveNativeColor = col And &HFFFFFF
    End If
End Function

Private Function BlendColor(ByVal baseRGB As Long, ByVal mixRGB As Long, ByVal ratio As Single) As Long
    Dim c1 As Long: c1 = ResolveNativeColor(baseRGB)
    Dim c2 As Long: c2 = ResolveNativeColor(mixRGB)
    Dim t As Single: t = ClampSng(ratio, 0!, 1!)
    Dim r1 As Long: r1 = c1 And &HFF&
    Dim g1 As Long: g1 = (c1 \ &H100&) And &HFF&
    Dim b1 As Long: b1 = (c1 \ &H10000) And &HFF&
    Dim r2 As Long: r2 = c2 And &HFF&
    Dim g2 As Long: g2 = (c2 \ &H100&) And &HFF&
    Dim b2 As Long: b2 = (c2 \ &H10000) And &HFF&
    BlendColor = RGB(CLng(r1 + (r2 - r1) * t) _
                   , CLng(g1 + (g2 - g1) * t) _
                   , CLng(b1 + (b2 - b1) * t))
End Function

Private Function MaxSng(ByVal a As Single, ByVal b As Single) As Single
    If a > b Then MaxSng = a Else MaxSng = b
End Function

Private Function MinSng(ByVal a As Single, ByVal b As Single) As Single
    If a < b Then MinSng = a Else MinSng = b
End Function

Private Function ClampSng(ByVal v As Single, ByVal minV As Single, ByVal maxV As Single) As Single
    If v < minV Then
        ClampSng = minV
    ElseIf v > maxV Then
        ClampSng = maxV
    Else
        ClampSng = v
    End If
End Function

Private Function MaxLng(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxLng = a Else MaxLng = b
End Function

Private Function MinLng(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinLng = a Else MinLng = b
End Function

Private Function ClampLng(ByVal v As Long, ByVal minV As Long, ByVal maxV As Long) As Long
    If v < minV Then
        ClampLng = minV
    ElseIf v > maxV Then
        ClampLng = maxV
    Else
        ClampLng = v
    End If
End Function
