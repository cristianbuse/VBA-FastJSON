# CustomJsonEditor — Native MSForms JSON Viewer & Editor for VBA-FastJSON

[`src/CustomJsonEditor.cls`](src/CustomJsonEditor.cls) is a standalone, pure-VBA / MSForms interactive JSON viewer and editor built directly on top of [`src/LibJSON.bas`](src/LibJSON.bas) (and a `Dictionary`: [VBA-FastDictionary](https://github.com/cristianbuse/VBA-FastDictionary) or `Scripting.Dictionary`).

All RFC 8259 parsing, encoding detection (`UTF-8` / `UTF-16` / `UTF-32`), number validation, and serialization delegate directly to `LibJSON.bas` — zero duplicate parser or serializer code.

![CustomJsonEditor Demo](images/demo.gif)

## Table of Contents

- [Views & Features](#views--features)
- [Quick Start](#quick-start)
- [Interactive Demo](#interactive-demo)
- [Direct LibJSON Integration](#direct-libjson-integration)
- [Read-Only & Schema Enforcement](#read-only--schema-enforcement)
- [Keyboard & Mouse Shortcuts](#keyboard--mouse-shortcuts)
- [Public API Reference](#public-api-reference)

---

## Views & Features

Plain multi-line `MSForms.TextBox` controls make editing nested JSON error-prone (broken quotes/commas, no folding, no type clarity, hard to scan arrays of objects). `CustomJsonEditor` provides three synchronized views backed by a single virtualized MSForms control pool:

1. **Tree-Grid View (`jeViewTree`, default)** — Best for deeply nested or asymmetrical JSON (configs, API payloads, settings):
   - Three resizable columns: **`Key / Node` | `Type` | `Value / Preview`**.
   - Clickable expand/collapse chevrons (`▼` / `►`) with depth indentation and inline collapsed previews (`{ 4 keys }  id: 1, name: "Alice", ...`).
   - Color-coded **Type badges** (`{}`, `[]`, `str`, `num`, `bool`, `null`). Click any badge to convert its JSON type via an inline Type Picker popup.
   - Syntax-colored values, one-click boolean checkboxes, inline double-click / `F2` / direct-type editing, and search with auto-expand.
2. **Table-Grid View (`jeViewTable`, JSONGrid-inspired)** — Best for arrays of objects (`[{...}, {...}]`) and tabular inspection:
   - Automatically discovers the union of object keys as resizable columns (including the last column) with row indices (`[0]`, `[1]`, ...).
   - **Single- and multi-column sorting**: click a column header to sort (`▲`/`▼`); **`Shift+Click`** additional headers to sort by multiple columns with priority badges.
   - **Quick column filtering**: right-click any cell or header to filter by value, exclude value, clear a single column filter, or clear all filters.
   - Primitive cells edit inline like a spreadsheet (editing a missing key on a sparse object creates the property automatically).
   - Nested objects and arrays inside cells render as structured summaries (`{ 3 keys }`, `[ 5 items ]`) — **double-click or press `Enter` to drill down** layer by layer.
   - Works gracefully on primitive arrays (`[#] | [Value]`) and plain objects (`[Key] | [Type] | [Value]`).
3. **Raw JSON View (`jeViewRaw`)** — Best for bulk paste/copy or syntax inspection:
   - Monospace editor (`Consolas`) with live validation as you type and `Line:Col` parse error reporting (positions the caret at the offending character).
   - Context-local bottom action bar with **Apply**, **Pretty**, **Minify**, and **Copy JSON** buttons.
4. **Interactive Breadcrumb Bar (`$ > company > employees[0] > projects`)**:
   - Displays the exact JSONPath of the active node or drill scope.
   - Click any ancestor segment (or `$`) to jump directly up, or click **`Copy Path`** (`Ctrl+Shift+P`).
5. **Context Menus & Extensibility**:
   - Right-click rows, cells, or table headers (or press `Shift+F10`) for context-aware actions: Edit, Change Type, Add Child / Row, Duplicate, Delete, Copy Value / Path / JSON, Paste JSON, Sort, Filter / Clear Filters, AutoFit Column / All Columns, and Undo / Redo.
   - Add custom items dynamically via `BeforeContextMenu`, `AddContextMenuItem`, and `ContextMenuClick`.

---

## Quick Start

1. Import [`src/LibJSON.bas`](src/LibJSON.bas) and [`src/CustomJsonEditor.cls`](src/CustomJsonEditor.cls) into your VBA project (along with `VBA-FastDictionary` or a reference to `Microsoft Scripting Runtime`).
2. Drop a standard `MSForms.Frame` (e.g. `Frame1`) on a UserForm — or create one dynamically via `CustomJsonEditor.Create(Me, L, T, W, H)`.
3. Wire it up in your UserForm code module:

```vb
Option Explicit

Private WithEvents m_json As CustomJsonEditor

Private Sub UserForm_Initialize()
    Set m_json = CustomJsonEditor.Init(Me.Frame1)
    m_json.BeginUpdate
    m_json.LoadJson "{""company"":""Acme"",""employees"":[{""id"":1,""name"":""Elena"",""remote"":true}]}"
    m_json.EndUpdate
End Sub

Private Sub Frame1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not m_json Is Nothing Then m_json.OnHostExit CommitChanges:=True
End Sub

Private Sub UserForm_MouseDown(ByVal Button As Integer _
                             , ByVal Shift As Integer _
                             , ByVal X As Single _
                             , ByVal Y As Single)
    If Not m_json Is Nothing Then m_json.OnHostExit CommitChanges:=True
End Sub

Private Sub m_json_NodeEdited(ByVal JsonPath As String _
                            , ByVal OldValue As String _
                            , ByVal NewValue As String _
                            , ByVal NodeType As jeNodeType)
    Debug.Print "Edited " & JsonPath & ": " & OldValue & " -> " & NewValue
End Sub
```

---

## Interactive Demo

- **Ready-to-run Excel workbook**: [`VBA-FastJSON_UI Demo.xlsm`](VBA-FastJSON_UI%20Demo.xlsm) — includes interactive presets (*Enterprise*, *40-Row Table*, *Deep Config*, *Schema Demo*), *Lock Schema* and *Read-Only* toggles, live event status bar, and mouse-wheel scrolling.
- **Standalone demo source modules** (no external mouse-scroll dependency): [`src/demo/`](src/demo/) contains [`frmJsonDemo.frm`](src/demo/frmJsonDemo.frm), [`frmJsonDemo.frx`](src/demo/frmJsonDemo.frx), and [`JsonDemo.bas`](src/demo/JsonDemo.bas). Import them alongside `LibJSON.bas` and `CustomJsonEditor.cls`, then run `ShowJsonDemo`.

---

## Direct LibJSON Integration

- `LoadJson(RawJson)` accepts a `String` **or** a `Byte()` / `Integer()` array, delegating directly to `LibJSON.Parse` with automatic `UTF-8` / `UTF-16` / `UTF-32` detection.
- `LoadValue(Value)` loads an already-parsed `Dictionary` / `Collection` / array / primitive directly.
- `ExportValue(Optional JsonPath = "$")` returns a live `Dictionary` / `Collection` / primitive `Variant`.
- `ToSerializable()` lets you pass the editor directly to `LibJSON.Serialize(m_json, indentSpaces:=2)`.

---

## Read-Only & Schema Enforcement

### Read-Only Mode
Set `m_json.ReadOnly = True` to lock the editor into inspection mode. All value edits, key renames, type conversions, structural mutations, paste operations, Raw Apply, and Undo/Redo are disabled, while navigation, sorting, filtering, search, expand/collapse, and copying remain fully active.

### Template / Infer-from-Data Mode
Lock the structure and data types from an existing payload or example template so users can edit values and add new array records whose keys and types automatically match the template:

```vb
' Lock keys & types based on the currently loaded JSON:
m_json.LockSchemaFromData

' Or load an explicit example template payload:
m_json.LoadSchemaTemplate "[{""code"":""SQFT"",""factor"":0.092903,""active"":true}]"
```

### JSON Schema Subset Mode
Load a JSON Schema object (as a JSON string or parsed `Dictionary`) with `LoadSchema`:

```vb
m_json.LoadSchema "{""type"":""array"",""minItems"":1,""items"":{""type"":""object"",""additionalProperties"":false,""required"":[""code"",""system"",""factor""],""properties"":{""code"":{""type"":""string"",""minLength"":1},""system"":{""type"":""string"",""enum"":[""Metric"",""Imperial""],""default"":""Metric""},""factor"":{""type"":""number"",""exclusiveMinimum"":0,""default"":1}}}}"
```

- **Supported keywords**: `type` (single type or union array such as `["string","null"]`, including `integer`), `readOnly`, `minimum`, `exclusiveMinimum` (Draft-07 numeric or Draft-04 boolean), `maximum`, `exclusiveMaximum`, `minLength`, `maxLength`, `minItems`, `maxItems`, `default`, `enum`, `properties` (including boolean schemas `true` / `false`), `required`, `additionalProperties` (`false` or sub-schema), and `items`. Any unrecognized keywords or type tokens encountered during `LoadSchema` are reported in `SchemaIgnoredKeywords`.
- **Inline Enum Picker**: Double-clicking or editing a node constrained by `enum` opens an inline dropdown picker of allowed values.
- **Schema-Guided Record Creation**: Adding a row/item to a schema-constrained array scaffolds a complete default object matching `properties`, `required`, and `default` values.
- **Validation Feedback**: Any blocked interactive edit raises `ValidationError(JsonPath, ErrorMessage)` and sets `LastValidationError` without marking an otherwise valid document invalid (`SchemaError` always reflects the current AST). Call `ValidateAgainstSchema` to validate the full document on demand, or `ClearSchema` to return to free-form editing.
- **Host API vs. UI Guards**: `ReadOnly` and schema constraints guard interactive user edits. Programmatic mutators (`SetValue`, `AddChild`, `DeletePath`) remain host-privileged and immediately re-validate the document (`SchemaError` updates on mutation).

---

## Keyboard & Mouse Shortcuts

| Action | Shortcut / Gesture |
| :--- | :--- |
| Navigate rows / columns | `Up` / `Down` / `Left` / `Right`, `PgUp` / `PgDn`, `Home` / `End` |
| Expand / collapse container node | Click `▼`/`►` chevron, `Right`/`Left` on Key col, or `Space` |
| Edit value, rename key, or open Enum Picker | Double-click, `F2`, `Enter`, or start typing directly |
| Toggle boolean value | Single-click `[x]`/`[ ]` or press `Space` |
| Change node type | Single-click the **Type** badge (`str`, `num`, `bool`, `null`, `{}`, `[]`) |
| Sort / multi-column sort (Table) | Click header / `Shift+Click` additional headers |
| Drill into nested Array/Object (Table) | Double-click / `Enter` on nested cell, or press `Ctrl+T` |
| Navigate up one drill level | Click ancestor in Breadcrumb bar, click `Up` pill, or press `Alt+Left` |
| Add child property / Table row | Click `+ Add` / `+ Row` pill or press `Insert` |
| Duplicate / Delete / Reorder node | `Ctrl+D`, `Delete`, `Alt+Up` / `Alt+Down` |
| Context menu (rows, cells, headers) | Right-click or press `Shift+F10` |
| Search & auto-expand matches | `Ctrl+F` (press `Esc` to clear) |
| Copy Value / Copy JSONPath / Paste JSON | `Ctrl+C`, `Ctrl+Shift+P`, `Ctrl+V` |
| Undo / Redo (32 steps) | `Ctrl+Z` / `Ctrl+Y` (`Ctrl+Shift+Z`) |
| Resize / AutoFit columns | Drag header divider / Double-click header divider |

---

## Public API Reference

### Enumerations
- `jeNodeType`: `jeNull`, `jeString`, `jeNumber`, `jeBoolean`, `jeObject`, `jeArray`
- `jeViewMode`: `jeViewTree`, `jeViewTable`, `jeViewRaw`
- `jeToolbarItems` *(bitmask)*: `jeToolNone`, `jeToolSearch`, `jeToolViewSwitch`, `jeToolExpandCollapse`, `jeToolAdd`, `jeToolFormat`, `jeToolAll`
- `jeSortDirection`: `jeSortNone`, `jeSortAscending`, `jeSortDescending`

### Lifecycle
- `CustomJsonEditor.Init(HostFrame As MSForms.Frame) As CustomJsonEditor` *(clears any existing child controls inside `HostFrame`)*
- `CustomJsonEditor.Create(Container As Object, LeftPt, TopPt, WidthPt, HeightPt) As CustomJsonEditor`
- `BeginUpdate()`, `EndUpdate()` *(batches undo snapshots into a single step, defers validation/projection rebuild/repaint, and raises `Change` once on `EndUpdate`)*
- `Refresh()`, `Move(LeftPt, TopPt, WidthPt, HeightPt)`
- `OnHostExit(Optional CommitChanges As Boolean = True) As Boolean` *(returns `False` if unapplied Raw JSON fails validation)*, `ExitEditMode(Optional CommitChanges As Boolean = True)`, `HasPendingEdit` *(Get)*
- `HostFrame` *(Get)*, `BodyFrame` *(Get)*

### JSON I/O & Validation
- `LoadJson(RawJson As Variant) As Boolean` *(accepts `String`, `Byte()`, or `Integer()`; on parse failure, preserves the previous document while setting `IsValid = False` and populating `LastError`)*
- `LoadValue(Value As Variant) As Boolean` *(supports up to 128 nesting levels and 4D arrays; returns `False` on overflow)*
- `ExportValue(Optional JsonPath As String = "$") As Variant`
- `ToSerializable() As Variant`
- `JsonText` *(Get/Let)*, `PrettyJson(Optional Indent As Long = 2) As String`, `CompactJson() As String`, `Clear()` *(note: `JsonText`/`CompactJson` serialize the committed AST; check `HasPendingEdit` or call `OnHostExit(True)` first to include an open edit box or unapplied Raw text)*
- `IsValid`, `LastError`, `LastErrorLine`, `LastErrorCol`, `NodeCount`

### Schema Enforcement
- `LoadSchema(SchemaJson As Variant) As Boolean`
- `LoadSchemaTemplate(TemplateJson As Variant) As Boolean`
- `LockSchemaFromData() As Boolean`
- `ClearSchema()`
- `HasSchema`, `SchemaError`, `SchemaErrorPath`, `SchemaIgnoredKeywords`, `LastValidationError`
- `ValidateAgainstSchema(Optional ByRef ErrorPath As String, Optional ByRef ErrorMessage As String) As Boolean`

### JSONPath Queries & Mutations
- `PathExists(JsonPath As String) As Boolean`
- `GetNodeType(JsonPath As String) As jeNodeType`
- `GetValue(JsonPath As String, Optional DefaultValue As Variant = Empty) As Variant`
- `GetSubtreeJson(JsonPath As String, Optional Pretty As Boolean = True) As String`
- `SetValue(JsonPath As String, Value As Variant, Optional ExplicitType As Long = -1) As Boolean` *(use `"$"` for root; empty `""` is rejected; commits open inline edit / applies dirty Raw text first)*
- `AddChild(ParentPath As String, KeyName As String, Value As Variant, Optional ExplicitType As Long = -1) As String`
- `DeletePath(JsonPath As String) As Boolean`
- `SelectPath(JsonPath As String) As Boolean`

### View, Navigation, Sorting, Filtering & Undo
- `ViewMode` (`jeViewTree`, `jeViewTable`, `jeViewRaw`), `ScopePath`, `DrillToPath(JsonPath, Optional OpenAsTable = True)`, `NavigateUp()`
- `SelectedPath`, `SelectedKey`, `SelectedValue`, `SelectedType`
- `ExpandAll()`, `CollapseAll()`, `ExpandToDepth(MaxDepth)`
- `SearchFilter` *(Get/Let)*
- `SortBy(Col, Optional Direction = jeSortAscending, Optional AppendMultiSort = False)`, `ClearSort()`, `GetColumnSortDirection(Col)`, `SortCount`
- `FilterColumn(Col, MatchValue, Optional IsExclude = False)`, `ClearColumnFilter(Col)`, `ClearFilters()`, `HasActiveFilters`, `ColumnFilterCount`
- `AddContextMenuItem(ActionKey, Caption, Optional BeginGroup = False, Optional ShortcutText = vbNullString)`
- `Undo()`, `Redo()`, `CanUndo`, `CanRedo`, `ClearUndoHistory()`

### Configuration & Appearance Properties
- **Behavior**: `ReadOnly`, `AllowRawEdit`, `ShowToolbar`, `ToolbarItems`, `ShowBreadcrumb`, `ShowHeaders`, `ShowFooter`, `EnableContextMenu`, `IndentSpaces`, `EscapeNonASCII`, `Enabled`, `Tag`
- **Styling**: `RowHeight`, `FontName`, `FontSize`, `BackColor`, `AlternateRowColor`, `ForeColor`, `HeaderBackColor`, `HeaderForeColor`, `GridLineColor`, `SelectionColor`, `SelectionForeColor`, `HoverColor`, `FooterBackColor`, `FooterForeColor`

### Events
- `Change()` *(raised after every committed AST mutation, Undo/Redo, Clear, or `EndUpdate` batch)*
- `SelectionChanged(JsonPath As String, NodeType As jeNodeType)`
- `BeforeEdit(JsonPath As String, IsKeyEdit As Boolean, ByRef Cancel As Boolean)` *(raised before inline edit, boolean toggle, type/enum pick, paste-replace, and interactive delete)*
- `NodeEdited(JsonPath As String, OldValue As String, NewValue As String, NodeType As jeNodeType)` *(raised after inline edit, boolean toggle, type/enum pick, paste-replace, and `SetValue`)*
- `ViewModeChanged(NewMode As jeViewMode, ScopePath As String)`
- `ParseError(ErrorMessage As String, ErrorLine As Long, ErrorCol As Long)`
- `ValidationError(JsonPath As String, ErrorMessage As String)`
- `KeyDown(KeyCode As MSForms.ReturnInteger, Shift As Integer)`
- `BeforeContextMenu(IsHeader As Boolean, JsonPath As String, Col As Long, ByRef Cancel As Boolean)`
- `ContextMenuClick(ActionKey As String, JsonPath As String, Col As Long)`

### Known Limits
- **Nesting depth & array dimensions**: Maximum nesting depth is 128 levels; `LoadValue` / `SetValue` / `AddChild` support up to 4D arrays.
- **Table columns**: Record Table view displays up to 63 data columns (64 including `#`); when a payload has additional keys, the footer notes `(more keys not shown)`.
- **Floating-point precision**: Numbers outside VBA `Decimal` range are stored as `Double` and serialized with 15 significant digits via `LibJSON.Serialize`.
