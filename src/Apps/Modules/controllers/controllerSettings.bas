Attribute VB_Name = "controllerSettings"
Option Explicit

' =========================================================
' CONTROLLER - SETTINGS (sheet SETTINGS)
'
'   APLIKASI > LOKASI  L8 (dropdown): the application location.
'     It is the default LOKASI of every sheet, the plant of the
'     DASHBOARD and REQUEST UPDATE, and the plant of new users.
'     Changing it moves every LOKASI cell to the new plant.
'
'   DATABASE > TableDatabasePath (from V8): which database
'     each Windows user opens (see coreConfig).
'       USERNAME  Windows login, or * for everybody else
'       PATH DB   the .accdb file or its folder
'       CHECK     double-click: shows the file the row points
'                 to and whether it exists
'     Made on first activation; the old single PATH DB cell
'     (L10) becomes the * row. A change reconnects to the
'     database on next use.
'
'   EMAIL > TO / CC / BCC tables: recipients of KIRIM EMAIL.
' =========================================================

Private Const MODULE_NAME As String = "controllerSettings"

' =========================================================
' ERROR CODES (15600 - 15699)
' =========================================================
' (none)

' Where TableDatabasePath is made (header row), and the
' DATABASE section title above it.
Private Const PATH_TABLE_ANCHOR As String = "V8"
Private Const PATH_SECTION_CELLS As String = "V5:W6"
Private Const PATH_SECTION_TITLE As String = "DATABASE"
Private Const PATH_COLUMN_WIDTH As Double = 60

' Design cells the new parts copy their look from.
Private Const SECTION_STYLE_CELLS As String = "I5:J6"
Private Const STYLE_TABLE_NAME As String = "TableEmailTo"

' The old single PATH DB row (label, path, CHECK).
Private Const LEGACY_PATH_ROW As String = "J10:T10"


' =========================================================
' EVENTS
' =========================================================

Public Sub OnActivate( _
    ByVal ws As Worksheet)

    On Error GoTo ErrorHandler

    Dim errInfo As ErrorInfo

    managerList.ApplyDropdown ws.Range(managerSheet.SETTINGS_PLANT_CELL), managerList.LIST_PLANT

    EnsureDatabasePathTable ws

    Exit Sub

ErrorHandler:
    errInfo = managerError.CaptureError()
    managerError.ShowError errInfo

End Sub


Public Sub OnDoubleClick( _
    ByVal ws As Worksheet, _
    ByVal target As Range, _
    ByRef cancel As Boolean)

    Dim tbl As ListObject
    Dim rowIndex As Long

    Set tbl = FindPathTable(ws)
    If tbl Is Nothing Then Exit Sub

    If managerTable.IsInColumn(target.Cells(1, 1), tbl, coreConfig.DATABASE_PATH_CHECK_COLUMN) Then
        cancel = True
        rowIndex = managerTable.GetRowIndex(tbl, target.Cells(1, 1))
        If rowIndex > 0 Then CheckDatabasePath tbl, rowIndex
    End If

End Sub


Public Sub OnChange( _
    ByVal ws As Worksheet, _
    ByVal target As Range)

    Dim tbl As ListObject

    If managerSheet.IsHit(target, ws, managerSheet.SETTINGS_PLANT_CELL) Then
        ApplyLocation managerSheet.SettingsPlantName()
        Exit Sub
    End If

    Set tbl = FindPathTable(ws)
    If tbl Is Nothing Then Exit Sub

    If Not Intersect(target, tbl.Range) Is Nothing Then
        ' The next database call opens the (new) path.
        managerDatabase.DisconnectFromDatabase
        FillCheckLabels tbl
        Application.StatusBar = "Database " & coreConfig.currentUser() & ": " & _
            coreConfig.DatabasePath()
    End If

End Sub


' =========================================================
' ACTIONS
' =========================================================

' Write plantName into the LOKASI cell of every sheet and
' reload the mobile posts of that plant.
Public Sub ApplyLocation( _
    ByVal plantName As String)

    On Error GoTo ErrorHandler

    Dim state As FormState
    Dim errInfo As ErrorInfo
    Dim target As Variant

    If Len(plantName) = 0 Then Exit Sub

    state = managerForm.BeginBusy("Mengganti lokasi...")

    For Each target In LocationCells()
        managerSheet.GetSheet(CStr(target(0))).Range(CStr(target(1))).Cells(1, 1).value = plantName
    Next target

    managerForm.EndBusy state

    controllerMDPosMobile.EnsurePlant plantName

    Application.StatusBar = "Lokasi aplikasi: " & plantName & "."

    Exit Sub

ErrorHandler:
    errInfo = managerError.CaptureError()
    managerForm.EndBusy state
    managerError.ShowError errInfo

End Sub


' CHECK of one TableDatabasePath row: the file it opens and
' whether that file exists.
Public Sub CheckDatabasePath( _
    ByVal tbl As ListObject, _
    ByVal rowIndex As Long)

    Dim rowUser As String
    Dim rowPath As String
    Dim isPersonal As Boolean
    Dim resolved As String
    Dim message As String

    rowUser = Trim$(managerTable.GetText(tbl, rowIndex, coreConfig.DATABASE_PATH_USER_COLUMN))
    rowPath = Trim$(managerTable.GetText(tbl, rowIndex, coreConfig.DATABASE_PATH_COLUMN))

    isPersonal = Len(rowUser) > 0 And rowUser <> coreConfig.DATABASE_PATH_ANY_USER

    resolved = coreConfig.ResolveDatabasePath(rowPath, isPersonal)

    If FileExists(resolved) Then
        message = "Database ditemukan:" & vbCrLf & resolved
    Else
        message = "Database TIDAK ditemukan:" & vbCrLf & resolved
    End If

    If Not isPersonal Then
        message = message & vbCrLf & vbCrLf & _
            "(Baris * : folder setelah \Users\ diganti dengan user yang membuka aplikasi, " & _
            "di sini " & coreConfig.currentUser() & ".)"
    End If

    message = message & vbCrLf & vbCrLf & _
        "Database yang dipakai " & coreConfig.currentUser() & " saat ini:" & vbCrLf & _
        coreConfig.DatabasePath()

    If FileExists(resolved) Then
        managerForm.ShowInfo message
    Else
        managerForm.ShowWarning message
    End If

End Sub


' =========================================================
' INTERNAL
' =========================================================

' Array(sheet, cell) of every LOKASI cell.
Private Function LocationCells() As Variant

    LocationCells = Array( _
        Array(managerSheet.SHEET_INPUT_ORDER, "K5"), _
        Array(managerSheet.SHEET_REKAP_ORDER, "K5"), _
        Array(managerSheet.SHEET_REKAP_PENDING_ORDER, "K5"), _
        Array(managerSheet.SHEET_INPUT_PENERIMAAN, "K5"), _
        Array(managerSheet.SHEET_REKAP_PENERIMAAN, "K5"), _
        Array(managerSheet.SHEET_INPUT_REQUEST, "K5"), _
        Array(managerSheet.SHEET_REKAP_REQUEST, "K5"), _
        Array(managerSheet.SHEET_KARTU_STOCK, "K5"), _
        Array(managerSheet.SHEET_REKAP_INVENTORY, "K5"), _
        Array(managerSheet.SHEET_STOCK_COUNT, "K5"), _
        Array(managerSheet.SHEET_REPORT_ORDER, "K5"))

End Function


Private Function FindPathTable( _
    ByVal ws As Worksheet) As ListObject

    On Error Resume Next
    Set FindPathTable = ws.ListObjects(coreConfig.DATABASE_PATH_TABLE)
    On Error GoTo 0

End Function


' Make TableDatabasePath when the sheet does not have it yet:
' the DATABASE title, the table (style of the email tables)
' and one * row holding the old PATH DB cell. The old row is
' then emptied, so the path lives in one place only.
Private Sub EnsureDatabasePathTable( _
    ByVal ws As Worksheet)

    Dim tbl As ListObject
    Dim legacyPath As String
    Dim anchor As Range
    Dim eventsWereOn As Boolean
    Dim styleTable As ListObject

    Set tbl = FindPathTable(ws)

    If Not tbl Is Nothing Then
        FillCheckLabels tbl
        Exit Sub
    End If

    eventsWereOn = Application.EnableEvents
    Application.EnableEvents = False

    legacyPath = Trim$(Replace(coreHelper.TextOrEmpty( _
        ws.Range(coreConfig.LEGACY_DATABASE_PATH_CELL).Cells(1, 1).value), """", ""))

    ' DATABASE title with the look of APLIKASI / EMAIL.
    ws.Range(SECTION_STYLE_CELLS).Copy
    ws.Range(PATH_SECTION_CELLS).Cells(1, 1).PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
    If Not ws.Range(PATH_SECTION_CELLS).MergeCells Then ws.Range(PATH_SECTION_CELLS).Merge
    ws.Range(PATH_SECTION_CELLS).Cells(1, 1).value = PATH_SECTION_TITLE

    Set anchor = ws.Range(PATH_TABLE_ANCHOR)

    anchor.Resize(2, 3).NumberFormat = managerSheet.TEXT_FORMAT
    anchor.Resize(1, 3).value = Array( _
        coreConfig.DATABASE_PATH_USER_COLUMN, _
        coreConfig.DATABASE_PATH_COLUMN, _
        coreConfig.DATABASE_PATH_CHECK_COLUMN)
    anchor.Offset(1, 0).Resize(1, 3).value = Array( _
        coreConfig.DATABASE_PATH_ANY_USER, legacyPath, managerSheet.LABEL_CHECK)

    Set tbl = ws.ListObjects.Add(xlSrcRange, anchor.Resize(2, 3), , xlYes)
    tbl.Name = coreConfig.DATABASE_PATH_TABLE

    On Error Resume Next
    Set styleTable = ws.ListObjects(STYLE_TABLE_NAME)
    If Not styleTable Is Nothing Then tbl.TableStyle = styleTable.TableStyle
    On Error GoTo 0

    tbl.ListColumns(coreConfig.DATABASE_PATH_COLUMN).Range.EntireColumn.ColumnWidth = PATH_COLUMN_WIDTH

    ws.Range(LEGACY_PATH_ROW).ClearContents

    Application.EnableEvents = eventsWereOn

    Application.StatusBar = "PATH DB dipindah ke tabel DATABASE (" & PATH_TABLE_ANCHOR & ")."

End Sub


' CHECK in every row that has a path.
Private Sub FillCheckLabels( _
    ByVal tbl As ListObject)

    Dim r As Long
    Dim eventsWereOn As Boolean

    If Not managerTable.HasColumn(tbl, coreConfig.DATABASE_PATH_CHECK_COLUMN) Then Exit Sub
    If tbl.ListRows.Count = 0 Then Exit Sub

    eventsWereOn = Application.EnableEvents
    Application.EnableEvents = False

    For r = 1 To tbl.ListRows.Count
        If Len(Trim$(managerTable.GetText(tbl, r, coreConfig.DATABASE_PATH_COLUMN))) > 0 Then
            managerTable.SetValue tbl, r, coreConfig.DATABASE_PATH_CHECK_COLUMN, managerSheet.LABEL_CHECK
        End If
    Next r

    Application.EnableEvents = eventsWereOn

End Sub


Private Function FileExists( _
    ByVal filePath As String) As Boolean

    On Error Resume Next
    FileExists = (Len(Dir(filePath)) > 0)
    On Error GoTo 0

End Function
