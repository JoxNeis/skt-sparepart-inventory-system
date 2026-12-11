Attribute VB_Name = "controllerStockCount"
Option Explicit

' =========================================================
' CONTROLLER - STOCK COUNT (sheet STOCK_COUNT)
'
' The stock of every sparepart of a plant at the end of a
' chosen day (stock card balance), for a stock count.
'
'   LOKASI   K5   dropdown (plant)
'   TANGGAL  K6   double-click = date picker (formTanggal),
'                 default today. Choosing a date or a plant
'                 loads the data again.
'   REFRESH  O8:P8   double-click: load again
'   JUMLAH SPAREPART  I10
'   DATA PER TANGGAL  P10 (time of the last load): a backdated
'                 document entered after this time is not in
'                 the count yet - REFRESH again.
'
'   TableStockCountLeft / TableStockCountRight
'     NAMA SPAREPART ("code - name"), JUMLAH
'   Sorted by sparepart name; the first half of the list is in
'   the left table, the rest in the right table.
'   Data: manufacturing_plant_stock_list_as_of (every row).
' =========================================================

Private Const MODULE_NAME As String = "controllerStockCount"

' =========================================================
' ERROR CODES (15800 - 15899)
' =========================================================

Private Const PLANT_CELL As String = "K5"
Private Const DATE_CELL As String = "K6"
Private Const COUNT_CELL As String = "I10"
Private Const AS_OF_CELL As String = "P10"
Private Const BUTTON_REFRESH As String = "O8:P8"

Private Const TABLE_LEFT As String = "TableStockCountLeft"
Private Const TABLE_RIGHT As String = "TableStockCountRight"


' =========================================================
' EVENTS
' =========================================================

Public Sub OnActivate( _
    ByVal ws As Worksheet)

    On Error GoTo ErrorHandler

    Dim errInfo As ErrorInfo
    Dim eventsWereOn As Boolean

    eventsWereOn = Application.EnableEvents
    Application.EnableEvents = False

    managerSheet.PreparePlantCell ws, PLANT_CELL
    managerSheet.PrepareDateCell ws, DATE_CELL, Date

    Application.EnableEvents = eventsWereOn
    Exit Sub

ErrorHandler:
    errInfo = managerError.CaptureError()
    Application.EnableEvents = eventsWereOn
    managerError.ShowError errInfo

End Sub


Public Sub OnDoubleClick( _
    ByVal ws As Worksheet, _
    ByVal target As Range, _
    ByRef cancel As Boolean)

    If managerForm.HandleDatePickerDoubleClick(target, ws.Range(DATE_CELL), cancel) Then
        Exit Sub
    End If

    If managerSheet.IsHit(target, ws, BUTTON_REFRESH) Then
        cancel = True
        LoadStock ws
    End If

End Sub


Public Sub OnChange( _
    ByVal ws As Worksheet, _
    ByVal target As Range)

    If managerSheet.IsHit(target, ws, DATE_CELL) Then
        If IsDate(ws.Range(DATE_CELL).Cells(1, 1).value) Then LoadStock ws
    ElseIf managerSheet.IsHit(target, ws, PLANT_CELL) Then
        If Len(Trim$(CStr(ws.Range(PLANT_CELL).Cells(1, 1).value))) > 0 Then LoadStock ws
    Else
        managerSheet.UndoIfReadOnly target, _
            Union(managerTable.GetTable(ws, TABLE_LEFT).Range, _
                  managerTable.GetTable(ws, TABLE_RIGHT).Range), _
            Nothing, "Tabel STOCK COUNT hanya bisa dibaca."
    End If

End Sub


' =========================================================
' ACTIONS
' =========================================================

' Load the stock of every sparepart of LOKASI at the end of
' TANGGAL into the two tables.
Public Sub LoadStock( _
    ByVal ws As Worksheet)

    On Error GoTo ErrorHandler

    Dim state As FormState
    Dim errInfo As ErrorInfo
    Dim plantName As String
    Dim countDate As Date
    Dim request As PageRequest
    Dim stocks As Collection
    Dim stockItem As ManufacturingPlantStock
    Dim leftData() As Variant
    Dim rightData() As Variant
    Dim leftCount As Long
    Dim rightCount As Long
    Dim r As Long
    Dim eventsWereOn As Boolean

    plantName = managerSheet.ReadText(ws, PLANT_CELL, "LOKASI")
    countDate = DateValue(managerSheet.ReadDate(ws, DATE_CELL, "TANGGAL"))

    state = managerForm.BeginBusy("Menghitung stok per tanggal...", True)

    Set request = New PageRequest
    request.PageSize = 0

    Set stocks = servicePlantStock.ListPlantStocksAsOf(plantName, countDate, request)

    leftCount = (stocks.Count + 1) \ 2
    rightCount = stocks.Count - leftCount

    If leftCount > 0 Then ReDim leftData(1 To leftCount, 1 To 2)
    If rightCount > 0 Then ReDim rightData(1 To rightCount, 1 To 2)

    For Each stockItem In stocks

        r = r + 1

        If r <= leftCount Then
            leftData(r, 1) = stockItem.Sparepart.DisplayName
            leftData(r, 2) = stockItem.StockOnDate
        Else
            rightData(r - leftCount, 1) = stockItem.Sparepart.DisplayName
            rightData(r - leftCount, 2) = stockItem.StockOnDate
        End If

    Next stockItem

    eventsWereOn = Application.EnableEvents
    Application.EnableEvents = False

    WriteTable ws, TABLE_LEFT, leftData, leftCount
    WriteTable ws, TABLE_RIGHT, rightData, rightCount

    ws.Range(COUNT_CELL).value = stocks.Count
    ws.Range(AS_OF_CELL).NumberFormat = "dd-mmm-yyyy hh:mm"
    ws.Range(AS_OF_CELL).value = Now

    Application.EnableEvents = eventsWereOn

    managerForm.EndBusy state

    If stocks.Count = 0 Then
        managerForm.ShowWarning "Belum ada sparepart di " & plantName & ".", _
            "Data Tidak Ditemukan"
    Else
        managerForm.ShowSuccess "Stock count " & plantName & " tanggal " & _
            Format$(countDate, "dd-mmm-yyyy") & " berhasil dimuat." & vbCrLf & _
            stocks.Count & " sparepart ditemukan."
    End If

    Exit Sub

ErrorHandler:
    errInfo = managerError.CaptureError()
    Application.EnableEvents = True
    managerForm.EndBusy state
    managerError.ShowError errInfo

End Sub


' =========================================================
' INTERNAL
' =========================================================

Private Sub WriteTable( _
    ByVal ws As Worksheet, _
    ByVal tableName As String, _
    ByVal data As Variant, _
    ByVal rowCount As Long)

    Dim tbl As ListObject

    Set tbl = managerTable.GetTable(ws, tableName)

    If rowCount = 0 Then
        managerTable.WriteData tbl, Empty, 0
    Else
        managerTable.WriteData tbl, data, rowCount, _
            Array(managerSheet.TEXT_FORMAT, managerSheet.NUMBER_FORMAT)
    End If

End Sub
