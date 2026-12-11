Attribute VB_Name = "controllerReportOrder"
Option Explicit

' =========================================================
' CONTROLLER - REPORT ORDER (sheet REPORT_ORDER)
'
'   LOKASI K5, DARI K9 / HINGGA K10 (double-click = date)
'   CARI S9:U9, SEBELUMNYA S7, SELANJUTNYA U7,
'   FILTER KOLOM P7 / NILAI Q7, BARIS YANG DITAMPILKAN U10
'   Paging and filter are done by order_report_list /
'   order_report_list_count (one page is loaded at a time).
'
'   TableReportOrder (read only)
'     TANGGAL PENYELESAIAN = date of the receive that made
'                            the order DATANG SEMUA (blank
'                            while the order is open)
'     SELISIH HARI         = TANGGAL PENYELESAIAN - TANGGAL
'                            ORDER (open orders: today -
'                            TANGGAL ORDER)
'   Sorted by SELISIH HARI, largest first.
' =========================================================

Private Const MODULE_NAME As String = "controllerReportOrder"

' =========================================================
' ERROR CODES (15700 - 15799)
' =========================================================

Private Const LAYOUT_KEY As String = "REPORT_ORDER"
Private Const TABLE_NAME As String = "TableReportOrder"

Private Const COL_UUID As String = "UUID"
Private Const COL_PO As String = "PO ID"
Private Const COL_SPAREPART As String = "NAMA SPAREPART"
Private Const COL_QUANTITY As String = "JUMLAH ORDER"
Private Const COL_UNIT As String = "SATUAN"
Private Const COL_VENDOR As String = "VENDOR"
Private Const COL_DATE As String = "TANGGAL ORDER"
Private Const COL_COMPLETION As String = "TANGGAL PENYELESAIAN"
Private Const COL_DAYS As String = "SELISIH HARI"
Private Const COL_STATUS As String = "STATUS KEDATANGAN"
Private Const COL_REMARKS As String = "REMARKS"
Private Const COL_PIC As String = "PIC"

Private Const DATA_COLUMNS As Long = 12

Private mPlantName As String
Private mFromDate As Date
Private mToDate As Date


' =========================================================
' EVENTS
' =========================================================

Public Sub OnActivate( _
    ByVal ws As Worksheet)

    On Error GoTo ErrorHandler

    Dim state As FormState
    Dim errInfo As ErrorInfo

    state = managerForm.BeginBusy()

    managerPaging.PrepareSheet ws, GetLayout(), FilterHeaders()

    managerForm.EndBusy state
    Exit Sub

ErrorHandler:
    errInfo = managerError.CaptureError()
    managerForm.EndBusy state
    managerError.ShowError errInfo

End Sub


Public Sub OnDoubleClick( _
    ByVal ws As Worksheet, _
    ByVal target As Range, _
    ByRef cancel As Boolean)

    Dim layout As PagingLayout
    Dim delta As Long

    Set layout = GetLayout()

    If managerPaging.IsDateCell(ws, layout, target) Then
        managerForm.HandleDatePickerDoubleClick target, target.Cells(1, 1), cancel
        Exit Sub
    End If

    delta = managerPaging.PageButtonDelta(ws, layout, target)

    If delta <> 0 Then
        cancel = True
        MovePage ws, delta
        Exit Sub
    End If

    If managerSheet.IsHit(target, ws, layout.SearchButton) Then
        cancel = True
        Search ws
        Exit Sub
    End If

End Sub


Public Sub OnChange( _
    ByVal ws As Worksheet, _
    ByVal target As Range)

    On Error GoTo ErrorHandler

    Dim errInfo As ErrorInfo
    Dim tbl As ListObject

    If managerPaging.IsViewCell(ws, GetLayout(), target) Then
        If managerPaging.HasState(LAYOUT_KEY) Then Search ws, False
        Exit Sub
    End If

    Set tbl = managerTable.GetTable(ws, TABLE_NAME)

    managerSheet.UndoIfReadOnly target, tbl.DataBodyRange, Nothing, _
        "REPORT ORDER hanya bisa dibaca. Ubah order di REKAP ORDER."

    Exit Sub

ErrorHandler:
    errInfo = managerError.CaptureError()
    managerError.ShowError errInfo

End Sub


' =========================================================
' ACTIONS
' =========================================================

' CARI: remember the criteria and load page 1 (count + rows,
' paged by the query). announce: popup with the result.
Public Sub Search( _
    ByVal ws As Worksheet, _
    Optional ByVal announce As Boolean = True)

    On Error GoTo ErrorHandler

    Dim errInfo As ErrorInfo
    Dim layout As PagingLayout

    Set layout = GetLayout()

    managerPaging.ReadCriteria ws, layout, mPlantName, mFromDate, mToDate

    LoadPage ws, managerPaging.FirstPageRequest(ws, layout, FilterHeaders()), 1, announce

    Exit Sub

ErrorHandler:
    errInfo = managerError.CaptureError()
    managerError.ShowError errInfo

End Sub


' SEBELUMNYA / SELANJUTNYA: load the neighbouring page.
Private Sub MovePage( _
    ByVal ws As Worksheet, _
    ByVal delta As Long)

    Dim request As PageRequest
    Dim newPage As Long

    Set request = managerPaging.MoveRequest(GetLayout(), delta, newPage)

    If Not request Is Nothing Then LoadPage ws, request, newPage

End Sub


' Load one page of the search and show it.
Private Sub LoadPage( _
    ByVal ws As Worksheet, _
    ByVal request As PageRequest, _
    ByVal pageNumber As Long, _
    Optional ByVal announce As Boolean = False)

    On Error GoTo ErrorHandler

    Dim state As FormState
    Dim errInfo As ErrorInfo
    Dim totalRows As Long
    Dim items As Collection
    Dim orderItem As Order
    Dim data() As Variant
    Dim r As Long
    Dim keyHolder As New PageRequest
    Dim firstKey As PageRequest
    Dim lastKey As PageRequest

    state = managerForm.BeginBusy("Mengambil data report order...", True)

    totalRows = serviceOrder.CountOrderReport(mPlantName, mFromDate, mToDate, request)
    Set items = serviceOrder.ListOrderReport(mPlantName, mFromDate, mToDate, request)

    If items.Count > 0 Then

        ReDim data(1 To items.Count, 1 To DATA_COLUMNS)

        For Each orderItem In items

            r = r + 1

            data(r, 1) = orderItem.UUID
            data(r, 2) = orderItem.PoNumber
            data(r, 3) = orderItem.Sparepart.DisplayName
            data(r, 4) = orderItem.Quantity
            data(r, 5) = orderItem.UnitOfMeasurement
            If orderItem.HasVendor Then data(r, 6) = orderItem.Vendor.DisplayName
            data(r, 7) = orderItem.OrderDate
            If orderItem.CompletionDate <> 0 Then data(r, 8) = orderItem.CompletionDate
            data(r, 9) = orderItem.DayDifference
            data(r, 10) = orderItem.Status
            data(r, 11) = orderItem.Remarks
            data(r, 12) = orderItem.PersonInCharge

            Set lastKey = keyHolder.KeyOf(0, orderItem.Id, vbNullString, vbNullString, _
                orderItem.DayDifference)
            If r = 1 Then Set firstKey = lastKey

        Next orderItem

        managerPaging.StorePage GetLayout(), data, items.Count, totalRows, _
            pageNumber, request, firstKey, lastKey
    Else
        managerPaging.StorePage GetLayout(), Empty, 0, totalRows, _
            pageNumber, request, Nothing, Nothing
    End If

    RenderPage ws

    managerForm.EndBusy state

    If announce Then
        managerForm.ShowSearchResult totalRows, "Tidak ada order pada periode ini."
    ElseIf totalRows = 0 Then
        Application.StatusBar = "Tidak ada order pada periode ini."
    End If

    Exit Sub

ErrorHandler:
    errInfo = managerError.CaptureError()
    managerForm.EndBusy state
    managerError.ShowError errInfo

End Sub


' =========================================================
' INTERNAL
' =========================================================

Private Function GetLayout() As PagingLayout

    Dim result As PagingLayout

    Set result = New PagingLayout
    result.UseStandardRecap LAYOUT_KEY, TABLE_NAME

    Set GetLayout = result

End Function


' Filter columns, in the order of the p_filter_index list of
' order_report_list (1 .. 12).
Private Function FilterHeaders() As Variant

    FilterHeaders = Array(COL_UUID, COL_PO, COL_SPAREPART, COL_QUANTITY, COL_UNIT, _
        COL_VENDOR, COL_DATE, COL_COMPLETION, COL_DAYS, COL_STATUS, COL_REMARKS, COL_PIC)

End Function


Private Function ColumnFormats() As Variant

    ColumnFormats = Array( _
        managerSheet.TEXT_FORMAT, managerSheet.TEXT_FORMAT, managerSheet.TEXT_FORMAT, _
        managerSheet.NUMBER_FORMAT, managerSheet.TEXT_FORMAT, managerSheet.TEXT_FORMAT, _
        managerSheet.DATE_FORMAT, managerSheet.DATE_FORMAT, managerSheet.NUMBER_FORMAT, _
        managerSheet.TEXT_FORMAT, managerSheet.TEXT_FORMAT, managerSheet.TEXT_FORMAT)

End Function


Private Sub RenderPage( _
    ByVal ws As Worksheet)

    Dim eventsWereOn As Boolean

    eventsWereOn = Application.EnableEvents
    Application.EnableEvents = False

    managerPaging.Render ws, GetLayout(), ColumnFormats()

    Application.EnableEvents = eventsWereOn

End Sub
