Attribute VB_Name = "controllerMDSparepart"
Option Explicit

' =========================================================
' CONTROLLER - MASTER DATA SPAREPART (sheet MD_SPAREPART)
'
'   Form: NAMA SPAREPART K6, KODE K7, APPLICABLE K8,
'         SATUAN K9, ALIAS K10 (blank = same as the name)
'   BATAL I12:J13, SIMPAN K12:L13, REFRESH I15:L16
'
'   TableMDSparepart (ID, NAMA SPAREPART, KODE, DISPLAY,
'   SATUAN, ALIAS, EDIT) is also the source of every sparepart
'   dropdown (ListSparepart = TableMDSparepart[DISPLAY]).
'   EDIT loads the row into the form; SIMPAN then updates that
'   sparepart. Spareparts cannot be deleted here.
' =========================================================

Private Const MODULE_NAME As String = "controllerMDSparepart"

' =========================================================
' ERROR CODES (14600 - 14699)
' =========================================================
' (validation errors come from managerSheet / the Sparepart model)

Private Const HEADER_CELL As String = "I5"
Private Const NAME_CELL As String = "K6"
Private Const CODE_CELL As String = "K7"
Private Const APPLICABLE_CELL As String = "K8"
Private Const UNIT_CELL As String = "K9"
Private Const ALIAS_CELL As String = "K10"

Private Const BUTTON_CANCEL As String = "I12:J13"
Private Const BUTTON_SAVE As String = "K12:L13"
Private Const BUTTON_REFRESH As String = "I15:L16"

Private Const TABLE_NAME As String = "TableMDSparepart"

Private Const COL_ID As String = "ID"
Private Const COL_EDIT As String = "EDIT"

Private Const HEADER_NEW As String = "FORM PENGISIAN SPAREPART BARU"
Private Const HEADER_EDIT As String = "FORM EDIT SPAREPART (ID "


' =========================================================
' EVENTS
' =========================================================

Public Sub OnActivate( _
    ByVal ws As Worksheet)

    ShowHeader ws

End Sub


Public Sub OnDoubleClick( _
    ByVal ws As Worksheet, _
    ByVal target As Range, _
    ByRef cancel As Boolean)

    Dim tbl As ListObject
    Dim rowIndex As Long

    If managerSheet.IsHit(target, ws, BUTTON_SAVE) Then
        cancel = True
        Save ws
        Exit Sub
    ElseIf managerSheet.IsHit(target, ws, BUTTON_CANCEL) Then
        cancel = True
        ClearForm ws
        Exit Sub
    ElseIf managerSheet.IsHit(target, ws, BUTTON_REFRESH) Then
        cancel = True
        Refresh ws, True
        Exit Sub
    End If

    Set tbl = managerTable.GetTable(ws, TABLE_NAME)
    rowIndex = managerTable.GetRowIndex(tbl, target.Cells(1, 1))
    If rowIndex = 0 Then Exit Sub
    If Not managerTable.HasValue(tbl, rowIndex, COL_ID) Then Exit Sub

    If managerTable.IsInColumn(target.Cells(1, 1), tbl, COL_EDIT) Then
        cancel = True
        LoadForEdit ws, rowIndex
    End If

End Sub


' =========================================================
' ACTIONS
' =========================================================

Public Sub Save( _
    ByVal ws As Worksheet)

    On Error GoTo ErrorHandler

    Dim state As FormState
    Dim errInfo As ErrorInfo
    Dim sparepartItem As Sparepart
    Dim original As Sparepart
    Dim aliasText As String
    Dim editId As Long

    editId = managerSheet.GetEditId(ws)

    Set sparepartItem = New Sparepart

    If editId > 0 Then
        ' Category and status are not on the form: keep them.
        Set original = FindById(serviceSparepart.ListSpareparts(), editId)
        sparepartItem.Id = editId
        sparepartItem.Category = original.Category
        sparepartItem.Status = original.Status
    End If

    With sparepartItem
        .Name = managerSheet.ReadText(ws, NAME_CELL, "NAMA SPAREPART")
        .Code = managerSheet.ReadText(ws, CODE_CELL, "KODE")
        .Applicable = managerSheet.ReadText(ws, APPLICABLE_CELL, "APPLICABLE", False)
        .UnitOfMeasurement = managerSheet.ReadText(ws, UNIT_CELL, "SATUAN")

        aliasText = managerSheet.ReadText(ws, ALIAS_CELL, "ALIAS", False)
        If Len(aliasText) = 0 Then aliasText = .Name
        .Alias = aliasText
    End With

    state = managerForm.BeginBusy("Menyimpan sparepart...")

    If editId > 0 Then
        serviceSparepart.UpdateSparepart sparepartItem
    Else
        serviceSparepart.CreateSparepart sparepartItem
    End If

    RefreshTable ws
    ClearFormCells ws

    managerForm.EndBusy state

    If editId > 0 Then
        managerForm.ShowSuccess "Perubahan sparepart " & sparepartItem.DisplayName & _
            " berhasil disimpan."
    Else
        managerForm.ShowSuccess "Sparepart baru " & sparepartItem.DisplayName & _
            " berhasil disimpan."
    End If

    Exit Sub

ErrorHandler:
    errInfo = managerError.CaptureError()
    managerForm.EndBusy state
    managerError.ShowError errInfo

End Sub


' BATAL: empty the form (and leave edit mode).
Public Sub ClearForm( _
    ByVal ws As Worksheet)

    ClearFormCells ws

    managerForm.ShowInfo "Form sparepart dikosongkan.", "Dibatalkan"

End Sub


' REFRESH: reload the table from the database.
Public Sub Refresh( _
    ByVal ws As Worksheet, _
    Optional ByVal showResult As Boolean = False)

    On Error GoTo ErrorHandler

    Dim state As FormState
    Dim errInfo As ErrorInfo
    Dim count As Long

    state = managerForm.BeginBusy("Memuat data sparepart...")
    count = RefreshTable(ws)
    managerForm.EndBusy state

    If showResult Then
        managerForm.ShowSuccess "Data sparepart berhasil dimuat ulang." & vbCrLf & _
            count & " sparepart ditemukan."
    End If

    Exit Sub

ErrorHandler:
    errInfo = managerError.CaptureError()
    managerForm.EndBusy state
    managerError.ShowError errInfo

End Sub


' Fill the table from the database (no error handling: the
' caller decides). Returns the number of spareparts.
Public Function RefreshTable( _
    ByVal ws As Worksheet) As Long

    Dim spareparts As Collection
    Dim sparepartItem As Sparepart
    Dim data() As Variant
    Dim r As Long
    Dim tbl As ListObject

    Set tbl = managerTable.GetTable(ws, TABLE_NAME)
    Set spareparts = serviceSparepart.ListSpareparts()

    If spareparts.Count = 0 Then
        managerTable.SetRowCount tbl, 0
        Exit Function
    End If

    ReDim data(1 To spareparts.Count, 1 To 7)

    For Each sparepartItem In spareparts
        r = r + 1
        data(r, 1) = sparepartItem.Id
        data(r, 2) = sparepartItem.Name
        data(r, 3) = sparepartItem.Code
        data(r, 4) = sparepartItem.DisplayName
        data(r, 5) = sparepartItem.UnitOfMeasurement
        data(r, 6) = sparepartItem.Alias
        data(r, 7) = managerSheet.LABEL_EDIT
    Next sparepartItem

    managerTable.WriteData tbl, data, spareparts.Count, _
        Array("0", managerSheet.TEXT_FORMAT, managerSheet.TEXT_FORMAT, _
              managerSheet.TEXT_FORMAT, managerSheet.TEXT_FORMAT, managerSheet.TEXT_FORMAT, _
              managerSheet.TEXT_FORMAT)

    RefreshTable = spareparts.Count

End Function


' =========================================================
' INTERNAL
' =========================================================

' EDIT: put the sparepart of the row in the form; SIMPAN
' then updates it.
Private Sub LoadForEdit( _
    ByVal ws As Worksheet, _
    ByVal rowIndex As Long)

    On Error GoTo ErrorHandler

    Dim errInfo As ErrorInfo
    Dim tbl As ListObject
    Dim sparepartItem As Sparepart

    Set tbl = managerTable.GetTable(ws, TABLE_NAME)
    Set sparepartItem = FindById(serviceSparepart.ListSpareparts(), _
        managerTable.GetLong(tbl, rowIndex, COL_ID))

    ws.Range(NAME_CELL).value = sparepartItem.Name
    ws.Range(CODE_CELL).value = sparepartItem.Code
    ws.Range(APPLICABLE_CELL).value = sparepartItem.Applicable
    ws.Range(UNIT_CELL).value = sparepartItem.UnitOfMeasurement
    ws.Range(ALIAS_CELL).value = sparepartItem.Alias

    managerSheet.SetEditId ws, sparepartItem.Id
    ShowHeader ws

    managerSheet.SelectCell ws.Range(NAME_CELL)

    managerForm.ShowInfo "Data sparepart " & sparepartItem.DisplayName & _
        " dimuat ke form." & vbCrLf & _
        "Ubah datanya lalu klik SIMPAN, atau klik BATAL.", "Mode Edit"

    Exit Sub

ErrorHandler:
    errInfo = managerError.CaptureError()
    managerError.ShowError errInfo

End Sub


' The active sparepart with this id (error when it is gone).
Private Function FindById( _
    ByVal spareparts As Collection, _
    ByVal sparepartId As Long) As Sparepart

    Dim sparepartItem As Sparepart

    For Each sparepartItem In spareparts
        If sparepartItem.Id = sparepartId Then
            Set FindById = sparepartItem
            Exit Function
        End If
    Next sparepartItem

    managerError.ThrowError serviceSparepart.UpdateFailed, _
        MODULE_NAME & ".FindById", _
        "Sparepart ID " & sparepartId & " tidak ditemukan atau sudah diarsipkan. " & _
        "Klik REFRESH lalu ulangi."

End Function


Private Sub ClearFormCells( _
    ByVal ws As Worksheet)

    managerForm.ClearCells ws, NAME_CELL, CODE_CELL, APPLICABLE_CELL, UNIT_CELL, ALIAS_CELL
    managerSheet.SetEditId ws, 0
    ShowHeader ws

End Sub


Private Sub ShowHeader( _
    ByVal ws As Worksheet)

    Dim editId As Long

    editId = managerSheet.GetEditId(ws)

    If editId > 0 Then
        ws.Range(HEADER_CELL).value = HEADER_EDIT & editId & ")"
    Else
        ws.Range(HEADER_CELL).value = HEADER_NEW
    End If

End Sub
