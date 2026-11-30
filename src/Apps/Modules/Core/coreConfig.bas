Attribute VB_Name = "coreConfig"

Option Explicit

' =========================================================
' CONFIG
'
' DATABASE PATH (SETTINGS > DATABASE, table TableDatabasePath)
'   USERNAME | PATH DB | CHECK
'   One row per Windows user whose database is somewhere else
'   (for example a SharePoint library synced under another
'   folder because of access rights). USERNAME "*" (or blank)
'   is the path of everybody else.
'
'   The database of the current user (Environ USERNAME) is:
'     1. the row with that USERNAME (ignoring case), taken
'        exactly as written
'     2. else the "*" row
'     3. else SETTINGS!L10 (older workbooks, before the table)
'     4. else the folder of this workbook
'   For 2 - 4 the folder after "\Users\" is replaced by the
'   current user, so one path fits every profile.
'
'   PATH DB may be the .accdb file or its folder (then
'   SIS.accdb in that folder). A web address (https://...,
'   the workbook opened from OneDrive / SharePoint) is turned
'   into the local OneDrive folder (SharePointToLocalPath).
' =========================================================

Private Const DATABASE_FILE_NAME As String = "SIS.accdb"
Private Const DATABASE_FILE_EXTENSION As String = ".accdb"

Public Const SETTINGS_SHEET_NAME As String = "SETTINGS"
Public Const DATABASE_PATH_TABLE As String = "TableDatabasePath"
Public Const DATABASE_PATH_USER_COLUMN As String = "USERNAME"
Public Const DATABASE_PATH_COLUMN As String = "PATH DB"
Public Const DATABASE_PATH_CHECK_COLUMN As String = "CHECK"
Public Const DATABASE_PATH_ANY_USER As String = "*"

' The single PATH DB cell of older workbooks (merged L10:R10).
Public Const LEGACY_DATABASE_PATH_CELL As String = "L10"


Public Function currentUser() As String
    currentUser = Environ$("USERNAME")
End Function

Public Function currentExcelPath() As String
    currentExcelPath = ThisWorkbook.Path
End Function

Public Function SharePointToLocalPath(ByVal sharePointUrl As String) As String

    Dim localRoot As String
    Dim pos As Long

    localRoot = "C:\Users\" & currentUser() & "\OneDrive - Philip Morris International\"
    sharePointUrl = Replace(sharePointUrl, "/", "\")
    pos = InStr(1, sharePointUrl, "\Documents\", vbTextCompare)

    If pos > 0 Then
        SharePointToLocalPath = _
            localRoot & mId$(sharePointUrl, pos + Len("\Documents\"))
    Else
        SharePointToLocalPath = sharePointUrl
    End If

End Function


' Full path of the .accdb of the current user (see the header).
Public Function DatabasePath() As String

    Dim configured As String
    Dim isPersonal As Boolean

    configured = ConfiguredDatabasePath(currentUser(), isPersonal)

    DatabasePath = ResolveDatabasePath(configured, isPersonal)

End Function


' The PATH DB written for userName, as typed: the row of that
' user (isPersonal = True), else the "*" row, else the old
' L10 cell. "" when nothing is set (= the workbook folder).
Public Function ConfiguredDatabasePath( _
    ByVal userName As String, _
    ByRef isPersonal As Boolean) As String

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim data As Variant
    Dim userIndex As Long
    Dim pathIndex As Long
    Dim r As Long
    Dim rowUser As String
    Dim rowPath As String
    Dim defaultPath As String

    isPersonal = False

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET_NAME)
    If Not ws Is Nothing Then Set tbl = ws.ListObjects(DATABASE_PATH_TABLE)
    If Not tbl Is Nothing Then
        userIndex = tbl.ListColumns(DATABASE_PATH_USER_COLUMN).Index
        pathIndex = tbl.ListColumns(DATABASE_PATH_COLUMN).Index
    End If
    On Error GoTo 0

    If ws Is Nothing Then Exit Function

    If userIndex > 0 And pathIndex > 0 Then
        If tbl.ListRows.Count > 0 Then

            data = tbl.DataBodyRange.value

            For r = 1 To UBound(data, 1)

                rowUser = CellText(data(r, userIndex))
                rowPath = CleanPath(CellText(data(r, pathIndex)))

                If Len(rowPath) > 0 Then

                    If StrComp(rowUser, Trim$(userName), vbTextCompare) = 0 Then
                        isPersonal = True
                        ConfiguredDatabasePath = rowPath
                        Exit Function
                    End If

                    If Len(defaultPath) = 0 Then
                        If Len(rowUser) = 0 Or rowUser = DATABASE_PATH_ANY_USER Then
                            defaultPath = rowPath
                        End If
                    End If

                End If

            Next r

        End If
    End If

    If Len(defaultPath) > 0 Then
        ConfiguredDatabasePath = defaultPath
        Exit Function
    End If

    ConfiguredDatabasePath = CleanPath(CellText(ws.Range(LEGACY_DATABASE_PATH_CELL).Cells(1, 1).value))

End Function


' The .accdb file for a PATH DB value (see the header).
' isPersonal: the path was written for this user, so the
' "\Users\<name>\" folder is kept as it is.
Public Function ResolveDatabasePath( _
    ByVal configured As String, _
    ByVal isPersonal As Boolean) As String

    Dim result As String
    Dim lastPart As String

    result = CleanPath(configured)

    If Len(result) = 0 Then
        result = currentExcelPath()
        isPersonal = False
    End If

    If Not isPersonal Then result = ReplaceUserFolder(result)

    If IsWebPath(result) Then result = SharePointToLocalPath(result)

    If LCase$(Right$(result, Len(DATABASE_FILE_EXTENSION))) = DATABASE_FILE_EXTENSION Then
        ResolveDatabasePath = result
        Exit Function
    End If

    ' Another file (for example the .xlsm): use its folder.
    If InStrRev(result, "\") > 0 Then
        lastPart = mId$(result, InStrRev(result, "\") + 1)
        If InStr(lastPart, ".") > 0 Then result = Left$(result, InStrRev(result, "\") - 1)
    End If

    If Right$(result, 1) <> "\" Then result = result & "\"

    ResolveDatabasePath = result & DATABASE_FILE_NAME

End Function


Public Function ApplicationName() As String
    ApplicationName = "Sparepart Inventory System"
End Function


' =========================================================
' INTERNAL
' =========================================================

' "C:\Users\someone\..." -> "C:\Users\<current user>\...".
Private Function ReplaceUserFolder( _
    ByVal pathText As String) As String

    Dim parts As Variant
    Dim i As Long

    parts = Split(pathText, "\")

    For i = LBound(parts) + 1 To UBound(parts)
        If StrComp(CStr(parts(i - 1)), "Users", vbTextCompare) = 0 Then
            parts(i) = currentUser()
        End If
    Next i

    ReplaceUserFolder = Join(parts, "\")

End Function


Private Function IsWebPath( _
    ByVal pathText As String) As Boolean

    IsWebPath = (LCase$(Left$(pathText, 7)) = "http://") _
        Or (LCase$(Left$(pathText, 8)) = "https://")

End Function


' Trimmed, without the quotes "Copy as path" adds.
Private Function CleanPath( _
    ByVal pathText As String) As String

    CleanPath = Trim$(Replace(pathText, """", ""))

End Function


' Text of a cell value; "" for blanks and errors.
Private Function CellText( _
    ByVal value As Variant) As String

    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then
        CellText = vbNullString
    Else
        CellText = Trim$(CStr(value))
    End If

End Function
