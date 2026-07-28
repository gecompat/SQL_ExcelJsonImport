Attribute VB_Name = "ExcelToSQL"
' =====================================================================
' Module:       ExcelToSQL
' Description:  Exports the data from an Excel worksheet to a SQL Server
'               table by converting each row to JSON and calling the
'               stored procedure dbo.usp_ImportExcelData.
'
' Requirements:
'   - Microsoft ActiveX Data Objects (ADODB) reference must be enabled:
'       Tools > References > "Microsoft ActiveX Data Objects x.x Library"
'   - SQL Server 2016+ with dbo.usp_ImportExcelData deployed
'
' Usage:
'   1. Adjust the connection constants at the top of the module.
'   2. Call ExportSheetToSQL() from a button or the Macro dialog.
'      Optionally pass a sheet name and target table:
'        Call ExportSheetToSQL("Sheet1", "Employees")
' =====================================================================
Option Explicit

' -----------------------------------------------------------------------
' CONNECTION DEFAULTS  –  change these to match your environment
' -----------------------------------------------------------------------
Private Const DEF_SERVER   As String = "localhost"          ' SQL Server name or IP
Private Const DEF_DATABASE As String = "YourDatabase"      ' Target database
Private Const DEF_TABLE    As String = "Employees"         ' Default target table

' Authentication: set USE_WINDOWS_AUTH = False to use SQL Server login
Private Const USE_WINDOWS_AUTH As Boolean = True
Private Const SQL_USER         As String  = ""             ' SQL login (if not Windows auth)
Private Const SQL_PASSWORD     As String  = ""             ' SQL password (if not Windows auth)

' Maximum JSON payload sent per EXEC call (split into batches beyond this)
Private Const BATCH_SIZE As Long = 500   ' rows per stored-procedure call


' -----------------------------------------------------------------------
' PUBLIC ENTRY POINT
' -----------------------------------------------------------------------

' ExportSheetToSQL
'   sheetName   – name of the source worksheet (default: ActiveSheet)
'   targetTable – destination SQL table (default: DEF_TABLE constant)
Public Sub ExportSheetToSQL( _
        Optional ByVal sheetName   As String = "", _
        Optional ByVal targetTable As String = "")

    Dim ws          As Worksheet
    Dim conn        As ADODB.Connection
    Dim rowCount    As Long
    Dim totalRows   As Long

    ' Resolve worksheet
    If sheetName = "" Then
        Set ws = ActiveSheet
    Else
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(sheetName)
        On Error GoTo 0
        If ws Is Nothing Then
            MsgBox "Worksheet '" & sheetName & "' not found.", vbExclamation, "ExcelToSQL"
            Exit Sub
        End If
    End If

    If targetTable = "" Then targetTable = DEF_TABLE

    ' Determine used range (row 1 = headers, rows 2..n = data)
    Dim lastRow As Long, lastCol As Long
    lastRow = LastUsedRow(ws)
    lastCol = LastUsedCol(ws)

    If lastRow < 2 Then
        MsgBox "No data rows found in sheet '" & ws.Name & "'.", vbInformation, "ExcelToSQL"
        Exit Sub
    End If

    ' Read header names from row 1
    Dim headers() As String
    ReDim headers(1 To lastCol)
    Dim c As Long
    For c = 1 To lastCol
        headers(c) = CStr(ws.Cells(1, c).Value)
        If Trim(headers(c)) = "" Then
            MsgBox "Column " & c & " in row 1 has an empty header. Please fill in all headers.", _
                   vbExclamation, "ExcelToSQL"
            Exit Sub
        End If
    Next c

    ' Open connection
    Set conn = OpenConnection()
    If conn Is Nothing Then Exit Sub

    Dim totalAffected As Long
    totalAffected = 0

    Application.StatusBar = "ExcelToSQL: exporting data…"
    Application.ScreenUpdating = False

    On Error GoTo ErrHandler

    ' Process in batches
    Dim batchStart As Long, batchEnd As Long
    batchStart = 2

    Do While batchStart <= lastRow
        batchEnd = batchStart + BATCH_SIZE - 1
        If batchEnd > lastRow Then batchEnd = lastRow

        Dim jsonPayload As String
        jsonPayload = BuildJson(ws, headers, lastCol, batchStart, batchEnd)

        Dim affected As Long
        affected = ExecStoredProcedure(conn, jsonPayload, targetTable)
        totalAffected = totalAffected + affected

        Application.StatusBar = "ExcelToSQL: processed " & (batchEnd - 1) & " / " & (lastRow - 1) & " rows…"

        batchStart = batchEnd + 1
    Loop

    conn.Close
    Set conn = Nothing

    Application.StatusBar = False
    Application.ScreenUpdating = True

    MsgBox "Export complete." & vbCrLf & _
           "Rows inserted/updated: " & totalAffected, vbInformation, "ExcelToSQL"
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    If Not conn Is Nothing Then
        If conn.State = adStateOpen Then conn.Close
    End If
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "ExcelToSQL"
End Sub


' -----------------------------------------------------------------------
' PRIVATE HELPERS
' -----------------------------------------------------------------------

' OpenConnection – builds an ADODB connection using the module constants
Private Function OpenConnection() As ADODB.Connection
    Dim conn    As ADODB.Connection
    Dim connStr As String

    Set conn = New ADODB.Connection

    If USE_WINDOWS_AUTH Then
        connStr = "Provider=SQLOLEDB;" & _
                  "Data Source=" & DEF_SERVER & ";" & _
                  "Initial Catalog=" & DEF_DATABASE & ";" & _
                  "Integrated Security=SSPI;"
    Else
        connStr = "Provider=SQLOLEDB;" & _
                  "Data Source=" & DEF_SERVER & ";" & _
                  "Initial Catalog=" & DEF_DATABASE & ";" & _
                  "User ID=" & SQL_USER & ";" & _
                  "Password=" & SQL_PASSWORD & ";"
    End If

    On Error Resume Next
    conn.Open connStr
    If Err.Number <> 0 Then
        MsgBox "Could not connect to SQL Server." & vbCrLf & _
               "Server:   " & DEF_SERVER & vbCrLf & _
               "Database: " & DEF_DATABASE & vbCrLf & vbCrLf & _
               "Error: " & Err.Description, vbCritical, "ExcelToSQL"
        Set OpenConnection = Nothing
        Exit Function
    End If
    On Error GoTo 0

    Set OpenConnection = conn
End Function


' BuildJson – converts a row range to a JSON array string
'   ws         – source worksheet
'   headers()  – array of column-header strings
'   lastCol    – number of columns
'   startRow   – first data row (1-based)
'   endRow     – last data row  (1-based)
Private Function BuildJson( _
        ByVal ws       As Worksheet, _
        ByRef headers() As String, _
        ByVal lastCol  As Long, _
        ByVal startRow As Long, _
        ByVal endRow   As Long) As String

    Dim sb   As String
    Dim r    As Long, c As Long
    Dim cell As Range
    Dim val  As String

    sb = "["
    For r = startRow To endRow
        sb = sb & "{"
        For c = 1 To lastCol
            Set cell = ws.Cells(r, c)
            val = JsonValue(cell)
            sb = sb & """" & JsonEscape(headers(c)) & """:" & val
            If c < lastCol Then sb = sb & ","
        Next c
        sb = sb & "}"
        If r < endRow Then sb = sb & ","
    Next r
    sb = sb & "]"

    BuildJson = sb
End Function


' JsonValue – returns the JSON representation of a cell value
'   Dates are formatted as ISO-8601 strings.
'   Numerics are returned without quotes.
'   Everything else is returned as a quoted, escaped string.
'   Empty / Null cells become JSON null.
Private Function JsonValue(ByVal cell As Range) As String
    Dim v As Variant
    v = cell.Value

    If IsEmpty(v) Or IsNull(v) Then
        JsonValue = "null"
        Exit Function
    End If

    Select Case VarType(v)
        Case vbBoolean
            JsonValue = IIf(v, "true", "false")

        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            ' Use invariant decimal separator
            JsonValue = CStr(v)
            JsonValue = Replace(JsonValue, ",", ".")

        Case vbDate
            ' ISO-8601: YYYY-MM-DD or YYYY-MM-DDThh:mm:ss
            If TimeValue(v) = 0 Then
                JsonValue = """" & Format(v, "yyyy-mm-dd") & """"
            Else
                JsonValue = """" & Format(v, "yyyy-mm-ddThh:mm:ss") & """"
            End If

        Case Else
            JsonValue = """" & JsonEscape(CStr(v)) & """"
    End Select
End Function


' JsonEscape – escapes special characters inside a JSON string value
Private Function JsonEscape(ByVal s As String) As String
    s = Replace(s, "\",  "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, "/",  "\/")
    s = Replace(s, Chr(8),  "\b")
    s = Replace(s, Chr(12), "\f")
    s = Replace(s, Chr(10), "\n")
    s = Replace(s, Chr(13), "\r")
    s = Replace(s, Chr(9),  "\t")
    JsonEscape = s
End Function


' ExecStoredProcedure – calls usp_ImportExcelData and returns rows affected
Private Function ExecStoredProcedure( _
        ByVal conn        As ADODB.Connection, _
        ByVal jsonPayload As String, _
        ByVal tableName   As String) As Long

    Dim cmd   As ADODB.Command
    Dim pJson As ADODB.Parameter
    Dim pTbl  As ADODB.Parameter
    Dim pRows As ADODB.Parameter

    Set cmd = New ADODB.Command
    cmd.ActiveConnection = conn
    cmd.CommandType      = adCmdStoredProc
    cmd.CommandText      = "dbo.usp_ImportExcelData"
    cmd.CommandTimeout   = 120

    ' @JsonData  NVARCHAR(MAX)
    Set pJson = cmd.CreateParameter("@JsonData", adLongVarWChar, adParamInput, -1, jsonPayload)
    cmd.Parameters.Append pJson

    ' @TargetTable  NVARCHAR(128)
    Set pTbl = cmd.CreateParameter("@TargetTable", adVarWChar, adParamInput, 128, tableName)
    cmd.Parameters.Append pTbl

    ' @RowsAffected  INT OUTPUT
    Set pRows = cmd.CreateParameter("@RowsAffected", adInteger, adParamOutput, , 0)
    cmd.Parameters.Append pRows

    cmd.Execute , , adExecuteNoRecords

    ExecStoredProcedure = CLng(pRows.Value)
End Function


' LastUsedRow – returns the last row index that has data in the worksheet
Private Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim rng As Range
    Set rng = ws.UsedRange
    If rng Is Nothing Then
        LastUsedRow = 1
    Else
        LastUsedRow = rng.Row + rng.Rows.Count - 1
    End If
End Function


' LastUsedCol – returns the last column index that has data in the worksheet
Private Function LastUsedCol(ByVal ws As Worksheet) As Long
    Dim rng As Range
    Set rng = ws.UsedRange
    If rng Is Nothing Then
        LastUsedCol = 1
    Else
        LastUsedCol = rng.Column + rng.Columns.Count - 1
    End If
End Function
