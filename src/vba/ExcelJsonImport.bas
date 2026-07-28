Attribute VB_Name = "ExcelJsonImport"
Option Explicit

' SQL_ExcelJsonImport - Excel table to SQL Server JSON client.
' This module uses late-bound ADO and therefore needs no VBA reference.

Private Type GUID_VALUE
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

#If VBA7 Then
    Private Declare PtrSafe Function CoCreateGuid Lib "ole32" ( _
        ByRef pguid As GUID_VALUE) As Long
    Private Declare PtrSafe Function StringFromGUID2 Lib "ole32" ( _
        ByRef rguid As GUID_VALUE, _
        ByVal lpsz As LongPtr, _
        ByVal cchMax As Long) As Long
#Else
    Private Declare Function CoCreateGuid Lib "ole32" ( _
        ByRef pguid As GUID_VALUE) As Long
    Private Declare Function StringFromGUID2 Lib "ole32" ( _
        ByRef rguid As GUID_VALUE, _
        ByVal lpsz As Long, _
        ByVal cchMax As Long) As Long
#End If

' Non-secret connection settings.
Private Const DEFAULT_SERVER As String = "127.0.0.1,14332"
Private Const DEFAULT_DATABASE As String = "ExcelJsonImportDemo"
Private Const USE_WINDOWS_AUTH As Boolean = True
Private Const TRUST_LOCAL_SERVER_CERTIFICATE As Boolean = True

' SQL authentication values are read from the Excel process environment.
Private Const SQL_USER_ENV As String = "SQL_EXCEL_IMPORT_USER"
Private Const SQL_PASSWORD_ENV As String = "SQL_EXCEL_IMPORT_PASSWORD"

Private Const DEMO_PROFILE As String = "DEMO_ORDER_LINES"
Private Const DEMO_APPLY_PROCEDURE As String = "Demo.usp_ApplyOrderLines"
Private Const BATCH_SIZE As Long = 250

' ADO constants for late binding.
Private Const AD_CMD_STORED_PROC As Long = 4
Private Const AD_PARAM_INPUT As Long = 1
Private Const AD_PARAM_OUTPUT As Long = 2
Private Const AD_PARAM_INPUT_OUTPUT As Long = 3
Private Const AD_INTEGER As Long = 3
Private Const AD_BOOLEAN As Long = 11
Private Const AD_VAR_WCHAR As Long = 202
Private Const AD_LONG_VAR_WCHAR As Long = 203
Private Const AD_EXECUTE_NO_RECORDS As Long = &H80
Private Const AD_STATE_OPEN As Long = 1

Public Sub ImportDemoOrderLines()
    RunTableImport DEMO_PROFILE, DEMO_APPLY_PROCEDURE
End Sub

Public Sub StageActiveTable(Optional ByVal profileCode As String = "RAW")
    RunTableImport profileCode, vbNullString
End Sub

Private Sub RunTableImport( _
        ByVal profileCode As String, _
        ByVal applyProcedure As String)

    Dim sourceTable As Object
    Dim connection As Object
    Dim importToken As String
    Dim rowsApplied As Long
    Dim validationErrors As Long
    Dim promptText As String
    Dim errorNumber As Long
    Dim errorDescription As String

    On Error GoTo ErrorHandler

    If Len(Trim$(profileCode)) = 0 Then
        Err.Raise vbObjectError + 1100, "ExcelJsonImport", _
                  "Profile code must not be empty."
    End If

    Set sourceTable = ResolveActiveTable()
    ValidateHeaders sourceTable

    promptText = "Import the selected Excel table?" & vbCrLf & vbCrLf & _
                 "Workbook: " & sourceTable.Parent.Parent.Name & vbCrLf & _
                 "Worksheet: " & sourceTable.Parent.Name & vbCrLf & _
                 "Table: " & sourceTable.Name & vbCrLf & _
                 "Rows: " & CStr(sourceTable.ListRows.Count) & vbCrLf & _
                 "Profile: " & profileCode & vbCrLf & _
                 "Server: " & DEFAULT_SERVER & vbCrLf & _
                 "Database: " & DEFAULT_DATABASE

    If MsgBox(promptText, vbQuestion Or vbYesNo Or vbDefaultButton2, _
              "SQL Excel JSON Import") <> vbYes Then
        Exit Sub
    End If

    Application.StatusBar = "SQL Excel JSON Import: connecting..."

    Set connection = OpenSqlConnection()
    importToken = SubmitTable(connection, sourceTable, profileCode)

    If Len(applyProcedure) > 0 Then
        ApplyImport connection, applyProcedure, importToken, _
                    rowsApplied, validationErrors
    End If

    CloseConnection connection
    Application.StatusBar = False

    If Len(applyProcedure) = 0 Then
        MsgBox "Staging completed." & vbCrLf & _
               "Import token: " & importToken & vbCrLf & _
               "Rows received: " & CStr(sourceTable.ListRows.Count), _
               vbInformation, "SQL Excel JSON Import"
    ElseIf validationErrors > 0 Then
        MsgBox "Staging completed, but validation failed." & vbCrLf & _
               "Import token: " & importToken & vbCrLf & _
               "Validation errors: " & CStr(validationErrors) & vbCrLf & _
               "Use ExcelJsonImport.usp_GetImportStatus for details.", _
               vbExclamation, "SQL Excel JSON Import"
    Else
        MsgBox "Import completed." & vbCrLf & _
               "Import token: " & importToken & vbCrLf & _
               "Rows applied: " & CStr(rowsApplied), _
               vbInformation, "SQL Excel JSON Import"
    End If

    Exit Sub

ErrorHandler:
    errorNumber = Err.Number
    errorDescription = Err.Description

    CloseConnection connection
    Application.StatusBar = False

    MsgBox "Import failed." & vbCrLf & _
           "Error " & CStr(errorNumber) & ": " & errorDescription, _
           vbCritical, "SQL Excel JSON Import"
End Sub

Private Function ResolveActiveTable() As Object
    Dim tableObject As Object

    On Error Resume Next
    Set tableObject = ActiveCell.ListObject
    On Error GoTo 0

    If tableObject Is Nothing Then
        Err.Raise vbObjectError + 1101, "ExcelJsonImport", _
                  "Select a cell inside an Excel table before starting the import."
    End If

    If tableObject.DataBodyRange Is Nothing _
       Or tableObject.ListRows.Count = 0 Then
        Err.Raise vbObjectError + 1102, "ExcelJsonImport", _
                  "The selected Excel table contains no data rows."
    End If

    Set ResolveActiveTable = tableObject
End Function

Private Sub ValidateHeaders(ByVal tableObject As Object)
    Dim seen As Object
    Dim columnIndex As Long
    Dim headerName As String

    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare

    For columnIndex = 1 To tableObject.ListColumns.Count
        headerName = Trim$(CStr( _
            tableObject.HeaderRowRange.Cells(1, columnIndex).Value))

        If Len(headerName) = 0 Then
            Err.Raise vbObjectError + 1103, "ExcelJsonImport", _
                      "Every Excel table column requires a non-empty header."
        End If

        If seen.Exists(headerName) Then
            Err.Raise vbObjectError + 1104, "ExcelJsonImport", _
                      "Duplicate Excel table header: " & headerName
        End If

        seen.Add headerName, True
    Next columnIndex
End Sub

Private Function SubmitTable( _
        ByVal connection As Object, _
        ByVal tableObject As Object, _
        ByVal profileCode As String) As String

    Dim importToken As String
    Dim totalRows As Long
    Dim startIndex As Long
    Dim currentBatchSize As Long
    Dim batchNumber As Long
    Dim firstSourceRow As Long
    Dim rowsJson As String
    Dim rowsAccepted As Long
    Dim wasReplay As Boolean

    importToken = CreateImportToken()
    totalRows = tableObject.ListRows.Count
    startIndex = 1
    batchNumber = 1

    Do While startIndex <= totalRows
        currentBatchSize = BATCH_SIZE
        If startIndex + currentBatchSize - 1 > totalRows Then
            currentBatchSize = totalRows - startIndex + 1
        End If

        firstSourceRow = tableObject.DataBodyRange.Row + startIndex - 1
        rowsJson = BuildBatchJson(tableObject, startIndex, currentBatchSize)

        Application.StatusBar = _
            "SQL Excel JSON Import: sending rows " & _
            CStr(startIndex) & "-" & _
            CStr(startIndex + currentBatchSize - 1) & _
            " of " & CStr(totalRows) & "..."

        SubmitBatch connection, _
                    importToken, _
                    profileCode, _
                    tableObject.Parent.Parent.Name, _
                    tableObject.Parent.Name, _
                    tableObject.Name, _
                    batchNumber, _
                    firstSourceRow, _
                    totalRows, _
                    (startIndex + currentBatchSize - 1 = totalRows), _
                    rowsJson, _
                    rowsAccepted, _
                    wasReplay

        If rowsAccepted <> currentBatchSize Then
            Err.Raise vbObjectError + 1105, "ExcelJsonImport", _
                      "SQL Server accepted an unexpected number of rows."
        End If

        startIndex = startIndex + currentBatchSize
        batchNumber = batchNumber + 1
    Loop

    SubmitTable = importToken
End Function

Private Function BuildBatchJson( _
        ByVal tableObject As Object, _
        ByVal startIndex As Long, _
        ByVal rowCount As Long) As String

    Dim jsonText As String
    Dim rowOffset As Long
    Dim columnIndex As Long
    Dim tableRowIndex As Long
    Dim headerName As String
    Dim cell As Object

    jsonText = "["

    For rowOffset = 0 To rowCount - 1
        tableRowIndex = startIndex + rowOffset
        jsonText = jsonText & "{"

        For columnIndex = 1 To tableObject.ListColumns.Count
            headerName = Trim$(CStr( _
                tableObject.HeaderRowRange.Cells(1, columnIndex).Value))
            Set cell = tableObject.DataBodyRange.Cells( _
                tableRowIndex, columnIndex)

            jsonText = jsonText & JsonString(headerName) & ":" & _
                       CellToJson(cell)

            If columnIndex < tableObject.ListColumns.Count Then
                jsonText = jsonText & ","
            End If
        Next columnIndex

        jsonText = jsonText & "}"

        If rowOffset < rowCount - 1 Then
            jsonText = jsonText & ","
        End If
    Next rowOffset

    BuildBatchJson = jsonText & "]"
End Function

Private Function CellToJson(ByVal cell As Object) As String
    Dim value As Variant
    Dim valueType As VbVarType

    value = cell.Value

    If IsError(value) Then
        Err.Raise vbObjectError + 1106, "ExcelJsonImport", _
                  "Excel error value at " & cell.Parent.Name & "!" & _
                  cell.Address(False, False) & "."
    End If

    If IsEmpty(value) Or IsNull(value) Then
        CellToJson = "null"
        Exit Function
    End If

    valueType = VarType(value)

    Select Case valueType
        Case vbBoolean
            If CBool(value) Then
                CellToJson = "true"
            Else
                CellToJson = "false"
            End If

        Case vbDate
            If CDbl(CDate(value)) = Fix(CDbl(CDate(value))) Then
                CellToJson = JsonString(Format$(CDate(value), "yyyy-mm-dd"))
            Else
                CellToJson = JsonString( _
                    Format$(CDate(value), "yyyy-mm-dd\Thh:nn:ss"))
            End If

        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, _
             vbCurrency, vbDecimal
            CellToJson = InvariantNumber(value)

        Case Else
            CellToJson = JsonString(CStr(value))
    End Select
End Function

Private Function InvariantNumber(ByVal value As Variant) As String
    Dim numberText As String

    numberText = Trim$(Str$(CDbl(value)))

    If numberText = "-0" Then
        numberText = "0"
    End If

    InvariantNumber = numberText
End Function

Private Function JsonString(ByVal value As String) As String
    JsonString = Chr$(34) & JsonEscape(value) & Chr$(34)
End Function

Private Function JsonEscape(ByVal value As String) As String
    Dim result As String
    Dim position As Long
    Dim character As String
    Dim characterCode As Long
    Dim slash As String

    slash = Chr$(92)

    For position = 1 To Len(value)
        character = Mid$(value, position, 1)
        characterCode = AscW(character)

        If characterCode < 0 Then
            characterCode = characterCode + 65536
        End If

        Select Case characterCode
            Case 34
                result = result & slash & Chr$(34)
            Case 92
                result = result & slash & slash
            Case 8
                result = result & slash & "b"
            Case 9
                result = result & slash & "t"
            Case 10
                result = result & slash & "n"
            Case 12
                result = result & slash & "f"
            Case 13
                result = result & slash & "r"
            Case 0 To 31
                result = result & slash & "u" & _
                         Right$("0000" & Hex$(characterCode), 4)
            Case Else
                result = result & character
        End Select
    Next position

    JsonEscape = result
End Function

Private Function OpenSqlConnection() As Object
    Dim connection As Object

    Set connection = CreateObject("ADODB.Connection")
    connection.ConnectionTimeout = 15
    connection.CommandTimeout = 120
    connection.Open BuildConnectionString()

    Set OpenSqlConnection = connection
End Function

Private Function BuildConnectionString() As String
    Dim connectionString As String
    Dim sqlUser As String
    Dim sqlPassword As String

    If TRUST_LOCAL_SERVER_CERTIFICATE _
       And Not IsLoopbackServer(DEFAULT_SERVER) Then
        Err.Raise vbObjectError + 1107, "ExcelJsonImport", _
                  "TrustServerCertificate is allowed only for a loopback server."
    End If

    connectionString = _
        "Provider=MSOLEDBSQL19;" & _
        "Server=" & QuoteConnectionValue(DEFAULT_SERVER) & ";" & _
        "Database=" & QuoteConnectionValue(DEFAULT_DATABASE) & ";" & _
        "Encrypt=Mandatory;" & _
        "TrustServerCertificate=" & _
            IIf(TRUST_LOCAL_SERVER_CERTIFICATE, "Yes", "No") & ";" & _
        "Persist Security Info=False;" & _
        "DataTypeCompatibility=80;" & _
        "Application Name=SQL_ExcelJsonImport;"

    If USE_WINDOWS_AUTH Then
        connectionString = connectionString & "Trusted_Connection=Yes;"
    Else
        sqlUser = Environ$(SQL_USER_ENV)
        sqlPassword = Environ$(SQL_PASSWORD_ENV)

        If Len(sqlUser) = 0 Or Len(sqlPassword) = 0 Then
            Err.Raise vbObjectError + 1108, "ExcelJsonImport", _
                      "SQL authentication environment variables are missing."
        End If

        connectionString = connectionString & _
            "UID=" & QuoteConnectionValue(sqlUser) & ";" & _
            "PWD=" & QuoteConnectionValue(sqlPassword) & ";"
    End If

    BuildConnectionString = connectionString
End Function

Private Function QuoteConnectionValue(ByVal value As String) As String
    Dim quote As String

    quote = Chr$(34)
    QuoteConnectionValue = quote & _
        Replace(value, quote, quote & quote) & quote
End Function

Private Function IsLoopbackServer(ByVal serverName As String) As Boolean
    Dim normalized As String
    Dim hostName As String
    Dim delimiterPosition As Long
    Dim instancePosition As Long
    Dim closingBracketPosition As Long

    normalized = LCase$(Trim$(serverName))

    If Left$(normalized, 4) = "tcp:" Then
        normalized = Mid$(normalized, 5)
    End If

    If Left$(normalized, 1) = "[" Then
        closingBracketPosition = InStr(2, normalized, "]", vbBinaryCompare)

        If closingBracketPosition = 0 Then
            IsLoopbackServer = False
            Exit Function
        End If

        hostName = Mid$(normalized, 2, closingBracketPosition - 2)
    Else
        delimiterPosition = InStr(1, normalized, ",", vbBinaryCompare)
        instancePosition = InStr(1, normalized, "\", vbBinaryCompare)

        If delimiterPosition = 0 _
           Or (instancePosition > 0 And instancePosition < delimiterPosition) Then
            delimiterPosition = instancePosition
        End If

        If delimiterPosition > 0 Then
            hostName = Left$(normalized, delimiterPosition - 1)
        Else
            hostName = normalized
        End If
    End If

    IsLoopbackServer = _
        (hostName = ".") Or _
        (hostName = "(local)") Or _
        (hostName = "localhost") Or _
        (hostName = "127.0.0.1") Or _
        (hostName = "::1")
End Function

Private Sub SubmitBatch( _
        ByVal connection As Object, _
        ByRef importToken As String, _
        ByVal profileCode As String, _
        ByVal sourceWorkbook As String, _
        ByVal sourceWorksheet As String, _
        ByVal sourceTable As String, _
        ByVal batchNumber As Long, _
        ByVal firstSourceRow As Long, _
        ByVal expectedRowCount As Long, _
        ByVal isFinalBatch As Boolean, _
        ByVal rowsJson As String, _
        ByRef rowsAccepted As Long, _
        ByRef wasReplay As Boolean)

    Dim command As Object

    Set command = CreateObject("ADODB.Command")
    Set command.ActiveConnection = connection
    command.CommandType = AD_CMD_STORED_PROC
    command.CommandText = "ExcelJsonImport.usp_SubmitBatch"
    command.CommandTimeout = 120

    AppendParameter command, "@ImportToken", AD_VAR_WCHAR, _
                    AD_PARAM_INPUT_OUTPUT, 36, importToken
    AppendParameter command, "@ProfileCode", AD_VAR_WCHAR, _
                    AD_PARAM_INPUT, 128, profileCode
    AppendParameter command, "@SourceWorkbook", AD_VAR_WCHAR, _
                    AD_PARAM_INPUT, 260, sourceWorkbook
    AppendParameter command, "@SourceWorksheet", AD_VAR_WCHAR, _
                    AD_PARAM_INPUT, 128, sourceWorksheet
    AppendParameter command, "@SourceTable", AD_VAR_WCHAR, _
                    AD_PARAM_INPUT, 128, sourceTable
    AppendParameter command, "@BatchNumber", AD_INTEGER, _
                    AD_PARAM_INPUT, 0, batchNumber
    AppendParameter command, "@FirstSourceRow", AD_INTEGER, _
                    AD_PARAM_INPUT, 0, firstSourceRow
    AppendParameter command, "@ExpectedRowCount", AD_INTEGER, _
                    AD_PARAM_INPUT, 0, expectedRowCount
    AppendParameter command, "@IsFinalBatch", AD_BOOLEAN, _
                    AD_PARAM_INPUT, 0, isFinalBatch
    AppendParameter command, "@RowsJson", AD_LONG_VAR_WCHAR, _
                    AD_PARAM_INPUT, Len(rowsJson), rowsJson
    AppendParameter command, "@RowsAccepted", AD_INTEGER, _
                    AD_PARAM_OUTPUT, 0, 0
    AppendParameter command, "@WasReplay", AD_BOOLEAN, _
                    AD_PARAM_OUTPUT, 0, False

    command.Execute , , AD_EXECUTE_NO_RECORDS

    importToken = CStr(command.Parameters("@ImportToken").Value)
    rowsAccepted = CLng(command.Parameters("@RowsAccepted").Value)
    wasReplay = CBool(command.Parameters("@WasReplay").Value)
End Sub

Private Sub ApplyImport( _
        ByVal connection As Object, _
        ByVal procedureName As String, _
        ByVal importToken As String, _
        ByRef rowsApplied As Long, _
        ByRef validationErrors As Long)

    Dim command As Object

    If procedureName <> DEMO_APPLY_PROCEDURE Then
        Err.Raise vbObjectError + 1109, "ExcelJsonImport", _
                  "Unregistered apply procedure."
    End If

    Application.StatusBar = "SQL Excel JSON Import: validating and applying..."

    Set command = CreateObject("ADODB.Command")
    Set command.ActiveConnection = connection
    command.CommandType = AD_CMD_STORED_PROC
    command.CommandText = procedureName
    command.CommandTimeout = 120

    AppendParameter command, "@ImportToken", AD_VAR_WCHAR, _
                    AD_PARAM_INPUT, 36, importToken
    AppendParameter command, "@RowsApplied", AD_INTEGER, _
                    AD_PARAM_OUTPUT, 0, 0
    AppendParameter command, "@ValidationErrorCount", AD_INTEGER, _
                    AD_PARAM_OUTPUT, 0, 0

    command.Execute , , AD_EXECUTE_NO_RECORDS

    rowsApplied = CLng(command.Parameters("@RowsApplied").Value)
    validationErrors = _
        CLng(command.Parameters("@ValidationErrorCount").Value)
End Sub

Private Sub AppendParameter( _
        ByVal command As Object, _
        ByVal parameterName As String, _
        ByVal dataType As Long, _
        ByVal direction As Long, _
        ByVal size As Long, _
        ByVal value As Variant)

    Dim parameter As Object

    If size > 0 Then
        Set parameter = command.CreateParameter( _
            parameterName, dataType, direction, size, value)
    Else
        Set parameter = command.CreateParameter( _
            parameterName, dataType, direction, , value)
    End If

    command.Parameters.Append parameter
End Sub

Private Function CreateImportToken() As String
    Dim guidValue As GUID_VALUE
    Dim buffer As String
    Dim characterCount As Long

    If CoCreateGuid(guidValue) <> 0 Then
        Err.Raise vbObjectError + 1110, "ExcelJsonImport", _
                  "Windows could not create an import token."
    End If

    buffer = String$(39, vbNullChar)
    characterCount = StringFromGUID2( _
        guidValue, StrPtr(buffer), Len(buffer))

    If characterCount = 0 Then
        Err.Raise vbObjectError + 1111, "ExcelJsonImport", _
                  "Windows could not format the import token."
    End If

    CreateImportToken = Mid$(buffer, 2, 36)
End Function

Private Sub CloseConnection(ByRef connection As Object)
    On Error Resume Next

    If Not connection Is Nothing Then
        If connection.State = AD_STATE_OPEN Then
            connection.Close
        End If
    End If

    Set connection = Nothing
    On Error GoTo 0
End Sub
