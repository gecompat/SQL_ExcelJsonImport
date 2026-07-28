/*
    Integration tests for SQL_ExcelJsonImport.

    Run only in an expendable test database.
*/

SET NOCOUNT ON;
SET XACT_ABORT ON;

DELETE Demo.OrderLine
WHERE OrderNumber LIKE N'TEST-%';

DELETE ExcelJsonImport.ImportJob
WHERE SourceWorkbook = N'SQL_ExcelJsonImport_Test';

DECLARE
    @ImportToken       nvarchar(36) = CONVERT(nvarchar(36), NEWID()),
    @RowsAccepted      int,
    @WasReplay         bit,
    @RowsApplied       int,
    @ValidationErrors  int;

EXEC ExcelJsonImport.usp_SubmitBatch
    @ImportToken = @ImportToken OUTPUT,
    @ProfileCode = N'DEMO_ORDER_LINES',
    @SourceWorkbook = N'SQL_ExcelJsonImport_Test',
    @SourceWorksheet = N'Demo',
    @SourceTable = N'DemoOrderLines',
    @BatchNumber = 1,
    @FirstSourceRow = 2,
    @ExpectedRowCount = 3,
    @IsFinalBatch = 0,
    @RowsJson = N'[
        {
            "OrderNumber": "TEST-1001",
            "LineNumber": 1,
            "ProductCode": "CONTOSO-CHAIR",
            "Quantity": 2,
            "UnitPrice": 129.90,
            "OrderDate": "2026-07-01",
            "Note": "synthetic integration test"
        },
        {
            "OrderNumber": "TEST-1001",
            "LineNumber": 2,
            "ProductCode": "FABRIKAM-DESK",
            "Quantity": 1,
            "UnitPrice": 349.50,
            "OrderDate": "2026-07-01",
            "Note": null
        }
    ]',
    @RowsAccepted = @RowsAccepted OUTPUT,
    @WasReplay = @WasReplay OUTPUT;

IF @RowsAccepted <> 2 OR @WasReplay <> 0
    THROW 52000, 'Test failed: first batch result is incorrect.', 1;

EXEC ExcelJsonImport.usp_SubmitBatch
    @ImportToken = @ImportToken OUTPUT,
    @ProfileCode = N'DEMO_ORDER_LINES',
    @SourceWorkbook = N'SQL_ExcelJsonImport_Test',
    @SourceWorksheet = N'Demo',
    @SourceTable = N'DemoOrderLines',
    @BatchNumber = 2,
    @FirstSourceRow = 4,
    @ExpectedRowCount = 3,
    @IsFinalBatch = 1,
    @RowsJson = N'[
        {
            "OrderNumber": "TEST-1002",
            "LineNumber": 1,
            "ProductCode": "CONTOSO-LAMP",
            "Quantity": 3.5,
            "UnitPrice": 24.75,
            "OrderDate": "2026-07-02",
            "Note": "synthetic integration test"
        }
    ]',
    @RowsAccepted = @RowsAccepted OUTPUT,
    @WasReplay = @WasReplay OUTPUT;

IF @RowsAccepted <> 1 OR @WasReplay <> 0
    THROW 52001, 'Test failed: final batch result is incorrect.', 1;

EXEC ExcelJsonImport.usp_SubmitBatch
    @ImportToken = @ImportToken OUTPUT,
    @ProfileCode = N'DEMO_ORDER_LINES',
    @SourceWorkbook = N'SQL_ExcelJsonImport_Test',
    @SourceWorksheet = N'Demo',
    @SourceTable = N'DemoOrderLines',
    @BatchNumber = 2,
    @FirstSourceRow = 4,
    @ExpectedRowCount = 3,
    @IsFinalBatch = 1,
    @RowsJson = N'[
        {
            "OrderNumber": "TEST-1002",
            "LineNumber": 1,
            "ProductCode": "CONTOSO-LAMP",
            "Quantity": 3.5,
            "UnitPrice": 24.75,
            "OrderDate": "2026-07-02",
            "Note": "synthetic integration test"
        }
    ]',
    @RowsAccepted = @RowsAccepted OUTPUT,
    @WasReplay = @WasReplay OUTPUT;

IF @RowsAccepted <> 1 OR @WasReplay <> 1
    THROW 52002, 'Test failed: identical batch replay was not detected.', 1;

EXEC Demo.usp_ApplyOrderLines
    @ImportToken = @ImportToken,
    @RowsApplied = @RowsApplied OUTPUT,
    @ValidationErrorCount = @ValidationErrors OUTPUT;

IF @RowsApplied <> 3 OR @ValidationErrors <> 0
    THROW 52003, 'Test failed: valid import was not applied.', 1;

IF
(
    SELECT COUNT(*)
    FROM Demo.OrderLine
    WHERE OrderNumber IN (N'TEST-1001', N'TEST-1002')
) <> 3
    THROW 52004, 'Test failed: target row count is incorrect.', 1;

IF
(
    SELECT Status
    FROM ExcelJsonImport.ImportJob
    WHERE ImportId = TRY_CONVERT(uniqueidentifier, @ImportToken)
) <> 'Applied'
    THROW 52005, 'Test failed: valid import status is incorrect.', 1;

DECLARE
    @InvalidToken      nvarchar(36) = CONVERT(nvarchar(36), NEWID()),
    @InvalidApplied    int,
    @InvalidErrors     int;

EXEC ExcelJsonImport.usp_SubmitBatch
    @ImportToken = @InvalidToken OUTPUT,
    @ProfileCode = N'DEMO_ORDER_LINES',
    @SourceWorkbook = N'SQL_ExcelJsonImport_Test',
    @SourceWorksheet = N'Invalid',
    @SourceTable = N'DemoOrderLines',
    @BatchNumber = 1,
    @FirstSourceRow = 2,
    @ExpectedRowCount = 1,
    @IsFinalBatch = 1,
    @RowsJson = N'[
        {
            "OrderNumber": "TEST-INVALID",
            "LineNumber": 0,
            "ProductCode": "",
            "Quantity": "not-a-number",
            "UnitPrice": -1,
            "OrderDate": "not-a-date",
            "Note": null
        }
    ]',
    @RowsAccepted = @RowsAccepted OUTPUT,
    @WasReplay = @WasReplay OUTPUT;

EXEC Demo.usp_ApplyOrderLines
    @ImportToken = @InvalidToken,
    @RowsApplied = @InvalidApplied OUTPUT,
    @ValidationErrorCount = @InvalidErrors OUTPUT;

IF @InvalidApplied <> 0 OR @InvalidErrors < 5
    THROW 52006, 'Test failed: invalid row was not rejected.', 1;

IF EXISTS
(
    SELECT 1
    FROM Demo.OrderLine
    WHERE OrderNumber = N'TEST-INVALID'
)
    THROW 52007, 'Test failed: invalid row reached the target table.', 1;

IF
(
    SELECT Status
    FROM ExcelJsonImport.ImportJob
    WHERE ImportId = TRY_CONVERT(uniqueidentifier, @InvalidToken)
) <> 'ValidationFailed'
    THROW 52008, 'Test failed: invalid import status is incorrect.', 1;

DECLARE @ConflictDetected bit = 0;

BEGIN TRY
    EXEC ExcelJsonImport.usp_SubmitBatch
        @ImportToken = @ImportToken OUTPUT,
        @ProfileCode = N'DEMO_ORDER_LINES',
        @SourceWorkbook = N'SQL_ExcelJsonImport_Test',
        @SourceWorksheet = N'Demo',
        @SourceTable = N'DemoOrderLines',
        @BatchNumber = 2,
        @FirstSourceRow = 4,
        @ExpectedRowCount = 3,
        @IsFinalBatch = 1,
        @RowsJson = N'[
            {
                "OrderNumber": "TEST-DIFFERENT",
                "LineNumber": 1,
                "ProductCode": "CONTOSO-LAMP",
                "Quantity": 1,
                "UnitPrice": 1,
                "OrderDate": "2026-07-02",
                "Note": null
            }
        ]',
        @RowsAccepted = @RowsAccepted OUTPUT,
        @WasReplay = @WasReplay OUTPUT;
END TRY
BEGIN CATCH
    IF ERROR_NUMBER() = 51015
        SET @ConflictDetected = 1;
    ELSE
        THROW;
END CATCH;

IF @ConflictDetected <> 1
    THROW 52009, 'Test failed: conflicting batch replay was not rejected.', 1;

DELETE Demo.OrderLine
WHERE OrderNumber LIKE N'TEST-%';

DELETE ExcelJsonImport.ImportJob
WHERE SourceWorkbook = N'SQL_ExcelJsonImport_Test';

PRINT 'SQL_ExcelJsonImport integration tests passed.';
