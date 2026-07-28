/*
    SQL_ExcelJsonImport - generic JSON staging layer

    Run in the intended target database.
    Supported project baseline: SQL Server 2019 or newer.
*/

SET NOCOUNT ON;
SET XACT_ABORT ON;
GO

IF (SELECT compatibility_level FROM sys.databases WHERE database_id = DB_ID()) < 130
BEGIN
    THROW 51000, 'SQL_ExcelJsonImport requires database compatibility level 130 or higher.', 1;
END;
GO

IF SCHEMA_ID(N'ExcelJsonImport') IS NULL
BEGIN
    EXEC(N'CREATE SCHEMA ExcelJsonImport AUTHORIZATION dbo;');
END;
GO

IF DATABASE_PRINCIPAL_ID(N'ExcelJsonImportClient') IS NULL
BEGIN
    CREATE ROLE ExcelJsonImportClient AUTHORIZATION dbo;
END;
GO

IF OBJECT_ID(N'ExcelJsonImport.ImportJob', N'U') IS NULL
BEGIN
    CREATE TABLE ExcelJsonImport.ImportJob
    (
        ImportId            uniqueidentifier NOT NULL,
        ProfileCode         sysname          NOT NULL,
        SourceWorkbook      nvarchar(260)    NULL,
        SourceWorksheet     sysname          NOT NULL,
        SourceTable         sysname          NOT NULL,
        FirstSourceRow      int              NOT NULL,
        ExpectedRowCount    int              NOT NULL,
        ReceivedRowCount    int              NOT NULL
            CONSTRAINT DF_ExcelJsonImport_ImportJob_ReceivedRowCount DEFAULT (0),
        Status              varchar(20)      NOT NULL,
        CreatedAtUtc        datetime2(3)     NOT NULL
            CONSTRAINT DF_ExcelJsonImport_ImportJob_CreatedAtUtc DEFAULT (SYSUTCDATETIME()),
        ReceivedAtUtc       datetime2(3)     NULL,
        AppliedAtUtc        datetime2(3)     NULL,

        CONSTRAINT PK_ExcelJsonImport_ImportJob
            PRIMARY KEY (ImportId),
        CONSTRAINT CK_ExcelJsonImport_ImportJob_FirstSourceRow
            CHECK (FirstSourceRow > 0),
        CONSTRAINT CK_ExcelJsonImport_ImportJob_ExpectedRowCount
            CHECK (ExpectedRowCount > 0),
        CONSTRAINT CK_ExcelJsonImport_ImportJob_ReceivedRowCount
            CHECK (ReceivedRowCount >= 0 AND ReceivedRowCount <= ExpectedRowCount),
        CONSTRAINT CK_ExcelJsonImport_ImportJob_Status
            CHECK (Status IN ('Receiving', 'Received', 'Applied', 'ValidationFailed'))
    );

    CREATE INDEX IX_ExcelJsonImport_ImportJob_StatusCreated
        ON ExcelJsonImport.ImportJob (Status, CreatedAtUtc);
END;
GO

IF OBJECT_ID(N'ExcelJsonImport.ImportBatch', N'U') IS NULL
BEGIN
    CREATE TABLE ExcelJsonImport.ImportBatch
    (
        ImportId            uniqueidentifier NOT NULL,
        BatchNumber         int              NOT NULL,
        FirstSourceRow      int              NOT NULL,
        SourceRowCount      int              NOT NULL,
        IsFinalBatch        bit              NOT NULL,
        PayloadHash         varbinary(32)    NOT NULL,
        ReceivedAtUtc       datetime2(3)     NOT NULL
            CONSTRAINT DF_ExcelJsonImport_ImportBatch_ReceivedAtUtc DEFAULT (SYSUTCDATETIME()),

        CONSTRAINT PK_ExcelJsonImport_ImportBatch
            PRIMARY KEY (ImportId, BatchNumber),
        CONSTRAINT FK_ExcelJsonImport_ImportBatch_ImportJob
            FOREIGN KEY (ImportId)
            REFERENCES ExcelJsonImport.ImportJob (ImportId)
            ON DELETE CASCADE,
        CONSTRAINT CK_ExcelJsonImport_ImportBatch_BatchNumber
            CHECK (BatchNumber > 0),
        CONSTRAINT CK_ExcelJsonImport_ImportBatch_FirstSourceRow
            CHECK (FirstSourceRow > 0),
        CONSTRAINT CK_ExcelJsonImport_ImportBatch_SourceRowCount
            CHECK (SourceRowCount > 0 AND SourceRowCount <= 1000)
    );
END;
GO

IF OBJECT_ID(N'ExcelJsonImport.ImportRow', N'U') IS NULL
BEGIN
    CREATE TABLE ExcelJsonImport.ImportRow
    (
        ImportId            uniqueidentifier NOT NULL,
        SourceRowNumber     int              NOT NULL,
        BatchNumber         int              NOT NULL,
        RowJson             nvarchar(max)    NOT NULL,

        CONSTRAINT PK_ExcelJsonImport_ImportRow
            PRIMARY KEY (ImportId, SourceRowNumber),
        CONSTRAINT FK_ExcelJsonImport_ImportRow_ImportBatch
            FOREIGN KEY (ImportId, BatchNumber)
            REFERENCES ExcelJsonImport.ImportBatch (ImportId, BatchNumber)
            ON DELETE CASCADE,
        CONSTRAINT CK_ExcelJsonImport_ImportRow_SourceRowNumber
            CHECK (SourceRowNumber > 0),
        CONSTRAINT CK_ExcelJsonImport_ImportRow_RowJson
            CHECK (ISJSON(RowJson) = 1)
    );
END;
GO

IF OBJECT_ID(N'ExcelJsonImport.ValidationError', N'U') IS NULL
BEGIN
    CREATE TABLE ExcelJsonImport.ValidationError
    (
        ValidationErrorId   bigint           NOT NULL IDENTITY(1, 1),
        ImportId            uniqueidentifier NOT NULL,
        SourceRowNumber     int              NOT NULL,
        ErrorCode           varchar(64)      NOT NULL,
        ColumnName          sysname          NULL,
        ErrorMessage        nvarchar(400)    NOT NULL,
        CreatedAtUtc        datetime2(3)     NOT NULL
            CONSTRAINT DF_ExcelJsonImport_ValidationError_CreatedAtUtc DEFAULT (SYSUTCDATETIME()),

        CONSTRAINT PK_ExcelJsonImport_ValidationError
            PRIMARY KEY (ValidationErrorId),
        CONSTRAINT FK_ExcelJsonImport_ValidationError_ImportJob
            FOREIGN KEY (ImportId)
            REFERENCES ExcelJsonImport.ImportJob (ImportId)
            ON DELETE CASCADE
    );

    CREATE INDEX IX_ExcelJsonImport_ValidationError_ImportRow
        ON ExcelJsonImport.ValidationError (ImportId, SourceRowNumber, ValidationErrorId);
END;
GO

CREATE OR ALTER PROCEDURE ExcelJsonImport.usp_SubmitBatch
    @ImportToken       nvarchar(36)  = NULL OUTPUT,
    @ProfileCode       sysname,
    @SourceWorkbook    nvarchar(260) = NULL,
    @SourceWorksheet   sysname,
    @SourceTable       sysname,
    @BatchNumber       int,
    @FirstSourceRow    int,
    @ExpectedRowCount  int,
    @IsFinalBatch      bit,
    @RowsJson          nvarchar(max),
    @RowsAccepted      int          = 0 OUTPUT,
    @WasReplay         bit          = 0 OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    SET @RowsAccepted = 0;
    SET @WasReplay = 0;

    IF NULLIF(LTRIM(RTRIM(@ProfileCode)), N'') IS NULL
        THROW 51001, 'ProfileCode must not be empty.', 1;

    IF NULLIF(LTRIM(RTRIM(@SourceWorksheet)), N'') IS NULL
        THROW 51002, 'SourceWorksheet must not be empty.', 1;

    IF NULLIF(LTRIM(RTRIM(@SourceTable)), N'') IS NULL
        THROW 51003, 'SourceTable must not be empty.', 1;

    IF @BatchNumber < 1
        THROW 51004, 'BatchNumber must be greater than zero.', 1;

    IF @FirstSourceRow < 1
        THROW 51005, 'FirstSourceRow must be greater than zero.', 1;

    IF @ExpectedRowCount < 1
        THROW 51006, 'ExpectedRowCount must be greater than zero.', 1;

    IF @IsFinalBatch IS NULL
        THROW 51007, 'IsFinalBatch must not be NULL.', 1;

    IF @RowsJson IS NULL
       OR ISJSON(@RowsJson) <> 1
       OR LEFT(LTRIM(@RowsJson), 1) <> N'['
        THROW 51008, 'RowsJson must be a valid JSON array.', 1;

    IF DATALENGTH(@RowsJson) > 16777216
        THROW 51009, 'RowsJson exceeds the 16 MiB batch limit.', 1;

    DECLARE @ParsedRows TABLE
    (
        ArrayIndex int           NOT NULL PRIMARY KEY,
        RowJson    nvarchar(max) NOT NULL,
        JsonType   int           NOT NULL
    );

    INSERT @ParsedRows (ArrayIndex, RowJson, JsonType)
    SELECT
        CONVERT(int, j.[key]),
        j.[value],
        j.[type]
    FROM OPENJSON(@RowsJson) AS j;

    DECLARE @BatchRowCount int = (SELECT COUNT(*) FROM @ParsedRows);

    IF @BatchRowCount < 1 OR @BatchRowCount > 1000
        THROW 51010, 'A batch must contain between 1 and 1000 rows.', 1;

    IF EXISTS (SELECT 1 FROM @ParsedRows WHERE JsonType <> 5)
        THROW 51011, 'Every RowsJson array element must be a JSON object.', 1;

    DECLARE @ImportId uniqueidentifier;

    IF NULLIF(LTRIM(RTRIM(@ImportToken)), N'') IS NULL
    BEGIN
        SET @ImportId = NEWID();
        SET @ImportToken = CONVERT(nvarchar(36), @ImportId);
    END
    ELSE
    BEGIN
        SET @ImportId = TRY_CONVERT(uniqueidentifier, @ImportToken);

        IF @ImportId IS NULL
            THROW 51012, 'ImportToken must be a valid GUID.', 1;

        SET @ImportToken = CONVERT(nvarchar(36), @ImportId);
    END;

    DECLARE @PayloadHash varbinary(32) =
        HASHBYTES('SHA2_256', CONVERT(varbinary(max), @RowsJson));

    BEGIN TRY
        BEGIN TRANSACTION;

        DECLARE
            @StoredProfileCode      sysname,
            @StoredSourceWorkbook   nvarchar(260),
            @StoredSourceWorksheet  sysname,
            @StoredSourceTable      sysname,
            @StoredFirstSourceRow   int,
            @StoredExpectedRows     int,
            @StoredReceivedRows     int,
            @StoredStatus           varchar(20);

        SELECT
            @StoredProfileCode = j.ProfileCode,
            @StoredSourceWorkbook = j.SourceWorkbook,
            @StoredSourceWorksheet = j.SourceWorksheet,
            @StoredSourceTable = j.SourceTable,
            @StoredFirstSourceRow = j.FirstSourceRow,
            @StoredExpectedRows = j.ExpectedRowCount,
            @StoredReceivedRows = j.ReceivedRowCount,
            @StoredStatus = j.Status
        FROM ExcelJsonImport.ImportJob AS j WITH (UPDLOCK, HOLDLOCK)
        WHERE j.ImportId = @ImportId;

        IF @StoredProfileCode IS NULL
        BEGIN
            IF @BatchNumber <> 1
                THROW 51013, 'A new import must start with batch 1.', 1;

            INSERT ExcelJsonImport.ImportJob
            (
                ImportId,
                ProfileCode,
                SourceWorkbook,
                SourceWorksheet,
                SourceTable,
                FirstSourceRow,
                ExpectedRowCount,
                ReceivedRowCount,
                Status
            )
            VALUES
            (
                @ImportId,
                @ProfileCode,
                NULLIF(@SourceWorkbook, N''),
                @SourceWorksheet,
                @SourceTable,
                @FirstSourceRow,
                @ExpectedRowCount,
                0,
                'Receiving'
            );

            SET @StoredProfileCode = @ProfileCode;
            SET @StoredSourceWorkbook = NULLIF(@SourceWorkbook, N'');
            SET @StoredSourceWorksheet = @SourceWorksheet;
            SET @StoredSourceTable = @SourceTable;
            SET @StoredFirstSourceRow = @FirstSourceRow;
            SET @StoredExpectedRows = @ExpectedRowCount;
            SET @StoredReceivedRows = 0;
            SET @StoredStatus = 'Receiving';
        END
        ELSE
        BEGIN
            IF @StoredProfileCode <> @ProfileCode
               OR ISNULL(@StoredSourceWorkbook, N'') <> ISNULL(NULLIF(@SourceWorkbook, N''), N'')
               OR @StoredSourceWorksheet <> @SourceWorksheet
               OR @StoredSourceTable <> @SourceTable
               OR @StoredExpectedRows <> @ExpectedRowCount
                THROW 51014, 'Import metadata does not match the existing import job.', 1;
        END;

        DECLARE
            @ExistingHash       varbinary(32),
            @ExistingFirstRow   int,
            @ExistingRowCount   int,
            @ExistingIsFinal    bit;

        SELECT
            @ExistingHash = b.PayloadHash,
            @ExistingFirstRow = b.FirstSourceRow,
            @ExistingRowCount = b.SourceRowCount,
            @ExistingIsFinal = b.IsFinalBatch
        FROM ExcelJsonImport.ImportBatch AS b WITH (UPDLOCK, HOLDLOCK)
        WHERE b.ImportId = @ImportId
          AND b.BatchNumber = @BatchNumber;

        IF @ExistingHash IS NOT NULL
        BEGIN
            IF @ExistingHash <> @PayloadHash
               OR @ExistingFirstRow <> @FirstSourceRow
               OR @ExistingRowCount <> @BatchRowCount
               OR @ExistingIsFinal <> @IsFinalBatch
                THROW 51015, 'The batch number already exists with different content.', 1;

            SET @RowsAccepted = @ExistingRowCount;
            SET @WasReplay = 1;

            COMMIT TRANSACTION;
            RETURN 0;
        END;

        IF @StoredStatus <> 'Receiving'
            THROW 51016, 'The import job no longer accepts additional batches.', 1;

        DECLARE @NextBatchNumber int =
        (
            SELECT ISNULL(MAX(b.BatchNumber), 0) + 1
            FROM ExcelJsonImport.ImportBatch AS b
            WHERE b.ImportId = @ImportId
        );

        IF @BatchNumber <> @NextBatchNumber
            THROW 51017, 'Batches must be submitted in ascending sequence without gaps.', 1;

        IF @FirstSourceRow <> @StoredFirstSourceRow + @StoredReceivedRows
            THROW 51018, 'FirstSourceRow does not continue the preceding batch.', 1;

        DECLARE @NewReceivedRows int = @StoredReceivedRows + @BatchRowCount;

        IF @NewReceivedRows > @StoredExpectedRows
            THROW 51019, 'The batch exceeds ExpectedRowCount.', 1;

        IF @IsFinalBatch = 1 AND @NewReceivedRows <> @StoredExpectedRows
            THROW 51020, 'The final batch does not complete ExpectedRowCount.', 1;

        IF @IsFinalBatch = 0 AND @NewReceivedRows = @StoredExpectedRows
            THROW 51021, 'The batch completes ExpectedRowCount but is not marked as final.', 1;

        INSERT ExcelJsonImport.ImportBatch
        (
            ImportId,
            BatchNumber,
            FirstSourceRow,
            SourceRowCount,
            IsFinalBatch,
            PayloadHash
        )
        VALUES
        (
            @ImportId,
            @BatchNumber,
            @FirstSourceRow,
            @BatchRowCount,
            @IsFinalBatch,
            @PayloadHash
        );

        INSERT ExcelJsonImport.ImportRow
        (
            ImportId,
            SourceRowNumber,
            BatchNumber,
            RowJson
        )
        SELECT
            @ImportId,
            @FirstSourceRow + p.ArrayIndex,
            @BatchNumber,
            p.RowJson
        FROM @ParsedRows AS p;

        UPDATE ExcelJsonImport.ImportJob
        SET
            ReceivedRowCount = @NewReceivedRows,
            Status = CASE WHEN @IsFinalBatch = 1 THEN 'Received' ELSE 'Receiving' END,
            ReceivedAtUtc = CASE WHEN @IsFinalBatch = 1 THEN SYSUTCDATETIME() ELSE NULL END
        WHERE ImportId = @ImportId;

        SET @RowsAccepted = @BatchRowCount;

        COMMIT TRANSACTION;
        RETURN 0;
    END TRY
    BEGIN CATCH
        IF XACT_STATE() <> 0
            ROLLBACK TRANSACTION;

        THROW;
    END CATCH;
END;
GO

CREATE OR ALTER PROCEDURE ExcelJsonImport.usp_GetImportStatus
    @ImportToken nvarchar(36)
AS
BEGIN
    SET NOCOUNT ON;

    DECLARE @ImportId uniqueidentifier = TRY_CONVERT(uniqueidentifier, @ImportToken);

    IF @ImportId IS NULL
        THROW 51030, 'ImportToken must be a valid GUID.', 1;

    IF NOT EXISTS
    (
        SELECT 1
        FROM ExcelJsonImport.ImportJob
        WHERE ImportId = @ImportId
    )
        THROW 51031, 'Import job was not found.', 1;

    SELECT
        CONVERT(nvarchar(36), j.ImportId) AS ImportToken,
        j.ProfileCode,
        j.SourceWorkbook,
        j.SourceWorksheet,
        j.SourceTable,
        j.FirstSourceRow,
        j.ExpectedRowCount,
        j.ReceivedRowCount,
        j.Status,
        j.CreatedAtUtc,
        j.ReceivedAtUtc,
        j.AppliedAtUtc
    FROM ExcelJsonImport.ImportJob AS j
    WHERE j.ImportId = @ImportId;

    SELECT
        e.SourceRowNumber,
        e.ErrorCode,
        e.ColumnName,
        e.ErrorMessage,
        e.CreatedAtUtc
    FROM ExcelJsonImport.ValidationError AS e
    WHERE e.ImportId = @ImportId
    ORDER BY e.SourceRowNumber, e.ValidationErrorId;
END;
GO

GRANT EXECUTE ON OBJECT::ExcelJsonImport.usp_SubmitBatch
    TO ExcelJsonImportClient;
GRANT EXECUTE ON OBJECT::ExcelJsonImport.usp_GetImportStatus
    TO ExcelJsonImportClient;
GO
