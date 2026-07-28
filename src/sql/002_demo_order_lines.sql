/*
    SQL_ExcelJsonImport - typed demo profile

    Profile code: DEMO_ORDER_LINES
*/

SET NOCOUNT ON;
SET XACT_ABORT ON;
GO

IF SCHEMA_ID(N'Demo') IS NULL
BEGIN
    EXEC(N'CREATE SCHEMA Demo AUTHORIZATION dbo;');
END;
GO

IF OBJECT_ID(N'Demo.OrderLine', N'U') IS NULL
BEGIN
    CREATE TABLE Demo.OrderLine
    (
        OrderNumber        nvarchar(30)  NOT NULL,
        LineNumber         int           NOT NULL,
        ProductCode        nvarchar(30)  NOT NULL,
        Quantity           decimal(18,4) NOT NULL,
        UnitPrice          decimal(19,4) NOT NULL,
        OrderDate          date          NOT NULL,
        Note               nvarchar(250) NULL,
        ImportedAtUtc      datetime2(3)  NOT NULL
            CONSTRAINT DF_Demo_OrderLine_ImportedAtUtc DEFAULT (SYSUTCDATETIME()),

        CONSTRAINT PK_Demo_OrderLine
            PRIMARY KEY (OrderNumber, LineNumber),
        CONSTRAINT CK_Demo_OrderLine_LineNumber
            CHECK (LineNumber > 0),
        CONSTRAINT CK_Demo_OrderLine_Quantity
            CHECK (Quantity > 0),
        CONSTRAINT CK_Demo_OrderLine_UnitPrice
            CHECK (UnitPrice >= 0)
    );
END;
GO

CREATE OR ALTER PROCEDURE Demo.usp_ApplyOrderLines
    @ImportToken          nvarchar(36),
    @RowsApplied          int = 0 OUTPUT,
    @ValidationErrorCount int = 0 OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    SET @RowsApplied = 0;
    SET @ValidationErrorCount = 0;

    DECLARE @ImportId uniqueidentifier = TRY_CONVERT(uniqueidentifier, @ImportToken);

    IF @ImportId IS NULL
        THROW 51100, 'ImportToken must be a valid GUID.', 1;

    CREATE TABLE #Parsed
    (
        SourceRowNumber   int             NOT NULL PRIMARY KEY,
        OrderNumberRaw    nvarchar(max)   NULL,
        LineNumberRaw     nvarchar(max)   NULL,
        ProductCodeRaw    nvarchar(max)   NULL,
        QuantityRaw       nvarchar(max)   NULL,
        UnitPriceRaw      nvarchar(max)   NULL,
        OrderDateRaw      nvarchar(max)   NULL,
        NoteRaw           nvarchar(max)   NULL,
        OrderNumber       nvarchar(30)    NULL,
        LineNumber        int             NULL,
        ProductCode       nvarchar(30)    NULL,
        Quantity          decimal(18,4)   NULL,
        UnitPrice         decimal(19,4)   NULL,
        OrderDate         date            NULL,
        Note              nvarchar(250)   NULL
    );

    BEGIN TRY
        BEGIN TRANSACTION;

        DECLARE
            @ProfileCode sysname,
            @Status      varchar(20);

        SELECT
            @ProfileCode = j.ProfileCode,
            @Status = j.Status
        FROM ExcelJsonImport.ImportJob AS j WITH (UPDLOCK, HOLDLOCK)
        WHERE j.ImportId = @ImportId;

        IF @ProfileCode IS NULL
            THROW 51101, 'Import job was not found.', 1;

        IF @ProfileCode <> N'DEMO_ORDER_LINES'
            THROW 51102, 'Import job does not use profile DEMO_ORDER_LINES.', 1;

        IF @Status = 'Receiving'
            THROW 51103, 'Import job has not received all expected rows.', 1;

        DELETE ExcelJsonImport.ValidationError
        WHERE ImportId = @ImportId;

        INSERT #Parsed
        (
            SourceRowNumber,
            OrderNumberRaw,
            LineNumberRaw,
            ProductCodeRaw,
            QuantityRaw,
            UnitPriceRaw,
            OrderDateRaw,
            NoteRaw,
            OrderNumber,
            LineNumber,
            ProductCode,
            Quantity,
            UnitPrice,
            OrderDate,
            Note
        )
        SELECT
            r.SourceRowNumber,
            p.OrderNumber,
            p.LineNumber,
            p.ProductCode,
            p.Quantity,
            p.UnitPrice,
            p.OrderDate,
            p.Note,
            CASE
                WHEN LEN(LTRIM(RTRIM(p.OrderNumber))) <= 30
                    THEN NULLIF(LTRIM(RTRIM(p.OrderNumber)), N'')
            END,
            TRY_CONVERT(int, p.LineNumber),
            CASE
                WHEN LEN(LTRIM(RTRIM(p.ProductCode))) <= 30
                    THEN NULLIF(LTRIM(RTRIM(p.ProductCode)), N'')
            END,
            TRY_CONVERT(decimal(18,4), p.Quantity),
            TRY_CONVERT(decimal(19,4), p.UnitPrice),
            TRY_CONVERT(date, p.OrderDate, 126),
            CASE
                WHEN p.Note IS NULL THEN NULL
                WHEN LEN(p.Note) <= 250 THEN p.Note
            END
        FROM ExcelJsonImport.ImportRow AS r
        OUTER APPLY OPENJSON(r.RowJson)
        WITH
        (
            OrderNumber nvarchar(max) '$.OrderNumber',
            LineNumber  nvarchar(max) '$.LineNumber',
            ProductCode nvarchar(max) '$.ProductCode',
            Quantity    nvarchar(max) '$.Quantity',
            UnitPrice   nvarchar(max) '$.UnitPrice',
            OrderDate   nvarchar(max) '$.OrderDate',
            Note        nvarchar(max) '$.Note'
        ) AS p
        WHERE r.ImportId = @ImportId;

        INSERT ExcelJsonImport.ValidationError
        (
            ImportId,
            SourceRowNumber,
            ErrorCode,
            ColumnName,
            ErrorMessage
        )
        SELECT @ImportId, SourceRowNumber, 'ORDER_NUMBER_REQUIRED', N'OrderNumber',
               N'OrderNumber is required.'
        FROM #Parsed
        WHERE NULLIF(LTRIM(RTRIM(OrderNumberRaw)), N'') IS NULL

        UNION ALL

        SELECT @ImportId, SourceRowNumber, 'ORDER_NUMBER_LENGTH', N'OrderNumber',
               N'OrderNumber exceeds 30 characters.'
        FROM #Parsed
        WHERE LEN(LTRIM(RTRIM(OrderNumberRaw))) > 30

        UNION ALL

        SELECT @ImportId, SourceRowNumber, 'LINE_NUMBER_INVALID', N'LineNumber',
               N'LineNumber must be a positive integer.'
        FROM #Parsed
        WHERE LineNumber IS NULL OR LineNumber <= 0

        UNION ALL

        SELECT @ImportId, SourceRowNumber, 'PRODUCT_CODE_REQUIRED', N'ProductCode',
               N'ProductCode is required.'
        FROM #Parsed
        WHERE NULLIF(LTRIM(RTRIM(ProductCodeRaw)), N'') IS NULL

        UNION ALL

        SELECT @ImportId, SourceRowNumber, 'PRODUCT_CODE_LENGTH', N'ProductCode',
               N'ProductCode exceeds 30 characters.'
        FROM #Parsed
        WHERE LEN(LTRIM(RTRIM(ProductCodeRaw))) > 30

        UNION ALL

        SELECT @ImportId, SourceRowNumber, 'QUANTITY_INVALID', N'Quantity',
               N'Quantity must be a number greater than zero.'
        FROM #Parsed
        WHERE Quantity IS NULL OR Quantity <= 0

        UNION ALL

        SELECT @ImportId, SourceRowNumber, 'UNIT_PRICE_INVALID', N'UnitPrice',
               N'UnitPrice must be a number greater than or equal to zero.'
        FROM #Parsed
        WHERE UnitPrice IS NULL OR UnitPrice < 0

        UNION ALL

        SELECT @ImportId, SourceRowNumber, 'ORDER_DATE_INVALID', N'OrderDate',
               N'OrderDate must be a valid ISO-compatible date.'
        FROM #Parsed
        WHERE OrderDate IS NULL

        UNION ALL

        SELECT @ImportId, SourceRowNumber, 'NOTE_LENGTH', N'Note',
               N'Note exceeds 250 characters.'
        FROM #Parsed
        WHERE LEN(NoteRaw) > 250;

        ;WITH DuplicateKeys AS
        (
            SELECT
                p.SourceRowNumber,
                COUNT(*) OVER
                (
                    PARTITION BY p.OrderNumber, p.LineNumber
                ) AS DuplicateCount
            FROM #Parsed AS p
            WHERE p.OrderNumber IS NOT NULL
              AND p.LineNumber IS NOT NULL
        )
        INSERT ExcelJsonImport.ValidationError
        (
            ImportId,
            SourceRowNumber,
            ErrorCode,
            ColumnName,
            ErrorMessage
        )
        SELECT
            @ImportId,
            d.SourceRowNumber,
            'DUPLICATE_ORDER_LINE',
            NULL,
            N'OrderNumber and LineNumber occur more than once in the import.'
        FROM DuplicateKeys AS d
        WHERE d.DuplicateCount > 1;

        SELECT
            @ValidationErrorCount = COUNT(*)
        FROM ExcelJsonImport.ValidationError
        WHERE ImportId = @ImportId;

        IF @ValidationErrorCount > 0
        BEGIN
            UPDATE ExcelJsonImport.ImportJob
            SET
                Status = 'ValidationFailed',
                AppliedAtUtc = NULL
            WHERE ImportId = @ImportId;

            COMMIT TRANSACTION;
            RETURN 0;
        END;

        UPDATE target
        SET
            ProductCode = source.ProductCode,
            Quantity = source.Quantity,
            UnitPrice = source.UnitPrice,
            OrderDate = source.OrderDate,
            Note = source.Note,
            ImportedAtUtc = SYSUTCDATETIME()
        FROM Demo.OrderLine AS target
        INNER JOIN #Parsed AS source
            ON source.OrderNumber = target.OrderNumber
           AND source.LineNumber = target.LineNumber;

        DECLARE @UpdatedRows int = @@ROWCOUNT;

        INSERT Demo.OrderLine
        (
            OrderNumber,
            LineNumber,
            ProductCode,
            Quantity,
            UnitPrice,
            OrderDate,
            Note
        )
        SELECT
            source.OrderNumber,
            source.LineNumber,
            source.ProductCode,
            source.Quantity,
            source.UnitPrice,
            source.OrderDate,
            source.Note
        FROM #Parsed AS source
        WHERE NOT EXISTS
        (
            SELECT 1
            FROM Demo.OrderLine AS target WITH (UPDLOCK, HOLDLOCK)
            WHERE target.OrderNumber = source.OrderNumber
              AND target.LineNumber = source.LineNumber
        );

        DECLARE @InsertedRows int = @@ROWCOUNT;

        UPDATE ExcelJsonImport.ImportJob
        SET
            Status = 'Applied',
            AppliedAtUtc = SYSUTCDATETIME()
        WHERE ImportId = @ImportId;

        SET @RowsApplied = @UpdatedRows + @InsertedRows;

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

GRANT EXECUTE ON OBJECT::Demo.usp_ApplyOrderLines
    TO ExcelJsonImportClient;
GO
