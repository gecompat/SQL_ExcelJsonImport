-- =====================================================================
-- Stored Procedure: usp_ImportExcelData
-- Description:      Receives a JSON array exported from Excel VBA and
--                   performs a bulk UPSERT (MERGE) into the specified
--                   target table.  Each JSON object's keys are mapped
--                   to column names; the first column is treated as the
--                   natural key for the MERGE ON condition.
--
-- Parameters:
--   @JsonData       NVARCHAR(MAX)   – JSON array of row objects
--   @TargetTable    NVARCHAR(128)   – destination table (must exist)
--   @RowsAffected   INT OUTPUT      – total rows inserted + updated
--
-- Requirements:     SQL Server 2016+ (OPENJSON / JSON_VALUE support)
--
-- Example call:
--   EXEC dbo.usp_ImportExcelData
--       @JsonData    = N'[{"ID":1,"Name":"Alice","Department":"HR"}]',
--       @TargetTable = N'Employees',
--       @RowsAffected = @n OUTPUT;
-- =====================================================================
CREATE OR ALTER PROCEDURE dbo.usp_ImportExcelData
    @JsonData     NVARCHAR(MAX),
    @TargetTable  NVARCHAR(128),
    @RowsAffected INT           = 0 OUTPUT
AS
BEGIN
    SET NOCOUNT ON;
    SET XACT_ABORT ON;

    -- ----------------------------------------------------------------
    -- 1.  Validate inputs
    -- ----------------------------------------------------------------
    IF @JsonData IS NULL OR LEN(LTRIM(RTRIM(@JsonData))) = 0
    BEGIN
        RAISERROR('Parameter @JsonData must not be NULL or empty.', 16, 1);
        RETURN 1;
    END;

    IF @TargetTable IS NULL OR LEN(LTRIM(RTRIM(@TargetTable))) = 0
    BEGIN
        RAISERROR('Parameter @TargetTable must not be NULL or empty.', 16, 1);
        RETURN 1;
    END;

    -- Guard against SQL-injection through the table name
    IF @TargetTable LIKE '%[^A-Za-z0-9_]%'
    BEGIN
        RAISERROR('Parameter @TargetTable contains invalid characters. Only letters, digits and underscores are allowed.', 16, 1);
        RETURN 1;
    END;

    IF ISJSON(@JsonData) = 0
    BEGIN
        RAISERROR('Parameter @JsonData does not contain valid JSON.', 16, 1);
        RETURN 1;
    END;

    -- ----------------------------------------------------------------
    -- 2.  Discover the column names of the target table (ordered by
    --     column_id so the first column becomes the merge key).
    -- ----------------------------------------------------------------
    DECLARE @Columns       NVARCHAR(MAX) = N'';
    DECLARE @KeyColumn     NVARCHAR(128) = N'';
    DECLARE @ColList       NVARCHAR(MAX) = N'';
    DECLARE @InsertCols    NVARCHAR(MAX) = N'';
    DECLARE @InsertSrc     NVARCHAR(MAX) = N'';
    DECLARE @UpdateSet     NVARCHAR(MAX) = N'';
    DECLARE @JsonColSelect NVARCHAR(MAX) = N'';

    -- Temporary table to hold column metadata
    CREATE TABLE #Cols (
        ColOrder  INT           NOT NULL,
        ColName   NVARCHAR(128) NOT NULL,
        ColType   NVARCHAR(128) NOT NULL
    );

    INSERT INTO #Cols (ColOrder, ColName, ColType)
    SELECT
        c.column_id,
        c.name,
        tp.name
    FROM sys.tables  t
    JOIN sys.columns c  ON c.object_id = t.object_id
    JOIN sys.types   tp ON tp.user_type_id = c.user_type_id
    WHERE t.name          = @TargetTable
      AND t.schema_id     = SCHEMA_ID('dbo')
      AND c.is_computed   = 0
      AND tp.name        <> 'timestamp'
    ORDER BY c.column_id;

    IF NOT EXISTS (SELECT 1 FROM #Cols)
    BEGIN
        DROP TABLE #Cols;
        RAISERROR('Target table ''%s'' was not found in schema dbo or has no usable columns.', 16, 1, @TargetTable);
        RETURN 1;
    END;

    -- ----------------------------------------------------------------
    -- 3.  Build dynamic SQL fragments from the discovered columns
    -- ----------------------------------------------------------------
    SELECT TOP 1 @KeyColumn = ColName FROM #Cols ORDER BY ColOrder;

    SELECT
        @JsonColSelect += N'        JSON_VALUE(j.value, N''$.' + ColName + N''') AS [' + ColName + N'],' + CHAR(10),
        @InsertCols    += N'[' + ColName + N'],'                ,
        @InsertSrc     += N'src.[' + ColName + N'],'            ,
        @UpdateSet     += N'tgt.[' + ColName + N'] = src.[' + ColName + N'],'
    FROM #Cols
    ORDER BY ColOrder;

    -- Remove trailing commas
    SET @JsonColSelect = LEFT(@JsonColSelect, LEN(@JsonColSelect) - 2); -- removes trailing comma+LF
    SET @InsertCols    = LEFT(@InsertCols,    LEN(@InsertCols)    - 1);
    SET @InsertSrc     = LEFT(@InsertSrc,     LEN(@InsertSrc)     - 1);

    -- Exclude the key column from the UPDATE SET clause
    SET @UpdateSet = LEFT(@UpdateSet, LEN(@UpdateSet) - 1);
    -- Re-build @UpdateSet without the key column
    SET @UpdateSet = N'';
    SELECT
        @UpdateSet += N'tgt.[' + ColName + N'] = src.[' + ColName + N'],'
    FROM #Cols
    WHERE ColName <> @KeyColumn
    ORDER BY ColOrder;
    SET @UpdateSet = LEFT(@UpdateSet, LEN(@UpdateSet) - 1);

    DROP TABLE #Cols;

    -- ----------------------------------------------------------------
    -- 4.  Build and execute the MERGE statement
    -- ----------------------------------------------------------------
    DECLARE @SQL NVARCHAR(MAX);

    SET @SQL = N'
MERGE dbo.[' + @TargetTable + N'] AS tgt
USING (
    SELECT
' + @JsonColSelect + N'
    FROM OPENJSON(@JsonData) AS j
) AS src
ON  tgt.[' + @KeyColumn + N'] = src.[' + @KeyColumn + N']
WHEN MATCHED THEN
    UPDATE SET
        ' + @UpdateSet + N'
WHEN NOT MATCHED BY TARGET THEN
    INSERT (' + @InsertCols + N')
    VALUES (' + @InsertSrc + N');

SET @RowsAffected = @@ROWCOUNT;
';

    BEGIN TRY
        EXEC sp_executesql
            @SQL,
            N'@JsonData NVARCHAR(MAX), @RowsAffected INT OUTPUT',
            @JsonData     = @JsonData,
            @RowsAffected = @RowsAffected OUTPUT;
    END TRY
    BEGIN CATCH
        DECLARE @ErrMsg  NVARCHAR(4000) = ERROR_MESSAGE();
        DECLARE @ErrSev  INT            = ERROR_SEVERITY();
        DECLARE @ErrStat INT            = ERROR_STATE();
        RAISERROR(@ErrMsg, @ErrSev, @ErrStat);
        RETURN 1;
    END CATCH;

    RETURN 0;
END;
GO
