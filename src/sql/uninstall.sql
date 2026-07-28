/*
    Removes SQL_ExcelJsonImport objects from the current database.

    WARNING: This deletes staged imports, validation errors, and demo target data.
    Review the selected database before execution.
*/

SET NOCOUNT ON;
SET XACT_ABORT ON;
GO

IF OBJECT_ID(N'Demo.usp_ApplyOrderLines', N'P') IS NOT NULL
    DROP PROCEDURE Demo.usp_ApplyOrderLines;
GO

IF OBJECT_ID(N'Demo.OrderLine', N'U') IS NOT NULL
    DROP TABLE Demo.OrderLine;
GO

IF SCHEMA_ID(N'Demo') IS NOT NULL
    EXEC(N'DROP SCHEMA Demo;');
GO

IF OBJECT_ID(N'ExcelJsonImport.usp_GetImportStatus', N'P') IS NOT NULL
    DROP PROCEDURE ExcelJsonImport.usp_GetImportStatus;
GO

IF OBJECT_ID(N'ExcelJsonImport.usp_SubmitBatch', N'P') IS NOT NULL
    DROP PROCEDURE ExcelJsonImport.usp_SubmitBatch;
GO

IF OBJECT_ID(N'ExcelJsonImport.ValidationError', N'U') IS NOT NULL
    DROP TABLE ExcelJsonImport.ValidationError;
GO

IF OBJECT_ID(N'ExcelJsonImport.ImportRow', N'U') IS NOT NULL
    DROP TABLE ExcelJsonImport.ImportRow;
GO

IF OBJECT_ID(N'ExcelJsonImport.ImportBatch', N'U') IS NOT NULL
    DROP TABLE ExcelJsonImport.ImportBatch;
GO

IF OBJECT_ID(N'ExcelJsonImport.ImportJob', N'U') IS NOT NULL
    DROP TABLE ExcelJsonImport.ImportJob;
GO

IF SCHEMA_ID(N'ExcelJsonImport') IS NOT NULL
    EXEC(N'DROP SCHEMA ExcelJsonImport;');
GO

IF DATABASE_PRINCIPAL_ID(N'ExcelJsonImportClient') IS NOT NULL
BEGIN
    IF EXISTS
    (
        SELECT 1
        FROM sys.database_role_members
        WHERE role_principal_id = DATABASE_PRINCIPAL_ID(N'ExcelJsonImportClient')
    )
    BEGIN
        PRINT 'Role ExcelJsonImportClient was retained because it still has members.';
    END
    ELSE
    BEGIN
        DROP ROLE ExcelJsonImportClient;
    END;
END;
GO
