-- =====================================================================
-- Setup Script: setup_demo_table.sql
-- Description:  Creates a sample target table used to demonstrate the
--               usp_ImportExcelData stored procedure.
--               Run this script once before the first import.
-- =====================================================================

USE YourDatabase;   -- <-- replace with your database name
GO

-- Create demo target table (drop first if it exists)
IF OBJECT_ID('dbo.Employees', 'U') IS NOT NULL
    DROP TABLE dbo.Employees;
GO

CREATE TABLE dbo.Employees (
    ID          INT           NOT NULL,   -- primary / merge key (first column)
    Name        NVARCHAR(100) NOT NULL,
    Department  NVARCHAR(100) NULL,
    HireDate    DATE          NULL,
    Salary      DECIMAL(12,2) NULL,
    CONSTRAINT PK_Employees PRIMARY KEY (ID)
);
GO

-- =====================================================================
-- Quick smoke-test: call the stored procedure with sample JSON
-- =====================================================================
DECLARE @Rows INT;

EXEC dbo.usp_ImportExcelData
    @JsonData     = N'[
        {"ID": 1, "Name": "Alice Müller",   "Department": "HR",          "HireDate": "2020-03-15", "Salary": 55000.00},
        {"ID": 2, "Name": "Bob Schmidt",    "Department": "Engineering", "HireDate": "2019-07-01", "Salary": 72000.00},
        {"ID": 3, "Name": "Clara Fischer",  "Department": "Marketing",   "HireDate": "2021-11-20", "Salary": 61000.00}
    ]',
    @TargetTable  = N'Employees',
    @RowsAffected = @Rows OUTPUT;

PRINT 'Rows affected: ' + CAST(@Rows AS NVARCHAR(10));

SELECT * FROM dbo.Employees ORDER BY ID;
GO
