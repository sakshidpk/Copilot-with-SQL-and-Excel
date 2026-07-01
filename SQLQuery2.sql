/*
This query text was retrieved from showplan XML, and may be truncated.
*/

-- Created by GitHub Copilot in SSMS - review carefully before executing
CREATE TABLE dbo.SalesData1 (
    CustomerID INT IDENTITY(1,1) PRIMARY KEY,
    Name VARCHAR(100) NULL,
    Age INT NULL,
    City VARCHAR(100) NULL,
    PurchaseAmount NUMERIC(10,2) NULL,
    PurchaseDate DATE NULL
)
;

-- Created by GitHub Copilot in SSMS - review carefully before executing
-- Insert 10,000 synthetic rows into dbo.SalesData (SQL Server T-SQL)

SET NOCOUNT ON;


DECLARE @FirstNames TABLE (ID INT PRIMARY KEY, FirstName VARCHAR(50));
DECLARE @LastNames TABLE (ID INT PRIMARY KEY, LastName VARCHAR(50));
DECLARE @Cities TABLE (ID INT PRIMARY KEY, City VARCHAR(50));

INSERT INTO @FirstNames (ID, FirstName) VALUES
(1,'John'), (2,'Jane'), (3,'Michael'), (4,'Emily'), (5,'David'), (6,'Sarah'), (7,'Chris'), (8,'Amanda'), (9,'James'), (10,'Jessica'),
(11,'Robert'), (12,'Mary'), (13,'William'), (14,'Patricia'), (15,'Richard'), (16,'Jennifer'), (17,'Joseph'), (18,'Linda'), (19,'Charles'), (20,'Barbara'),
(21,'Daniel'), (22,'Susan'), (23,'Matthew'), (24,'Karen'), (25,'Mark'), (26,'Nancy'), (27,'Donald'), (28,'Lisa'), (29,'Steven'), (30,'Betty'),
(31,'Paul'), (32,'Margaret'), (33,'Andrew'), (34,'Sandra'), (35,'Joshua'), (36,'Ashley'), (37,'Kevin'), (38,'Kimberly'), (39,'Ronald'), (40,'Donna'),
(41,'George'), (42,'Carol'), (43,'Edward'), (44,'Michelle'), (45,'Timothy'), (46,'Dorothy'), (47,'Jason'), (48,'Melissa'), (49,'Jeffrey'), (50,'Deborah')
;

INSERT INTO @LastNames (ID, LastName) VALUES
(1,'Smith'), (2,'Johnson'), (3,'Williams'), (4,'Brown'), (5,'Jones'), (6,'Miller'), (7,'Davis'), (8,'Garcia'), (9,'Rodriguez'), (10,'Martinez'),
(11,'Hernandez'), (12,'Lopez'), (13,'Gonzalez'), (14,'Wilson'), (15,'Anderson'), (16,'Thomas'), (17,'Taylor'), (18,'Moore'), (19,'Jackson'), (20,'Martin'),
(21,'Lee'), (22,'Perez'), (23,'Thompson'), (24,'White'), (25,'Harris'), (26,'Sanchez'), (27,'Clark'), (28,'Ramirez'), (29,'Lewis'), (30,'Robinson'),
(31,'Young'), (32,'Allen'), (33,'King'), (34,'Wright'), (35,'Scott'), (36,'Torres'), (37,'Peterson'), (38,'Phillips'), (39,'Campbell'), (40,'Parker'),
(41,'Evans'), (42,'Edwards'), (43,'Collins'), (44,'Reeves'), (45,'Stewart'), (46,'Morris'), (47,'Morales'), (48,'Murphy'), (49,'Cook'), (50,'Rogers')
;

INSERT INTO @Cities (ID, City) VALUES
(1,'New York'), (2,'Los Angeles'), (3,'Chicago'), (4,'Houston'), (5,'Phoenix'), (6,'Philadelphia'), (7,'San Antonio'), (8,'San Diego'),
(9,'Dallas'), (10,'San Jose'), (11,'Austin'), (12,'Jacksonville'), (13,'Fort Worth'), (14,'Columbus'), (15,'Indianapolis'), (16,'Charlotte'),
(17,'San Francisco'), (18,'Seattle'), (19,'Denver'), (20,'Boston'), (21,'Miami'), (22,'Atlanta'), (23,'Portland'), (24,'Minneapolis'), (25,'Detroit'),
(26,'New Orleans'), (27,'Las Vegas'), (28,'Nashville'), (29,'Baltimore'), (30,'Memphis')
;

;WITH Tally AS (
    SELECT TOP (10000) ROW_NUMBER() OVER (ORDER BY (SELECT NULL)) AS rn
    FROM sys.all_objects a CROSS JOIN sys.all_objects b
)
INSERT INTO dbo.SalesData (Name, Age, City, PurchaseAmount, PurchaseDate)
SELECT
    fn.FirstName + ' ' + ln.LastName AS Name,
    (ABS(CHECKSUM(NEWID(), t.rn)) % 58) + 18 AS Age, -- 18..75
    c.City,
    CAST(((ABS(CHECKSUM(NEWID(), t.rn)) % 50001) / 100.0) + 5.00 AS DECIMAL(10,2)) AS PurchaseAmount, -- 5.00..505.00
    DATEADD(DAY, - (ABS(CHECKSUM(NEWID(), t.rn)) % 730), CAST(GETDATE() AS DATE)) AS PurchaseDate
FROM Tally t
CROSS APPLY (SELECT FirstName FROM @FirstNames WHERE ID = (ABS(CHECKSUM(NEWID(), t.rn)) % 50) + 1) fn
CROSS APPLY (SELECT LastName FROM @LastNames WHERE ID = (ABS(CHECKSUM(NEWID(), t.rn)) % 50) + 1) ln
CROSS APPLY (SELECT City FROM @Cities WHERE ID = (ABS(CHECKSUM(NEWID(), t.rn)) % 30) + 1) c
;

SET NOCOUNT OFF;

-- First query (valid SQL Server syntax)

SELECT 
    City,
    COUNT(CustomerID) AS TotalOrders,
    SUM(PurchaseAmount) AS TotalSales
FROM dbo.SalesData
GROUP BY City
ORDER BY TotalSales DESC
;

-- Second query (corrected - use TOP instead of LIMIT)
SELECT TOP 5
    City,
    SUM(PurchaseAmount) AS TotalSales
FROM dbo.SalesData
GROUP BY City
ORDER BY TotalSales DESC

-- Find customers with purchases above average
SELECT 
    CustomerID,
    Name,
    City,
    PurchaseAmount,
    PurchaseDate,
    (SELECT AVG(PurchaseAmount) FROM dbo.SalesData) AS AvgPurchaseAmount
FROM dbo.SalesData
WHERE PurchaseAmount > (SELECT AVG(PurchaseAmount) FROM dbo.SalesData)
ORDER BY PurchaseAmount DESC;