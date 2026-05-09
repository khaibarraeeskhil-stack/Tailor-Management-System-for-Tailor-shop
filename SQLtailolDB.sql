
 create database TailorsDBs

 
CREATE TABLE Customers (
    CustomerID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(150) NOT NULL,
    Phone NVARCHAR(20),
    Address NVARCHAR(250)
);
-------------------------------------------
CREATE TABLE CustomersForcloth(
    CustomerID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(150) NOT NULL,
    Phone NVARCHAR(20),
    Address NVARCHAR(250)
);
------------------------------------

CREATE TABLE Workers (
    WorkerId INT IDENTITY(1,1) PRIMARY KEY,
    WorkerName NVARCHAR(150) NOT NULL,
	 Phone NVARCHAR(20),
    Address NVARCHAR(250)
);

CREATE TABLE Orders (
    OrderID INT IDENTITY(1,1) PRIMARY KEY,

    CustomerID INT NOT NULL,
    WorkerId INT NULL,

    Quantity INT,
    ClothType NVARCHAR(100),
    PricePerPiece DECIMAL(18,2),
    Clothprice DECIMAL(18,2),
    TotalPrice DECIMAL(18,2),
    PaidAmount DECIMAL(18,2),
    RemainingAmount DECIMAL(18,2),

    EntryDate DATETIME,
    DeliveryDate DATETIME,
    Status NVARCHAR(50),

    CONSTRAINT FK_Orders_Customers
    FOREIGN KEY (CustomerID)
    REFERENCES Customers(CustomerID)
    ON DELETE CASCADE,

    CONSTRAINT FK_Orders_Workers
    FOREIGN KEY (WorkerId)
    REFERENCES Workers(WorkerId)
);

CREATE TABLE Measurements (
    MeasurementID INT IDENTITY(1,1) PRIMARY KEY,

    OrderID INT NOT NULL,

    Qad NVARCHAR(50),
    Asteen NVARCHAR(50),
    Shana NVARCHAR(50),
    Ekhn NVARCHAR(50),
    Baghal NVARCHAR(50),
    Daman NVARCHAR(50),
    chahti NVARCHAR(50),
    QadTamaban NVARCHAR(50),
    Pajha NVARCHAR(50),
    Qol NVARCHAR(50),
    Bartamban NVARCHAR(50),
    tumbanpoket NVARCHAR(50),

    CONSTRAINT FK_Measurements_Orders
    FOREIGN KEY (OrderID)
    REFERENCES Orders(OrderID)
    ON DELETE CASCADE
);

CREATE TABLE Styles (
    StyleID INT IDENTITY(1,1) PRIMARY KEY,

    OrderID INT NOT NULL,

    Ekhan NVARCHAR(100),
    Cofe NVARCHAR(100),
    Asteen NVARCHAR(100),
    DahanAsteen NVARCHAR(100),
    Shana NVARCHAR(100),
    DamanType NVARCHAR(100),
    SidePocketType NVARCHAR(100),
    FrontPocketType NVARCHAR(100),
    ButtonStyle NVARCHAR(100),
    SalayType NVARCHAR(100),
    darzipaty NVARCHAR(100),
    zkhamtpatyType NVARCHAR(100),
    Notes NVARCHAR(500),

    CONSTRAINT FK_Styles_Orders
    FOREIGN KEY (OrderID)
    REFERENCES Orders(OrderID)
    ON DELETE CASCADE
);


 --Styles
 
CREATE TABLE YaqanStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE KafStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE AstinStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE DamanStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE DarazipatiStyle (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE ZakhamtptiStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE SalayStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE ShaneStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE DhanAstinStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE ButtonStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE FPocketTypeStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE SPocketTypeStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE VShaneStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE VEkhnStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE VButtonStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

CREATE TABLE VPoketStyles (
    ID INT IDENTITY(1,1) PRIMARY KEY,
    Name NVARCHAR(100) NOT NULL,
);

--------------------------------
--vest measurments
CREATE TABLE MeasurementsVest (
    MeasurementVestID INT IDENTITY(1,1) PRIMARY KEY,

    OrderID INT NOT NULL,

    Qad NVARCHAR(50),
    Ekhane NVARCHAR(50),
    Shana NVARCHAR(50),
    Baghal NVARCHAR(50),
    Kamer NVARCHAR(50),
    Surin NVARCHAR(50),

    CONSTRAINT FK_MeasurementsVest_OrdersVest
    FOREIGN KEY (OrderID)
    REFERENCES Orders(OrderID)
    ON DELETE CASCADE
);


-------- styles vest
CREATE TABLE StylesVest (
    StyleVestID INT IDENTITY(1,1) PRIMARY KEY,

    OrderID INT NOT NULL,

    Shana NVARCHAR(100),
    Ekhan NVARCHAR(100),
    PocketType NVARCHAR(100),
    ButtonStyle NVARCHAR(100),
    Notes NVARCHAR(500),

    CONSTRAINT FK_StylesVest_OrdersVest
    FOREIGN KEY (OrderID)
    REFERENCES Orders(OrderID)
    ON DELETE CASCADE
);

-----worker
CREATE TABLE SalaryPayments (
    SalaryPaymentID INT IDENTITY(1,1) PRIMARY KEY,

    WorkerId INT NOT NULL,

    SalaryAmount DECIMAL(18,2) NOT NULL,
    AdvanceAmount DECIMAL(18,2) DEFAULT 0,

    PayDate DATE NOT NULL,

    CONSTRAINT FK_SalaryPayments_Workers
    FOREIGN KEY (WorkerId)
    REFERENCES Workers(WorkerId)
    ON DELETE CASCADE
);

CREATE TABLE ClothTypes ( 
ClothTypeID INT IDENTITY PRIMARY KEY, 
TypeName NVARCHAR(100)
); 
---TABLE (جنس / سټاک)



CREATE TABLE ClothItems (
    ClothItemID INT IDENTITY(1,1) PRIMARY KEY,

    ItemCode NVARCHAR(50) NOT NULL,
    ItemName NVARCHAR(150) NOT NULL,
    ItemColor NVARCHAR(100),

    RollMeters DECIMAL(18,2) NOT NULL,
    TotalMeters DECIMAL(18,2) NOT NULL,

    BuyPricePerMeter DECIMAL(18,2) NOT NULL,
    TotalCost DECIMAL(18,2) NOT NULL,

    CreatedDate DATETIME NOT NULL DEFAULT GETDATE()
);

CREATE TABLE Sales (
    SaleID INT IDENTITY(1,1) PRIMARY KEY,

    CustomerID INT NOT NULL,
    ItemID INT NOT NULL,

    Meters DECIMAL(18,2) NOT NULL,
    PricePerMeter DECIMAL(18,2) NOT NULL,

    TotalAmount DECIMAL(18,2) NOT NULL,
    PaidAmount DECIMAL(18,2) NOT NULL,
    RemainingAmount DECIMAL(18,2) NOT NULL,

    SaleDate DATETIME NOT NULL DEFAULT GETDATE(),

    CONSTRAINT FK_Sales_CustomersForcloth
    FOREIGN KEY (CustomerID)
    REFERENCES CustomersForcloth(CustomerID)
    ON DELETE CASCADE,

    CONSTRAINT FK_Sales_ClothItems
    FOREIGN KEY (ItemID)
    REFERENCES ClothItems(ClothItemID)
);

CREATE TABLE Users
(
    UserID INT IDENTITY PRIMARY KEY,
    FullName NVARCHAR(100) NOT NULL,
    UserName NVARCHAR(50) NOT NULL UNIQUE,
    UserPassword NVARCHAR(50) NOT NULL,
    UserType NVARCHAR(20) NOT NULL -- Admin / Employee
);
INSERT INTO Users (FullName, UserName, UserPassword, UserType)
VALUES 
(N'Admin User', 'admin', '123', 'Admin'),
(N'Employee User', 'emp', '123', 'Employee');
