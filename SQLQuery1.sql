CREATE TABLE IF NOT EXISTS baihat (
    mabaihat VARCHAR(20) NOT NULL,
    tenbaihat VARCHAR(100) NOT NULL,
    casi VARCHAR(100),
    theloai VARCHAR(50),
    namphathanh INT,
    PRIMARY KEY (mabaihat)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;
IF OBJECT_ID('baihat', 'U') IS NOT NULL
DROP TABLE baihat;

CREATE TABLE baihat (
    mabaihat NVARCHAR(20) NOT NULL,      
    tenbaihat NVARCHAR(100) NOT NULL,
    casi NVARCHAR(100),
    theloai NVARCHAR(50),
    namphathanh INT,
    PRIMARY KEY (mabaihat)
);
-- 1. Chuyển về database gốc để tránh lỗi
USE master;
GO

-- 2. Tạo database 'quanlynhac' nếu chưa có
IF NOT EXISTS (SELECT * FROM sys.databases WHERE name = 'quanlynhac')
BEGIN
    CREATE DATABASE quanlynhac;
END
GO

-- 3. Chọn database vừa tạo để làm việc
USE quanlynhac;
GO

-- 4. Tạo bảng 'baihat'
IF OBJECT_ID('baihat', 'U') IS NOT NULL
    DROP TABLE baihat;

CREATE TABLE baihat (
    mabaihat NVARCHAR(20) NOT NULL,
    tenbaihat NVARCHAR(100) NOT NULL,
    casi NVARCHAR(100),
    theloai NVARCHAR(50),
    namphathanh INT,
    PRIMARY KEY (mabaihat)
);
GO