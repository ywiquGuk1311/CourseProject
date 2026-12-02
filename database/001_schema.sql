IF DB_ID(N'SberegatelCourse2026') IS NULL CREATE DATABASE SberegatelCourse2026;
GO
USE SberegatelCourse2026;
GO
IF OBJECT_ID('dbo.Users') IS NULL
CREATE TABLE dbo.Users (
 Id int IDENTITY PRIMARY KEY,
 Login nvarchar(40) NOT NULL UNIQUE,
 PasswordHash varbinary(32) NOT NULL,
 Salt varbinary(16) NOT NULL,
 Role nvarchar(20) NOT NULL CHECK(Role IN ('User','Admin')),
 Blocked bit NOT NULL DEFAULT 0,
 CreatedAt datetime2 NOT NULL DEFAULT SYSUTCDATETIME()
);
IF OBJECT_ID('dbo.Goals') IS NULL
CREATE TABLE dbo.Goals (
 Id int IDENTITY PRIMARY KEY,
 UserId int NOT NULL REFERENCES dbo.Users(Id),
 Title nvarchar(100) NOT NULL,
 Category nvarchar(40) NOT NULL,
 Target decimal(14,2) NOT NULL CHECK(Target>0),
 Deadline date NOT NULL,
 Version bigint NOT NULL DEFAULT 1
);
IF OBJECT_ID('dbo.Entries') IS NULL
CREATE TABLE dbo.Entries (
 Id int IDENTITY PRIMARY KEY,
 GoalId int NOT NULL REFERENCES dbo.Goals(Id) ON DELETE CASCADE,
 Amount decimal(14,2) NOT NULL CHECK(Amount>0),
 EntryDate date NOT NULL,
 Note nvarchar(200) NOT NULL DEFAULT ''
);
IF NOT EXISTS(SELECT 1 FROM sys.indexes WHERE name='IX_Goals_UserId') CREATE INDEX IX_Goals_UserId ON dbo.Goals(UserId);
IF NOT EXISTS(SELECT 1 FROM sys.indexes WHERE name='IX_Entries_GoalId') CREATE INDEX IX_Entries_GoalId ON dbo.Entries(GoalId);
GO

