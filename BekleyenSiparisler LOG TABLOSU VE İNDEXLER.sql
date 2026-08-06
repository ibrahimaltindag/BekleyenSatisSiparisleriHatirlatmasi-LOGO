USE BekleyenSiparisler;
GO

CREATE TABLE dbo.ServiceLog
(
    Id BIGINT IDENTITY(1,1) NOT NULL PRIMARY KEY,
    LogDate DATETIME NOT NULL CONSTRAINT DF_ServiceLog_LogDate DEFAULT (GETDATE()),
    JobName NVARCHAR(100) NOT NULL,
    Status NVARCHAR(30) NOT NULL,
    Success BIT NOT NULL,
    Detail NVARCHAR(MAX) NULL,
    MachineName NVARCHAR(100) NULL,
    ServiceName NVARCHAR(100) NULL
);
GO

CREATE INDEX IX_ServiceLog_LogDate
ON dbo.ServiceLog (LogDate DESC);
GO

CREATE INDEX IX_ServiceLog_JobName_LogDate
ON dbo.ServiceLog (JobName, LogDate DESC);
GO