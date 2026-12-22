CREATE TABLE [tbl_Zuwendungen] (
  [ZuwendungID] AUTOINCREMENT CONSTRAINT [PrimaryKey] UNIQUE CONSTRAINT [PrimaryKey1] PRIMARY KEY UNIQUE NOT NULL CONSTRAINT [ZuwendungID] UNIQUE,
  [MitgliedID] LONG,
  [Betrag] CURRENCY,
  [Eingangsdatum] DATETIME,
  [Zahlungsmethode] VARCHAR (50),
  [Status] VARCHAR (30),
  [Anmerkungen] LONGTEXT,
  [Created Date] DATETIME,
  [Lfd_Nr] VARCHAR (20),
  [Zuwendungsart] VARCHAR (50)
)
