CREATE TABLE [tbl_Zuwendungsarten] (
  [Zuwendungsart] VARCHAR (50) CONSTRAINT [Index_299F9201_D61F_477D] UNIQUE CONSTRAINT [PrimaryKey] PRIMARY KEY UNIQUE NOT NULL,
  [Beschreibung] LONGTEXT,
  [IsAktiv] BIT
)
