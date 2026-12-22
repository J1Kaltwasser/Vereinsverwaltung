SELECT
  e.ErrorLogID,
  e.TimeStamp,
  e.UserName,
  e.ErrorNumber,
  e.ErrorCode,
  e.ErrorSource,
  e.ErrorDescription,
  e.ErrorCategory,
  e.ErrorSeverity,
  e.LineNumber,
  e.Context,
  e.IsResolved,
  e.ResolutionNotes
FROM
  tbl_ErrorLog AS e
ORDER BY
  e.TimeStamp DESC;
