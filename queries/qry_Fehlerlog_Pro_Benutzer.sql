SELECT
  e.UserName,
  Count(e.ErrorLogID) AS Fehler_Gesamt,
  Count(
    IIf(e.ErrorSeverity = 1, 1, Null)
  ) AS Info,
  Count(
    IIf(e.ErrorSeverity = 2, 1, Null)
  ) AS Warnung,
  Count(
    IIf(e.ErrorSeverity = 3, 1, Null)
  ) AS Kritisch,
  Count(
    IIf(e.ErrorSeverity = 4, 1, Null)
  ) AS Fatal,
  Count(
    IIf(e.IsResolved = True, 1, Null)
  ) AS Geloest,
  Max(e.TimeStamp) AS Letzter_Fehler
FROM
  tbl_ErrorLog AS e
WHERE
  (
    (
      (e.TimeStamp) >= DateAdd(
        'd',
        -30,
        Date()
      )
    )
  )
GROUP BY
  e.UserName
ORDER BY
  Count(e.ErrorLogID) DESC;
