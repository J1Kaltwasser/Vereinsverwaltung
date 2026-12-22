SELECT
  a.AuditID,
  a.ÄnderungsDatum,
  a.BenutzerName,
  a.Tabelle,
  a.RecordID,
  a.Aktion,
  a.Feld,
  a.AlterWert,
  a.NeuerWert,
  DateDiff(
    'd',
    a.ÄnderungsDatum,
    Date()
  ) AS TageSeitAenderung
FROM
  tbl_AuditLog AS a
WHERE
  (
    (
      (a.ÄnderungsDatum) >= DateAdd(
        'd',
        -90,
        Date()
      )
    )
  )
ORDER BY
  a.ÄnderungsDatum DESC;
