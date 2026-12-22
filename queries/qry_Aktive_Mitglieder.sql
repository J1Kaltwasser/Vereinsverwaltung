SELECT
  *
FROM
  tbl_Mitglieder
WHERE
  (
    (
      (tbl_Mitglieder.Status) = 'Aktiv'
    )
  )
  OR (
    (
      (tbl_Mitglieder.Status) = 'Gekündigt'
    )
    AND (
      (
        tbl_Mitglieder.AktivBeiKündigung
      ) = True
    )
    AND (
      (tbl_Mitglieder.Austrittsdatum) > Date()
    )
  )
ORDER BY
  tbl_Mitglieder.Mitgliedsnummer;
