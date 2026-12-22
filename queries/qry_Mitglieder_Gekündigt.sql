SELECT
  m.MitgliedID,
  m.Mitgliedsnummer,
  m.Nachname_Name,
  m.Vorname,
  m.Mitgliedsgruppe,
  m.Eintrittsdatum,
  m.Kündigungsdatum,
  m.Austrittsdatum,
  DateDiff(
    'd',
    Date(),
    m.Austrittsdatum
  ) AS TageBisAustritt,
  m.Status,
  m.Email,
  m.Telefon
FROM
  tbl_Mitglieder AS m
WHERE
  (
    (
      (m.Kündigungsdatum) Is Not Null
    )
    AND (
      (m.Austrittsdatum) > Date()
    )
    AND (
      (m.Status) = 'Gekündigt'
    )
  )
ORDER BY
  m.Austrittsdatum;
