SELECT
  m.MitgliedID,
  m.Mitgliedsnummer,
  m.Nachname_Name,
  m.Vorname,
  m.Kündigungsdatum,
  m.Austrittsdatum,
  DateDiff(
    'd',
    Date(),
    m.Austrittsdatum
  ) AS TageBisAustritt,
  m.Mitgliedsgruppe,
  m.Email,
  m.Telefon,
  DateDiff(
    'yyyy', m.Eintrittsdatum, m.Austrittsdatum
  ) AS Mitgliedschaftsjahre
FROM
  tbl_Mitglieder AS m
WHERE
  (
    (
      (m.Austrittsdatum) <= DateAdd(
        'd',
        90,
        Date()
      )
      And (m.Austrittsdatum) > Date()
    )
    AND (
      (m.Status) = 'Gekündigt'
    )
  )
ORDER BY
  m.Austrittsdatum;
