SELECT
  z.ZuwendungsID,
  z.MitgliedID,
  m.Mitgliedsnummer,
  m.Nachname_Name,
  m.Vorname,
  m.Mitgliedsgruppe,
  z.Jahr,
  z.QuitungNummer,
  z.Gesamtbetrag,
  z.Erstellungsdatum,
  z.Versanddatum,
  z.Status,
  DateDiff(
    'd',
    z.Erstellungsdatum,
    Date()
  ) AS TageSeitErstellung
FROM
  tbl_Zuwendungsbestätigungen AS z
  INNER JOIN tbl_Mitglieder AS m ON z.MitgliedID = m.MitgliedID
WHERE
  (
    (
      (m.Status) = 'Aktiv'
    )
  )
ORDER BY
  z.Jahr DESC,
  z.QuitungNummer DESC;
