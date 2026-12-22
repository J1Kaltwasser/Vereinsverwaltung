SELECT
  m.MitgliedID,
  m.Mitgliedsnummer,
  m.Nachname_Name,
  m.Vorname,
  m.Mitgliedsgruppe,
  b.Jahr,
  b.Betrag AS Sollbetrag,
  b.Eingangsbetrag,
  b.Eingangsdatum,
  b.Status,
  z.QuitungNummer,
  z.Erstellungsdatum AS Zuwendungsdatum,
  z.Status AS Zuwendungsstatus
FROM
  (
    tbl_Mitglieder AS m
    LEFT JOIN tbl_Mitglied_Beiträge AS b ON m.MitgliedID = b.MitgliedID
  )
  LEFT JOIN tbl_Zuwendungsbestätigungen AS z ON b.BeitragID = z.BeitragID
WHERE
  (
    (
      (m.Status) = 'Aktiv'
    )
  )
ORDER BY
  m.Nachname_Name,
  b.Jahr DESC;
