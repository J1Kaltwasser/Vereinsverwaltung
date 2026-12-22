SELECT
  b.BeitragID,
  b.MitgliedID,
  m.Mitgliedsnummer,
  m.Nachname_Name,
  m.Vorname,
  m.Mitgliedsgruppe,
  b.Jahr,
  b.Betrag AS Sollbetrag,
  b.Eingangsdatum,
  b.Eingangsbetrag,
  b.Status,
  DateDiff(
    'd',
    b.Eingangsdatum,
    Date()
  ) AS TageSeitEingang,
  m.Email,
  m.Telefon
FROM
  tbl_Mitglied_Beiträge AS b
  INNER JOIN tbl_Mitglieder AS m ON b.MitgliedID = m.MitgliedID
WHERE
  (
    (
      (m.Status) = 'Aktiv'
    )
  )
ORDER BY
  b.Jahr DESC,
  b.Eingangsdatum DESC;
