SELECT
  b.BeitragID,
  b.MitgliedID,
  m.Mitgliedsnummer,
  m.Nachname_Name,
  m.Vorname,
  m.Mitgliedsgruppe,
  b.Jahr,
  b.Betrag,
  b.Eingangsdatum,
  DateDiff(
    'd',
    b.Eingangsdatum,
    Date()
  ) AS TageSeitErfassung,
  b.Status,
  m.Email,
  m.Telefon
FROM
  tbl_Mitglied_Beiträge AS b
  INNER JOIN tbl_Mitglieder AS m ON b.MitgliedID = m.MitgliedID
WHERE
  (
    (
      (b.Status) = 'Erfasst'
    )
    AND (
      (m.Status) = 'Aktiv'
    )
  )
ORDER BY
  b.Eingangsdatum,
  m.Nachname_Name;
