SELECT
  b.BeitragID,
  b.MitgliedID,
  m.Mitgliedsnummer,
  m.Nachname_Name,
  m.Vorname,
  m.Mitgliedsgruppe,
  b.Jahr,
  b.Betrag AS Sollbetrag,
  b.Eingangsbetrag AS Zahlbetrag,
  b.Zahlungsdatum,
  b.Status,
  m.Email
FROM
  tbl_Mitglied_Beiträge AS b
  INNER JOIN tbl_Mitglieder AS m ON b.MitgliedID = m.MitgliedID
WHERE
  (
    (
      (b.Jahr) = Year(
        Date()
      )
    )
    AND (
      (b.Status) = 'Bezahlt'
    )
    AND (
      (m.Status) = 'Aktiv'
    )
  )
ORDER BY
  b.Zahlungsdatum DESC,
  m.Nachname_Name;
