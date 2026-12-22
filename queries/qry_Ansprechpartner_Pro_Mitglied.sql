SELECT
  a.AnsprechpartnerID,
  a.MitgliedID,
  m.Mitgliedsnummer,
  m.Nachname_Name,
  m.Vorname,
  a.Anrede,
  a.Vorname AS Ansprechpartner_Vorname,
  a.Nachname,
  a.Titel,
  a.Email,
  a.Telefon,
  a.Mobil,
  a.Fax,
  a.IsPrimär,
  m.Status
FROM
  tbl_Mitglied_Ansprechpartner AS a
  INNER JOIN tbl_Mitglieder AS m ON a.MitgliedID = m.MitgliedID
WHERE
  (
    (
      (m.Status) = 'Aktiv'
    )
    AND (
      (m.IsDeleted) = False
    )
  )
ORDER BY
  m.Nachname_Name,
  a.IsPrimär DESC,
  a.Nachname;
