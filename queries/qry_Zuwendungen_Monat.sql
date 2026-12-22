SELECT
  z.Lfd_Nr,
  z.Eingangsdatum,
  z.Betrag,
  z.Zuwendungsart,
  m.Mitgliedsnummer,
  m.Vorname,
  m.Nachname_Name,
  a.Straße,
  a.Hausnummer,
  a.PLZ,
  a.Stadt,
  a.Land
FROM
  (
    tbl_Zuwendungen AS z
    LEFT JOIN tbl_Mitglieder AS m ON z.MitgliedID = m.MitgliedID
  )
  LEFT JOIN tbl_Mitglied_Adressen AS a ON m.MitgliedID = a.MitgliedID
ORDER BY
  z.Eingangsdatum,
  z.Lfd_Nr;
