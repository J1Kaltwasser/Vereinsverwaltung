SELECT
  m.MitgliedID,
  m.Mitgliedsnummer,
  m.Nachname_Name,
  m.Vorname,
  a.AdressID,
  a.Adresstyp,
  a.Straße,
  a.Hausnummer,
  a.PLZ,
  a.Stadt,
  a.Bundesland,
  a.Land,
  a.GültigAb,
  a.GültigBis,
  a.Created_Date,
  a.Modified_Date
FROM
  tbl_Mitglieder AS m
  INNER JOIN tbl_Mitglied_Adressen AS a ON m.MitgliedID = a.MitgliedID
WHERE
  (
    (
      (m.IsDeleted) = False
    )
  )
ORDER BY
  m.Nachname_Name,
  a.Adresstyp,
  a.GültigAb DESC;
