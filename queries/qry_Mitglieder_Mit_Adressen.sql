SELECT
  m.MitgliedID,
  m.Mitgliedsnummer,
  m.Vorname,
  m.Nachname_Name,
  m.Titel,
  m.Mitgliedstyp,
  m.Mitgliedsgruppe,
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
  m.Email,
  m.Telefon,
  m.Status
FROM
  tbl_Mitglieder AS m
  LEFT JOIN tbl_Mitglied_Adressen AS a ON m.MitgliedID = a.MitgliedID
WHERE
  (
    (
      (a.GültigBis) Is Null
    )
    AND (
      (m.Status) = 'Aktiv'
    )
    AND (
      (m.IsDeleted) = False
    )
  )
  OR (
    (
      (a.AdressID) Is Null
    )
    AND (
      (m.Status) = 'Aktiv'
    )
    AND (
      (m.IsDeleted) = False
    )
  )
ORDER BY
  m.Nachname_Name,
  m.Vorname,
  a.Adresstyp;
