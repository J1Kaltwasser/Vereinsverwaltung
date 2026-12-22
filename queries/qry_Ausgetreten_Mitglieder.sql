SELECT
  m.MitgliedID,
  m.Mitgliedsnummer,
  m.Nachname_Name,
  m.Vorname,
  m.Mitgliedsgruppe,
  m.Eintrittsdatum,
  m.Kündigungsdatum,
  m.Austrittsdatum,
  m.Ausscheidungsgrund,
  m.Status,
  a.Straße,
  a.Hausnummer,
  a.PLZ,
  a.Stadt,
  a.Land
FROM
  tbl_Mitglieder AS m
  LEFT JOIN tbl_Mitglied_Adressen AS a ON m.MitgliedID = a.MitgliedID
WHERE
  (
    (
      (m.Status) In ('Ausgetreten', 'Gekündigt')
    )
    AND (
      (a.Adresstyp) = 'Normal'
    )
    AND (
      (m.IsDeleted) = False
    )
    AND (
      (a.GültigBis) Is Null
    )
  )
  OR (
    (
      (m.Status) In ('Ausgetreten', 'Gekündigt')
    )
    AND (
      (m.IsDeleted) = False
    )
    AND (
      (a.GültigBis) Is Null
    )
    AND (
      (a.AdressID) Is Null
    )
  )
  OR (
    (
      (m.Status) In ('Ausgetreten', 'Gekündigt')
    )
    AND (
      (a.Adresstyp) = 'Normal'
    )
    AND (
      (m.IsDeleted) = False
    )
    AND (
      (a.AdressID) Is Null
    )
  )
  OR (
    (
      (m.Status) In ('Ausgetreten', 'Gekündigt')
    )
    AND (
      (m.IsDeleted) = False
    )
    AND (
      (a.AdressID) Is Null
      And (a.AdressID) Is Null
    )
  )
ORDER BY
  m.Austrittsdatum DESC;
