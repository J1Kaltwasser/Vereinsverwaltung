SELECT
  m.Mitgliedsgruppe,
  Count(m.MitgliedID) AS Anzahl_Mitglieder,
  Sum(
    IIf(m.Status = 'Aktiv', 1, 0)
  ) AS Aktiv,
  Sum(
    IIf(m.Status = 'Inaktiv', 1, 0)
  ) AS Inaktiv,
  Sum(
    IIf(m.Status = 'Gekündigt', 1, 0)
  ) AS Gekündigt,
  Sum(
    IIf(m.Status = 'Ausgetreten', 1, 0)
  ) AS Ausgetreten
FROM
  tbl_Mitglieder AS m
WHERE
  (
    (
      (m.IsDeleted) = False
    )
  )
GROUP BY
  m.Mitgliedsgruppe
ORDER BY
  m.Mitgliedsgruppe;
