SELECT
  m.Mitgliedstyp,
  Count(m.MitgliedID) AS Anzahl,
  Sum(
    IIf(m.Status = 'Aktiv', 1, 0)
  ) AS Aktiv,
  Sum(
    IIf(
      m.Email Is Not Null
      And m.Email <> '',
      1, 0
    )
  ) AS Mit_Email,
  Sum(
    IIf(
      m.Telefon Is Not Null
      And m.Telefon <> '',
      1, 0
    )
  ) AS Mit_Telefon,
  Avg(m.Beitrag) AS Durchschnittlicher_Beitrag,
  Sum(m.Beitrag) AS Gesamtbeiträge
FROM
  tbl_Mitglieder AS m
WHERE
  (
    (
      (m.IsDeleted) = False
    )
  )
GROUP BY
  m.Mitgliedstyp
ORDER BY
  m.Mitgliedstyp;
