SELECT
  b.Jahr,
  Count(b.MitgliedID) AS Anzahl_Mitglieder,
  Sum(
    IIf(b.Status = 'Bezahlt', 1, 0)
  ) AS Bezahlt_Mitglieder,
  Sum(
    IIf(b.Status = 'Erfasst', 1, 0)
  ) AS Offen_Mitglieder,
  Sum(b.Betrag) AS Sollbetrag_Gesamt,
  Sum(
    IIf(
      b.Status = 'Bezahlt', b.Eingangsbetrag,
      0
    )
  ) AS Eingegangen_Gesamt,
  Sum(
    IIf(b.Status = 'Erfasst', b.Betrag, 0)
  ) AS Offen_Gesamt
FROM
  tbl_Mitglied_Beiträge AS b
WHERE
  (
    (
      (b.Jahr) >= Year(
        Date()
      ) - 3
    )
  )
GROUP BY
  b.Jahr
ORDER BY
  b.Jahr DESC;
