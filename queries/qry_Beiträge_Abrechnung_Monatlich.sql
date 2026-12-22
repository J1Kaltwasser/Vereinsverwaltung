SELECT
  b.Jahr,
  Month(b.Eingangsdatum) AS Monat,
  Count(b.BeitragID) AS Anzahl_Beiträge,
  Sum(
    IIf(b.Status = 'Bezahlt', 1, 0)
  ) AS Bezahlt,
  Sum(
    IIf(b.Status = 'Erfasst', 1, 0)
  ) AS Offen,
  Sum(b.Betrag) AS Sollbetrag,
  Sum(
    IIf(
      b.Status = 'Bezahlt', b.Eingangsbetrag,
      0
    )
  ) AS Eingegangen,
  Sum(
    IIf(b.Status = 'Erfasst', b.Betrag, 0)
  ) AS Ausstehend
FROM
  tbl_Mitglied_Beiträge AS b
WHERE
  (
    (
      (b.Jahr) = Year(
        Date()
      )
    )
  )
GROUP BY
  b.Jahr,
  Month(b.Eingangsdatum)
ORDER BY
  b.Jahr,
  Month(b.Eingangsdatum);
