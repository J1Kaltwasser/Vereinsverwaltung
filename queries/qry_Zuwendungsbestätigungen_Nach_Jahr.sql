SELECT
  z.Jahr,
  Count(z.ZuwendungsID) AS Anzahl_Quittungen,
  Count(z.MitgliedID) AS Anzahl_Mitglieder,
  Sum(z.Gesamtbetrag) AS Gesamtsumme,
  Sum(
    IIf(z.Status = 'Erstellt', 1, 0)
  ) AS Erstellt,
  Sum(
    IIf(z.Status = 'Versandt', 1, 0)
  ) AS Versandt,
  Sum(
    IIf(z.Status = 'Storniert', 1, 0)
  ) AS Storniert
FROM
  tbl_Zuwendungsbestätigungen AS z
GROUP BY
  z.Jahr
ORDER BY
  z.Jahr DESC;
