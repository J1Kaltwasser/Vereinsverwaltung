SELECT
  Zuwendungsart,
  COUNT(*) AS Anzahl,
  SUM(Betrag) AS Gesamtbetrag
FROM
  tbl_Zuwendungen
GROUP BY
  Zuwendungsart
ORDER BY
  Zuwendungsart;
