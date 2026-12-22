SELECT
  *
FROM
  tbl_Zuwendungen
WHERE
  Zuwendungsart = 'Spende'
ORDER BY
  Eingangsdatum DESC;
