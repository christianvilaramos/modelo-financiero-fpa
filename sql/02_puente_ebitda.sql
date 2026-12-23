-- Puente de EBITDA acumulado: volumen, mezcla, precio, costo unitario, gastos y tipo de cambio (USD).
WITH v AS (
    SELECT s.kg_ppto kb, s.kg_real kr, s.precio_ppto_ml pb, s.precio_real_ml pr, s.costo_ppto_pen cb, s.costo_real_pen cr,
           t.tc_ppto tb, t.tc_real tr, p.tc_ppto sb, p.tc_real sr
    FROM ventas s
    JOIN tipo_cambio t ON t.mes = s.mes AND t.pais = s.pais
    JOIN tipo_cambio p ON p.mes = s.mes AND p.pais = 'Perú'
    WHERE s.mes <= :cierre
), g AS (
    SELECT o.gasto_ppto_ml gb, o.gasto_real_ml gr, t.tc_ppto tb, t.tc_real tr
    FROM gastos o JOIN tipo_cambio t ON t.mes = o.mes AND t.pais = o.pais
    WHERE o.mes <= :cierre
), e AS (
    SELECT SUM(kb * (pb / tb - cb / sb))                                   AS margen_ppto,
           (SUM(kr) - SUM(kb)) * SUM(kb * (pb / tb - cb / sb)) / SUM(kb)   AS volumen,
           SUM((kr - kb) * (pb / tb - cb / sb))                            AS volumen_mezcla,
           SUM(kr * (pr - pb) / tb)                                        AS precio,
           -SUM(kr * (cr - cb) / sb)                                       AS costo,
           SUM(kr * pr * (1 / tr - 1 / tb) - kr * cr * (1 / sr - 1 / sb))  AS tc_margen,
           SUM(kr * pr / tr - kr * cr / sr)                                AS margen_real
    FROM v
), h AS (
    SELECT SUM(gb / tb) AS ppto, SUM(gr / tr) AS real, -SUM((gr - gb) / tb) AS gasto,
           -SUM(gr * (1 / tr - 1 / tb)) AS tc FROM g
)
SELECT 1 AS orden, 'Presupuesto' AS efecto, margen_ppto - h.ppto AS usd FROM e, h
UNION ALL SELECT 2, 'Volumen', volumen FROM e
UNION ALL SELECT 3, 'Mezcla', volumen_mezcla - volumen FROM e
UNION ALL SELECT 4, 'Precio', precio FROM e
UNION ALL SELECT 5, 'Costo unitario', costo FROM e
UNION ALL SELECT 6, 'Gastos', gasto FROM h
UNION ALL SELECT 7, 'Tipo de cambio', tc_margen + tc FROM e, h
UNION ALL SELECT 8, 'Real', margen_real - h.real FROM e, h
ORDER BY orden;
