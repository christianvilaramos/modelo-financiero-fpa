-- Variación mensual y acumulada de gastos por país, a tipo de cambio de presupuesto (USD). Positivo = gasto de más.
WITH m AS (
    SELECT o.pais, o.categoria, o.mes, SUM((o.gasto_real_ml - o.gasto_ppto_ml) / t.tc_ppto) AS exceso,
           SUM(o.gasto_ppto_ml / t.tc_ppto) AS ppto
    FROM gastos o JOIN tipo_cambio t ON t.mes = o.mes AND t.pais = o.pais
    WHERE o.mes <= :cierre GROUP BY o.pais, o.categoria, o.mes
)
SELECT pais, categoria, mes, ROUND(exceso, 0) AS exceso_usd,
       ROUND(SUM(exceso) OVER w, 0) AS exceso_acumulado_usd,
       ROUND(100.0 * SUM(exceso) OVER w / SUM(ppto) OVER w, 1) AS exceso_acumulado_pct
FROM m WINDOW w AS (PARTITION BY pais, categoria ORDER BY mes)
ORDER BY pais, categoria, mes;
