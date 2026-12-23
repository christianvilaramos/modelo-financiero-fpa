-- Resultado acumulado por entidad en USD, con ventas intercompañía y eliminaciones. :cierre = último mes real.
WITH v AS (
    SELECT s.mes, s.pais, s.kg_real * s.precio_real_ml / t.tc_real       AS venta,
           s.kg_real * s.costo_real_pen / p.tc_real                      AS costo,
           CASE WHEN s.pais <> 'Perú' THEN s.kg_real * x.precio_transferencia_usd ELSE 0 END AS interco
    FROM ventas s
    JOIN tipo_cambio t ON t.mes = s.mes AND t.pais = s.pais
    JOIN tipo_cambio p ON p.mes = s.mes AND p.pais = 'Perú'
    JOIN precio_transferencia x ON x.linea = s.linea
    WHERE s.mes <= :cierre
), g AS (
    SELECT o.pais, SUM(o.gasto_real_ml / t.tc_real) AS gastos
    FROM gastos o JOIN tipo_cambio t ON t.mes = o.mes AND t.pais = o.pais
    WHERE o.mes <= :cierre GROUP BY o.pais
), entidad AS (
    SELECT v.pais AS entidad, SUM(venta) AS ventas_terceros,
           CASE WHEN v.pais = 'Perú' THEN (SELECT SUM(interco) FROM v) ELSE 0 END AS ventas_interco,
           CASE WHEN v.pais = 'Perú' THEN -(SELECT SUM(costo) FROM v) ELSE 0 END  AS costo_produccion,
           -SUM(interco) AS compras_interco, -MAX(g.gastos) AS gastos
    FROM v JOIN g ON g.pais = v.pais GROUP BY v.pais
), todo AS (
    SELECT * FROM entidad
    UNION ALL
    SELECT 'Eliminaciones', 0, -SUM(ventas_interco), 0, -SUM(compras_interco), 0 FROM entidad
)
SELECT *, ventas_terceros + ventas_interco + costo_produccion + compras_interco + gastos AS ebitda FROM todo
UNION ALL
SELECT 'Consolidado', SUM(ventas_terceros), SUM(ventas_interco), SUM(costo_produccion), SUM(compras_interco), SUM(gastos),
       SUM(ventas_terceros + ventas_interco + costo_produccion + compras_interco + gastos) FROM todo;
