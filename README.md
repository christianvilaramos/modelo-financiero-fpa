# Modelo financiero: grupo chocolatero en Perú, Chile y Panamá

Modelo de FP&A en Excel para una empresa ficticia que produce en Perú y vende en tres países. Va desde el
presupuesto y los reales mensuales en moneda local hasta los estados financieros proyectados a 2031 y un DCF.
Los datos son simulados y los supuestos (WACC, primas, tasas) son ilustrativos, no de mercado.

El archivo principal es [`excel/modelo_financiero_fpa.xlsx`](excel/modelo_financiero_fpa.xlsx). El escenario y el mes
de cierre se cambian en la hoja `Supuestos`.

![Resumen](outputs/excel/01_resumen.png)

## Cierre 2026

A setiembre las ventas van 4 % sobre el presupuesto y el EBITDA 15 % por debajo.

![Puente](outputs/charts/01_puente_ebitda.png)

Casi todo viene del costo unitario (USD -440K) y del tipo de cambio (USD -152K). El costo está en soles y parte de
la venta no, así que un sol más fuerte reduce el margen. En gastos, lo que más se desvía es marketing en Chile, 15 %
sobre su presupuesto.

El forecast 9+3 cierra el año con un EBITDA de USD 2.8 millones contra 3.3 presupuestados. Proyecta los meses que
faltan con el cumplimiento acumulado de cada país y línea. Probé el método con los cierres de febrero a agosto y
siempre quedó por encima de lo real, entre 7 % y 20 %, porque promedia un costo que viene subiendo. Es probable que
el cierre real sea menor a 2.8.

## Proyección y valor

Miles de USD:

| | Base | Optimista | Adverso |
|---|---:|---:|---:|
| EBITDA 2031 | 4,966 | 6,509 | 2,575 |
| Uso máximo de la línea | 2,506 | 2,010 | 3,919 |
| EV | 20,575 | 29,180 | 7,178 |

El plan incluye USD 2.4 millones de expansión entre 2027 y 2028. En el caso base se financia con la línea y casi se
termina de pagar en 2031. En el adverso la deuda de la línea no baja en ningún año; sin la expansión, el máximo
sería 1.5 millones en vez de 3.9. Por eso condicionaría el desembolso de 2028 a que el precio haya seguido al costo
durante 2027.

![Sensibilidad](outputs/charts/04_sensibilidad.png)

## Notas del modelo

- Los intereses se calculan sobre el saldo inicial para no tener referencias circulares.
- El flujo terminal descuenta la reinversión necesaria para crecer (g/RONIC).
- No hay utilidad no realizada en inventarios intercompañía ni ajuste por conversión.
- Se usa una sola tasa de impuesto para los tres países.
- Quitar el capex de expansión no baja el volumen; hay que ajustarlo a mano.

## Archivos

`excel/` tiene el modelo. `sql/` tiene la consolidación y el puente en SQLite, y `src/` genera los datos y repite el
modelo en Python para comprobar el Excel. En `notebooks/` están el análisis del cierre y el de escenarios.

```bash
pip install -r requirements.txt
python src/run_all.py
python -m pytest
```

`run_all.py` regenera el Excel sin valores guardados: hay que abrirlo y guardarlo una vez.

Christian Vila Ramos · [LinkedIn](https://www.linkedin.com/in/christianvilaramos/)
