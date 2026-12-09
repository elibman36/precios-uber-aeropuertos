# DSA Bolivia con bloque externo integrado

Análisis de sostenibilidad de deuda (2025-2035) que integra la deuda pública del SPNF con la balanza de pagos, las reservas y un tipo de cambio endógeno.

- `DSA_Bolivia.xlsx`: el modelo con fórmulas vivas. El escenario se elige en `Portada!C6` (del 1 al 11; el 9 es la Propuesta de consolidación gradual) y los insumos están en azul en la hoja `Supuestos`.
- `modelo.py`: el motor con las mismas ecuaciones. Corre los escenarios, calibra el balance primario y el escenario "Réplica FMI", y hace el Monte Carlo (5.000 sendas).
- Hoja `Programa_vs_Propuesta`: los dos senderos fiscales con la misma macro, y la deuda de 2035 en cada escenario de tensión para ambos.
- `construir_excel.py`: regenera el Excel (`python construir_excel.py DSA_Bolivia.xlsx 1`).

Validación: para los 11 escenarios, las hojas del Excel recalculadas en LibreOffice coinciden con `modelo.py`, con diferencias máximas de alrededor de 1e-14.

La Propuesta (Producto 3, dic-2026) entra como diferencia de saldo primario contra el programa (serie `prop_pb`) más USD 1.060 M de préstamos multilaterales de proyecto en 2027-31 (`prop_disb`). Su efecto sobre importaciones usa la misma propensión que el desliz fiscal, aplicada a la variación anual de esa diferencia. Con cláusula contingente, el sendero primario vuelve al del programa desde 2028.

Fecha de los datos: 14-oct-2026. Las fuentes están en la hoja `Fuentes`. Varias cifras vienen de prensa que cita al FMI, al BCB o al INE, así que hay que verificarlas contra los documentos originales.

## Cronograma con el FMI

- `Cronograma_FMI_Bolivia.xlsx`: desembolsos, repagos y cargos del SAF 2026-2029 (DEG 1.369 mm). Tiene tramos editables en `Supuestos`, una grilla mensual de oct-2026 a dic-2039 y un resumen anual en DEG y USD. Lo genera `python cronograma_fmi.py`.
- Validación: el Excel recalculado coincide con un cálculo independiente en Python, con diferencias de alrededor de 1e-12.
