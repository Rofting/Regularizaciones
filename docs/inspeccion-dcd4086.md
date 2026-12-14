# Inspección del Excel histórico y del lector

Revisión de `dcd4086afad4c852e672bf68584acbc0457191b9` en `integracion/mejoras-y-correcciones`. Los ejemplos son sintéticos. Los riesgos siguientes proceden de la lectura del código. Queda pendiente reproducirlos en el portable y comprobar el impacto en el reparto final.

## 1. Una factura puede sumar en dos partidas del histórico

En `core/excel_writer.py` (700–737, 1663–1666), las cuatro sumas de mantenimiento buscan palabras en las notas de forma independiente. Con una factura de 100 € y notas «Mantenimiento caldera ACS», tanto la fila 6 como la 9 de OTROS GASTOS reciben 100 €. H27 y H26 de ANALISIS recogen los dos importes.

Prueba propuesta. Generar el histórico con esa única factura y sin otros gastos. Comprobar que solo se imputan 100 € entre ambas partidas o que se pide aclarar el concepto antes de exportar. Repetir con «lectura ACS y calefacción».

## 2. Una reparación puede entrar también como gasto íntegro

En `core/excel_writer.py` (708–720, 1574–1597, 1668–1681), la comprobación de número e importe contra gastos extra solo se aplica a las facturas sin las palabras de las cuatro partidas. Una factura R-42 de 500 € con notas «Reparación caldera» puede entrar en la fila 9 y además aportar 100 € en H30 si existe su reparación R-42 de 500 € a cinco años.

Prueba propuesta. Vincular ambos registros al mismo gasto y comprobar que el primer año solo cuenta 100 €. Como control, añadir otra factura distinta por el mismo importe y verificar que se conserva.

## 3. Los dos libros pueden imputar céntimos en años distintos

Para 0,03 € a cinco años, `core/excel_export_service.py` (909–918) distribuye los céntimos como 1, 1, 1, 0, 0. Las fórmulas de `core/excel_writer.py` (855–867) dan 1, 0, 1, 0, 1. El total coincide. Los ejercicios segundo y quinto difieren.

Prueba propuesta. Comparar las cinco cuotas de los dos libros tras recalcular, también para −0,03 €. Exigir igualdad por año y suma exacta.

## Evidencia previa de la versión inspeccionada

- [Portable en Windows](https://github.com/Rofting/Regularizaciones/actions/runs/49325104673). Dos posibles CIF de emisor, uno ya aprendido, dejaron el documento en revisión sin crear facturas. Los importes de 370,47 € y 179,94 € cuadraron a cinco años.
- [Pruebas generales](https://github.com/Rofting/Regularizaciones/actions/runs/49325104728). La prueba del histórico recalculado permite comprobar las cuotas de 0,03 €. El control de emisor personalizado exige un único candidato en `core/source_analysis.py` (496–506).
