# Checklist de Cierre Mensual (Plantilla para MiPyMEs)

Esta guía resume los controles recomendados al cierre de cada período contable (`AAAA-MM`) en un sistema basado en **Google Sheets + Apps Script + AppSheet** con partida doble y causación.

> **Nota importante:** Este checklist y cualquier apoyo de revisión asistida por IA son herramientas de control interno y organización. No sustituyen la revisión, criterio ni firma de un contador público titulado ni el cumplimiento de la normativa fiscal o contable local.

---

## 1. Preparación del período y respaldos
- [ ] Confirmar el período a cerrar (`AAAA-MM`) y verificar que las zonas horarias y formatos de fecha sean consistentes en las hojas operativa y contable.
- [ ] Generar o verificar el respaldo de seguridad de las hojas de cálculo y revisar el registro de ejecuciones / logs de Apps Script por si hubo errores o bloqueos de concurrencia.
- [ ] Revisar que los archivos de comprobantes o documentos generados en Drive estén organizados en su carpeta correspondiente por año y mes.

## 2. Consistencia operativa y facturación / cobros
- [ ] Verificar que los registros ingresados desde las vistas o apps móviles (pagos, gastos, movimientos o liquidaciones) estén sincronizados y no presenten campos obligatorios vacíos.
- [ ] Cruzar los comprobantes emitidos y los cobros/pagos registrados contra el estado de cuentas por cobrar (cartera) y cuentas por pagar / liquidaciones pendientes.
- [ ] Confirmar que no queden borradores o movimientos sin clasificar en las hojas operativas.

## 3. Partida doble, causación y reversiones
- [ ] Verificar que el `Libro_Diario` esté cuadrado (`Total Débitos = Total Créditos`) dentro de la tolerancia definida para el período.
- [ ] Revisar los asientos de causación y liquidación (por ejemplo, ingresos/cartera y costos/cuentas por pagar o proveedores) para asegurar que correspondan al período correcto.
- [ ] Auditar los comprobantes con marcas de reversión (`-REV`) y nuevas versiones (`-V2`) para comprobar que las anulaciones o correcciones se hicieron de forma trazable y sin duplicar saldos en reportes o dashboards.
- [ ] Validar que `Libro_Mayor` y los reportes/estados financieros reflejen el saldo neto esperado y no inflen ingresos o gastos por reversiones.

## 4. Cierre, reporte y revisión profesional
- [ ] Ejecutar la rutina o revisión de cierre mensual y revisar alertas o diferencias detectadas.
- [ ] Compartir el resumen del período y los soportes con el contador o responsable financiero para su validación final.
- [ ] Registrar la fecha de cierre y cualquier observación pendiente antes de iniciar las operaciones del mes siguiente.
