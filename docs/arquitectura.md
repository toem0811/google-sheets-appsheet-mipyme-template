# Arquitectura del Sistema (Plantilla para MiPyMEs)

Esta plantilla organiza la operación, facturación, captura en campo y contabilidad en una arquitectura modular basada en **Google Sheets**, **Google Apps Script** y **AppSheet**, pensada para adaptarse a distintas MiPyMEs.

## Visión general por capas

1. **Capa operativa y de facturación (Google Sheets + Apps Script)**
   - Centraliza los registros del negocio (clientes/usuarios, agenda o servicios, facturación/cobros y pagos o liquidaciones).
   - Expone menús y rutinas en Apps Script para emitir documentos (por ejemplo, facturas o comprobantes en PDF), organizar carpetas en Drive (como rutas por año y mes) y registrar ejecuciones o respaldos.
2. **Capa móvil de captura (AppSheet)**
   - Permite registrar pagos, gastos o movimientos operativos desde el teléfono, adjuntando comprobantes en Drive y navegando entre vistas o accesos rápidos (como el dashboard).
   - Separa las tablas editables de aquellas de solo lectura para proteger cálculos o controles operativos.
3. **Capa contable por partida doble (Google Sheets + Apps Script)**
   - Estructura la contabilidad con Plan de Cuentas, `Libro_Diario`, `Libro_Mayor`, estados/reportes financieros y auxiliares (cartera, bancos, cuentas por pagar/honorarios, etc.).
   - Aplica lógica de causación y liquidación con trazabilidad no destructiva mediante comprobantes de reversión, control de concurrencia (`LockService`) y alertas/respaldos.
4. **Capa de visualización y apoyo al cierre mensual**
   - Combina vistas web/dashboard (HTML/JS) para indicadores clave con una checklist de cierre mensual y apoyo asistido por IA para revisar consistencia, sin sustituir el criterio ni la firma de un contador público titulado.

## Flujo resumido de datos
1. **Registro / programación:** Se capturan servicios, facturación o movimientos en las hojas operativas o mediante las apps de AppSheet.
2. **Emisión y soporte:** Se generan comprobantes/PDFs y se almacenan en carpetas organizadas en Google Drive.
3. **Causación y liquidación:** Los eventos contables pasan al `Libro_Diario` bajo partida doble; las correcciones o anulaciones se registran con trazabilidad (`-REV` / `-V2`).
4. **Mayor, reportes y cierre:** Se consolidan saldos en `Libro_Mayor` y reportes, se revisan indicadores en el dashboard y se ejecuta el checklist de cierre mensual.
