# Guía de Instalación y Adaptación para una Nueva MiPyME

## 1. Clonar o duplicar recursos en Google Workspace
1. Crea una cuenta o espacio limpio para la nueva empresa (sin datos reales de operaciones anteriores).
2. Duplica la hoja operativa/de facturación, la hoja contable y la carpeta de respaldo o documentos en Google Drive.
3. Duplica las aplicaciones de **AppSheet** y enlázalas a las hojas recién copiadas.

## 2. Configurar variables y catálogo del negocio
1. Copia `CONFIG_EJEMPLO.gs` y reemplaza los IDs de hojas, carpetas, correos y parámetros del negocio.
2. Adapta el **Plan de Cuentas**, códigos contables, categorías y reglas de causación/liquidación al giro de la MiPyME.
3. Revisa nombres de hojas, filas reservadas y activadores (*triggers*) programados en Apps Script.

## 3. Pruebas y puesta en marcha
1. Ejecuta pruebas con **datos ficticios** (altas, cobros/pagos, reversiones/versiones, generación de documentos y cierre).
2. Verifica permisos de scripts, despliegues de interfaz/dashboard y vistas en AppSheet.
3. Limpia los datos de prueba antes de abrir el entorno a operación real.
