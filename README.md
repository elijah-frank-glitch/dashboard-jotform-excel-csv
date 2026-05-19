# Dashboard Jotform Excel/CSV

Dashboard local para importar respuestas de Jotform en Excel o CSV, editar datos, visualizar métricas por BOX y exportar el resultado actualizado.

## Funcionalidades

- Importa archivos `.xlsx`, `.xls` y `.csv`.
- Edita todos los campos desde la tabla.
- Actualiza métricas y barras por BOX en tiempo real.
- Calcula `Terms and Conditions` automáticamente:
  - `Aceptado` si el BOX no es `0` y el código IA tiene valor.
  - `No Aceptado` si el BOX es `0`, el código IA es `0`, está vacío o solo tiene espacios.
- Actualiza registros por `Número de Cédula` cuando importas un archivo nuevo.
- Permite eliminar datos cargados antes de importar otro archivo.
- Exporta a CSV o Excel.
- Guarda cambios localmente en el navegador.

## Uso Local

### Opción Recomendada

Requiere Node.js LTS instalado.

```bash
npm start
```

Luego abre:

```text
http://127.0.0.1:5173
```

En Windows también puedes hacer doble clic en:

```text
abrir-dashboard.bat
```

### Opción Sin Node.js

Abre `index.html` directamente en el navegador y usa el botón **Importar Excel/CSV**.

En este modo el archivo base puede no cargarse automáticamente por restricciones del navegador, pero la importación manual sí funciona.

## Compartir Datos

Los datos se guardan localmente en el navegador de cada usuario. No se sincronizan entre computadoras.

Para compartir una versión actualizada:

1. Exporta a Excel o CSV.
2. Envía ese archivo.
3. La otra persona puede importarlo en su dashboard.

## Publicación En GitHub Pages

Este proyecto puede alojarse como sitio estático en GitHub Pages. Para un demo público, evita subir archivos reales con cédulas, nombres o datos privados. Usa un archivo de ejemplo anonimizado.

## Archivos Principales

- `index.html`: estructura de la app.
- `styles.css`: diseño visual.
- `app.js`: lógica de importación, edición, reglas y exportación.
- `server.mjs`: servidor local mínimo.
- `abrir-dashboard.bat`: lanzador para Windows.
- `vendor/xlsx.full.min.js`: lector/exportador Excel local.
- `sample-data.csv`: datos de ejemplo anónimos.

## Licencia

MIT
