# Evaluaciones de desempeño en Google Sheets

Automatiza el ciclo de evaluaciones de desempeño de personal con **Google Apps Script**. Un Formulario de Google registra la evaluación y el script calcula el puntaje, asigna el criterio, genera el PDF y lo deja disponible en un panel web con filtros.

## Problema

Las evaluaciones se llenaban en un formulario, pero el puntaje, el criterio y el PDF de cada persona se armaban a mano. Los reportes por mes y por nómina se copiaban entre hojas. Esto tomaba tiempo y causaba errores, y el panel web no tenía control de acceso.

## Qué hice

- **Procesamiento automático:** al enviar el formulario, un trigger suma las competencias, asigna el criterio (Deficiente, Aceptable, Bueno o Excelente), genera el PDF desde una plantilla con `{{marcadores}}` y escribe en la fila el puntaje, el enlace y el criterio.
- **Menú en la hoja** con tres opciones:
  - reporte filtrado por año, mes, nómina y criterio;
  - PDF de la fila seleccionada;
  - regeneración masiva de PDFs.
- **Panel web** (`doGet`) con gráficas y filtros sobre la hoja consolidada.
- **Auditoría y corrección del proyecto heredado:**
  - control de acceso con lista de correos permitidos (`ALLOWED_USERS`), aplicado tanto al panel como a cada función llamada desde el navegador;
  - IDs y configuración fuera del código, en Propiedades del script;
  - las columnas de resultado se ubican por encabezado y no por posición, lo que corrigió escrituras en la columna equivocada;
  - se eliminaron código duplicado y entradas de menú rotas, se renombraron archivos engañosos, y se agregaron `.claspignore` y una prueba local con mocks de Apps Script.

## Resultado

- La evaluación queda calificada y con su PDF en segundos, sin intervención manual.
- Los reportes por periodo y nómina se generan desde el menú.
- El panel solo lo pueden abrir los correos autorizados.

## Estructura

| Archivo | Rol |
|---|---|
| `src/Código.js` | Trigger del formulario, cálculo, PDF, menú, reportes y backend del panel |
| `src/Regeneracion.js` | Regeneración masiva y PDF por fila |
| `src/Export.js` | Exportación de un rango a PDF en una carpeta configurable |
| `src/index.html` | Panel web con gráficas y filtros |
| `tests/local.test.js` | Prueba local de estructura y control de acceso |

## Configuración

1. Crea una hoja con un formulario vinculado y las hojas `CONSOLIDADO` y `REPORTE` (plantilla).
2. Sube el código con [clasp](https://github.com/google/clasp) (`clasp push`). Para eso necesitas tu propio `.clasp.json`, que no se incluye.
3. En **Propiedades del script**, define:
   - `ALLOWED_USERS`: correos separados por coma;
   - `EXPORT_FOLDER_ID`: solo si usas `Export.js`.
4. Instala el trigger `onFormSubmit` → `procesarRespuestaDeFormulario`.
5. Despliega la aplicación web con acceso restringido a tu dominio.

```bash
npm test   # node tests/local.test.js
```

El repositorio no incluye datos, formularios ni IDs reales.

## Tecnologías

Google Apps Script · Google Sheets y Forms · Drive · HTML Service · Chart.js · clasp · Node (pruebas)

Autor: [Victor Manuel Meza León](https://www.vm3z.com). Software propietario; ver [LICENSE](LICENSE).
