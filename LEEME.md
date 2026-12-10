# Indicadores · Mosaico Sierras de Ambato

Formulario web para completar la planilla mensual de indicadores y **generar el
informe Word directamente en el navegador**.

## Cómo usarlo

1. Abrí esta página.
2. Cargá tu planilla `.xlsx` (arrastrándola o con el botón).
3. Completá **Estado**, **Avance %** y **Observaciones**.
4. Hacé clic en **Generar reporte Word**: el `.docx` se descarga.

La primera vez el navegador descarga el motor de Python (Pyodide, ~20 MB) y sus
librerías; después quedan en caché y funciona sin conexión.

## Privacidad

La planilla **no se sube a ningún servidor**: todo el procesamiento (Excel,
gráficos y Word) ocurre en tu navegador. El sitio es estático y no guarda datos.

## Estructura

| Archivo | Función |
|---|---|
| `index.html` | Formulario web. |
| `generar_reporte.py` | Generador del informe (se ejecuta en el navegador con Pyodide). |
| `config_reporte.json` | Umbrales, mapeo de pilares y datos institucionales. |
| `logomosaico.png` | Logo institucional. |
| `vendor/xlsx-populate.min.js` | Edición del `.xlsx` conservando el formato. |

Generado con `preparar_sitio.py` desde el proyecto local.
