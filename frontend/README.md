# ConvertiCircle

Herramienta web de conversión de archivos y enlaces construida con **React 19**, **Vite 8**, **TypeScript** y **Tailwind CSS v4**.

## Módulos y formatos

* **Documentos:** Conversión en navegador entre `XLSX`, `XLS`, `CSV`, `JSON`, `TXT` y `PDF` (mediante `xlsx` y `jspdf`).
* **Imágenes:** Conversión local en navegador a `PNG`, `JPG` y `WEBP` mediante `Canvas`.
* **Comprimidos:** Empaquetado de múltiples archivos en `.zip` (mediante `fflate`).
* **Enlaces web:** Generación de reporte descargable en `PDF` con enlace de origen, con soporte opcional para conectar un backend (`API_BASE`).
* **Música y Vídeos:** Preparación de archivos/enlaces con barra de progreso del `0%` al `100%` y soporte para conectar `API_BASE`.
* **AutoCAD y Modelos 3D:** Módulos reservados en preparación.

## Desarrollo local

```bash
npm install
npm run dev