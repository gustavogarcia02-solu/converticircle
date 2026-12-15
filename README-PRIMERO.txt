CONVERTICIRCLE - VERSION MEJORADA
=================================

1. Descomprime la carpeta CONVERTICIRCLE.
2. Abre Visual Studio Code y selecciona la carpeta CONVERTICIRCLE/frontend.
3. Abre una terminal dentro de frontend.
4. Ejecuta:

   npm install
   npm run dev

5. Abre en Chrome la dirección local que indique Vite (normalmente http://localhost:5173).

FUNCIONES QUE YA ESTAN IMPLEMENTADAS
------------------------------------
- Interfaz adaptable a PC y celular, con tema oscuro y claro.
- Navegación por categorías y selección múltiple de archivos.
- Arrastrar y soltar archivos.
- Eliminar archivos de la lista.
- Conversión de imágenes a PNG, JPG y WEBP mediante el navegador.
- Conversión de archivos de texto/CSV/JSON entre TXT, CSV y JSON, según el formato de origen.
- Descarga de los archivos generados.
- Historial local de conversiones y opción para borrarlo.
- Mensajes de error y confirmación.
- Procesamiento local para las conversiones implementadas.

IMPORTANTE SOBRE LOS MOTORES PENDIENTES
--------------------------------------
La interfaz incluye las categorías PDF/Office, audio, vídeo, enlaces web, AutoCAD,
modelos 3D y comprimidos, pero todavía no realiza esas conversiones. Para habilitarlas
se necesita integrar motores específicos y, para varios formatos, un backend seguro.
No se simula una conversión ni se entrega un archivo que no haya sido convertido.

Para convertir DOC/DOCX, XLS/XLSX, PPT/PPTX y PDF con fidelidad se recomienda integrar
un servicio de servidor basado en LibreOffice y herramientas especializadas. Para audio
 y vídeo se requiere FFmpeg; para CAD y 3D, motores compatibles con cada formato.

NOTA
----
No copies node_modules de otro sistema operativo. Ejecuta npm install en tu PC para
instalar las dependencias correctas para Windows.
