# Trabajo Dekra: customs integrados y generación optimizada

Ejecuta `INICIAR_CUESTIONARIO.bat` y elige tu base de datos. Para instalar
las dependencias, utiliza `INSTALAR_DEPENDENCIAS.bat` si lo necesitas.
Conserva `customs_guardados.json` junto a los .py; si has cambiado de carpeta,
cópialo de tu instalación anterior para conservar Tetra y los demás customs.

La generación reutiliza el catálogo, indexa las búsquedas y procesa las
plantillas y los archivos temporales localmente antes de guardar el Excel
en el destino elegido. La ventana muestra la fase y el tiempo transcurrido.
Se guarda un registro `.generacion.log` junto al proyecto.

Los customs admiten varias filas y producen pestañas independientes.
Los datos, las fórmulas y los formatos se mantienen iguales a la versión
anterior. Consulta `LEEME_RENDIMIENTO.txt` y `VALIDACION_RENDIMIENTO.json`.
