# Trabajo Dekra: formato 5G, columnas, customs y SAR

Extrae el ZIP completo y ejecuta `INICIAR_CUESTIONARIO.bat`. Elige tu base
de datos actual. Si hace falta instalar dependencias, ejecuta
`INSTALAR_DEPENDENCIAS.bat`.

Para conservar tus customs, copia `customs_guardados.json` de la carpeta
anterior. Puedes añadir y editar varias filas dentro del mismo custom.
Su hoja usa el formato original de Libro2 y su nombre elegido; los customs
seleccionados también se incluyen en SAR EN y SAR FCC-ISED, con las
fórmulas originales adaptadas al proyecto.

Las tecnologías muestran únicamente las columnas solicitadas; las demás
siguen presentes, ocultas. Se corrigen la transferencia del ancho de banda
y la conservación de campos maestros de 5G, además de los nombres
repetidos de hojas auxiliares.

Se mantienen el procesamiento temporal local, los índices, el indicador de
fase y tiempo y el registro `.generacion.log` de la entrega anterior.

Consulta **LEEME_ACTUALIZACION.txt** para actualizar una instalación,
ver las comprobaciones y la limitación del adjunto Libro3. El ZIP de
actualización incluido sirve sobre `rendimiento-customs-integrados-20261203`.

## Corrección de formato 5G de la captura

Los rótulos de banda, módulo, SCS, BW, canal y frecuencia se centran en
los grupos realmente seleccionados, con un grupo por modulación.
Se conservan los valores y las fórmulas en todas las filas; las selecciones
pequeñas ya no pierden la única etiqueta visible del original.
`Actualizacion_Formato_5G.zip` contiene los dos archivos necesarios sobre
la última versión del 04/12/2026. Consulta `LEEME_5G_CAPTURA.txt`.
