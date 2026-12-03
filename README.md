# Trabajo Dekra — programa completo corregido

Esta carpeta incluye el programa, la base de datos, las plantillas originales,
los formatos y las correcciones entregadas de 5G, tablas y enlaces SAR.
Conserva las correcciones de WiFi y del formato numérico de AI en 2G-3G.

## Cómo empezar en Windows

1. Extrae **todo** el ZIP en una carpeta nueva. No lo ejecutes dentro del ZIP.
2. Si ya tienes Python y las dependencias instaladas, abre
   **INICIAR_CUESTIONARIO.bat**.
3. Si falta `lxml`, ejecuta una vez **INSTALAR_DEPENDENCIAS.bat** y después
   vuelve a abrir **INICIAR_CUESTIONARIO.bat**.

Necesitas Python 3 con tkinter. Este paquete contiene el programa Python;
no incluye un intérprete Python ni es un ejecutable EXE independiente.

También puedes abrir una terminal en esta carpeta y ejecutar:

```
py -3 -m pip install -r requirements.txt
py -3 cuestionario_ensayo.py
```

## Contenido

- Archivos `.py`: programa completo y correcciones.
- `datos/`: base de datos de bandas, canales y frecuencias utilizada en las pruebas.
- `plantilla/`: plantilla base, formatos y copias originales requeridas.
- `herramientas/`: comprobación de los Excel generados.
- `CAMBIOS_Y_VALIDACION/`: explicación y verificaciones de las correcciones.

Mantén juntas estas carpetas. No necesitas copiar las de una versión anterior.
Tus Excel de proyectos anteriores no se modifican; genera uno nuevo con esta versión.

Las plantillas grandes pueden hacer que la generación tarde varios minutos.
No se ha ejecutado Microsoft Excel en Windows en las pruebas: el recálculo y
las macros deben comprobarse en tu equipo.

La corrección vigente de 5G y SAR EN se describe en CORRECCION_5G_SAR_EN.txt.
La carpeta datos/ incluye la base ampliada con Module Port y SCS.


## Customs persistentes

Consulta LEEME_CUSTOMS.txt. La base predeterminada de esta entrega es
`datos/Base_de_datos_Final_V1.xlsx`, copia exacta de la última base adjuntada.
Los customs se crean con el botón «Crear custom» y se recuerdan en
`customs_guardados.json`; su copia de base se guarda con los nombres elegidos.


## Corrección de rendimiento

Consulta `LEEME_RENDIMIENTO.txt`. Esta entrega conserva los customs y
optimiza la lectura, los índices, la memoria XML y el trabajo en carpetas
de red. La ventana muestra fases, contadores y tiempo, con registro junto
al proyecto. No se eliminan combinaciones RF para terminar antes.


El cuestionario inicia sin abrir ninguna base de datos. Cada sesión utiliza
solo el XLSX elegido por el usuario y conserva los customs guardados. Consulta `LEEME_ARRANQUE.txt`.


## Customs con varias filas

Un solo custom puede contener varias bandas, canales, frecuencias y modos.
El editor permite añadir, corregir y quitar filas, y ampliar un custom existente
sin ocupar otro CustomN. BW y modulación son opcionales. Se conservan todas
las filas para los siguientes cuestionarios. Consulta `LEEME_CUSTOMS_FILAS.txt`.


## Añadir customs sin modificar otras pestañas

Los customs se generan como pestañas independientes. Con las mismas opciones,
las hojas de las demás tecnologías y SAR mantienen su contenido y formato.
Se ha verificado la identidad de todas las hojas existentes y de los estilos.
Consulta `LEEME_SOLO_CUSTOMS.txt`.
