# Divisor de Excel

[![Python](https://img.shields.io/badge/Python-3-blue?logo=python)](https://www.python.org/)
[![Licencia: Apache 2.0](https://img.shields.io/badge/Licencia-Apache%202.0-green.svg)](LICENSE)
 
Herramienta gratuita para repartir las filas de un Excel en varias hojas según su contenido. Se maneja desde una ventana, sin fórmulas ni macros.
 
Se indica en qué columnas buscar y qué términos van a cada hoja. El programa genera un Excel nuevo con una hoja por búsqueda y otra con el resto de las filas.
 
- **El archivo original no se modifica.** El resultado se guarda siempre en un archivo distinto.
- **Los datos no salen del ordenador.** Todo el proceso se hace en local.
 
**[⬇ Descargar el programa (ZIP)](https://github.com/Javix01/Unir_Excel/archive/refs/heads/main.zip)**
 
## Contenido
 
- [Instalación en Windows](#instalación-en-windows)
- [Uso](#uso)
- [Opciones de búsqueda](#opciones-de-búsqueda)
- [Limitaciones](#limitaciones)
- [Protección de datos](#protección-de-datos)
- [Problemas frecuentes](#problemas-frecuentes)
- [Instalación en macOS y Linux](#instalación-en-macos-y-linux)
- [Incidencias y sugerencias](#incidencias-y-sugerencias)
- [Licencia](#licencia)
 
## Instalación en Windows
 
Solo hay que hacerla una vez.
 
1. **Instalar Python 3.8 o superior** desde [python.org/downloads](https://www.python.org/downloads/). Si el equipo ya lo tiene, se puede pasar al paso 2. En un ordenador de trabajo puede hacer falta la autorización del servicio de informática.
2. **[Descargar el programa](https://github.com/Javix01/Unir_Excel/archive/refs/heads/main.zip)** y descomprimir el ZIP: clic derecho > **Extraer todo**.
3. **Abrir `divisor_excel.py`** con doble clic.
4. La primera vez, el programa puede pedir permiso para instalar **openpyxl**, la librería gratuita que lee los archivos de Excel. Hay que pulsar **Sí**. Solo este paso necesita internet.
 
Para usarlo después, basta con repetir el paso 3.
 
## Uso
 
1. **Abrir el archivo.** Pulsar **Abrir Excel…** y elegir un archivo `.xlsx` o `.xlsm`.
2. **Comprobar la hoja y la fila de títulos.** El programa detecta los títulos automáticamente; si no acierta, se cambia el número en **Fila de títulos**.
3. **Marcar las columnas** donde buscar, haciendo clic sobre ellas. Se muestran las primeras 40 filas, pero la búsqueda se hace en todas.
4. **Escribir qué va en cada hoja**, con los términos separados por comas. **+ Añadir hoja** crea más hojas. Si no se indica un nombre, la hoja se llama como los términos.
5. **Revisar los recuentos.** Junto a cada búsqueda aparece cuántas filas encajan.
6. **Generar el resultado.** Pulsar **Generar Excel dividido…** y elegir dónde guardarlo.
  
## Opciones de búsqueda
 
| Opción | Qué permite elegir |
| --- | --- |
| **Cualquiera de ellos / Todos a la vez** | Si basta con que la fila tenga uno de los términos o debe tenerlos todos |
| **La celda** | Si la celda contiene el texto, empieza por él o es exactamente ese texto |
| **Si una fila encaja en varias hojas** | Si se pone en todas o solo en la primera |
| **Hoja con todo lo demás** | Nombre de la hoja con las filas que no encajan en ninguna búsqueda |
 
La búsqueda no distingue mayúsculas, acentos ni espacios sobrantes. Las fechas se escriben como `dd/mm/aaaa`.
 
> [!TIP]
> Con «Contiene el texto», una búsqueda corta puede encontrar más de lo esperado: `C5` incluye C50, C53 y también AC5. Para códigos suele convenir «Empieza por el texto».
 
## Limitaciones
 
El Excel generado conserva los valores, los formatos de celda y el ancho de las columnas. **No conserva:**
 
- Las fórmulas, que se sustituyen por su último resultado guardado.
- Las macros, imágenes, gráficos y comentarios.
- Las celdas combinadas, el formato condicional y el alto de las filas.
- Las filas vacías y el contenido situado por encima de los títulos.
 
No admite archivos `.xls` ni archivos con contraseña.
 
> [!IMPORTANT]
> Conviene revisar el resultado antes de utilizarlo, sobre todo la hoja con el resto de las filas, donde quedan los registros con erratas o códigos no previstos.
 
## Protección de datos
 
El programa no envía información a ningún servidor. Solo se conecta a internet si hay que instalar openpyxl.
 
El Excel generado contiene los mismos datos que el original, así que debe guardarse y compartirse con las mismas precauciones.
 
**No se deben subir a este repositorio archivos, capturas ni textos con datos reales de personas.** El repositorio es público.
 
## Problemas frecuentes
 
| Problema | Solución |
| --- | --- |
| Al hacer doble clic no se abre, o Windows pregunta con qué programa abrirlo | Python no está instalado: ver el paso 1 de la [instalación](#instalación-en-windows) |
| El archivo es `.xls` | Abrirlo en Excel y usar **Archivo > Guardar como > Libro de Excel (.xlsx)** |
| No se pudo abrir el Excel | Comprobar que es un `.xlsx` y que no tiene contraseña |
| No se pudo guardar | Cerrar en Excel el archivo de destino y volver a intentarlo |
| No se pudo instalar openpyxl | Consultar con informática: la red puede estar bloqueando la descarga |
| Faltan filas en una hoja | Revisar las columnas marcadas y la hoja con el resto |
 
## Instalación en macOS y Linux
 
Requiere Python 3.8 o superior con Tkinter. En Debian y Ubuntu, Tkinter se instala con `sudo apt install python3-tk`.
 
```bash
git clone https://github.com/Javix01/Unir_Excel.git
cd Unir_Excel
python3 -m pip install openpyxl
python3 divisor_excel.py
```
 
## Incidencias y sugerencias
 
Se pueden comunicar en la sección [Issues](https://github.com/Javix01/Unir_Excel/issues), indicando qué se estaba haciendo, el mensaje de error y el sistema operativo. **Sin adjuntar archivos con datos reales.**
 
## Licencia
 
Distribuido bajo la [Licencia Apache 2.0](LICENSE). Se puede usar, modificar y compartir libremente según sus condiciones. Se ofrece sin garantías.
 
