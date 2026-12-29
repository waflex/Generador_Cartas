# Generador de Cartas

Aplicacion de escritorio para generar cartas de presentacion de practicas
clinicas, preparar la planilla de correos y crear borradores en Outlook.

La interfaz permite seleccionar el listado de alumnos, la planilla de
rotaciones, el catalogo de tutores y las plantillas Word. Tambien permite
revisar los grupos antes de generar, editar el diccionario de campos clinicos
y ajustar la configuracion sin modificar el codigo.

## Requisitos

- Windows 10 u 11.
- Python 3.11 o superior. El proyecto fue probado con Python 3.15.
- Tkinter incluido con Python en Windows.
- Microsoft Word instalado para convertir cartas a PDF.
- Microsoft Outlook instalado para crear los borradores.

## Instalacion

```bat
python -m venv .venv
.venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
```

Para desarrollo o empaquetado:

```bat
pip install -r requirements-dev.txt
```

## Ejecucion

Interfaz grafica:

```bat
Iniciar_interfaz.bat
```

o directamente:

```bat
python interfaz_cartas.py
```

Flujo recomendado en la interfaz:

1. Seleccionar el listado de alumnos.
2. Seleccionar la planilla de rotaciones.
3. Seleccionar el catalogo de tutores.
4. Elegir la plantilla de carta y las plantillas de correo.
5. Marcar las rotaciones y usar `Revisar grupos y tutores`.
6. Generar las cartas.
7. Generar la planilla de correos.
8. Crear los borradores de Outlook.

Los borradores se guardan en Outlook; la aplicacion no envia correos
automaticamente.

## Archivos de entrada

- Listado de alumnos: Excel con RUT, nombre y correo institucional.
- Planilla de rotaciones: Excel con columnas `R1`, `R2`, etc., campos
  clinicos y alumnos asignados.
- Catalogo de tutores: Excel con columnas como `Campo Clinico`, `Direccion`,
  `Contacto` y `Tutor(a)`.
- `Correo_Tutor` es opcional. Si no existe o esta vacia, el correo se busca
  primero dentro de `Tutor(a)`; solo si no hay un correo valido se busca en `Contacto`. No se combinan automaticamente los destinatarios.
- Plantillas Word: carta de presentacion, correo de presentacion y correo de
  recordatorio.

Los archivos `.xlsx` de entrada no se versionan porque son datos locales. Las
plantillas Word necesarias para ejecutar y empaquetar si se versionan.

## Salidas

- Cartas en `cartas_output/<rotacion>_<fecha>/`.
- Planilla Excel de correspondencia.
- Borradores de Outlook por grupo o por alumno, segun la configuracion.

## Configuracion

La configuracion se guarda en `config.json`:

- `campos_clinicos`: nombres completos y abreviaturas de campos clinicos.
- `alias_campos`: equivalencias entre nombres de campos.
- `outlook`: modo de borradores, uso de CCO y copia al tutor.
- `recordatorio`: plantilla y hora de ingreso.

El diccionario de campos clinicos tambien se puede editar desde el boton
`Diccionario` de la interfaz.

## Uso por linea de comandos

Generar todas las rotaciones:

```bat
python generar_cartas.py --all --lista ruta\lista.xlsx --grilla ruta\rotaciones.xlsx --template carta_template.docx
```

Generar rotaciones especificas y la planilla de correos:

```bat
python generar_cartas.py --rotacion R1 R2 --lista ruta\lista.xlsx --grilla ruta\rotaciones.xlsx --planilla
```

Opciones utiles:

- `--solo-docx`: genera Word sin convertir a PDF.
- `--hoja-lista` y `--hoja-grilla`: seleccionan una hoja del Excel.
- `--planilla-salida`: cambia la ruta del Excel de salida.
- `--adjuntos-comunes`: agrega archivos comunes a los correos.

## Empaquetado

```bat
pip install -r requirements-dev.txt
pyinstaller GeneradorCartas.spec
```

El ejecutable queda en `dist/GeneradorCartas/`. Las carpetas `build/`,
`dist/`, `cartas_output/` y `__pycache__/` son generadas y no se versionan.

## Estructura del proyecto

- `interfaz_cartas.py`: interfaz grafica Tkinter.
- `generar_cartas.py`: lectura de Excel, generacion de cartas y conversion.
- `planilla_correos.py`: planilla Excel y borradores de Outlook.
- `catalogo_tutores.py`: lectura y busqueda de tutores.
- `config.py`: carga y guardado de `config.json`.
- `GeneradorCartas.spec`: configuracion de PyInstaller.
- `requirements.txt`: dependencias de ejecucion.
- `requirements-dev.txt`: dependencias de desarrollo y empaquetado.

## Problemas comunes

- Si no se genera el PDF, verificar que Microsoft Word este instalado y que
  `docx2pdf` este disponible.
- Si no se crean los borradores, verificar que Outlook este instalado y que
  `pywin32` este correctamente instalado.
- Si un tutor aparece como `Sin coincidencia`, revisar que el campo clinico o
  el nombre del tutor coincidan con el catalogo.
- Si no aparece ningun correo de tutor, confirmar que el catalogo tenga las
  columnas `Tutor(a)` y `Contacto`, o agregar la columna opcional
  `Correo_Tutor`.

## Demostración sin datos reales

```bat
python interfaz_cartas.py --demo
```

Crea tres Excel y plantillas Word ficticias en una carpeta temporal independiente.
Permite revisar seis grupos de tres rotaciones, generar cartas y la planilla de
correspondencia. El modo demo no abre Outlook, no envía correo y comienza con
la conversión a PDF desactivada; todos los correos usan `example.invalid`.
Los Excel reales, cartas generadas y datos personales nunca deben subirse al repositorio.

## Revisión antes de crear borradores

- Primero se utiliza el correo explícito del alumno. Si falta, el correo calculado se
  muestra como sugerencia y requiere confirmar/corregir el listado.
- El correo del tutor se elige por prioridad: columna explícita, texto del tutor,
  y en último lugar contacto del campo. Se marca una coincidencia ambigua o débil.
- Los grupos con alumnos sin coincidencia no generan cartas incompletas.
  Los borradores de presentación requieren su carta del campo y fecha correctos.
- Si un grupo necesita revisión de alumnos o de su destinatario en CC, el borrador
  no se crea hasta corregir los Excel (o desactivar CC deliberadamente).
- Confirma los documentos y destinatarios en Outlook antes de enviar.

Pruebas automatizadas (Outlook simulado; no necesitan Word ni Windows):

```bat
python -m unittest discover -s tests -v
```

## Espacio de trabajo SQLite (recomendado)

1. Pulsa **Importar Excel** y selecciona el listado maestro, las rotaciones y,
   si existe, el catálogo de tutores. Elige las hojas correctas.
2. Pulsa **Crear espacio de trabajo** y guarda un archivo `.sqlite3` nuevo.
   Los archivos Excel originales solo se leen.
3. **Calendario y registros** permite recorrer meses, modificar las fechas
   de cada rotación, agregar/quitar asignaciones, corregir correo/área/tipo de
   práctica de los alumnos (por ejemplo, preclínica o internado) y actualizar
   los tutores. Las fechas anómalas importadas se advierten sin corregirlas
   automáticamente.
4. Genera cartas y correspondencia desde el espacio activo. La aplicación
   recuerda el último espacio y sus preferencias; se puede abrir otro para
   otra carrera o periodo. Las modificaciones crean una revisión de salida
   independiente para no adjuntar por error cartas antiguas.

La base SQLite contiene datos personales. Se guarda localmente, está excluida
de Git y debe respaldarse y protegerse como los archivos originales. No es
una base de datos multiusuario ni cifra los datos por sí misma.
