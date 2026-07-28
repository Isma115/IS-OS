# Floating Command Palette

Aplicacion Python que escucha el teclado de forma global y muestra una ventana flotante al pulsar `Mayús derecha`.

## Instalacion

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python main.py
```

## Motor de busqueda

Los recorridos de aplicaciones y archivos dentro de rutas preferidas los realiza un worker persistente escrito en Rust. La detección de addons es una lectura local y superficial para que el arranque no compile ni lance el worker antes de necesitar una búsqueda de archivos o aplicaciones. La app intenta compilarlo automaticamente con `cargo` la primera vez que lo necesita:

```bash
cargo build --manifest-path search_worker/Cargo.toml --release
```

Si quieres usar un binario concreto, define `IS_OS_SEARCH_WORKER=/ruta/al/binario`. Si Rust no esta disponible, la app mantiene un fallback Python para no bloquear el arranque.

En macOS la aplicacion solicita automaticamente el permiso de accesibilidad al arrancar el listener global. Si el sistema lo pide, aceptalo en `Ajustes del Sistema > Privacidad y seguridad > Accesibilidad` y reinicia la aplicacion si el atajo global aun no responde.

En macOS el atajo global usa Quartz y solo escucha cambios de teclas modificadoras, para evitar fallos nativos al pulsar teclas especiales. En otros sistemas se usa `pynput`.

El comando `Abrir aplicacion [aplicacion]` consulta las aplicaciones instaladas en macOS y muestra sugerencias mientras escribes. Al seleccionar una sugerencia se inserta la ruta exacta de la `.app`, por lo que tambien funciona con nombres incompletos como `saf` o `visual studio`. No abre directorios ni ficheros generales; los scripts `.py` son la excepción y se ejecutan con el intérprete actual.

El comando `Cerrar aplicacion [aplicacion]` hace lo contrario, pero solo sugiere aplicaciones que se estan ejecutando en ese momento.

## Uso

Pulsa `Mayús derecha` una vez para mostrar IS-OS si está oculta u ocultarla si ya está visible. Escribe un comando y espera medio segundo: apareceran sugerencias basadas en el dataset de ejemplos de cada addon.

Comandos iniciales:

- `Leer archivo [archivo]`
- `Buscar archivo [archivo]`
- `Abrir aplicacion [aplicacion]`
- `Cerrar aplicacion [aplicacion]`
- `Abrir directorio [directorio]`
- `Ver tamaños [directorio]`
- `Convertir [archivo] de [formato_origen] a [formato_destino]`
- `Comprimir [formato] [archivo]`
- `Descomprimir archivo [archivo]`
- `Abrir archivo [archivo]`
- `Bloquear pantalla`
- `Vaciar papelera`
- `Buscar Google [busqueda]`
- `Buscar YouTube [busqueda]`
- `Buscar GitHub [busqueda]`
- `Buscar StackOverflow [busqueda]`
- `Abrir URL [url]`
- `Traducir [texto]`
- `Copiar ruta [ruta]`
- `Leer portapapeles`
- `Abrir URL del portapapeles`
- `Limpiar portapapeles`
- `Convertir texto a mayusculas [texto]`
- `Añadir ruta preferida [ruta] como [alias]`
- `Eliminar ruta preferida [alias]`
- `Listar rutas preferidas`
- `Scripts disponibles` (abre el gestor de configuraciones de scripts Python)
- `venauto` (abre el editor de automatismos)
- `auto [automatismo]` (ejecuta un automatismo guardado)
- `Capturar imagen` (selecciona una zona de pantalla y la añade a la base de conocimiento)
- `Diagnostico ejecucion` (abre un monitor simplificado de CPU, RAM, GPU y procesos)
- `Python importar declaraciones` (abre el script integrado en IS-OS)
- `Python muestra bbdd ia` (exporta estructura y muestras MySQL para analizarlas con una IA)
- `Python capturar pantalla` (captura un área de pantalla y la guarda como PNG en una carpeta normal)
- `Python generar contraseñas seguras` (crea contraseñas locales configurables con aleatoriedad criptográfica)
- `Python limpiar temporales` (muestra cachés, temporales y archivos antiguos antes de eliminarlos)
- `Python visor de archivos` (explora carpetas y busca archivos por nombre de forma simplificada)

Pulsa `Enter` para ejecutar la mejor sugerencia. Las sugerencias de archivos y aplicaciones se calculan en segundo plano para que la escritura no se bloquee; si sigues escribiendo, se descartan los resultados anteriores. Las flechas `↑` y `↓` ocultan la barra de sugerencias y recorren los comandos ejecutados anteriormente; `↓` vuelve a restaurar el texto pendiente. El boton `-` minimiza la ventana flotante.

`Ver tamaños [directorio]` abre una ventana con un árbol expandido de todos los ficheros y carpetas, su tamaño legible, bytes exactos, total del directorio y avisos de lectura. El recuento se ejecuta en segundo plano; desde la ventana puedes actualizarlo, copiar el informe o abrir el directorio.

`Descomprimir archivo [archivo]` admite ZIP, TAR, GZ, BZ2, XZ y RAR. Los contenedores se extraen en una carpeta nueva junto al archivo original; los formatos de flujo (`.gz`, `.bz2`, `.xz`) generan el fichero descomprimido junto al original. RAR requiere la dependencia `rarfile` y un motor compatible (`bsdtar`, `unar`, `unrar` o 7-Zip).

`Comprimir [formato] [archivo]` crea un ZIP o RAR junto al origen. También puedes escribir solo `comprimir zip` o `comprimir rar` para seleccionar el archivo desde un diálogo. ZIP usa la librería estándar; para crear RAR necesitas tener instalado `rar` o WinRAR.

`Convertir [archivo] de [formato_origen] a [formato_destino]` crea una copia con el sufijo `_convertido` junto al original, sin sobrescribirlo. Por ejemplo: `convertir foto.png de png a webp`. Admite conversiones de imágenes (`PNG`, `JPG`, `WEBP`, `BMP`, `GIF`, `TIFF`, `ICO` y PDF desde imagen), texto y tablas (`TXT`, `MD`, `HTML`, `CSV`, `TSV`, `JSON`, `XLSX`). Si están instalados, usa LibreOffice para documentos y FFmpeg para audio/vídeo. El formato de origen debe coincidir con la extensión o puede indicarse como `auto`.

`Python limpiar temporales` analiza cachés de usuario, el directorio temporal actual y los archivos antiguos de una carpeta que elijas (por defecto, Descargas si existe). La herramienta solo muestra una vista previa durante el análisis. Para borrar algo debes seleccionarlo y confirmar la eliminación; no sigue enlaces simbólicos ni permite eliminar fuera de las ubicaciones analizadas.

`Python generar contraseñas seguras` permite elegir longitud, cantidad y tipos de caracteres. Usa el módulo criptográfico `secrets`, puede evitar caracteres ambiguos y permite copiar una o todas las contraseñas al portapapeles. Las contraseñas no se guardan ni se envían.

`Python capturar pantalla` permite elegir una carpeta y un nombre, ocultar la herramienta, arrastrar el área que quieres guardar y crear un PNG normal. No añade la imagen a la base de conocimiento; pulsa `Esc` durante la selección para cancelar.

`Python visor de archivos` abre un explorador sencillo en tu carpeta de usuario. Puedes elegir otra ubicación, entrar en carpetas con doble clic, abrir archivos con la aplicación predeterminada, copiar rutas y buscar por nombre. La búsqueda en subcarpetas es opcional, no sigue enlaces simbólicos y muestra los resultados progresivamente.

## Automatismos

Escribe `venauto` y pulsa `Enter` para abrir el editor modal. Un automatismo tiene nombre, descripción, una pausa inicial de seguridad y una lista ordenada de acciones. El editor permite añadir, editar, duplicar, reordenar y eliminar acciones de:

- espera;
- movimiento, clic y rueda de ratón;
- teclas o atajos (`cmd,space`, `ctrl,c`, `enter`...);
- escritura de texto;
- click sobre una imagen registrada en la base de conocimiento;
- cualquier comando ya registrado en IS-OS, con sus propios parámetros.

Los automatismos se guardan en `data/automations.json`. Hay un ejemplo real llamado `ejemplo_busqueda_is_os`, ejecutable con:

```text
auto ejemplo_busqueda_is_os
```

El ejemplo espera dos segundos y lanza el comando interno `Buscar Google` con la consulta `IS-OS automatismos`. Para automatismos de teclado o ratón, usa la pausa inicial para dejar enfocada la aplicación destino. Mientras se ejecuta, el botón `Cancelar ejecución` del editor o el comando `cancelar auto` lo detiene entre acciones. En macOS, las acciones de ratón y teclado requieren conceder permiso de Accesibilidad a la aplicación/terminal que ejecuta IS-OS.

## Capturas para la base de conocimiento

Ejecuta `capturar imagen`. IS-OS se oculta y aparece una capa translúcida: arrastra con el ratón sobre el área que quieras guardar; `Esc` cancela. Después indica un nombre para la imagen. El PNG queda en `data/knowledge_base/images/` y su nombre, archivo, fecha y región se registran en `data/knowledge_base/images.json`.

En macOS, concede permiso de **Grabación de pantalla** a la aplicación que inicia IS-OS (normalmente Terminal) en Ajustes del Sistema > Privacidad y seguridad si el sistema lo solicita. Este permiso también es necesario para `Python capturar pantalla`.

## Click en imagen dentro de automatismos

Tras crear una imagen con `capturar imagen`, abre `venauto`, añade la acción **Click en imagen** y selecciónala en la lista. Durante la ejecución, IS-OS oculta la paleta, captura la pantalla, busca visualmente la imagen (incluye pequeñas variaciones de escala), verifica la confianza indicada y hace clic en el centro de la coincidencia. Si no alcanza el umbral, el automatismo se detiene sin hacer clic.

### Automatismo de acceso a Gestor de Equipos

El automatismo `abrir_gestor_equipos` ya está preparado. Ejecuta:

```text
auto abrir_gestor_equipos
```

Antes de ejecutarlo, captura y registra estas cuatro imágenes con `capturar imagen`. El nombre mostrado debe ser exactamente el indicado para que el identificador generado coincida:

| Nombre de la captura | Identificador usado |
|---|---|
| `Campo usuario` | `campo-usuario` |
| `Campo contraseña` | `campo-contrasena` |
| `Botón iniciar sesión` | `boton-iniciar-sesion` |
| `Gestor de Equipos` | `gestor-de-equipos` |

Captura solo el control visual (campo, botón o acceso), evitando incluir elementos que cambien como el texto escrito. El automatismo abre `http://localhost:5400`, escribe el usuario `Ismael Moraleda`, escribe la contraseña configurada y pulsa `Gestor de Equipos` después de iniciar sesión.

## Rutas preferidas

El boton `Rutas` abre un gestor para añadir rutas, archivos o directorios con uno o varios alias separados por coma o punto y coma. Esas rutas se guardan en `data/favorite_paths.json`.

Cuando el comando actual espera un archivo, directorio o ruta, aparece un boton `Ruta...` al lado del campo de texto para escoger la ruta con selector. Si escribes parte de un alias, por ejemplo `abrir archivo repo`, las rutas preferidas compatibles aparecen como sugerencias y tambien se resuelven automaticamente al ejecutar.

Tambien puedes ejecutar `Añadir ruta` sin parametros. Al pulsar `Enter`, en macOS se abre un selector que permite escoger archivo o directorio en el mismo panel y despues pide los alias. Si escribes `Añadir archivo preferido` o `Añadir directorio preferido`, abre directamente el selector adecuado.

El comando `Buscar archivo [archivo]` busca dentro de las rutas preferidas y sugiere archivos encontrados por nombre o ruta relativa. Al aceptar una sugerencia, abre el archivo directamente.

## Historial

La aplicacion guarda el uso de comandos en `data/history.json`. Las sugerencias recientes o usadas con frecuencia reciben una pequeña mejora de ranking, sin ocultar coincidencias textuales mejores.

## Addons

Cada addon se instala dejando una carpeta dentro de `addons/`:

```text
addons/
  mi_addon/
    manifest.json
    commands.json
    handler.py
```

`manifest.json`:

```json
{
  "id": "mi_addon",
  "name": "Mi addon",
  "version": "1.0.0",
  "handler": "handler.py"
}
```

`commands.json`:

```json
{
  "commands": [
    {
      "id": "mi_comando",
      "title": "Mi comando",
      "description": "Descripcion visible en sugerencias",
      "parameters": [
        {"name": "valor", "label": "valor", "required": true, "type": "text"}
      ],
      "examples": [
        "mi comando [valor]",
        "ejecuta mi comando [valor]"
      ]
    }
  ]
}
```

Los tipos de parametro soportados son `text`, `path`, `file` y `directory`. Los tipos de ruta activan el boton `Ruta...` y la coincidencia contra rutas preferidas.

`handler.py` debe exponer:

```python
def execute(command_id, parameters, raw_text, context):
    return "Resultado"
```

Opcionalmente puede exponer sugerencias propias para un comando:

```python
def suggest(command_id, parameters, raw_text, context):
    return [
        {
            "parameter": "valor",
            "value": "valor a insertar",
            "label": "Texto visible",
            "description": "Detalle visible",
            "score": 0.95
        }
    ]
```

La app principal pasa servicios compartidos en `context`, como `favorite_paths`, `application_index` y `running_application_index`. El addon de aplicaciones usa `context.application_index` para sugerir y resolver aplicaciones instaladas, y `context.running_application_index` para cerrar solo aplicaciones en ejecucion, sin acoplar el escaneo al nucleo de comandos.

El nucleo detecta automaticamente los addons al arrancar.

## Scripts Python integrados

Los scripts forman parte del propio proyecto y estan guardados en `addons/global_python_scripts/`, organizados por categoria. IS-OS descubre automaticamente las herramientas `.py` de esas subcarpetas y crea un comando global para cada una. El nombre se obtiene del fichero, sustituyendo guiones y guiones bajos por espacios. Por ejemplo:

```text
importar_declaraciones.py -> Python importar declaraciones
visor_poligonos_catastro.py -> Python visor poligonos catastro
```

Al ejecutar el comando, los scripts que ya incluyen interfaz grafica abren directamente su propia ventana. Para los scripts de consola, IS-OS crea una ventana con los parametros `argparse`, selector de archivos, argumentos extra, salida en tiempo real y boton para detener el proceso.

La ejecucion ya no lee scripts ni importa el shell desde `Documentos`: la fuente es exclusivamente el addon incluido en IS-OS. Los nuevos `.py` añadidos dentro de una subcarpeta de `addons/global_python_scripts/` quedan disponibles al reiniciar la aplicacion.

Los scripts usan el mismo entorno virtual que IS-OS. Si existe un `.env` en la raiz del proyecto, se publica automaticamente como `HIDRASMART_ENV_PATH`. Para forzar un interprete concreto:

```text
IS_OS_PYTHON_SCRIPTS_EXECUTABLE=/ruta/al/python
```

La herramienta `Python muestra bbdd ia` separa la ventana en dos vistas: una para introducir host, puerto, usuario, contraseña y certificado CA/PEM opcional, y otra para seleccionar bases/tablas y generar la muestra. Al conectar muestra todas las bases, tablas y vistas visibles en un árbol de casillas, seleccionadas inicialmente. `Imprimir Muestra` crea `muestras_bbdd.txt` en `~/Documents` o en la carpeta elegida, con `SHOW CREATE`, columnas, claves, foreign keys, triggers, procedimientos/funciones y hasta 20 filas variadas por tabla; también copia al portapapeles el mensaje escrito para la IA. Sus ajustes locales se guardan en `data/python_scripts.json`, excluido de Git y con permisos restringidos al usuario.

### Configuraciones de scripts disponibles

`Scripts disponibles` (también accesible desde el botón `Scripts` de la paleta) abre una ventana donde puedes crear, cargar, editar, guardar, eliminar y activar configuraciones. Cada configuración contiene un checkbox por script y permite filtrar por categoría o nombre.

La configuración activa se guarda en `data/script_availability.json`. Durante el arranque IS-OS lee únicamente las rutas marcadas como activas; no hace un recorrido recursivo de todos los `.py`. Los scripts nuevos aparecen en la ventana de configuración desactivados hasta que los habilites. Los cambios de la configuración activa se aplican en la paleta inmediatamente después de guardar o activar.
# IS-OS
# IS-OS
