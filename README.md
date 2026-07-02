# Floating Command Palette

Aplicacion Python que escucha el teclado de forma global y muestra una ventana flotante al pulsar `Ctrl` dos veces seguidas.

## Instalacion

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python main.py
```

En macOS la aplicacion solicita automaticamente el permiso de accesibilidad al arrancar el listener global. Si el sistema lo pide, aceptalo en `Ajustes del Sistema > Privacidad y seguridad > Accesibilidad` y reinicia la aplicacion si el atajo global aun no responde.

En macOS el atajo global usa Quartz y solo escucha cambios de teclas modificadoras, para evitar fallos nativos al pulsar teclas especiales. En otros sistemas se usa `pynput`.

El comando `Abrir aplicacion [aplicacion]` consulta las aplicaciones instaladas en macOS y muestra sugerencias mientras escribes. Al seleccionar una sugerencia se inserta la ruta exacta de la `.app`, por lo que tambien funciona con nombres incompletos como `saf` o `visual studio`.

El comando `Cerrar aplicacion [aplicacion]` hace lo contrario, pero solo sugiere aplicaciones que se estan ejecutando en ese momento.

## Uso

Pulsa `Ctrl` dos veces seguidas para abrir la paleta. Escribe un comando y espera medio segundo: apareceran sugerencias basadas en el dataset de ejemplos de cada addon.

Comandos iniciales:

- `Leer archivo [archivo]`
- `Abrir aplicacion [aplicacion]`
- `Cerrar aplicacion [aplicacion]`
- `Abrir directorio [directorio]`
- `Abrir archivo [archivo]`
- `Añadir ruta preferida [ruta] como [alias]`
- `Eliminar ruta preferida [alias]`
- `Listar rutas preferidas`

Pulsa `Enter` para ejecutar la mejor sugerencia. El boton `-` minimiza la ventana flotante.

## Rutas preferidas

El boton `Rutas` abre un gestor para añadir rutas, archivos o directorios con uno o varios alias separados por coma o punto y coma. Esas rutas se guardan en `data/favorite_paths.json`.

Cuando el comando actual espera un archivo, directorio o ruta, aparece un boton `Ruta...` al lado del campo de texto para escoger la ruta con selector. Si escribes parte de un alias, por ejemplo `abrir archivo repo`, las rutas preferidas compatibles aparecen como sugerencias y tambien se resuelven automaticamente al ejecutar.

Tambien puedes ejecutar `Añadir ruta` sin parametros. Al pulsar `Enter`, en macOS se abre un selector que permite escoger archivo o directorio en el mismo panel y despues pide los alias. Si escribes `Añadir archivo preferido` o `Añadir directorio preferido`, abre directamente el selector adecuado.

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
# IS-OS
# IS-OS
