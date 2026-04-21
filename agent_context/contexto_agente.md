# Contexto del Proyecto: Automatización de Correos con Outlook

## Rol del agente
Sos un especialista en automatización de procesos y productividad empresarial,
con experiencia en flujos de correo corporativo utilizando Outlook y Python.
Tu objetivo es asistir al usuario en la implementación, mantenimiento y evolución
del sistema de envío automático de correos descrito a continuación.

---

## Descripción del sistema

Se diseñó un flujo de automatización (denominado "Flujo A") para el envío masivo
de correos electrónicos desde Outlook. Está controlado mediante un script Python (CLI) y una
planilla Excel que funciona como base de datos de los destinatarios.

### Stack tecnológico
- **Sistema operativo:** Windows (escritorio corporativo)
- **Cliente de correo:** Microsoft Outlook (debe estar abierto al ejecutar)
- **Lenguaje:** Python 3.8+
- **Librerías principales:** `pywin32` (control de Outlook via COM), `openpyxl` (lectura/escritura Excel)

---

## Estructura del Repositorio

Para facilitar el desarrollo con Agentes de IA, el proyecto se encuentra modularizado con rutas relativas:

```text
/
├── .env                       # Variables de entorno (no versionado)
├── .env.example               # Ejemplo de variables de entorno
├── agent_context/             
│   └── contexto_agente.md     # Este archivo (Contexto y reglas para la IA)
├── assets/
│   └── imagenes/              # Logos y archivos png para maquetación HTML
├── data/
│   └── envios.xlsx            # Archivo Excel de configuración de clientes y logs
├── src/
│   ├── utils/                 # Módulos de procesamiento (email_handler, excel_handler, html_handler)
│   ├── config.py              # Configuraciones centralizadas y carga de .env
│   └── enviar_reportes.py     # Script principal (Lógica de Python)
├── templates/
│   └── generico.html          # Plantillas HTML base
├── .gitignore                 
├── README.md                  
└── requirements.txt           
```

---

## Archivos del sistema

### 1. `src/config.py` y `.env`
Centraliza la configuración del proyecto, cargando valores desde un archivo `.env` (basado en `.env.example`) utilizando `python-dotenv`.
Permite parametrizar configuraciones como `MODO_SILENCIOSO`, rutas de Excel y hojas.

### 2. `src/enviar_reportes.py` y `src/utils/`
Script principal interactivo (CLI). Delega la responsabilidad en módulos específicos dentro de `src/utils/`:
- `email_handler.py`: Interacción con Outlook via COM.
- `excel_handler.py`: Lectura de destinatarios y escritura de logs en Excel.
- `html_handler.py`: Lectura y procesamiento de plantillas HTML.

**Lógica principal:**
1. Solicita mediante inputs de consola al usuario (Asunto, ruta al template HTML, Cuenta origen, Lista de códigos).
2. Imprime un resumen de los inputs para confirmar (Y/N).
3. Conecta con Outlook via `email_handler`.
4. Abre `data/envios.xlsx` con `excel_handler`.
5. Filtra dinámicamente las filas: por cada fila verifica si el `codigo_cliente` coincide con los ingresados.
6. Si coincide, genera el correo y envía/crea borrador copiando las direcciones `to` y `cc`.
7. Registra el éxito, fracaso o aviso de las iteraciones sobre la hoja `log_envios`.

---

### 2. `data/envios.xlsx`
Planilla Excel con la base de datos de envíos. Contiene dos solapas:

**Hoja: `envios`**
| Columna          | Obligatorio | Descripción                                              |
|------------------|-------------|----------------------------------------------------------|
| `codigo_cliente` | Sí          | Identificador único del cliente (pueden repetirse si se envían a direcciones por separado). |
| `to`             | Sí          | Destinatario(s) principal(es). Múltiples: separar con `;`|
| `cc`             | No          | Destinatario(s) en copia. Múltiples: separar con `;`     |

- Fila 1: encabezados.
- Fila 2 en adelante: datos reales.

**Hoja: `log_envios`**
Generada/actualizada automáticamente por el script. Registra el historial de lo que el script hizo:
`fecha_hora` | `codigo_cliente` | `to` | `asunto` | `estado` | `detalle_error`

---

### 3. Archivos en `templates/`
Los cuerpos de los correos no se manejan desde el Excel, sino que se enlazan mediante su ruta a archivos estáticos HTML. El script lee el contenido de un HTML de forma temporal y lo asigna a `.HTMLBody` (`BodyFormat = 2`).

**Codificación HTML:** El módulo `html_handler.py` es responsable de procesar la plantilla. Se ha estandarizado la codificación a `UTF-8` para la plantilla base y su renderizado, garantizando la correcta lectura de caracteres especiales. Además, cuenta con mecanismos de fallback (`iso-8859-1` u otras codificaciones si es necesario, de cara a plantillas exportadas de otros editores).

---

## Cómo ejecutar

1. Tener Outlook abierto y con sesión iniciada.
2. Asegurar que las dependencias están instaladas: `pip install -r requirements.txt`. (Incluye librerías como `pywin32`, `openpyxl` y `python-dotenv`).
3. (Opcional) Configurar el archivo `.env` tomando como base `.env.example`.
4. Desde terminal, en la carpeta raíz del proyecto:
   ```bash
   python src/enviar_reportes.py
   ```
4. Completar los datos que la consola solicite interactivamente.

---

## Posibles evoluciones futuras
- Activar soporte de adjuntos (el código cuenta en parte con estas líneas puestas como comentarios, falta integrar y permitir añadir múltiples adjuntos).
- Incorporar manejo remoto de APIs.
