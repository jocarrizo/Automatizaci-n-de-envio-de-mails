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
├── agent_context/             
│   └── contexto_agente.md     # Este archivo (Contexto y reglas para la IA)
├── assets/
│   └── imagenes/              # Logos y archivos png para maquetación HTML
├── data/
│   └── envios.xlsx            # Archivo Excel de configuración de clientes y logs
├── src/
│   └── enviar_reportes.py     # Script principal (Lógica de Python)
├── templates/
│   └── generico.html          # Plantillas HTML base
├── .gitignore                 
├── README.md                  
└── requirements.txt           
```

---

## Archivos del sistema

### 1. `src/enviar_reportes.py`
Script principal interactivo (CLI). Lee primero una serie de configuraciones vía consola, y luego itera la planilla Excel filtrando y creando correos en Outlook.

**Configuración interna (tope del script):**
- `MODO_SILENCIOSO = False`: Abre cada correo como borrador en Outlook para revisión manual antes de enviar.
- `MODO_SILENCIOSO = True`: Envía automáticamente sin intervención del usuario.
- `FILA_DATOS = 2`: El script asume que la cabecera está en la Fila 1 del Excel, y los datos inician en la Fila 2.

**Lógica principal:**
1. Solicita mediante inputs de consola al usuario:
   - Asunto del correo.
   - Ruta relativa al template HTML.
   - Cuenta origen de Outlook.
   - Lista de "Códigos de Clientes" separados por coma, o la palabra "TODOS".
2. Imprime un resumen de los inputs para confirmar (Y/N).
3. Conecta con Outlook via `win32com`.
4. Abre `data/envios.xlsx` con openpyxl.
5. Filtra dinámicamente las filas: por cada fila verifica si el `codigo_cliente` coincide con los ingresados en el paso 1. Ignora la fila si el código no coincide.
6. Si coincide, genera el `olMailItem` y envía/crea borrador copiando las direcciones de las columnas `to` y `cc`.
7. Registra el éxito, fracaso o aviso de las iteraciones sobre la hoja `log_envios`. Si un código escrito en consola no se encontró en la hoja, se registra como "NO ENCONTRADO".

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

---

## Cómo ejecutar

1. Tener Outlook abierto y con sesión iniciada.
2. Asegurar que las dependencias están instaladas: `pip install -r requirements.txt`.
3. Desde terminal, en la carpeta raíz del proyecto:
   ```bash
   python src/enviar_reportes.py
   ```
4. Completar los datos que la consola solicite interactivamente.

---

## Posibles evoluciones futuras
- Activar soporte de adjuntos (el código cuenta en parte con estas líneas puestas como comentarios, falta integrar y permitir añadir múltiples adjuntos).
- Incorporar manejo remoto de APIs.
