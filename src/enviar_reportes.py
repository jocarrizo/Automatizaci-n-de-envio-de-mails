"""
enviar_reportes.py
==================
Script principal del "Flujo A" para el envío masivo de correos electrónicos
desde Microsoft Outlook.

El esquema actual pide los parámetros críticos (Asunto, HTML, Cuenta y Códigos a procesar)
vía consola. Los remitentes se levantan del archivo Excel configurado.
"""

import os
import sys
from pathlib import Path
from datetime import datetime

# ---------------------------------------------------------------------------
# CONFIGURACIÓN
# ---------------------------------------------------------------------------

ROOT_DIR = Path(__file__).resolve().parent.parent

EXCEL_PATH      = ROOT_DIR / "data" / "envios.xlsx"
HOJA_ENVIOS     = "envios"
HOJA_LOG        = "log_envios"
FILA_DATOS      = 2
MODO_SILENCIOSO = False

# ---------------------------------------------------------------------------
# CONSTANTES OUTLOOK
# ---------------------------------------------------------------------------
OL_MAIL_ITEM   = 0
OL_FORMAT_HTML = 2

# ---------------------------------------------------------------------------
# HELPERS
# ---------------------------------------------------------------------------

def obtener_cuenta_outlook(outlook_app, direccion: str):
    for account in outlook_app.Session.Accounts:
        if account.SmtpAddress.lower() == direccion.strip().lower():
            return account
    return None

def leer_html(ruta_relativa: str) -> str:
    ruta = Path(ruta_relativa)
    if not ruta.is_absolute():
        ruta = ROOT_DIR / ruta
    if not ruta.exists():
        raise FileNotFoundError(f"Archivo HTML no encontrado: {ruta}")
    return ruta.read_text(encoding="utf-8")

def registrar_log(ws_log, codigo: str, to: str, asunto: str, estado: str, detalle: str = ""):
    fecha_hora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws_log.append([fecha_hora, codigo, to, asunto, estado, detalle])

def validar_fila(codigo_cliente, to) -> list[str]:
    faltantes = []
    if not codigo_cliente:
        faltantes.append("codigo_cliente")
    if not to:
        faltantes.append("to")
    return faltantes

# ---------------------------------------------------------------------------
# FUNCIÓN PRINCIPAL
# ---------------------------------------------------------------------------

def main():
    try:
        import win32com.client
    except ImportError:
        print("[ERROR] La librería 'pywin32' no está instalada.")
        sys.exit(1)

    try:
        import openpyxl
    except ImportError:
        print("[ERROR] La librería 'openpyxl' no está instalada.")
        sys.exit(1)

    if not EXCEL_PATH.exists():
        print(f"[ERROR] No se encontró la planilla en: {EXCEL_PATH}")
        sys.exit(1)

    print(f"\n{'='*60}")
    print(f"  Flujo A — Envío Masivo de Correos")
    print(f"{'='*60}\n")

    # — 1. Inputs dinámicos por consola ——————————————————————————————————————
    asunto_glob = input("Ingrese el Asunto del correo: ").strip()
    cuerpo_html_glob = input("Ingrese la ruta relativa al template HTML (ej: templates/aviso.html): ").strip()
    cuenta_origen_glob = input("Ingrese la cuenta origen de Outlook (ej: usuario@empresa.com): ").strip()
    codigos_input = input("Ingrese los códigos de clientes (separados por coma) o 'TODOS': ").strip()

    if not asunto_glob or not cuerpo_html_glob or not cuenta_origen_glob or not codigos_input:
        print("[ERROR] Todos los campos de entrada son obligatorios.")
        sys.exit(1)

    print(f"\n{'='*60}")
    print("  CONFIRMACIÓN DE ENVÍO")
    print(f"{'='*60}")
    print(f"  Asunto        : {asunto_glob}")
    print(f"  Template HTML : {cuerpo_html_glob}")
    print(f"  Desde Cuenta  : {cuenta_origen_glob}")
    print(f"  Códigos       : {codigos_input}")
    print(f"  Modo Actual   : {'Automático (Silencioso) TENER EN CUENTA QUE SE ENVIARA DE FORMA AUTOMATICA, NO SE VA A CREAR UN BORRADOR  PARA REVISION. NO RECOMENDADO' if MODO_SILENCIOSO else 'Revisión (Borradores)'}")
    print(f"{'='*60}")
    
    confirmacion = input("¿Proceder con la configuración mostrada? (S/N): ").strip().upper()
    if confirmacion != 'S' and confirmacion != 'SI' and confirmacion != 'Y' and confirmacion != 'YES':
        print("\nOperación cancelada por el usuario.")
        sys.exit(0)

    # Procesar códigos
    enviar_a_todos = codigos_input.upper() == "TODOS"
    codigos_lista = [c.strip().upper() for c in codigos_input.split(',')]

    # — Leer contenido del HTML una sola vez ————————————————————————————————
    try:
        cuerpo_html_contenido = leer_html(cuerpo_html_glob)
    except FileNotFoundError as e:
        print(f"\n[ERROR] {e}")
        sys.exit(1)

    # — 2. Conectar con Outlook y buscar cuenta ——————————————————————————————
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
    except Exception as e:
        print(f"\n[ERROR] No se pudo conectar con Outlook: {e}")
        sys.exit(1)

    cuenta_outlook = obtener_cuenta_outlook(outlook, cuenta_origen_glob)
    if cuenta_outlook is None:
        print(f"\n[ERROR] Cuenta no encontrada en Outlook: '{cuenta_origen_glob}'")
        sys.exit(1)

    # — 3. Abrir planilla Excel ———————————————————————————————————————————————
    wb = openpyxl.load_workbook(EXCEL_PATH)

    if HOJA_ENVIOS not in wb.sheetnames:
        print(f"[ERROR] No se encontró la hoja '{HOJA_ENVIOS}' en el Excel.")
        sys.exit(1)

    if HOJA_LOG not in wb.sheetnames:
        ws_log = wb.create_sheet(title=HOJA_LOG)
        ws_log.append(["fecha_hora", "codigo_cliente", "to", "asunto", "estado", "detalle_error"])
    else:
        ws_log = wb[HOJA_LOG]

    ws_envios = wb[HOJA_ENVIOS]

    encabezados = {
        str(cell.value).strip().lower(): idx
        for idx, cell in enumerate(ws_envios[1])
        if cell.value
    }

    columnas_requeridas = ["codigo_cliente", "to"]
    for col in columnas_requeridas:
        if col not in encabezados:
            print(f"[ERROR] Columna obligatoria no encontrada en Excel: '{col}'")
            sys.exit(1)

    col_codigo = encabezados["codigo_cliente"]
    col_to     = encabezados["to"]
    col_cc     = encabezados.get("cc", None)

    # — 4. Iterar filas de datos —————————————————————————————————————————————
    print(f"\n{'='*60}")
    print("Iniciando procesamiento...")
    
    total = 0
    enviados = 0
    borradores = 0
    omitidos = 0
    errores = 0
    codigos_encontrados = set()

    for fila_num, fila in enumerate(
        ws_envios.iter_rows(min_row=FILA_DATOS, values_only=True), start=FILA_DATOS
    ):
        if not any(fila):
            continue

        codigo = str(fila[col_codigo]).strip() if fila[col_codigo] else ""
        to     = str(fila[col_to]).strip()     if fila[col_to]     else ""
        cc     = str(fila[col_cc]).strip()     if col_cc and fila[col_cc] else ""

        # Filtrado de código (omite si no cumple)
        if not enviar_a_todos:
            if codigo.upper() not in codigos_lista:
                continue
            codigos_encontrados.add(codigo.upper())

        total += 1
        print(f"[Fila {fila_num}] → [{codigo}] {to}")

        faltantes = validar_fila(codigo, to)
        if faltantes:
            msg = f"Campos obligatorios faltantes en fila: {', '.join(faltantes)}"
            print(f"         [OMITIDO] {msg}")
            registrar_log(ws_log, codigo, to, asunto_glob, "OMITIDO", msg)
            omitidos += 1
            continue

        # Crear el correo
        try:
            mail = outlook.CreateItem(OL_MAIL_ITEM)
            mail.SendUsingAccount = cuenta_outlook
            mail.To              = to
            if cc:
                mail.CC          = cc
            mail.Subject         = asunto_glob
            mail.BodyFormat      = OL_FORMAT_HTML
            mail.HTMLBody        = cuerpo_html_contenido

            if MODO_SILENCIOSO:
                mail.Send()
                estado = "ENVIADO"
                print(f"         [✓] Enviado.")
                enviados += 1
            else:
                mail.Display(False)
                estado = "BORRADOR ABIERTO"
                print(f"         [◎] Borrador abierto.")
                borradores += 1

            registrar_log(ws_log, codigo, to, asunto_glob, estado)

        except Exception as e:
            msg = f"Error de Outlook: {e}"
            print(f"         [ERROR] {msg}")
            registrar_log(ws_log, codigo, to, asunto_glob, "ERROR", msg)
            errores += 1

    # — 5. Avisos de no encontrados ——————————————————————————————————————————
    if not enviar_a_todos:
        no_encontrados = set(codigos_lista) - codigos_encontrados
        if no_encontrados:
            print(f"\n[AVISO] Los siguientes códigos solicitados NO se encontraron en la planilla Excel:")
            for ne_cod in no_encontrados:
                print(f"        -> {ne_cod}")
                registrar_log(ws_log, ne_cod, "N/A", asunto_glob, "NO ENCONTRADO", "El código dictado no figura en hoja 'envios'")

    # — 6. Guardar log ———————————————————————————————————————————————————————
    try:
        wb.save(EXCEL_PATH)
        print(f"\n[✓] Log guardado en: {EXCEL_PATH}")
    except Exception as e:
        print(f"\n[ERROR] No guardado: {e}")

    # — 7. Resumen ———————————————————————————————————————————————————————————
    print(f"\n{'='*60}")
    print(f"  RESUMEN DE EJECUCIÓN")
    print(f"{'='*60}")
    print(f"  Total iterado (que coinciden) : {total}")
    print(f"  Enviados                      : {enviados}")
    print(f"  Borradores                    : {borradores}")
    print(f"  Omitidos (por error datos)    : {omitidos}")
    print(f"  No Encontrados en Excel       : {len(no_encontrados) if not enviar_a_todos else 0}")
    print(f"  Errores de Outlook            : {errores}")
    print(f"{'='*60}\n")

if __name__ == "__main__":
    main()
