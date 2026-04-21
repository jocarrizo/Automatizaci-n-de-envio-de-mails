from datetime import datetime
import openpyxl

def abrir_y_validar_excel(ruta_excel, hoja_envios, hoja_log):
    """Abre el archivo Excel y valida las hojas necesarias."""
    wb = openpyxl.load_workbook(ruta_excel)
    
    if hoja_envios not in wb.sheetnames:
        raise ValueError(f"No se encontró la hoja '{hoja_envios}' en el Excel.")
        
    if hoja_log not in wb.sheetnames:
        ws_log = wb.create_sheet(title=hoja_log)
        ws_log.append(["fecha_hora", "codigo_cliente", "to", "asunto", "estado", "detalle_error"])
    else:
        ws_log = wb[hoja_log]
        
    return wb, wb[hoja_envios], ws_log

def registrar_log(ws_log, codigo: str, to: str, asunto: str, estado: str, detalle: str = ""):
    fecha_hora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws_log.append([fecha_hora, codigo, to, asunto, estado, detalle])

def validar_fila(codigo_cliente, to) -> list:
    faltantes = []
    if not codigo_cliente:
        faltantes.append("codigo_cliente")
    if not to:
        faltantes.append("to")
    return faltantes

def obtener_encabezados(ws_envios):
    return {
        str(cell.value).strip().lower(): idx
        for idx, cell in enumerate(ws_envios[1])
        if cell.value
    }
