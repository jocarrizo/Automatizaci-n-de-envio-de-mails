import os
from src.config import OL_MAIL_ITEM, OL_FORMAT_HTML

def obtener_cuenta_outlook(outlook_app, direccion: str):
    """Busca y devuelve la cuenta de Outlook configurada que coincida con la dirección proporcionada."""
    for account in outlook_app.Session.Accounts:
        if account.DisplayName.strip().lower() == direccion.strip().lower():
            return account
    return None

def preparar_y_enviar_correo(outlook_app, to: str, cc: str, asunto: str, cuerpo_html: str, cuenta_origen_glob: str, cuenta_outlook, modo_silencioso: bool) -> str:
    """
    Prepara el objeto MailItem de Outlook y lo envía o lo deja como borrador.
    Retorna el estado de la operación.
    """
    mail = outlook_app.CreateItem(OL_MAIL_ITEM)
    
    # Obtener el correo compartido desde las variables de entorno
    cuenta_compartida = os.getenv("CUENTA_COMPARTIDA", "").strip().lower()
    
    if cuenta_compartida and cuenta_origen_glob.strip().lower() == cuenta_compartida:
        # Si es un buzón compartido, usamos SentOnBehalfOfName
        mail.SentOnBehalfOfName = cuenta_origen_glob
    else:
        # Caso contrario, se usa como cuenta principal
        if cuenta_outlook:
            mail.SendUsingAccount = cuenta_outlook
            
    mail.To = to
    if cc:
        mail.CC = cc
    mail.Subject = asunto
    mail.BodyFormat = OL_FORMAT_HTML
    mail.HTMLBody = cuerpo_html

    if modo_silencioso:
        mail.Send()
        return "ENVIADO"
    else:
        mail.Display(False)
        return "BORRADOR ABIERTO"
