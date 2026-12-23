import os
import time as time_module
import threading
import requests
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from datetime import datetime, timezone, timedelta, time
import pandas as pd
from supabase import create_client
from fastapi import FastAPI, Header, HTTPException
from fastapi.responses import PlainTextResponse
import io
import traceback
from email.mime.image import MIMEImage
import base64

app = FastAPI()

# Controla la frecuencia de los intentos de reconexión de WhatsApp.
_ultimo_intento_reconexion = 0.0
_lock_reconexion = threading.Lock()
_ultimo_estado_whatsapp = None
_lock_estado_whatsapp = threading.Lock()
_INTERVALO_RECONEXION_SEGUNDOS = 120

# ==========================================
# CONFIGURACIÓN DE ENTORNO
# ==========================================
SUPABASE_URL = os.environ.get("SUPABASE_URL", "")
SUPABASE_KEY = os.environ.get("SUPABASE_KEY", "")
EVOLUTION_API_URL = os.environ.get("EVOLUTION_API_URL", "")
EVOLUTION_API_KEY = os.environ.get("EVOLUTION_API_KEY", "")
INSTANCE_NAME = os.environ.get("INSTANCE_NAME", "bims_instance")
RENDER_DEPLOY_HOOK_URL = os.environ.get("RENDER_DEPLOY_HOOK_URL", "")

SMTP_SERVER = os.environ.get("SMTP_SERVER", "smtp.gmail.com")
SMTP_PORT = int(os.environ.get("SMTP_PORT", 587))
EMAIL_EMISOR = os.environ.get("EMAIL_EMISOR", "")
EMAIL_PASSWORD = os.environ.get("EMAIL_PASSWORD", "")
CRON_SECRET_TOKEN = os.environ.get("CRON_SECRET_TOKEN", "bims_secret_cron_123")

supabase = create_client(SUPABASE_URL, SUPABASE_KEY)
tz_py = timezone(timedelta(hours=-3))


def registrar_evento_sistema(source, category, level, event, message=None, details=None):
    """Guarda eventos técnicos en Supabase sin interrumpir la operación si falla el registro."""
    try:
        supabase.table("system_logs").insert({
            "source": str(source),
            "category": str(category),
            "level": str(level),
            "event": str(event),
            "message": str(message) if message is not None else None,
            "details": details or {}
        }).execute()
        return True
    except Exception as exc:
        print(f"⚠️ No se pudo guardar el evento en Supabase ({event}): {exc}")
        return False


def registrar_notificacion(channel, notification_type, status, destination_label=None,
                           conversation_id=None, provider=None, provider_status_code=None,
                           provider_message_id=None, attempt=1, error=None, details=None):
    """Guarda el resultado de una notificación sin afectar el flujo de envío."""
    try:
        supabase.table("notification_logs").insert({
            "channel": str(channel),
            "notification_type": str(notification_type),
            "status": str(status),
            "conversation_id": str(conversation_id) if conversation_id is not None else None,
            "destination_label": str(destination_label) if destination_label is not None else None,
            "provider": str(provider) if provider is not None else None,
            "provider_status_code": provider_status_code,
            "provider_message_id": str(provider_message_id) if provider_message_id is not None else None,
            "attempt": int(attempt or 1),
            "error": str(error)[:2000] if error is not None else None,
            "details": details or {}
        }).execute()
        return True
    except Exception as exc:
        print(f"⚠️ No se pudo guardar el historial de notificaciones: {exc}")
        return False

FERIADOS_DEFAULT = [
    "2026-01-01", "2026-03-02", "2026-04-02", "2026-04-03", "2026-05-01",
    "2026-05-14", "2026-05-15", "2026-06-12", "2026-06-22", "2026-06-30",
    "2026-08-15", "2026-09-28", "2026-12-08", "2026-12-25", "2026-12-31"
]

def obtener_feriados_bot():
    """Obtiene los feriados desde la configuración general sin peticiones adicionales."""
    try:
        res = supabase.table("config_notificaciones").select("feriados").eq("id", 1).execute()
        if res.data and res.data[0].get("feriados"):
            return res.data[0]["feriados"]
    except Exception:
        pass
    return FERIADOS_DEFAULT

FERIADOS = obtener_feriados_bot()

def bot_esta_activo() -> bool:
    """Verifica si el interruptor de emergencia del bot está encendido en Supabase."""
    try:
        res = supabase.table("config_notificaciones").select("bot_activo").eq("id", 1).limit(1).execute()
        if res.data:
            return bool(res.data[0].get("bot_activo", True))
    except Exception:
        pass
    return True

ESTADOS_CERRADOS = ["cerrado", "closed", "resolved", "resuelto", "snoozed", "Cerrado", "Closed", "Resolved"]

# ==========================================
# FUNCIONES AUXILIARES Y AUTO-HEALING
# ==========================================

def es_horario_laboral(now_dt):
    """
    Verifica si estamos en jornada laboral (Paraguay) y NO es feriado:
    - Lunes a Viernes: 08:00 a 18:00 hs
    - Sábados: 09:00 a 12:00 hs
    """
    fecha_str = now_dt.strftime("%Y-%m-%d")
    
    # 1. Si hoy es feriado, se inhabilita el envío de notificaciones
    if fecha_str in FERIADOS:
        return False

    dia_semana = now_dt.weekday()
    hora_actual = now_dt.time()
    
    # 2. Evaluación de franja según el día de la semana
    if dia_semana in [0, 1, 2, 3, 4]:  # Lunes a Viernes
        return time(8, 15, 0) <= hora_actual <= time(18, 0, 0)
    elif dia_semana == 5:  # Sábado
        return time(9, 15, 0) <= hora_actual <= time(12, 0, 0)
        
    return False

def parsear_fecha_utc(fecha_raw):
    """Convierte de forma segura un string ISO/UTC a datetime de Paraguay, o retorna None."""
    if not fecha_raw or pd.isna(fecha_raw):
        return None
    try:
        fecha_str = str(fecha_raw).replace("Z", "+00:00")
        return datetime.fromisoformat(fecha_str).astimezone(tz_py)
    except Exception:
        return None

def asegurar_conexion_whatsapp():
    """Comprueba WhatsApp y reconecta solo ante desconexión confirmada, con cooldown."""
    global _ultimo_intento_reconexion

    base_url = EVOLUTION_API_URL.rstrip('/')
    headers = {"apikey": EVOLUTION_API_KEY}
    url_state = f"{base_url}/instance/connectionState/{INSTANCE_NAME}"

    # Si Evolution no responde o devuelve un error, no asumir que WhatsApp está desconectado.
    try:
        res = requests.get(url_state, headers=headers, timeout=8)
        if res.status_code != 200:
            print(f"⚠️ Evolution no pudo informar el estado de WhatsApp (HTTP {res.status_code}).")
            registrar_evento_sistema("notificador_bot", "whatsapp", "warning",
                                     "evolution_state_check_failed",
                                     "Evolution no pudo informar el estado de WhatsApp.",
                                     {"http_status": res.status_code})
            return False

        datos = res.json()
        estado = str(datos.get("instance", {}).get("state", "")).strip().lower()
        global _ultimo_estado_whatsapp
        with _lock_estado_whatsapp:
            if estado != _ultimo_estado_whatsapp:
                estado_anterior = _ultimo_estado_whatsapp
                _ultimo_estado_whatsapp = estado
                registrar_evento_sistema(
                    "notificador_bot", "whatsapp",
                    "info" if estado == "open" else "warning",
                    "whatsapp_connection_state_changed",
                    "Se detectó un cambio en el estado de conexión de WhatsApp.",
                    {"previous_state": estado_anterior, "state": estado or "empty"}
                )
    except Exception as e:
        print(f"⚠️ Error verificando estado de WhatsApp/Evolution: {e}")
        registrar_evento_sistema("notificador_bot", "whatsapp", "error",
                                 "evolution_state_check_error",
                                 "Error verificando el estado de WhatsApp/Evolution.",
                                 {"error": str(e)})
        return False

    if estado == "open":
        return True

    # Si ya está conectando, dejar que Evolution complete el proceso.
    if estado == "connecting":
        print("⏳ WhatsApp figura como connecting. Se esperará sin solicitar otra conexión.")
        return False

    # Solo reconectar ante estados explícitos de desconexión.
    if estado not in ("close", "closed", "disconnected"):
        print(f"⚠️ Estado de WhatsApp no reconocido ({estado or 'vacío'}). No se fuerza la reconexión.")
        registrar_evento_sistema("notificador_bot", "whatsapp", "warning",
                                 "whatsapp_state_unrecognized",
                                 "Estado de WhatsApp no reconocido; no se forzó la reconexión.",
                                 {"state": estado or "empty"})
        return False

    # El cron se ejecuta cada minuto: limitar los intentos a uno cada 2 minutos.
    with _lock_reconexion:
        ahora = time_module.monotonic()
        transcurrido = ahora - _ultimo_intento_reconexion
        if transcurrido < _INTERVALO_RECONEXION_SEGUNDOS:
            restante = int(_INTERVALO_RECONEXION_SEGUNDOS - transcurrido)
            print(f"⏳ Reconexión en cooldown. Se volverá a intentar en aproximadamente {restante} segundos.")
            return False

        # Reservar el intento antes de llamar a Evolution para evitar duplicados concurrentes.
        _ultimo_intento_reconexion = ahora

    print(f"🚨 [Auto-Healing] WhatsApp figura como '{estado}'. Se solicitará una reconexión.")
    try:
        url_connect = f"{base_url}/instance/connect/{INSTANCE_NAME}"
        res_connect = requests.get(url_connect, headers=headers, timeout=10)
        if res_connect.status_code == 200:
            print("🔄 Solicitud de reconexión enviada a Evolution API.")
            registrar_evento_sistema("notificador_bot", "whatsapp", "warning",
                                     "whatsapp_reconnection_requested",
                                     "Se solicitó reconectar WhatsApp ante una desconexión confirmada.",
                                     {"previous_state": estado, "http_status": res_connect.status_code})
        else:
            print(f"⚠️ Evolution rechazó la solicitud de reconexión (HTTP {res_connect.status_code}).")
            registrar_evento_sistema("notificador_bot", "whatsapp", "error",
                                     "whatsapp_reconnection_rejected",
                                     "Evolution rechazó la solicitud de reconexión.",
                                     {"previous_state": estado, "http_status": res_connect.status_code})
    except Exception as e:
        print(f"⚠️ Error al solicitar la reconexión de WhatsApp: {e}")
        registrar_evento_sistema("notificador_bot", "whatsapp", "error",
                                 "whatsapp_reconnection_error",
                                 "Error al solicitar la reconexión de WhatsApp.",
                                 {"previous_state": estado, "error": str(e)})

    # La conexión se verificará nuevamente en la próxima ejecución del cron.
    return False

# ==========================================
# ENVÍO DE CORREO VÍA GMAIL REST API (HTTPS / PUERTO 443)
# ==========================================
def obtener_access_token_gmail():
    """Genera un token de acceso temporal utilizando el refresh token de Google."""
    client_id = os.environ.get("GMAIL_CLIENT_ID", "")
    client_secret = os.environ.get("GMAIL_CLIENT_SECRET", "")
    refresh_token = os.environ.get("GMAIL_REFRESH_TOKEN", "")

    if not client_id or not client_secret or not refresh_token:
        print("❌ Faltan credenciales de Gmail OAuth en las variables de entorno.")
        return None

    url = "https://oauth2.googleapis.com/token"
    payload = {
        "client_id": client_id,
        "client_secret": client_secret,
        "refresh_token": refresh_token,
        "grant_type": "refresh_token"
    }

    try:
        resp = requests.post(url, data=payload, timeout=12)
        if resp.status_code == 200:
            return resp.json().get("access_token")
        else:
            print(f"❌ Error renovando Access Token de Gmail: {resp.text}")
            return None
    except Exception as e:
        print(f"❌ Excepción contactando endpoint OAuth de Google: {e}")
        return None

def enviar_correo_gmail_api(email_emisor, email_dest, asunto, html_body):
    """Construye el mensaje MIME y lo envía por la API de Gmail por puerto 443."""
    access_token = obtener_access_token_gmail()
    if not access_token:
        return {"status": "error_token", "error": "No se pudo obtener el Access Token de Gmail"}

    # Construcción estándar del correo HTML
    msg = MIMEMultipart("alternative")
    msg["From"] = email_emisor
    msg["To"] = email_dest
    msg["Subject"] = asunto
    msg.attach(MIMEText(html_body, "html"))

    # Gmail API requiere codificación Base64 URL-Safe
    raw_message = base64.urlsafe_b64encode(msg.as_bytes()).decode("utf-8")

    url_send = "https://gmail.googleapis.com/gmail/v1/users/me/messages/send"
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json"
    }

    try:
        res = requests.post(url_send, json={"raw": raw_message}, headers=headers, timeout=15)
        if res.status_code in [200, 201]:
            print(f"✅ Reporte diario enviado exitosamente vía Gmail API a {email_dest}")
            return {"status": "success", "destino": email_dest, "gmail_id": res.json().get("id")}
        else:
            print(f"❌ Error en Gmail API: {res.text}")
            return {"status": "error_gmail_api", "error": res.json()}
    except Exception as ex:
        print(f"❌ Excepción enviando correo por Gmail API: {ex}")
        return {"status": "error_http", "error": str(ex)}
        

def calcular_minutos_habiles_rapido(dt_inicio, dt_fin):
    if pd.isna(dt_inicio) or pd.isna(dt_fin) or dt_fin <= dt_inicio:
        return 0.0

    tz = "America/Asuncion"
    total_minutos_habiles = 0.0
    dia_actual = dt_inicio.date() - timedelta(days=1)
    dia_fin = dt_fin.date()

    while dia_actual <= dia_fin:
        fecha_str = dia_actual.strftime("%Y-%m-%d")
        dia_semana = dia_actual.weekday()

        if fecha_str in FERIADOS:
            dia_actual += timedelta(days=1)
            continue

        intervalos = []
        if dia_semana in [0, 1, 2, 3, 4]:
            intervalos.append((time(8, 0), time(17, 30), False))
        elif dia_semana == 5:
            intervalos.append((time(9, 0), time(11, 45), False))

        for h_inicio, h_fin, cruza_medianoche in intervalos:
            inicio_franja = pd.Timestamp.combine(dia_actual, h_inicio).tz_localize(tz)
            fin_franja = pd.Timestamp.combine(dia_actual, h_fin).tz_localize(tz)
            
            start_overlap = max(dt_inicio, inicio_franja)
            end_overlap = min(dt_fin, fin_franja)
            
            if start_overlap < end_overlap:
                total_minutos_habiles += (end_overlap - start_overlap).total_seconds() / 60.0

        dia_actual += timedelta(days=1)

    return round(total_minutos_habiles, 1)

def enviar_whatsapp(numero_destino, texto, menciones=None, mencionar_todos=False,
                    notification_type="whatsapp", conversation_id=None,
                    destination_label="Destino configurado"):
    """Envía un mensaje de WhatsApp y registra su resultado sin guardar el contenido."""
    if not bot_esta_activo():
        print("⏸️ [BOT PAUSADO] Envío de WhatsApp cancelado manualmente desde el panel.")
        registrar_notificacion("whatsapp", notification_type, "skipped",
                               destination_label=destination_label,
                               conversation_id=conversation_id,
                               provider="evolution",
                               error="Bot pausado manualmente")
        return {"status": "skipped", "reason": "bot_paused"}

    base_url = EVOLUTION_API_URL.rstrip('/')
    url = f"{base_url}/message/sendText/{INSTANCE_NAME}"
    
    headers = {
        "apikey": EVOLUTION_API_KEY, 
        "Content-Type": "application/json"
    }
    
    payload = {
        "number": str(numero_destino),
        "text": str(texto)
    }
    
    # Mención a todos en el grupo
    if mencionar_todos:
        payload["mentionsEveryOne"] = True
    elif menciones:
        payload["mentionsEveryOne"] = False
        payload["mentioned"] = menciones

    try:
        res = requests.post(url, json=payload, headers=headers, timeout=10)
        print(f"Respuesta Evolution API ({res.status_code}): {res.text}")
        respuesta = {}
        try:
            respuesta = res.json() if res.content else {}
        except Exception:
            respuesta = {}
        key_data = respuesta.get("key") or {} if isinstance(respuesta, dict) else {}
        message_data = respuesta.get("message") or {} if isinstance(respuesta, dict) else {}
        message_key_data = message_data.get("key") or {} if isinstance(message_data, dict) else {}
        message_id = (
            key_data.get("id")
            or message_key_data.get("id")
            or respuesta.get("id")
        ) if isinstance(respuesta, dict) else None
        status = "sent" if 200 <= res.status_code < 300 else "failed"
        registrar_notificacion(
            "whatsapp", notification_type, status,
            destination_label=destination_label,
            conversation_id=conversation_id,
            provider="evolution",
            provider_status_code=res.status_code,
            provider_message_id=message_id,
            error=None if status == "sent" else f"Evolution HTTP {res.status_code}"
        )
        return {"status": status, "http_status": res.status_code, "provider_message_id": message_id}
    except Exception as e:
        print(f"Error enviando WhatsApp: {e}")
        registrar_notificacion(
            "whatsapp", notification_type, "failed",
            destination_label=destination_label,
            conversation_id=conversation_id,
            provider="evolution",
            error=str(e)
        )
        return {"status": "failed", "error": str(e)}

# ==========================================
# PROCESAMIENTO PRINCIPAL
# ==========================================

def procesar_alertas_y_reportes():
    if not bot_esta_activo():
        print("⏸️ [BOT PAUSADO] Evaluación de alertas omitida por interruptor manual.")
        return {"status": "paused", "reason": "Bot pausado manualmente desde el panel"}
    # Verificar salud de la conexión antes de evaluar chats
    if not asegurar_conexion_whatsapp():
        print("❌ Se pausó la evaluación de alertas debido a un reinicio en curso de WhatsApp.")
        return {"status": "reconnecting", "reason": "Restableciendo conexión con WhatsApp"}
        
    now_dt = datetime.now(tz_py)

    if not es_horario_laboral(now_dt):
        print(f"⏰ [{now_dt.strftime('%Y-%m-%d %H:%M:%S')}] Fuera de horario laboral. Omitido.")
        return {"status": "skipped", "reason": "Fuera de horario laboral"}

    cfg_res = supabase.table("config_notificaciones").select("*").eq("id", 1).execute()
    if not cfg_res.data:
        return {"status": "error", "reason": "Configuración no encontrada"}
    cfg = cfg_res.data[0]

    # Actualiza los feriados en memoria si existen en la configuración
    global FERIADOS
    if cfg.get("feriados"):
        FERIADOS = cfg.get("feriados")

    usrs_res = supabase.table("usuarios_autorizados").select("nombre, telefono_whatsapp").execute()
    mapa_tels = {
        u["nombre"].strip().lower(): "".join(ch for ch in str(u.get("telefono_whatsapp") or "") if ch.isdigit())
        for u in (usrs_res.data or []) if u.get("telefono_whatsapp")
    }

    # -------------------------------------------------------------
    # A. NOTIFICACIÓN DE EVALUACIONES NEGATIVAS (CSAT 1 y 2)
    # -------------------------------------------------------------
    jid_csat_negativo = str(cfg.get("jid_csat_negativo_whatsapp") or "").strip()
    if jid_csat_negativo:
        try:
            # Solo se consideran notificaciones enviadas; los fallos pueden reintentarse
            # en la siguiente ejecución del cron, sin duplicar los chats ya notificados.
            logs_csat = (
                supabase.table("notification_logs")
                .select("conversation_id")
                .eq("notification_type", "csat_negativo_grupal")
                .eq("status", "sent")
                .limit(1000)
                .execute()
            )
            chats_ya_notificados = {
                str(row.get("conversation_id"))
                for row in (logs_csat.data or [])
                if row.get("conversation_id") is not None
            }

            res_csat_negativo = (
                supabase.table("conversaciones")
                .select("id, created_at, canal, etiquetas, tenant, nombre_contacto, agente_asignado, ai_title, rating, fecha_calificacion")
                .in_("rating", [1, 2])
                .gte("fecha_calificacion", cfg.get("csat_negativo_desde"))
                .order("fecha_calificacion")
                .limit(500)
                .execute()
            )

            for chat in (res_csat_negativo.data or []):
                chat_id = str(chat.get("id") or "").strip()
                if not chat_id or chat_id in chats_ya_notificados:
                    continue

                canal = str(chat.get("canal") or "").strip().lower()
                etiquetas = str(chat.get("etiquetas") or "").lower()
                if any(k in canal for k in ["correo", "email", "mail"]) or "correo" in etiquetas or "spam" in etiquetas:
                    continue

                try:
                    rating = int(float(chat.get("rating")))
                except (TypeError, ValueError):
                    continue
                if rating not in (1, 2):
                    continue

                agente = str(chat.get("agente_asignado") or "").strip()
                if not agente or agente.lower() in {"sin asignar", "none", "nan", "null"}:
                    agente = "Agente no identificado"

                agente_lower = agente.lower()
                telefono_agente = mapa_tels.get(agente_lower)
                if not telefono_agente:
                    primer_nombre = agente_lower.split()[0] if agente_lower.split() else agente_lower
                    for nombre_usuario, telefono_usuario in mapa_tels.items():
                        if primer_nombre in nombre_usuario or nombre_usuario in agente_lower:
                            telefono_agente = telefono_usuario
                            break

                etiqueta_agente = f"@{telefono_agente}" if telefono_agente else f"*{agente}*"
                menciones_agente = [telefono_agente] if telefono_agente else []
                emoji_rating = "😡" if rating == 1 else "😠"
                titulo_ia = str(chat.get("ai_title") or "Sin título")
                fecha_creacion = parsear_fecha_utc(chat.get("created_at"))
                espera_habil_hs = (
                    round(calcular_minutos_habiles_rapido(fecha_creacion, now_dt) / 60.0, 1)
                    if fecha_creacion else None
                )
                mensaje_csat = (
                    "🚨 *EVALUACIÓN NEGATIVA — SEGUIMIENTO REQUERIDO*\n\n"
                    f"*ID:* {chat_id}\n"
                    f"*Título IA:* {titulo_ia}\n"
                    f"*Cliente:* {chat.get('nombre_contacto') or 'Sin nombre'}\n"
                    f"*Tenant:* {chat.get('tenant') or 'Sin datos'}\n"
                    f"*Agente:* {etiqueta_agente}\n"
                    + (f"*Espera:* {espera_habil_hs} hs hábiles\n" if espera_habil_hs is not None else "")
                    + f"*Evaluación:* {emoji_rating}\n\n"
                    + "Favor reabrir el chat y dar seguimiento"
                )

                resultado_csat = enviar_whatsapp(
                    jid_csat_negativo,
                    mensaje_csat,
                    menciones=menciones_agente,
                    notification_type="csat_negativo_grupal",
                    conversation_id=chat.get("id"),
                    destination_label="Grupo de evaluaciones negativas"
                )
                if resultado_csat.get("status") == "sent":
                    chats_ya_notificados.add(chat_id)
        except Exception as exc_csat:
            print(f"⚠️ Error procesando evaluaciones negativas: {exc_csat}")
            registrar_evento_sistema(
                "notificador_bot", "whatsapp", "error",
                "negative_csat_notification_error",
                "No se pudo procesar el lote de evaluaciones negativas."
            )

    # -------------------------------------------------------------
    # B. ALERTA INDIVIDUAL (Únicamente para chats SIN ASIGNAR >= X min)
    # -------------------------------------------------------------
    min_indiv_th = float(cfg.get("minutos_alerta_individual", 5.0))
    tel_destino_indiv = cfg.get("telefono_alerta_individual")

    # Los sábados la mención individual se dirige únicamente al agente de guardia.
    # La fecha se calcula con la zona horaria de Paraguay y se resuelve el usuario
    # mediante guardias_sabado.usuario_id -> usuarios_autorizados.id.
    es_sabado = now_dt.weekday() == 5
    guardia_sabado_nombre = None
    guardia_sabado_telefono = None

    if es_sabado:
        fecha_guardia_hoy = now_dt.strftime("%Y-%m-%d")
        try:
            guardia_res = (
                supabase.table("guardias_sabado")
                .select("usuario_id")
                .eq("fecha", fecha_guardia_hoy)
                .limit(1)
                .execute()
            )
            if guardia_res.data:
                usuario_id_guardia = guardia_res.data[0].get("usuario_id")
                if usuario_id_guardia is not None:
                    usuario_res = (
                        supabase.table("usuarios_autorizados")
                        .select("nombre, telefono_whatsapp")
                        .eq("id", usuario_id_guardia)
                        .limit(1)
                        .execute()
                    )
                    if usuario_res.data:
                        guardia = usuario_res.data[0]
                        guardia_sabado_nombre = str(guardia.get("nombre") or "").strip() or None
                        telefono_raw = str(guardia.get("telefono_whatsapp") or "")
                        guardia_sabado_telefono = "".join(ch for ch in telefono_raw if ch.isdigit()) or None

            if not guardia_sabado_nombre:
                print(
                    f"⚠️ [GUARDIA SÁBADO] No se encontró un agente válido "
                    f"en guardias_sabado para {fecha_guardia_hoy}. "
                    "La alerta se enviará sin mención global."
                )
            elif not guardia_sabado_telefono:
                print(
                    f"⚠️ [GUARDIA SÁBADO] {guardia_sabado_nombre} no tiene "
                    "telefono_whatsapp válido. La alerta se enviará sin mención."
                )
        except Exception as exc:
            guardia_sabado_nombre = None
            guardia_sabado_telefono = None
            print(f"⚠️ [GUARDIA SÁBADO] No se pudo consultar la guardia: {exc}")

    if tel_destino_indiv:
        res_activos = supabase.table("conversaciones")\
            .select("id, created_at, canal, etiquetas, updated_at, tenant, nombre_contacto, primera_respuesta_min, estado, agente_asignado")\
            .is_("primera_respuesta_min", "null")\
            .not_.in_("estado", ESTADOS_CERRADOS)\
            .neq("canal", "Correo electrónico")\
            .execute()

        for c in (res_activos.data or []):
            canal_lower = str(c.get("canal") or "").strip().lower()
            etiquetas_lower = str(c.get("etiquetas") or "").lower()
            
            # Blindaje estricto: jamás enviar alertas de WhatsApp por correos electrónicos o spam
            if any(k in canal_lower for k in ["correo", "email", "mail"]) or "correo" in etiquetas_lower or "spam" in etiquetas_lower:
                continue
            conv_id_str = str(c.get("id") or "").strip().lower()
            if not conv_id_str or conv_id_str in ["undefined", "null", "none", "nan"] or not conv_id_str.isdigit():
                continue
                
            agente_raw = str(c.get("agente_asignado") or "").strip()
            agente_lower = agente_raw.lower()

            # Descarte de Mónica (IA) y de cualquier agente humano que ya esté asignado
            if any(bot_tag in agente_lower for bot_tag in ["monica", "mónica", "bot", "soporte bims"]):
                continue
                
            # 2. Evaluación de 'Sin Asignar': Solo se evalúa si NO tiene agente humano asignado
            es_sin_asignar = (
                not agente_lower or 
                agente_lower in ["sin asignar", "none", "nan"] or 
                "sin asignar" in agente_lower
            )

            if not es_sin_asignar:
                continue

            fecha_ref = c.get("updated_at") or c.get("created_at")
            created_dt = parsear_fecha_utc(fecha_ref)
            if not created_dt:
                continue

            min_trans = (now_dt - created_dt).total_seconds() / 60.0

            if min_trans >= min_indiv_th:
                # Entre semana se conserva @todos. Los sábados se menciona
                # exclusivamente al agente asignado a la guardia de esa fecha.
                if es_sabado:
                    if guardia_sabado_telefono:
                        texto_mencion = f"@{guardia_sabado_telefono}"
                        menciones_guardia = [guardia_sabado_telefono]
                    elif guardia_sabado_nombre:
                        texto_mencion = f"*{guardia_sabado_nombre}*"
                        menciones_guardia = None
                    else:
                        texto_mencion = "*Guardia sin identificar*"
                        menciones_guardia = None

                    encabezado_alerta = f"⚠️ *Chat sin 1ra respuesta — Guardia: {texto_mencion}*"
                    mencionar_todos_alerta = False
                else:
                    encabezado_alerta = "⚠️ *@todos chat sin 1ra Respuesta*"
                    menciones_guardia = None
                    mencionar_todos_alerta = True

                msg = (
                    f"{encabezado_alerta}\n\n"
                    f"*ID:* {c['id']}\n"
                    f"*Contacto:* {c.get('nombre_contacto', 'Sin nombre')}\n"
                    f"*Tenant:* {c.get('tenant', 'Sin datos')}\n"
                    f"*Espera:* {round(min_trans, 1)} min\n"
                )

                enviar_whatsapp(
                    tel_destino_indiv,
                    msg,
                    menciones=menciones_guardia,
                    mencionar_todos=mencionar_todos_alerta,
                    notification_type="sla_sin_primera_respuesta",
                    conversation_id=c.get("id"),
                    destination_label="Alerta individual de SLA"
                )

    # -------------------------------------------------------------
    # B. ALERTA GRUPAL RECURRENTE (Múltiplos de X hs HÁBILES)
    # -------------------------------------------------------------
    hs_grupo_th = float(cfg.get("horas_alerta_grupo", 3.0))
    minutos_grupo_th = hs_grupo_th * 60.0
    jid_grupo = cfg.get("jid_grupo_whatsapp")

    print(f"📌 [PUNTO DE CONTROL 1] Llegó a Sección B. JID: '{jid_grupo}' | Umbral: {hs_grupo_th}")
    
    if jid_grupo and hs_grupo_th > 0:
        res_abiertos = supabase.table("conversaciones")\
            .select("id, created_at, canal, tenant, agente_asignado, etiquetas, nombre_contacto, estado, fecha_cierre, ultimo_multiplo_notificado, ai_title")\
            .not_.in_("estado", ESTADOS_CERRADOS)\
            .neq("canal", "Correo electrónico")\
            .execute()

        chats_recuperados = res_abiertos.data or []
        print(f"📌 [PUNTO 2] Supabase devolvió {len(chats_recuperados)} chats abiertos.")

        agentes_omitidos = [
            "monica", "mónica", "soporte", "soporte bims", "sin asignar", "none", "nan",
            "l2 -", "l2-", "laura almirón", "laura almiron",
            "martin moreira", "martín moreira",
            "dario olmedo", "darío olmedo",
            "ivan amarilla", "iván amarilla",
            "gerardo gaona",
            "hector trinidad", "héctor trinidad"
        ]

        for c in chats_recuperados:
            # Omitir conversaciones con fecha de cierre, aunque estado siga figurando como Abierto.
            if c.get("fecha_cierre") is not None:
                print(f"⏭️ [OMITIDO CON FECHA DE CIERRE] Chat {c.get('id')} | Fecha: {c.get('fecha_cierre')}")
                continue

            canal_lower = str(c.get("canal") or "").strip().lower()
            etiquetas_lower = str(c.get("etiquetas") or "").lower()
            
            # Blindaje estricto: jamás enviar alertas de WhatsApp por correos electrónicos o spam
            if any(k in canal_lower for k in ["correo", "email", "mail"]) or "correo" in etiquetas_lower or "spam" in etiquetas_lower:
                continue
            conv_id_str = str(c.get("id") or "").strip().lower()
            if not conv_id_str or conv_id_str in ["undefined", "null", "none", "nan"] or not conv_id_str.isdigit():
                continue
                
            agente_raw = str(c.get("agente_asignado") or "").strip()
            agente_lower = agente_raw.lower()
            etiquetas_lower = str(c.get("etiquetas") or "").lower()

            # Descarte inmediato si tiene etiqueta de Nivel 2 ("l2: ...", "niv-l2")
            if "l2" in etiquetas_lower:
                print(f"⏭️ [OMITIDO ETIQUETA L2] Chat {c['id']} ({agente_raw}) | Tags: {etiquetas_lower}")
                continue

            # Descarte de IA, bots, sin asignar y especialistas L2
            if not agente_lower or any(b in agente_lower for b in agentes_omitidos):
                print(f"⏭️ [OMITIDO BOT/SIN ASIGNAR/L2] Chat {c['id']} ({agente_raw})")
                continue

            created_dt = parsear_fecha_utc(c.get("created_at"))
            if not created_dt:
                continue

            minutos_habiles = calcular_minutos_habiles_rapido(created_dt, now_dt)
            hs_habiles = round(minutos_habiles / 60.0, 1)

            # Múltiplo actual según las horas transcurridas
            multiplo_actual = int(minutos_habiles // minutos_grupo_th)
            ultimo_multiplo = int(c.get("ultimo_multiplo_notificado") or 0)

            print(f"🔍 [EVALUANDO GRUPO] Chat: {c['id']} | Agente: '{agente_raw}' | Hs Hábiles: {hs_habiles} | Múltiplo actual: {multiplo_actual} | Último notificado: {ultimo_multiplo}")

            # Si alcanzó un nuevo múltiplo (1x, 2x, 3x...), dispara la alerta correspondiente
            if multiplo_actual >= 1 and multiplo_actual > ultimo_multiplo:
                tel_agente = None
                
                # Búsqueda limpia del teléfono del agente
                if agente_lower in mapa_tels:
                    tel_agente = mapa_tels[agente_lower]
                else:
                    primer_nombre = agente_lower.split()[0] if agente_lower.split() else agente_lower
                    for nom_usr, tel_usr in mapa_tels.items():
                        if primer_nombre in nom_usr or nom_usr in agente_lower:
                            tel_agente = tel_usr
                            break

                tag_agente = f"@{tel_agente}" if tel_agente else f"*{agente_raw}*"
                menciones_list = [tel_agente] if tel_agente else []

                ai_title = c.get("ai_title") or "Sin título"

                if multiplo_actual == 1:
                    header_alerta = "🚨 *ALERTA DE SLA: Chat Pendiente*"
                else:
                    header_alerta = f"🚨 *REITERACIÓN DE SLA #{multiplo_actual}: Chat Pendiente*"

                msg_chat = (
                    f"{header_alerta}\n\n"
                    f"*ID:* {c['id']}\n"
                    f"*Título IA:* {ai_title}\n"
                    f"*Cliente:* {c.get('nombre_contacto', 'Sin nombre')}\n"
                    f"*Tenant:* {c.get('tenant', 'Sin datos')}\n"
                    f"*Agente:* {tag_agente}\n"
                    f"*Espera:* {hs_habiles} hs hábiles"
                )

                enviar_whatsapp(
                    jid_grupo, msg_chat, menciones=menciones_list,
                    notification_type="sla_recurrente_grupal",
                    conversation_id=c.get("id"),
                    destination_label="Grupo de soporte BIMS"
                )

                # Actualizar el registro en Supabase con el nuevo múltiplo notificado
                supabase.table("conversaciones")\
                    .update({"ultimo_multiplo_notificado": multiplo_actual})\
                    .eq("id", c['id'])\
                    .execute()
                
    
    return {"status": "success", "processed_at": now_dt.strftime("%Y-%m-%d %H:%M:%S")}

# ==========================================
# RUTAS DEL SERVIDOR FASTAPI
# ==========================================

@app.get("/")
def home():
    return {"status": "ok", "service": "Notificador BIMS activo."}

@app.get("/ejecutar-notificaciones")
def trigger_notificaciones(authorization: str = Header(None)):
    if authorization != f"Bearer {CRON_SECRET_TOKEN}":
        raise HTTPException(status_code=401, detail="No autorizado")
    
    try:
        resultado = procesar_alertas_y_reportes()
        print(f"✅ Resultado ejecucion: {resultado}")
        return PlainTextResponse("OK", status_code=200)
    except Exception as e:
        print(f"❌ ERROR CRÍTICO EN PROCESAR NOTIFICACIONES:\n{traceback.format_exc()}")
        registrar_evento_sistema(
            "notificador_bot", "cron", "critical",
            "notification_job_failed",
            "Falló la ejecución del proceso de notificaciones.",
            {"error": str(e), "traceback": traceback.format_exc()[-6000:]}
        )
        # Retornamos 200 con el detalle en log para que cron-job.org no suspenda el cron
        return PlainTextResponse(f"ERROR: {str(e)}", status_code=200)

@app.get("/health-status")
def health_status():
    """Consulta el estado de salud del webhook y la conexión con WhatsApp."""
    base_url = EVOLUTION_API_URL.rstrip('/')
    url_state = f"{base_url}/instance/connectionState/{INSTANCE_NAME}"
    
    estado_whatsapp = "disconnected"
    evolution_online = False

    try:
        res = requests.get(url_state, headers={"apikey": EVOLUTION_API_KEY}, timeout=5)
        if res.status_code == 200:
            evolution_online = True
            datos = res.json()
            estado_whatsapp = datos.get("instance", {}).get("state", "disconnected")
    except Exception as e:
        print(f"Error consultando estado de WhatsApp: {e}")

    bot_active = bot_esta_activo()

    return {
        "webhook_online": True,
        "evolution_online": evolution_online,
        "whatsapp_state": estado_whatsapp,
        "bot_active": bot_active,
        "status_general": "OK" if (evolution_online and estado_whatsapp == "open") else "CRITICAL"
    }

@app.post("/reiniciar-servicio")
def reiniciar_servicio(authorization: str = Header(None)):
    """Dispara un re-despliegue/reinicio del contenedor en Render."""
    if authorization != f"Bearer {CRON_SECRET_TOKEN}":
        raise HTTPException(status_code=401, detail="No autorizado")

    if not RENDER_DEPLOY_HOOK_URL:
        return {"status": "error", "message": "Deploy Hook URL no configurado"}

    try:
        res = requests.post(RENDER_DEPLOY_HOOK_URL, timeout=10)
        registrar_evento_sistema(
            "notificador_bot", "render", "warning",
            "manual_restart_requested",
            "Se envió una solicitud manual de reinicio a Render.",
            {"render_response_code": res.status_code}
        )
        return {
            "status": "success",
            "message": "Petición de reinicio enviada a Render exitosamente.",
            "render_response_code": res.status_code
        }
    except Exception as e:
        registrar_evento_sistema(
            "notificador_bot", "render", "error",
            "manual_restart_request_failed",
            "Falló la solicitud manual de reinicio a Render.",
            {"error": str(e)}
        )
        return {"status": "error", "message": str(e)}

#Recordatorio de guardia sabatina
@app.post("/notificar-guardia-sabado")
def notificar_guardia_sabado(authorization: str = Header(None)):
    if authorization != f"Bearer {CRON_SECRET_TOKEN}":
        raise HTTPException(status_code=401, detail="No autorizado")

    try:
        import re
        from datetime import datetime, timedelta
        from zoneinfo import ZoneInfo

        # 1. Leer configuración global
        cfg_res = (
            supabase.table("config_notificaciones")
            .select("*")
            .eq("id", 1)
            .limit(1)
            .execute()
        )
        if not cfg_res.data:
            return {"status": "error", "message": "Falta configuración en config_notificaciones"}

        cfg = cfg_res.data[0]
        if not cfg.get("bot_activo", True):
            return {"status": "paused", "message": "Bot pausado manualmente"}

        jid_grupo = (cfg.get("jid_grupo_whatsapp") or "").strip()
        if not jid_grupo:
            return {"status": "error", "message": "Falta configurar jid_grupo_whatsapp"}

        # 2. Calcular mañana sábado en hora de Paraguay (UTC-3)
        tz_py = ZoneInfo("America/Asuncion")
        manana_sabado = (datetime.now(tz_py) + timedelta(days=1)).strftime("%Y-%m-%d")

        # 3. Verificar feriados
        feriados_activos = [str(f).strip() for f in (cfg.get("feriados") or []) if str(f).strip()]
        if manana_sabado in feriados_activos:
            return {"status": "skip", "message": f"Omitido: {manana_sabado} es feriado."}

        # 4. Consultar guardia programada para mañana (sin join implícito)
        guardia_res = (
            supabase.table("guardias_sabado")
            .select("id, fecha, usuario_id, notificado_viernes")
            .eq("fecha", manana_sabado)
            .limit(1)
            .execute()
        )

        if not guardia_res.data:
            return {"status": "skip", "message": f"Sin guardia programada para {manana_sabado}"}

        registro = guardia_res.data[0]
        if registro.get("notificado_viernes"):
            return {"status": "skip", "message": f"La guardia del {manana_sabado} ya fue notificada"}

        # 5. Buscar datos del agente en usuarios_autorizados
        usr_res = (
            supabase.table("usuarios_autorizados")
            .select("nombre, telefono_whatsapp")
            .eq("id", registro["usuario_id"])
            .limit(1)
            .execute()
        )
        agente = usr_res.data[0] if usr_res.data else {}
        nombre = agente.get("nombre", "Agente")
        tel_limpio = re.sub(r"\D", "", str(agente.get("telefono_whatsapp") or ""))

        tag_agente = f"@{tel_limpio}" if tel_limpio else f"*{nombre}*"
        menciones_list = [tel_limpio] if tel_limpio else []

        fecha_fmt = datetime.strptime(manana_sabado, "%Y-%m-%d").strftime("%d/%m")
        msg_guardia = (
            f"🛡️ *Recordatorio de Guardia*\n\n"
            f"Buen cierre de semana equipo 👋\n"
            f"Recordamos que mañana *sábado {fecha_fmt}* de *09:00 a 12:00 hs* le corresponde la guardia a {tag_agente}.\n\n"
            f"_Si realizaron algún intercambio, recuerden registrarlo en el dashboard._"
        )

        enviar_whatsapp(jid_grupo, msg_guardia, menciones=menciones_list)

        supabase.table("guardias_sabado").update({"notificado_viernes": True}).eq("id", registro["id"]).execute()

        return {"status": "success", "agente": nombre, "fecha": manana_sabado}

    except Exception as e:
        print(f"❌ Error en /notificar-guardia-sabado: {e}")
        return {"status": "error", "detail": str(e)}

# ==========================================
# ENDPOINT EXCLUSIVO: REPORTE DIARIO CON BARRAS HTML & MÉTRICAS COMPLETAS
# ==========================================
@app.post("/ejecutar-reporte-email-diario")
@app.get("/ejecutar-reporte-email-diario")
def trigger_reporte_email(authorization: str = Header(None)):
    """
    Cron exclusivo para enviar el resumen diario por correo.
    Protegido contra excepciones y blindado para responder 200 OK a cron-job.org.
    """
    if authorization != f"Bearer {CRON_SECRET_TOKEN}":
        raise HTTPException(status_code=401, detail="No autorizado")

    try:
        cfg_res = supabase.table("config_notificaciones").select("*").eq("id", 1).execute()
        if not cfg_res.data:
            print("⚠️ [Reporte Email] Configuración no encontrada en Supabase.")
            return PlainTextResponse("ERROR: Configuración no encontrada", status_code=200)

        cfg = cfg_res.data[0]
        email_dest = cfg.get("email_destino_reporte")

        if not email_dest:
            print("⚠️ [Reporte Email] No hay email de destino configurado.")
            return PlainTextResponse("SKIPPED: Sin destinatario", status_code=200)
            
        if not EMAIL_EMISOR:
            print("❌ [Reporte Email] Falta la variable de entorno EMAIL_EMISOR en Render.")
            return PlainTextResponse("ERROR: Falta EMAIL_EMISOR", status_code=200)

        now_dt = datetime.now(tz_py)
        hoy_str = now_dt.strftime("%Y-%m-%d")
        hoy_date_py = now_dt.date()

        agentes_omitir = [
            "monica", "mónica", "monica (bot)", "soporte", "soporte bims",
            "gerardo gaona", "gerardo.gaona@itti.digital", 
            "none", "nan", "sin asignar", ""
        ]

        sla_1ra_th = 2.0
        sla_gest_th = 60.0

        # 1. Obtener lista de agentes autorizados
        lista_agentes_maestra = set()
        try:
            res_u = supabase.table("usuarios_autorizados").select("nombre").eq("activo", True).execute()
            for u in (res_u.data or []):
                nom = u.get("nombre", "").strip()
                if nom and nom.lower() not in agentes_omitir:
                    lista_agentes_maestra.add(nom)
        except Exception as e_usr:
            print(f"⚠️ Error cargando usuarios: {e_usr}")

        # 2. Consultar chats necesarios desde Supabase
        hoy_inicio_utc = datetime(now_dt.year, now_dt.month, now_dt.day, 0, 0, 0, tzinfo=tz_py).astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

        COLUMNAS_CONSULTA = (
            "id, created_at, updated_at, estado, agente_asignado, por_agente, "
            "primera_respuesta_min, tiempo_resolucion_minutos, rating, fecha_calificacion, "
            "etiquetas, fecha_cierre"
        )

        try:
            res_abiertos = supabase.table("conversaciones").select(COLUMNAS_CONSULTA).not_.in_("estado", ESTADOS_CERRADOS).execute()
            res_creados_hoy = supabase.table("conversaciones").select(COLUMNAS_CONSULTA).gte("created_at", hoy_inicio_utc).execute()
            res_csat_hoy = supabase.table("conversaciones").select(COLUMNAS_CONSULTA).gte("fecha_calificacion", hoy_inicio_utc).execute()
            res_cerrados_hoy = supabase.table("conversaciones").select(COLUMNAS_CONSULTA).in_("estado", ESTADOS_CERRADOS).gte("fecha_cierre", hoy_inicio_utc).execute()

            todos = (res_abiertos.data or []) + (res_creados_hoy.data or []) + (res_csat_hoy.data or []) + (res_cerrados_hoy.data or [])
            unicos = {r["id"]: r for r in todos}
            df_all = pd.DataFrame(list(unicos.values())) if unicos else pd.DataFrame()
        except Exception as e_db:
            print(f"❌ Error consultando Supabase: {e_db}")
            df_all = pd.DataFrame()

        # Garantizar columnas obligatorias en df_all para evitar KeyError
        columnas_necesarias = [
            "id", "created_at", "updated_at", "estado", "agente_asignado", "por_agente",
            "primera_respuesta_min", "tiempo_resolucion_minutos", "rating", "fecha_calificacion",
            "etiquetas", "fecha_cierre"
        ]
        for col in columnas_necesarias:
            if col not in df_all.columns:
                df_all[col] = None

        # 3. Normalización y cálculo de fechas
        if not df_all.empty:
            c_dt = pd.to_datetime(df_all["created_at"], errors="coerce", utc=True)
            df_all["created_at_dt"] = c_dt.dt.tz_convert("America/Asuncion")
            df_all["fecha_creado_py"] = df_all["created_at_dt"].dt.date

            df_all["fecha_ref"] = df_all["fecha_cierre"].fillna(df_all["updated_at"])
            ref_dt = pd.to_datetime(df_all["fecha_ref"], errors="coerce", utc=True)
            df_all["fecha_cierre_dt"] = ref_dt.dt.tz_convert("America/Asuncion")
            df_all["fecha_cierre_py"] = df_all["fecha_cierre_dt"].dt.date

            calif_dt = pd.to_datetime(df_all["fecha_calificacion"], errors="coerce", utc=True)
            df_all["fecha_calif_py"] = calif_dt.dt.tz_convert("America/Asuncion").dt.date

            df_all["estado_clean"] = df_all["estado"].fillna("").astype(str).str.strip().str.lower()
            df_all["es_cerrado"] = df_all["estado_clean"].isin([e.lower() for e in ESTADOS_CERRADOS])
            df_all["agente_clean"] = df_all["agente_asignado"].fillna("Sin asignar").astype(str).str.strip()
            df_all["por_agente_clean"] = df_all["por_agente"].fillna("").astype(str).str.strip().str.lower()
            df_all["etiquetas_clean"] = df_all["etiquetas"].fillna("").astype(str).str.strip().str.lower()

            dias_sem = df_all["created_at_dt"].dt.dayofweek
            horas_dec = df_all["created_at_dt"].dt.hour + (df_all["created_at_dt"].dt.minute / 60.0)
            es_normal_lv = (dias_sem.isin([0, 1, 2, 3, 4])) & (horas_dec >= 8.0) & (horas_dec <= 17.5)
            es_normal_sab = (dias_sem == 5) & (horas_dec >= 9.0) & (horas_dec <= 11.75)
            df_all["es_horario_habil"] = (es_normal_lv | es_normal_sab) & (~df_all["created_at_dt"].dt.strftime("%Y-%m-%d").isin(FERIADOS))

            df_all["tiempo_res_min"] = df_all.apply(
                lambda r: calcular_minutos_habiles_rapido(r["created_at_dt"], r["fecha_cierre_dt"])
                if r.get("es_horario_habil") and r.get("es_cerrado") else None,
                axis=1
            )

        # 4. Cálculos principales
        df_hoy = df_all[df_all["fecha_creado_py"] == hoy_date_py].copy() if not df_all.empty else pd.DataFrame()
        total_recibidos_hoy = len(df_hoy)
        total_abiertos_actuales = int((~df_all["es_cerrado"]).sum()) if not df_all.empty else 0
        
        cerrados_hoy_asig_hoy = (
            (df_all["es_cerrado"]) & 
            (df_all["fecha_cierre_py"] == hoy_date_py) & 
            (df_all["fecha_creado_py"] == hoy_date_py)
        ) if not df_all.empty else pd.Series(dtype=bool)
        total_cerrados_hoy = int(cerrados_hoy_asig_hoy.sum()) if not df_all.empty else 0

        # CSAT
        csat_pct = 0.0
        csat_total = 0
        if not df_all.empty:
            df_csat = df_all[
                (df_all["fecha_calif_py"] == hoy_date_py) & 
                (df_all["rating"].notna()) &
                (df_all["por_agente_clean"] != "excluido")
            ].copy()
            if not df_csat.empty:
                df_csat["rating_num"] = pd.to_numeric(df_csat["rating"], errors="coerce")
                df_csat = df_csat.dropna(subset=["rating_num"])
                csat_total = len(df_csat)
                if csat_total > 0:
                    positivas = (df_csat["rating_num"] >= 4).sum()
                    csat_pct = round((positivas / csat_total) * 100, 1)

        # SLA 1ra Respuesta
        prom_1ra = 0.0
        pct_sla_1ra = 0.0
        if not df_hoy.empty:
            es_agente_valido_1ra = (
                (df_hoy["por_agente_clean"] == "no excluido") &
                (~df_hoy["agente_clean"].str.lower().isin(agentes_omitir))
            )
            df_1ra = df_hoy[es_agente_valido_1ra & df_hoy["es_horario_habil"]].copy()
            df_1ra["p_1ra_num"] = pd.to_numeric(df_1ra["primera_respuesta_min"], errors="coerce")
            s_1ra = df_1ra["p_1ra_num"].dropna()
            if not s_1ra.empty:
                prom_1ra = round(s_1ra.mean(), 2)

            if not df_1ra.empty:
                cumplen_1ra = (df_1ra["p_1ra_num"] <= sla_1ra_th).sum()
                pct_sla_1ra = round((cumplen_1ra / len(df_1ra)) * 100, 1)

        # SLA Gestión
        prom_gest = 0.0
        pct_sla_gest = 0.0
        if not df_hoy.empty:
            es_sin_respuesta = df_hoy["etiquetas_clean"].str.contains("sin respuesta", na=False)
            es_agente_valido_gest = (
                (df_hoy["por_agente_clean"] == "no excluido") &
                (~df_hoy["agente_clean"].str.lower().isin(agentes_omitir))
            )
            df_gest = df_hoy[
                es_agente_valido_gest & 
                df_hoy["es_horario_habil"] & 
                (~es_sin_respuesta) & 
                df_hoy["es_cerrado"]
            ].copy()
            df_gest["p_gest_num"] = pd.to_numeric(df_gest["tiempo_res_min"], errors="coerce")
            s_gest = df_gest["p_gest_num"].dropna()
            if not s_gest.empty:
                prom_gest = round(s_gest.mean(), 2)
                cumplen_gest = (s_gest <= sla_gest_th).sum()
                pct_sla_gest = round((cumplen_gest / len(s_gest)) * 100, 1)

        # Distribución de agentes
        if not df_all.empty:
            df_all["es_cerrado_hoy_asig_hoy"] = cerrados_hoy_asig_hoy
            df_all["es_abierto_actual"] = ~df_all["es_cerrado"]
            for ag in df_all["agente_clean"].unique():
                if ag.lower() not in agentes_omitir:
                    lista_agentes_maestra.add(ag)

        resumen_agentes = []
        for agente in sorted(list(lista_agentes_maestra)):
            if agente.lower() in agentes_omitir:
                continue

            if not df_all.empty:
                grp = df_all[df_all["agente_clean"] == agente]
                pendientes = int(grp["es_abierto_actual"].sum()) if not grp.empty else 0
                cerrados = int(grp["es_cerrado_hoy_asig_hoy"].sum()) if not grp.empty else 0
            else:
                pendientes = 0
                cerrados = 0

            resumen_agentes.append({
                "agente": agente,
                "cerrados": cerrados,
                "pendientes": pendientes,
                "total": cerrados + pendientes
            })

        df_res = pd.DataFrame(resumen_agentes)
        if not df_res.empty:
            df_res = df_res.sort_values(by="total", ascending=False)

        max_total = df_res["total"].max() if (not df_res.empty and df_res["total"].max() > 0) else 1
        barras_grafico_html = []

        for _, r in df_res.iterrows():
            nom = r["agente"]
            c = r["cerrados"]
            p = r["pendientes"]
            tot = r["total"]

            pct_c = round((c / max_total) * 100, 1) if max_total > 0 else 0
            pct_p = round((p / max_total) * 100, 1) if max_total > 0 else 0

            txt_c = f"{c}" if c > 0 else ""
            txt_p = f"{p}" if p > 0 else ""

            barras_grafico_html.append(f"""
            <div style="margin-bottom: 14px;">
                <div style="display: flex; justify-content: space-between; font-size: 0.85rem; color: #cbd5e1; margin-bottom: 4px;">
                    <span><b>{nom}</b></span>
                    <span style="color: #f8fafc; font-weight: 700;">: {tot}</span>
                </div>
                <div style="background-color: #0f172a; border-radius: 6px; height: 26px; display: flex; overflow: hidden; width: 100%; border: 1px solid #334155;">
                    <div style="width: {pct_c}%; background-color: #10b981; color: white; font-size: 0.78rem; font-weight: 700; display: flex; align-items: center; justify-content: center;" title="Cerrados: {c}">
                        {txt_c}
                    </div>
                    <div style="width: {pct_p}%; background-color: #f97316; color: white; font-size: 0.78rem; font-weight: 700; display: flex; align-items: center; justify-content: center;" title="Pendientes: {p}">
                        {txt_p}
                    </div>
                </div>
            </div>
            """)

        filas_table = "".join([
            f"<tr><td style='padding:9px;border:1px solid #334155;color:#f8fafc;'>{r['agente']}</td>"
            f"<td style='padding:9px;border:1px solid #334155;text-align:center;font-weight:700;color:#f8fafc;'>{r['total']}</td>"
            f"<td style='padding:9px;border:1px solid #334155;text-align:center;color:#10b981;font-weight:700;'>{r['cerrados']}</td>"
            f"<td style='padding:9px;border:1px solid #334155;text-align:center;color:#f97316;font-weight:700;'>{r['pendientes']}</td></tr>"
            for _, r in df_res.iterrows()
        ]) if not df_res.empty else "<tr><td colspan='4' style='text-align:center;padding:12px;color:#94a3b8;'>Sin actividad registrada.</td></tr>"

        color_sla_1ra = "#10b981" if pct_sla_1ra >= 90.0 else "#ef4444"
        color_sla_gest = "#10b981" if pct_sla_gest >= 90.0 else "#ef4444"
        color_csat = "#10b981" if csat_pct >= 90.0 else "#38bdf8"

        html_body = f"""
        <div style="font-family: Arial, sans-serif; background-color: #0f172a; padding: 25px; color: #f8fafc;">
            <div style="max-width: 660px; margin: 0 auto; background-color: #1e293b; border-radius: 12px; border: 1px solid #334155; padding: 24px;">
                <h2 style="color: #38bdf8; margin-top: 0; font-size: 1.3rem;">Cierre Operativo Soporte BIMS - {hoy_str}</h2>
                <p style="color: #94a3b8; font-size: 0.88rem; margin-bottom: 20px;">
                    Resumen ejecutivo de indicadores de servicio, SLA y distribución de carga de la jornada:
                </p>

                <table style="width: 100%; border-collapse: separate; border-spacing: 8px; margin-bottom: 16px;">
                    <tr>
                        <td style="background-color: #0f172a; border-radius: 8px; padding: 12px; border: 1px solid #334155; border-left: 4px solid #0284c7; text-align: center; width: 33%;">
                            <div style="color: #94a3b8; font-size: 0.75rem; text-transform: uppercase; font-weight: 600;">Ingresados Hoy</div>
                            <div style="color: #f8fafc; font-size: 1.4rem; font-weight: 700; margin-top: 4px;">{total_recibidos_hoy}</div>
                        </td>
                        <td style="background-color: #0f172a; border-radius: 8px; padding: 12px; border: 1px solid #334155; border-left: 4px solid #10b981; text-align: center; width: 33%;">
                            <div style="color: #94a3b8; font-size: 0.75rem; text-transform: uppercase; font-weight: 600;">Cerrados Hoy</div>
                            <div style="color: #10b981; font-size: 1.4rem; font-weight: 700; margin-top: 4px;">{total_cerrados_hoy}</div>
                            <div style="color: #64748b; font-size: 0.7rem;">(Asignados hoy)</div>
                        </td>
                        <td style="background-color: #0f172a; border-radius: 8px; padding: 12px; border: 1px solid #334155; border-left: 4px solid #f97316; text-align: center; width: 33%;">
                            <div style="color: #94a3b8; font-size: 0.75rem; text-transform: uppercase; font-weight: 600;">Pendientes Actuales</div>
                            <div style="color: #f97316; font-size: 1.4rem; font-weight: 700; margin-top: 4px;">{total_abiertos_actuales}</div>
                        </td>
                    </tr>
                </table>

                <table style="width: 100%; border-collapse: separate; border-spacing: 8px; margin-bottom: 24px;">
                    <tr>
                        <td style="background-color: #0f172a; border-radius: 8px; padding: 12px; border: 1px solid #334155; border-left: 4px solid {color_csat}; text-align: center; width: 20%;">
                            <div style="color: #94a3b8; font-size: 0.72rem; text-transform: uppercase; font-weight: 600;">CSAT Hoy</div>
                            <div style="color: {color_csat}; font-size: 1.3rem; font-weight: 700; margin-top: 4px;">{csat_pct}%</div>
                            <div style="color: #64748b; font-size: 0.7rem;">{csat_total} encuestas</div>
                        </td>
                        <td style="background-color: #0f172a; border-radius: 8px; padding: 12px; border: 1px solid #334155; border-left: 4px solid #0284c7; text-align: center; width: 20%;">
                            <div style="color: #94a3b8; font-size: 0.72rem; text-transform: uppercase; font-weight: 600;">Prom. 1ra Resp.</div>
                            <div style="color: #f8fafc; font-size: 1.3rem; font-weight: 700; margin-top: 4px;">{prom_1ra}m</div>
                            <div style="color: #64748b; font-size: 0.7rem;">Meta ≤ {sla_1ra_th}m</div>
                        </td>
                        <td style="background-color: #0f172a; border-radius: 8px; padding: 12px; border: 1px solid #334155; border-left: 4px solid {color_sla_1ra}; text-align: center; width: 20%;">
                            <div style="color: #94a3b8; font-size: 0.72rem; text-transform: uppercase; font-weight: 600;">% SLA 1ra</div>
                            <div style="color: {color_sla_1ra}; font-size: 1.3rem; font-weight: 700; margin-top: 4px;">{pct_sla_1ra}%</div>
                            <div style="color: #64748b; font-size: 0.7rem;">Meta ≥ 90%</div>
                        </td>
                        <td style="background-color: #0f172a; border-radius: 8px; padding: 12px; border: 1px solid #334155; border-left: 4px solid #0284c7; text-align: center; width: 20%;">
                            <div style="color: #94a3b8; font-size: 0.72rem; text-transform: uppercase; font-weight: 600;">Prom. Gestión</div>
                            <div style="color: #f8fafc; font-size: 1.3rem; font-weight: 700; margin-top: 4px;">{prom_gest}m</div>
                            <div style="color: #64748b; font-size: 0.7rem;">Meta ≤ {sla_gest_th}m</div>
                        </td>
                        <td style="background-color: #0f172a; border-radius: 8px; padding: 12px; border: 1px solid #334155; border-left: 4px solid {color_sla_gest}; text-align: center; width: 20%;">
                            <div style="color: #94a3b8; font-size: 0.72rem; text-transform: uppercase; font-weight: 600;">% SLA Gest.</div>
                            <div style="color: {color_sla_gest}; font-size: 1.3rem; font-weight: 700; margin-top: 4px;">{pct_sla_gest}%</div>
                            <div style="color: #64748b; font-size: 0.7rem;">Meta ≥ 90%</div>
                        </td>
                    </tr>
                </table>

                <div style="background-color: #1e293b; border: 1px solid #334155; border-radius: 8px; padding: 16px; margin-bottom: 24px;">
                    <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 15px;">
                        <span style="font-weight: 700; font-size: 0.95rem; color: #38bdf8;">Carga por Agente</span>
                        <div style="font-size: 0.78rem;">
                            <span style="color: #10b981; font-weight: 700; margin-right: 12px;">🟢 Cerrados Hoy</span>
                            <span style="color: #f97316; font-weight: 700;">🔴 Pendientes</span>
                        </div>
                    </div>
                    {''.join(barras_grafico_html)}
                </div>

                <table style='border-collapse:collapse;width:100%;font-size:0.85rem;background-color:#0f172a;border-radius:6px;overflow:hidden;'>
                    <thead>
                        <tr style='background:#0284c7;color:white;'>
                            <th style='padding:9px;border:1px solid #0284c7;text-align:left;'>Agente</th>
                            <th style='padding:9px;border:1px solid #0284c7;text-align:center;'>Total</th>
                            <th style='padding:9px;border:1px solid #0284c7;text-align:center;'>Cerrados (Hoy)</th>
                            <th style='padding:9px;border:1px solid #0284c7;text-align:center;'>Pendientes</th>
                        </tr>
                    </thead>
                    <tbody>
                        {filas_table}
                    </tbody>
                </table>

                <p style="font-size:0.75rem;color:#64748b;margin-top:22px;border-top:1px solid #334155;padding-top:12px;">
                    Reporte diario automatizado emitido por el sistema de monitoreo.
                </p>
            </div>
        </div>
        """

        asunto_mail = f"Cierre Operativo Soporte BIMS - {hoy_str}"
        res_mail = enviar_correo_gmail_api(EMAIL_EMISOR, email_dest, asunto_mail, html_body)
        print(f"📧 [Reporte Email] Resultado: {res_mail}")
        resultado_mail = res_mail or {}
        registrar_notificacion(
            "email", "reporte_diario",
            "sent" if resultado_mail.get("status") == "success" else "failed",
            destination_label="Destinatario del reporte diario",
            provider="gmail",
            provider_message_id=resultado_mail.get("gmail_id"),
            error=resultado_mail.get("error") if resultado_mail.get("status") != "success" else None
        )

        return PlainTextResponse("OK", status_code=200)

    except Exception as ex_general:
        print(f"❌ [Reporte Email] ERROR INESPERADO:\n{traceback.format_exc()}")
        return PlainTextResponse(f"ERROR: {str(ex_general)}", status_code=200)
