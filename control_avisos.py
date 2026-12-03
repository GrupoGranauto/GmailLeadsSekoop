"""Control de los WhatsApp del worker desde la pestaña "Avisos" del Sheet
Leads-Kommo-Seekop (la misma que usa WebHook-Seekop para APV y gerentes).

Lo que lee este worker de esa pestaña (ubicado por encabezados, no por
celdas fijas):

- Tipo | Estado (casillas):
    "Avisos internos"    -> aviso al equipo por cada lead de DealerOn.
    "Mensaje a clientes" -> WhatsApp automático al cliente.
  Casilla marcada = se envía; desmarcada = no se envía.
- Tabla "AVISOS DEALERON" con encabezados Destinatario | Numero: a quién le
  llega el aviso interno.

Se lee con cache corto. Si una lectura falla se usa la última buena. Si
nunca se ha podido leer, o falta la fila de una casilla, ese envío queda
ENCENDIDO; si no hay tabla de destinatarios se usan los números de la
variable WHATSAPP_RECIPIENTS (comportamiento anterior).
"""
import os
import re
import time
import unicodedata

import gspread
from gspread.utils import ValueRenderOption

CONTROL_SHEET_ID = os.getenv("CONTROL_SHEET_ID", "1o_gr48pIWG5hrVf51Q5R8RPTa4eJL6f6a0Whk-2LGN0")
CONTROL_TAB = os.getenv("CONTROL_TAB", "Avisos")
CACHE_TTL = 60  # segundos

ETIQUETA_INTERNOS = "Avisos internos"
ETIQUETA_CLIENTES = "Mensaje a clientes"
ENCABEZADO_DESTINATARIO = "Destinatario"

_VALORES_ENCENDIDO = {"true", "verdadero", "si", "1", "x", "on", "encendido", "activo"}
_ENCABEZADOS_NUMERO = {"numero", "telefono", "celular", "whatsapp"}

_cache = {"data": None, "ts": 0.0}


def normalizar(texto) -> str:
    s = unicodedata.normalize("NFKD", str(texto if texto is not None else ""))
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return " ".join(s.lower().split())


def normalizar_telefono(valor):
    """Solo dígitos; 10 dígitos -> agrega 52. None si no parece teléfono."""
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    digitos = re.sub(r"\D", "", str(valor if valor is not None else ""))
    if len(digitos) == 10:
        digitos = "52" + digitos
    return digitos if len(digitos) >= 11 else None


def _destinatarios_env():
    crudo = os.getenv("WHATSAPP_RECIPIENTS", "")
    salida = []
    for parte in crudo.split(","):
        tel = normalizar_telefono(parte)
        if tel:
            salida.append(("", tel))
        elif parte.strip():
            print(f"[control] Número inválido en WHATSAPP_RECIPIENTS, se omite: {parte.strip()!r}")
    return salida


def _defaults():
    return {"internos": True, "clientes": True, "destinatarios": _destinatarios_env(), "origen": "WHATSAPP_RECIPIENTS"}


def _celda(vals, r, c):
    if 0 <= r < len(vals) and c is not None and 0 <= c < len(vals[r]):
        return vals[r][c]
    return ""


def _buscar(vals, etiqueta):
    objetivo = normalizar(etiqueta)
    for r, fila in enumerate(vals):
        for c, v in enumerate(fila):
            if normalizar(v) == objetivo:
                return r, c
    return None


def _a_bool(valor) -> bool:
    if isinstance(valor, bool):
        return valor
    return normalizar(valor) in _VALORES_ENCENDIDO


def _leer_switch(vals, etiqueta):
    pos = _buscar(vals, etiqueta)
    if pos is None:
        print(f"[control] No se encontró '{etiqueta}' en la pestaña {CONTROL_TAB}; queda encendido.")
        return True
    r, c = pos
    col_estado = c + 1
    estado = _buscar(vals, "Estado")
    if estado is not None and estado[0] < r:
        col_estado = estado[1]
    return _a_bool(_celda(vals, r, col_estado))


def _leer_destinatarios(vals):
    """Lista de (nombre, telefono) o None si la tabla no existe."""
    pos = _buscar(vals, ENCABEZADO_DESTINATARIO)
    if pos is None:
        return None
    r0, c_nombre = pos
    # La columna de número es la primera con encabezado "Numero" a la derecha de "Destinatario".
    c_numero = next((c for c in range(c_nombre + 1, len(vals[r0])) if normalizar(vals[r0][c]) in _ENCABEZADOS_NUMERO), None)
    if c_numero is None:
        print("[control] La tabla de destinatarios no tiene columna 'Numero'.")
        return None
    salida = []
    for r in range(r0 + 1, len(vals)):
        nombre = str(_celda(vals, r, c_nombre)).strip()
        crudo = _celda(vals, r, c_numero)
        if not nombre and not str(crudo).strip():
            continue
        tel = normalizar_telefono(crudo)
        if tel:
            salida.append((nombre, tel))
        else:
            print(f"[control] Número inválido para '{nombre}' en la pestaña {CONTROL_TAB}, se omite: {crudo!r}")
    return salida


def parsear_control(vals) -> dict:
    destinatarios = _leer_destinatarios(vals)
    origen = f"pestaña {CONTROL_TAB}"
    if destinatarios is None:
        destinatarios, origen = _destinatarios_env(), "WHATSAPP_RECIPIENTS"
    return {
        "internos": _leer_switch(vals, ETIQUETA_INTERNOS),
        "clientes": _leer_switch(vals, ETIQUETA_CLIENTES),
        "destinatarios": destinatarios,
        "origen": origen,
    }


def leer_control(creds, forzar: bool = False) -> dict:
    """Configuración de avisos (ver docstring del módulo)."""
    entrada = _cache["data"]
    if entrada is not None and not forzar and (time.time() - _cache["ts"]) < CACHE_TTL:
        return entrada
    try:
        hoja = gspread.authorize(creds).open_by_key(CONTROL_SHEET_ID).worksheet(CONTROL_TAB)
        data = parsear_control(hoja.get_values(value_render_option=ValueRenderOption.unformatted))
    except Exception as e:
        print(f"[control] Error leyendo la pestaña {CONTROL_TAB}: {type(e).__name__}: {e}")
        if entrada is not None:
            return entrada
        return _defaults()  # sin cachear: se reintenta la próxima vez
    if entrada is None or (entrada["internos"], entrada["clientes"], entrada["destinatarios"]) != (data["internos"], data["clientes"], data["destinatarios"]):
        print(f"[control] Avisos internos={'ON' if data['internos'] else 'OFF'}, "
              f"Mensaje a clientes={'ON' if data['clientes'] else 'OFF'}, "
              f"{len(data['destinatarios'])} destinatario(s) ({data['origen']}).")
    _cache["data"], _cache["ts"] = data, time.time()
    return data
