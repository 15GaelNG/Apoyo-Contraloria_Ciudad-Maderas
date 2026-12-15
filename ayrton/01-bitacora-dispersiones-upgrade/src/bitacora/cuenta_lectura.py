"""Acceso a Google Sheets con la cuenta de la persona (OAuth2).

Dos modos:
- **Solo lectura** (`spreadsheets.readonly`, archivo `token_lectura`): lee la bitácora real de Bere y los
  Controles. Con este token es imposible escribir.
- **Escritura** (`spreadsheets`, archivo `token_escritura`, app de Bere): con su propia cuenta lee lo mismo
  y publica en el Sheet destino. Los candados siguen en código: `hojas.Libro` solo escribe en pestañas
  "AUTO " y `cli.publicar` se niega a publicar en la bitácora real salvo `permitir_bitacora_real`.

Los tokens (con su refresh token) nunca se imprimen.
"""

from __future__ import annotations

from pathlib import Path

import gspread
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow

ALCANCE = ["https://www.googleapis.com/auth/spreadsheets.readonly"]
ALCANCE_ESCRITURA = ["https://www.googleapis.com/auth/spreadsheets"]


def login(cliente_oauth: Path, token: Path, correo: str = "", escritura: bool = False) -> str:
    """Abre el navegador para iniciar sesión y guarda el token. Devuelve el correo autorizado (si Google lo da)."""
    flujo = InstalledAppFlow.from_client_secrets_file(str(cliente_oauth), ALCANCE_ESCRITURA if escritura else ALCANCE)
    cred = flujo.run_local_server(port=0, open_browser=True, login_hint=correo or None,
                                  authorization_prompt_message="Abriendo el navegador para iniciar sesión con Google…",
                                  success_message="Listo: Google quedó conectado. Ya puedes cerrar esta pestaña.")
    token.write_text(cred.to_json(), encoding="utf-8")
    return correo


def cliente(token: Path, escritura: bool = False) -> gspread.Client:
    """Cliente gspread con la cuenta de la persona (solo lectura, salvo escritura=True)."""
    alcance = ALCANCE_ESCRITURA if escritura else ALCANCE
    if not token.is_file():
        raise SystemExit("No hay sesión de Google. Conéctala en la app (o corre: bitacora login)")
    cred = Credentials.from_authorized_user_file(str(token), alcance)
    if cred.expired and cred.refresh_token:
        cred.refresh(Request())
        token.write_text(cred.to_json(), encoding="utf-8")
    if set(cred.scopes or []) - set(alcance):
        raise SystemExit("El token de Google tiene permisos de más; bórralo y vuelve a iniciar sesión.")
    return gspread.authorize(cred)


def _es_archivo(p) -> bool:
    return bool(p) and str(p) not in ("", ".") and Path(p).is_file()


def hay_sesion(cfg) -> bool:
    return _es_archivo(cfg.token_lectura) or _es_archivo(cfg.token_escritura)


def para_leer(cfg) -> gspread.Client:
    """Lectura: el token de solo lectura si existe; si no, el de escritura de la persona (lee igual)."""
    if _es_archivo(cfg.token_lectura):
        return cliente(cfg.token_lectura)
    return cliente(cfg.token_escritura, escritura=True)


def para_escribir(cfg) -> gspread.Client | None:
    """Escritura con la cuenta de la persona; None = se usa la cuenta de servicio (llave_google)."""
    return cliente(cfg.token_escritura, escritura=True) if _es_archivo(cfg.token_escritura) else None


def usa_escritura(cfg) -> bool:
    """¿Esta PC inicia sesión con permiso de escritura? (sí cuando config.local define token_escritura)."""
    return str(cfg.token_escritura) not in ("", ".")
