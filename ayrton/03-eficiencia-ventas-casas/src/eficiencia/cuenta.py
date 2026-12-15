"""Acceso a Google Sheets con la cuenta de la persona (OAuth2, permiso solo de hojas de cálculo; nada de Drive).

El token (con su refresh token) vive en la ruta `token` de config.local.toml y nunca se imprime.
"""
from __future__ import annotations

from pathlib import Path

import gspread
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials

ALCANCE = ["https://www.googleapis.com/auth/spreadsheets"]


def login(cliente_oauth: Path, token: Path, correo: str = "") -> None:
    """Abre el navegador para iniciar sesión con Google y guarda el token."""
    from google_auth_oauthlib.flow import InstalledAppFlow
    flujo = InstalledAppFlow.from_client_secrets_file(str(cliente_oauth), ALCANCE)
    cred = flujo.run_local_server(port=0, open_browser=True, login_hint=correo or None,
                                  authorization_prompt_message="Abriendo el navegador para iniciar sesión con Google…",
                                  success_message="Listo: Google quedó conectado. Ya puedes cerrar esta pestaña.")
    token.parent.mkdir(parents=True, exist_ok=True)
    token.write_text(cred.to_json(), encoding="utf-8")


def hay_sesion(token: Path) -> bool:
    return bool(token) and str(token) not in ("", ".") and Path(token).is_file()


def cliente(token: Path) -> gspread.Client:
    if not hay_sesion(token):
        raise RuntimeError("No hay sesión de Google: conéctala desde la app («Conectar Google»).")
    cred = Credentials.from_authorized_user_file(str(token))
    if cred.expired and cred.refresh_token:
        cred.refresh(Request())
        Path(token).write_text(cred.to_json(), encoding="utf-8")
    return gspread.authorize(cred, http_client=gspread.http_client.BackOffHTTPClient)
