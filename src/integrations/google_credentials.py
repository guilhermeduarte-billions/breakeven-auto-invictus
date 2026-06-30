"""Google OAuth — Brain Ingest (preferencial) ou legacy assessor-pessoal."""
from __future__ import annotations

import json
import os
from pathlib import Path

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials

PROJECT = Path(__file__).resolve().parents[2]

DEFAULT_BRAIN_TOKEN = Path.home() / "Brain" / "credentials" / "google_drive_token.json"
LEGACY_TOKEN = (
    PROJECT.parent / "assessor-pessoal" / "mcp" / "credentials" / "google_sheets_token.json"
)


def resolve_token_path() -> Path:
    for key in ("BREAKEVEN_GOOGLE_TOKEN", "GOOGLE_DRIVE_TOKEN", "GOOGLE_TOKEN_PATH"):
        raw = os.environ.get(key)
        if raw:
            path = Path(raw).expanduser()
            if path.exists():
                return path
    if DEFAULT_BRAIN_TOKEN.exists():
        return DEFAULT_BRAIN_TOKEN
    return LEGACY_TOKEN


def load_credentials(*, persist_refresh: bool = True) -> Credentials:
    cred_path = resolve_token_path()
    if not cred_path.exists():
        raise FileNotFoundError(
            f"Token OAuth não encontrado: {cred_path}. "
            "Rode automations/meet_transcripts/setup_google_drive_auth.py no Brain."
        )
    info = json.loads(cred_path.read_text(encoding="utf-8"))
    creds = Credentials(
        token=info.get("token"),
        refresh_token=info.get("refresh_token"),
        token_uri=info.get("token_uri", "https://oauth2.googleapis.com/token"),
        client_id=info.get("client_id"),
        client_secret=info.get("client_secret"),
        scopes=list(info.get("scopes") or []),
    )
    if creds.expired and creds.refresh_token:
        creds.refresh(Request())
        if persist_refresh:
            cred_path.write_text(creds.to_json(), encoding="utf-8")
    return creds


def oauth_account_hint() -> str:
    return os.environ.get("BREAKEVEN_OAUTH_EMAIL", "guilherme.duarte@v4company.com")
