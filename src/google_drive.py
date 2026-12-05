"""Google Drive helpers: per-user OAuth sign-in and saving reports as Google Sheets.

Uses plain HTTPS calls (requests), so no extra Google client libraries are needed.
Scope used is drive.file, which only lets the app see files it created itself.
"""
import time
from urllib.parse import urlencode

import requests

AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth"
TOKEN_URL = "https://oauth2.googleapis.com/token"
UPLOAD_URL = "https://www.googleapis.com/upload/drive/v3/files"
FILES_URL = "https://www.googleapis.com/drive/v3/files"
SCOPE = "https://www.googleapis.com/auth/drive.file"
SHEET_MIME = "application/vnd.google-apps.spreadsheet"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def build_auth_url(client_id: str, redirect_uri: str) -> str:
    """URL the user opens to grant the app access to their Drive."""
    params = {
        "client_id": client_id,
        "redirect_uri": redirect_uri,
        "response_type": "code",
        "scope": SCOPE,
        "access_type": "offline",   # gives a refresh token
        "prompt": "consent",        # makes sure a refresh token is issued
    }
    return f"{AUTH_URL}?{urlencode(params)}"


def exchange_code(code: str, client_id: str, client_secret: str, redirect_uri: str) -> dict:
    """Trade the one-time code from Google for tokens. Raises on failure."""
    resp = requests.post(
        TOKEN_URL,
        data={
            "code": code,
            "client_id": client_id,
            "client_secret": client_secret,
            "redirect_uri": redirect_uri,
            "grant_type": "authorization_code",
        },
        timeout=30,
    )
    resp.raise_for_status()
    return _with_expiry(resp.json())


def refresh_access_token(tokens: dict, client_id: str, client_secret: str) -> dict:
    """Get a new access token using the stored refresh token."""
    resp = requests.post(
        TOKEN_URL,
        data={
            "refresh_token": tokens["refresh_token"],
            "client_id": client_id,
            "client_secret": client_secret,
            "grant_type": "refresh_token",
        },
        timeout=30,
    )
    resp.raise_for_status()
    new = resp.json()
    tokens = dict(tokens)
    tokens["access_token"] = new["access_token"]
    tokens["expires_at"] = time.time() + int(new.get("expires_in", 3600)) - 60
    return tokens


def valid_access_token(tokens: dict, client_id: str, client_secret: str) -> str:
    """Return a usable access token, refreshing it first if it has expired.

    Note: the refreshed tokens are not saved back here; the caller should store
    the returned dict if it wants to keep it.
    """
    if time.time() < tokens.get("expires_at", 0):
        return tokens["access_token"]
    return refresh_access_token(tokens, client_id, client_secret)["access_token"]


def upload_as_google_sheet(access_token: str, file_name: str, xlsx_bytes: bytes,
                           folder_id: str | None = None) -> dict:
    """Upload an .xlsx file and convert it to a Google Sheet. Returns file metadata."""
    metadata = {"name": file_name, "mimeType": SHEET_MIME}
    if folder_id:
        metadata["parents"] = [folder_id]

    files = {
        "metadata": ("metadata", _json_bytes(metadata), "application/json; charset=UTF-8"),
        "file": (file_name, xlsx_bytes, XLSX_MIME),
    }
    resp = requests.post(
        f"{UPLOAD_URL}?uploadType=multipart&fields=id,name,webViewLink",
        headers={"Authorization": f"Bearer {access_token}"},
        files=files,
        timeout=120,
    )
    resp.raise_for_status()
    return resp.json()


def list_reports(access_token: str, page_size: int = 50, name_query: str = "") -> list:
    """List Google Sheets the app has created in this user's Drive, newest first.

    With the drive.file scope, this only returns files the app created.
    name_query, if given, keeps only sheets whose name contains that text.
    """
    q = f"mimeType='{SHEET_MIME}' and trashed=false"
    if name_query.strip():
        safe = name_query.strip().replace("\\", "\\\\").replace("'", "\\'")
        q += f" and name contains '{safe}'"
    resp = requests.get(
        FILES_URL,
        headers={"Authorization": f"Bearer {access_token}"},
        params={
            "q": q,
            "orderBy": "modifiedTime desc",
            "pageSize": page_size,
            "fields": "files(id,name,modifiedTime,webViewLink)",
        },
        timeout=30,
    )
    resp.raise_for_status()
    return resp.json().get("files", [])


def export_as_xlsx(access_token: str, file_id: str) -> bytes:
    """Download a Google Sheet as an .xlsx file."""
    resp = requests.get(
        f"{FILES_URL}/{file_id}/export",
        headers={"Authorization": f"Bearer {access_token}"},
        params={"mimeType": XLSX_MIME},
        timeout=120,
    )
    resp.raise_for_status()
    return resp.content


def download_picked_file(access_token: str, file_id: str, mime_type: str) -> bytes:
    """Download a file the user picked with Google Picker, as .xlsx bytes.

    Google Sheets are exported to .xlsx. Uploaded .xlsx files are downloaded as-is.
    Picker grants the app access to the picked file under drive.file.
    """
    headers = {"Authorization": f"Bearer {access_token}"}
    if mime_type == SHEET_MIME:
        return export_as_xlsx(access_token, file_id)
    resp = requests.get(f"{FILES_URL}/{file_id}", headers=headers, params={"alt": "media"}, timeout=120)
    resp.raise_for_status()
    return resp.content


def _json_bytes(obj) -> bytes:
    import json
    return json.dumps(obj).encode("utf-8")


def _with_expiry(tokens: dict) -> dict:
    tokens = dict(tokens)
    tokens["expires_at"] = time.time() + int(tokens.get("expires_in", 3600)) - 60
    return tokens
