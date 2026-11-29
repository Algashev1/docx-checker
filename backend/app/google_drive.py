"""Minimal Google Drive REST client for the Google Drive page.

No third-party Google SDK is required: OAuth token exchange and the Drive v3
REST calls are made with the standard library. Refresh tokens are encrypted
at rest with a key derived from GOST_CHECKER_SECRET_KEY.
"""

import base64
import hashlib
import json
import urllib.error
import urllib.parse
import urllib.request

from cryptography.fernet import Fernet, InvalidToken

from .config import (
    GOOGLE_CLIENT_ID,
    GOOGLE_CLIENT_SECRET,
    GOOGLE_DRIVE_SCOPE,
    GOOGLE_SHEETS_SCOPE,
    GOOGLE_REDIRECT_URI,
    SECRET_KEY,
)

AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth"
TOKEN_URL = "https://oauth2.googleapis.com/token"
DRIVE_API = "https://www.googleapis.com/drive/v3"
DRIVE_UPLOAD = "https://www.googleapis.com/upload/drive/v3/files"
USERINFO_URL = "https://www.googleapis.com/oauth2/v2/userinfo"


class GoogleDriveError(Exception):
    pass


def is_configured():
    return bool(GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET)


def _fernet():
    digest = hashlib.sha256(SECRET_KEY.encode("utf-8")).digest()
    return Fernet(base64.urlsafe_b64encode(digest))


def encrypt_token(value):
    return _fernet().encrypt(value.encode("utf-8")).decode("ascii")


def decrypt_token(value):
    if not value:
        return None
    try:
        return _fernet().decrypt(value.encode("ascii")).decode("utf-8")
    except (InvalidToken, ValueError):
        return None


def build_auth_url(state):
    params = {
        "client_id": GOOGLE_CLIENT_ID,
        "redirect_uri": GOOGLE_REDIRECT_URI,
        "response_type": "code",
        "scope": f"openid email {GOOGLE_DRIVE_SCOPE} {GOOGLE_SHEETS_SCOPE}",
        "access_type": "offline",
        "prompt": "consent",
        "include_granted_scopes": "true",
        "state": state,
    }
    return f"{AUTH_URL}?{urllib.parse.urlencode(params)}"


def _read_error(exc):
    try:
        payload = json.loads(exc.read().decode("utf-8", "ignore"))
        return payload.get("error_description") or payload.get("error") or str(exc)
    except Exception:
        return str(exc)


def _post_form(url, data):
    body = urllib.parse.urlencode(data).encode("utf-8")
    request = urllib.request.Request(
        url,
        data=body,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=60) as response:
            return json.loads(response.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        raise GoogleDriveError(_read_error(exc)) from exc
    except urllib.error.URLError as exc:
        raise GoogleDriveError(f"Нет связи с Google: {exc.reason}") from exc


def exchange_code(code):
    return _post_form(TOKEN_URL, {
        "code": code,
        "client_id": GOOGLE_CLIENT_ID,
        "client_secret": GOOGLE_CLIENT_SECRET,
        "redirect_uri": GOOGLE_REDIRECT_URI,
        "grant_type": "authorization_code",
    })


def refresh_access_token(refresh_token):
    return _post_form(TOKEN_URL, {
        "refresh_token": refresh_token,
        "client_id": GOOGLE_CLIENT_ID,
        "client_secret": GOOGLE_CLIENT_SECRET,
        "grant_type": "refresh_token",
    })


def _json_request(url, access_token, *, method="GET", data=None, content_type=None):
    headers = {"Authorization": f"Bearer {access_token}"}
    if content_type:
        headers["Content-Type"] = content_type
    request = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(request, timeout=60) as response:
            raw = response.read()
            return json.loads(raw.decode("utf-8")) if raw else {}
    except urllib.error.HTTPError as exc:
        raise GoogleDriveError(_read_error(exc)) from exc
    except urllib.error.URLError as exc:
        raise GoogleDriveError(f"Нет связи с Google: {exc.reason}") from exc


def userinfo(access_token):
    return _json_request(USERINFO_URL, access_token)


def get_file(access_token, file_id):
    fields = "id,name,mimeType,size,modifiedTime,webViewLink"
    url = f"{DRIVE_API}/files/{urllib.parse.quote(file_id)}?fields={urllib.parse.quote(fields)}"
    return _json_request(url, access_token)


def find_folder(access_token, parent_id, name):
    params = {
        "q": (
            f"'{parent_id}' in parents and trashed = false "
            f"and mimeType = 'application/vnd.google-apps.folder' "
            f"and name = '{name.replace(chr(39), chr(92) + chr(39))}'"
        ),
        "fields": "files(id,name)",
        "pageSize": "10",
    }
    url = f"{DRIVE_API}/files?{urllib.parse.urlencode(params)}"
    files = _json_request(url, access_token).get("files", [])
    return files[0] if files else None


def create_folder(access_token, parent_id, name):
    metadata = json.dumps({
        "name": name,
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [parent_id],
    }, ensure_ascii=False).encode("utf-8")
    fields = "id,name,webViewLink"
    url = f"{DRIVE_API}/files?fields={urllib.parse.quote(fields)}"
    return _json_request(
        url, access_token, method="POST", data=metadata,
        content_type="application/json; charset=UTF-8",
    )


def list_files(access_token, folder_id, page_token=None):
    params = {
        "q": f"'{folder_id}' in parents and trashed = false",
        "fields": "nextPageToken,files(id,name,mimeType,size,modifiedTime,webViewLink)",
        "orderBy": "folder,name",
        "pageSize": "100",
    }
    if page_token:
        params["pageToken"] = page_token
    url = f"{DRIVE_API}/files?{urllib.parse.urlencode(params)}"
    data = _json_request(url, access_token)
    return data.get("files", []), data.get("nextPageToken")


def download_file(access_token, file_id):
    url = f"{DRIVE_API}/files/{urllib.parse.quote(file_id)}?alt=media"
    request = urllib.request.Request(
        url, headers={"Authorization": f"Bearer {access_token}"}
    )
    try:
        with urllib.request.urlopen(request, timeout=120) as response:
            return response.read()
    except urllib.error.HTTPError as exc:
        raise GoogleDriveError(_read_error(exc)) from exc
    except urllib.error.URLError as exc:
        raise GoogleDriveError(f"Нет связи с Google: {exc.reason}") from exc


def upload_file(access_token, folder_id, filename, content):
    boundary = "----gost-checker-" + base64.urlsafe_b64encode(
        hashlib.sha256(filename.encode("utf-8") + content[:64]).digest()
    ).decode("ascii").rstrip("=")
    metadata = json.dumps({
        "name": filename,
        "parents": [folder_id],
    }, ensure_ascii=False).encode("utf-8")
    body = b"".join([
        b"--", boundary.encode("ascii"), b"\r\n",
        b"Content-Type: application/json; charset=UTF-8\r\n\r\n",
        metadata, b"\r\n",
        b"--", boundary.encode("ascii"), b"\r\n",
        b"Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document\r\n\r\n",
        content, b"\r\n",
        b"--", boundary.encode("ascii"), b"--\r\n",
    ])
    fields = "id,name,webViewLink"
    url = f"{DRIVE_UPLOAD}?uploadType=multipart&fields={urllib.parse.quote(fields)}"
    return _json_request(
        url, access_token, method="POST", data=body,
        content_type=f"multipart/related; boundary={boundary}",
    )
