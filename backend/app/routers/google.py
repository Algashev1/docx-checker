import datetime
import os
import re
import tempfile
import urllib.parse
import uuid

import docx as docx_lib
from fastapi import APIRouter, Depends, HTTPException, Query
from fastapi.responses import RedirectResponse
from jose import JWTError, jwt
from sqlalchemy.orm import Session

from .. import models, schemas, security
from ..config import (
    ALGORITHM,
    GOOGLE_DRIVE_SCOPE,
    GOOGLE_FRONTEND_REDIRECT,
    GOOGLE_REDIRECT_URI,
    GOOGLE_SHEETS_SCOPE,
    SECRET_KEY,
    STORAGE_DIR,
)
from ..database import get_db
from ..docx_comments import build_commented_docx
from ..docx_parser import compute_page_count, parse_paragraphs
from ..google_drive import (
    GoogleDriveError,
    build_auth_url,
    decrypt_token,
    download_file,
    encrypt_token,
    exchange_code,
    get_file,
    is_configured,
    list_files,
    refresh_access_token,
    upload_file,
    userinfo,
)
from ..pdf_pagination import try_accurate_pagination

router = APIRouter(prefix="/api/google", tags=["google"])


def _normalize_folder_id(value):
    value = (value or "").strip()
    if not value:
        return "root"
    match = re.search(r"/folders/([A-Za-z0-9_-]+)", value)
    if match:
        return match.group(1)
    return value


def _get_credential(db, user_id):
    return db.query(models.GoogleCredential).filter(
        models.GoogleCredential.user_id == user_id
    ).first()


def _save_credential(db, user_id, tokens, email=None):
    credential = _get_credential(db, user_id)
    refresh_token = tokens.get("refresh_token")
    if credential is None:
        if not refresh_token:
            raise HTTPException(
                status_code=400,
                detail="Google не вернул refresh_token; подключите диск заново с согласием на доступ.",
            )
        credential = models.GoogleCredential(
            user_id=user_id,
            refresh_token=encrypt_token(refresh_token),
        )
        db.add(credential)
    elif refresh_token:
        credential.refresh_token = encrypt_token(refresh_token)

    credential.access_token = encrypt_token(tokens["access_token"]) if tokens.get("access_token") else None
    expires_in = int(tokens.get("expires_in", 3600))
    credential.expires_at = models.utcnow() + datetime.timedelta(seconds=expires_in)
    if email:
        credential.email = email
    db.commit()


def _access_token(db, user_id):
    credential = _get_credential(db, user_id)
    if credential is None:
        raise HTTPException(status_code=400, detail="Google Диск не подключён")
    now = models.utcnow()
    if credential.access_token and credential.expires_at and credential.expires_at > now + datetime.timedelta(seconds=60):
        token = decrypt_token(credential.access_token)
        if token:
            return token
    refresh_token = decrypt_token(credential.refresh_token)
    if not refresh_token:
        raise HTTPException(status_code=400, detail="Не удалось прочитать токен Google; подключите диск заново")
    try:
        tokens = refresh_access_token(refresh_token)
    except GoogleDriveError as exc:
        raise HTTPException(status_code=400, detail=f"Google Диск: {exc}. Подключите диск заново.") from exc
    credential.access_token = encrypt_token(tokens["access_token"])
    credential.expires_at = now + datetime.timedelta(seconds=int(tokens.get("expires_in", 3600)))
    if tokens.get("refresh_token"):
        credential.refresh_token = encrypt_token(tokens["refresh_token"])
    db.commit()
    return tokens["access_token"]


def _frontend_redirect(status, message=""):
    params = {"google": status}
    if message:
        params["message"] = message
    return RedirectResponse(
        f"{GOOGLE_FRONTEND_REDIRECT}?{urllib.parse.urlencode(params)}",
        status_code=302,
    )


@router.get("/status")
def google_status(
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    credential = _get_credential(db, current_user.id)
    return {
        "configured": is_configured(),
        "connected": credential is not None,
        "email": credential.email if credential else None,
        "scope": f"{GOOGLE_DRIVE_SCOPE} {GOOGLE_SHEETS_SCOPE}",
        "redirect_uri": GOOGLE_REDIRECT_URI,
    }


@router.get("/oauth/start")
def google_oauth_start(
    current_user: models.User = Depends(security.get_current_user),
):
    if not is_configured():
        raise HTTPException(
            status_code=503,
            detail="Google Диск не настроен: задайте GOOGLE_CLIENT_ID и GOOGLE_CLIENT_SECRET.",
        )
    state = jwt.encode(
        {
            "sub": str(current_user.id),
            "exp": datetime.datetime.utcnow() + datetime.timedelta(minutes=15),
        },
        SECRET_KEY,
        algorithm=ALGORITHM,
    )
    return {"auth_url": build_auth_url(state)}


@router.get("/oauth/callback")
def google_oauth_callback(
    code: str = Query(""),
    state: str = Query(""),
    error: str = Query(""),
    db: Session = Depends(get_db),
):
    if error:
        return _frontend_redirect("error", error)
    if not code or not state:
        return _frontend_redirect("error", "Google не вернул код авторизации")
    try:
        payload = jwt.decode(state, SECRET_KEY, algorithms=[ALGORITHM])
        user_id = int(payload["sub"])
    except (JWTError, KeyError, TypeError, ValueError):
        return _frontend_redirect("error", "Ссылка авторизации устарела, попробуйте снова")
    user = db.query(models.User).filter(models.User.id == user_id).first()
    if not user:
        return _frontend_redirect("error", "Пользователь не найден")
    try:
        tokens = exchange_code(code)
    except GoogleDriveError as exc:
        return _frontend_redirect("error", str(exc))
    email = None
    try:
        email = userinfo(tokens["access_token"]).get("email")
    except GoogleDriveError:
        pass
    try:
        _save_credential(db, user.id, tokens, email=email)
    except HTTPException as exc:
        return _frontend_redirect("error", str(exc.detail))
    return _frontend_redirect("connected")


@router.delete("/disconnect")
def google_disconnect(
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    credential = _get_credential(db, current_user.id)
    if credential:
        db.delete(credential)
        db.commit()
    return {"connected": False}


@router.get("/files")
def google_files(
    folder_id: str = Query("root"),
    page_token: str = Query(""),
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    token = _access_token(db, current_user.id)
    folder = _normalize_folder_id(folder_id)
    try:
        files, next_page_token = list_files(token, folder, page_token or None)
    except GoogleDriveError as exc:
        raise HTTPException(status_code=400, detail=f"Google Диск: {exc}") from exc
    return {
        "folder_id": folder,
        "files": files,
        "next_page_token": next_page_token,
    }


@router.post("/import", response_model=schemas.DocumentOut)
def google_import(
    payload: schemas.GoogleImportRequest,
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    token = _access_token(db, current_user.id)
    try:
        file_info = get_file(token, payload.file_id)
    except GoogleDriveError as exc:
        raise HTTPException(status_code=400, detail=f"Google Диск: {exc}") from exc
    if file_info.get("mimeType") == "application/vnd.google-apps.folder":
        raise HTTPException(status_code=400, detail="Это папка, а не документ")
    filename = file_info.get("name") or "document.docx"
    if not filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Поддерживаются только файлы .docx")
    try:
        content = download_file(token, payload.file_id)
    except GoogleDriveError as exc:
        raise HTTPException(status_code=400, detail=f"Google Диск: {exc}") from exc
    if len(content) > 50 * 1024 * 1024:
        raise HTTPException(status_code=400, detail="Файл больше 50 МБ")

    user_dir = os.path.join(STORAGE_DIR, str(current_user.id))
    os.makedirs(user_dir, exist_ok=True)
    stored_name = f"{uuid.uuid4().hex}_{filename}"
    stored_path = os.path.join(user_dir, stored_name)
    with open(stored_path, "wb") as handle:
        handle.write(content)

    try:
        document = docx_lib.Document(stored_path)
        parsed = parse_paragraphs(document)
    except Exception as exc:
        os.remove(stored_path)
        raise HTTPException(status_code=400, detail=f"Не удалось разобрать .docx: {exc}") from exc

    pdf_target_path = os.path.splitext(stored_path)[0] + ".pdf"
    parsed, page_count, pagination_method, pdf_saved_path = try_accurate_pagination(
        stored_path, parsed, persist_pdf_path=pdf_target_path,
    )
    if page_count is None:
        page_count = compute_page_count(parsed)

    doc_row = models.Document(
        owner_id=current_user.id,
        original_filename=filename,
        stored_path=stored_path,
        page_count_approx=page_count,
        paragraphs_json=parsed,
        pagination_method=pagination_method,
        pdf_path=pdf_saved_path,
    )
    db.add(doc_row)
    db.commit()
    db.refresh(doc_row)

    return schemas.DocumentOut(
        id=doc_row.id,
        original_filename=doc_row.original_filename,
        uploaded_at=doc_row.uploaded_at,
        page_count_approx=doc_row.page_count_approx,
        pagination_method=doc_row.pagination_method,
        paragraphs=[
            schemas.ParagraphOut(
                index=item["index"],
                text=item["text"],
                page_number=item["page_number"],
                is_heading=item["is_heading"],
                style_name=item["style_name"],
                boxes=item.get("boxes", []),
            )
            for item in parsed
        ],
    )


@router.post("/checks/{check_id}/save")
def google_save_check(
    check_id: int,
    payload: schemas.GoogleSaveRequest,
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    run = db.query(models.CheckRun).filter(models.CheckRun.id == check_id).first()
    if not run:
        raise HTTPException(status_code=404, detail="Проверка не найдена")
    if run.requested_by != current_user.id and current_user.role != "admin":
        raise HTTPException(status_code=403, detail="Нет доступа к этой проверке")
    doc_row = db.query(models.Document).filter(models.Document.id == run.document_id).first()
    if not doc_row or not os.path.exists(doc_row.stored_path):
        raise HTTPException(status_code=404, detail="Исходный документ не найден")

    issue_rows = db.query(models.Issue).filter(
        models.Issue.check_run_id == run.id,
        models.Issue.ignored.is_(False),
    ).all()
    if not issue_rows:
        raise HTTPException(status_code=400, detail="Нет активных замечаний для сохранения")

    rules = db.query(models.Rule).filter(models.Rule.rule_set_id == run.ruleset_id).all()
    rule_names = {rule.code: rule.name for rule in rules}
    folder_id = _normalize_folder_id(payload.folder_id)
    if not folder_id:
        raise HTTPException(status_code=400, detail="Укажите папку Google Диска")

    fd, output_path = tempfile.mkstemp(prefix="drive_", suffix=".docx")
    os.close(fd)
    try:
        build_commented_docx(
            doc_row.stored_path,
            issue_rows,
            output_path,
            rule_names=rule_names,
        )
        with open(output_path, "rb") as handle:
            content = handle.read()
        filename = f"{os.path.splitext(doc_row.original_filename)[0]}_с_замечаниями.docx"
        token = _access_token(db, current_user.id)
        try:
            result = upload_file(token, folder_id, filename, content)
        except GoogleDriveError as exc:
            raise HTTPException(status_code=400, detail=f"Google Диск: {exc}") from exc
    finally:
        if os.path.exists(output_path):
            os.remove(output_path)

    return {
        "file_id": result.get("id"),
        "name": result.get("name", filename),
        "web_view_link": result.get("webViewLink"),
    }
