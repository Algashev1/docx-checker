import os
import uuid

from fastapi import APIRouter, Depends, HTTPException, UploadFile, File, Query
from fastapi.responses import FileResponse
from sqlalchemy.orm import Session
import docx as docx_lib

from .. import models, schemas, security
from ..database import get_db
from ..config import STORAGE_DIR
from ..docx_parser import parse_paragraphs, compute_page_count
from ..pdf_pagination import try_accurate_pagination

router = APIRouter(prefix="/api/documents", tags=["documents"])


def _paragraphs_to_out(parsed, issue_map=None):
    issue_map = issue_map or {}
    return [
        schemas.ParagraphOut(
            index=p["index"],
            text=p["text"],
            page_number=p["page_number"],
            is_heading=p["is_heading"],
            style_name=p["style_name"],
            issue_ids=issue_map.get(p["index"], []),
            boxes=p.get("boxes", []),
        )
        for p in parsed
    ]


@router.post("", response_model=schemas.DocumentOut)
async def upload_document(
    file: UploadFile = File(...),
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    filename = file.filename or "document.docx"
    ext = os.path.splitext(filename)[1].lower()
    if ext not in (".doc", ".docx"):
        raise HTTPException(status_code=400, detail="Поддерживаются только файлы .doc и .docx")

    user_dir = os.path.join(STORAGE_DIR, str(current_user.id))
    os.makedirs(user_dir, exist_ok=True)
    stored_name = f"{uuid.uuid4().hex}_{filename}"
    stored_path = os.path.join(user_dir, stored_name)

    content = await file.read()
    with open(stored_path, "wb") as f:
        f.write(content)

    if ext == ".doc":
        raise HTTPException(
            status_code=400,
            detail="Формат .doc не поддерживается для автоматического разбора, пожалуйста сохраните как .docx",
        )

    try:
        document = docx_lib.Document(stored_path)
        parsed = parse_paragraphs(document)
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"Не удалось разобрать документ .docx: {exc}",
        )

    # Try to get real, rendered page numbers (plus highlight boxes and a
    # persisted PDF for the WYSIWYG viewer) via LibreOffice; falls back to
    # the page/section-break heuristic from parse_paragraphs() if LibreOffice
    # isn't available or rendering fails for any reason.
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
        paragraphs=_paragraphs_to_out(parsed),
    )


@router.get("", response_model=list[schemas.DocumentListItemOut])
def list_documents(
    all: bool = Query(False),
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    query = db.query(models.Document)
    if not (all and current_user.role == "admin"):
        query = query.filter(models.Document.owner_id == current_user.id)
    docs = query.order_by(models.Document.uploaded_at.desc()).all()
    return docs


@router.get("/{doc_id}", response_model=schemas.DocumentOut)
def get_document(
    doc_id: int,
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    doc_row = db.query(models.Document).filter(models.Document.id == doc_id).first()
    if not doc_row:
        raise HTTPException(status_code=404, detail="Документ не найден")
    if doc_row.owner_id != current_user.id and current_user.role != "admin":
        raise HTTPException(status_code=403, detail="Нет доступа к этому документу")

    parsed = doc_row.paragraphs_json or []
    return schemas.DocumentOut(
        id=doc_row.id,
        original_filename=doc_row.original_filename,
        uploaded_at=doc_row.uploaded_at,
        page_count_approx=doc_row.page_count_approx,
        pagination_method=doc_row.pagination_method,
        paragraphs=_paragraphs_to_out(parsed),
    )


@router.get("/{doc_id}/pdf")
def get_document_pdf(
    doc_id: int,
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    doc_row = db.query(models.Document).filter(models.Document.id == doc_id).first()
    if not doc_row:
        raise HTTPException(status_code=404, detail="Документ не найден")
    if doc_row.owner_id != current_user.id and current_user.role != "admin":
        raise HTTPException(status_code=403, detail="Нет доступа к этому документу")

    if not doc_row.pdf_path or not os.path.exists(doc_row.pdf_path):
        raise HTTPException(status_code=404, detail="PDF-рендер недоступен для этого документа")

    return FileResponse(doc_row.pdf_path, media_type="application/pdf")
