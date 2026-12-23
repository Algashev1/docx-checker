from fastapi import APIRouter, Depends, HTTPException, Query
from fastapi.responses import FileResponse
from sqlalchemy.orm import Session
from starlette.background import BackgroundTask
import os
import shutil
import tempfile
import docx as docx_lib

from .. import models, schemas, security
from ..database import get_db
from ..docx_comments import build_commented_docx
from ..pdf_pagination import convert_docx_to_pdf
from ..rule_engine import run_checks, run_checks_no_rules

router = APIRouter(prefix="/api/checks", tags=["checks"])


def _paragraphs_with_issue_ids(parsed, issues_with_ids):
    """issues_with_ids: list of (issue_row) with .id and .paragraph_index"""
    by_para = {}
    for iss in issues_with_ids:
        if getattr(iss, "ignored", False):
            continue
        if iss.paragraph_index is not None and iss.paragraph_index >= 0:
            by_para.setdefault(iss.paragraph_index, []).append(iss.id)
    return [
        schemas.ParagraphOut(
            index=p["index"],
            text=p["text"],
            page_number=p["page_number"],
            is_heading=p["is_heading"],
            style_name=p["style_name"],
            issue_ids=by_para.get(p["index"], []),
            boxes=p.get("boxes", []),
        )
        for p in parsed
    ]


@router.post("", response_model=schemas.CheckRunDetailOut)
def create_check(
    payload: schemas.CheckRequest,
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    doc_row = db.query(models.Document).filter(models.Document.id == payload.document_id).first()
    if not doc_row:
        raise HTTPException(status_code=404, detail="Документ не найден")
    if doc_row.owner_id != current_user.id and current_user.role != "admin":
        raise HTTPException(status_code=403, detail="Нет доступа к этому документу")

    ruleset = db.query(models.RuleSet).filter(models.RuleSet.id == payload.ruleset_id).first()
    if not ruleset:
        raise HTTPException(status_code=404, detail="Набор правил не найден")

    try:
        document = docx_lib.Document(doc_row.stored_path)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Не удалось открыть документ: {exc}")

    enabled_rules = db.query(models.Rule).filter(
        models.Rule.rule_set_id == ruleset.id, models.Rule.is_enabled == True  # noqa: E712
    ).all()
    enabled_codes = {r.code for r in enabled_rules}

    if not enabled_rules:
        issues = run_checks_no_rules()
        parsed = doc_row.paragraphs_json or []
    else:
        issues, parsed = run_checks(
            document, enabled_codes, payload.excluded_pages,
            precomputed_paragraphs=doc_row.paragraphs_json,
            source_path=doc_row.stored_path,
            pdf_path=getattr(doc_row, "pdf_path", None),
        )

    summary = {"errors": 0, "warnings": 0, "info": 0}
    for iss in issues:
        if iss.severity == "error":
            summary["errors"] += 1
        elif iss.severity == "warning":
            summary["warnings"] += 1
        else:
            summary["info"] += 1

    result = "ok" if len(issues) == 0 else "has_issues"

    check_run = models.CheckRun(
        document_id=doc_row.id,
        ruleset_id=ruleset.id,
        requested_by=current_user.id,
        status="done",
        excluded_pages=payload.excluded_pages or [],
        result=result,
        summary=summary,
    )
    db.add(check_run)
    db.flush()

    issue_rows = []
    for iss in issues:
        row = models.Issue(
            check_run_id=check_run.id,
            rule_code=iss.rule_code,
            severity=iss.severity,
            message=iss.message,
            paragraph_index=iss.paragraph_index,
            page_number=iss.page_number,
            excerpt=iss.excerpt,
        )
        db.add(row)
        issue_rows.append(row)

    db.commit()
    db.refresh(check_run)
    for row in issue_rows:
        db.refresh(row)

    paragraphs_out = _paragraphs_with_issue_ids(parsed, issue_rows)

    return schemas.CheckRunDetailOut(
        check_run=schemas.CheckRunOut.model_validate(check_run),
        issues=[schemas.IssueOut.model_validate(r) for r in issue_rows],
        paragraphs=paragraphs_out,
        document_filename=doc_row.original_filename,
        ruleset_name=ruleset.name,
        document_pagination_method=doc_row.pagination_method,
    )


@router.get("", response_model=list[schemas.CheckHistoryItemOut])
def list_checks(
    all: bool = Query(False),
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    query = db.query(models.CheckRun)
    if not (all and current_user.role == "admin"):
        query = query.filter(models.CheckRun.requested_by == current_user.id)
    runs = query.order_by(models.CheckRun.created_at.desc()).all()

    result = []
    for run in runs:
        doc = db.query(models.Document).filter(models.Document.id == run.document_id).first()
        ruleset = db.query(models.RuleSet).filter(models.RuleSet.id == run.ruleset_id).first()
        requester = db.query(models.User).filter(models.User.id == run.requested_by).first()
        result.append(schemas.CheckHistoryItemOut(
            id=run.id,
            document_filename=doc.original_filename if doc else "?",
            ruleset_name=ruleset.name if ruleset else "?",
            result=run.result,
            summary=run.summary or {},
            created_at=run.created_at,
            requested_by_email=requester.email if requester else None,
        ))
    return result


@router.get("/{check_id}/commented-docx")
def download_commented_docx(
    check_id: int,
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    """Return a copy of the checked document with native Word comments."""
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
        raise HTTPException(status_code=400, detail="В этой проверке нет активных замечаний")

    rules = db.query(models.Rule).filter(models.Rule.rule_set_id == run.ruleset_id).all()
    rule_names = {rule.code: rule.name for rule in rules}

    fd, output_path = tempfile.mkstemp(prefix="commented_", suffix=".docx")
    os.close(fd)
    try:
        result = build_commented_docx(
            doc_row.stored_path,
            issue_rows,
            output_path,
            rule_names=rule_names,
        )
    except Exception as exc:
        if os.path.exists(output_path):
            os.remove(output_path)
        raise HTTPException(status_code=500, detail=f"Не удалось собрать документ с комментариями: {exc}")

    if result["comments"] == 0:
        os.remove(output_path)
        raise HTTPException(
            status_code=400,
            detail="Все замечания относятся к документу целиком; привязать комментарии к абзацам не удалось",
        )

    stem = os.path.splitext(doc_row.original_filename)[0]
    download_name = f"{stem}_с_замечаниями.docx"
    return FileResponse(
        output_path,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=download_name,
        headers={
            "X-Comments-Added": str(result["comments"]),
            "X-Issues-Skipped": str(result["skipped"]),
        },
        background=BackgroundTask(os.remove, output_path),
    )


@router.get("/{check_id}/commented-pdf")
def download_commented_pdf(
    check_id: int,
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    """Render the commented DOCX to PDF for an in-page WYSIWYG preview."""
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
        raise HTTPException(status_code=400, detail="В этой проверке нет активных замечаний")

    rules = db.query(models.Rule).filter(models.Rule.rule_set_id == run.ruleset_id).all()
    rule_names = {rule.code: rule.name for rule in rules}
    workdir = tempfile.mkdtemp(prefix="commented_preview_")
    docx_path = os.path.join(workdir, "preview.docx")
    try:
        build_commented_docx(
            doc_row.stored_path,
            issue_rows,
            docx_path,
            rule_names=rule_names,
        )
        pdf_path = convert_docx_to_pdf(docx_path, workdir)
        if not pdf_path:
            raise HTTPException(
                status_code=503,
                detail="LibreOffice недоступен: PDF-предпросмотр с комментариями не может быть построен.",
            )
    except HTTPException:
        shutil.rmtree(workdir, ignore_errors=True)
        raise
    except Exception as exc:
        shutil.rmtree(workdir, ignore_errors=True)
        raise HTTPException(
            status_code=500,
            detail=f"Не удалось построить PDF-предпросмотр: {exc}",
        )

    return FileResponse(
        pdf_path,
        media_type="application/pdf",
        filename=f"{os.path.splitext(doc_row.original_filename)[0]}_с_замечаниями.pdf",
        background=BackgroundTask(shutil.rmtree, workdir, True),
    )


def _check_detail(run: models.CheckRun, db: Session) -> schemas.CheckRunDetailOut:
    doc_row = db.query(models.Document).filter(models.Document.id == run.document_id).first()
    ruleset = db.query(models.RuleSet).filter(models.RuleSet.id == run.ruleset_id).first()
    issue_rows = db.query(models.Issue).filter(models.Issue.check_run_id == run.id).all()
    parsed = doc_row.paragraphs_json if doc_row else []
    paragraphs_out = _paragraphs_with_issue_ids(parsed, issue_rows)
    return schemas.CheckRunDetailOut(
        check_run=schemas.CheckRunOut.model_validate(run),
        issues=[schemas.IssueOut.model_validate(r) for r in issue_rows],
        paragraphs=paragraphs_out,
        document_filename=doc_row.original_filename if doc_row else "?",
        ruleset_name=ruleset.name if ruleset else "?",
        document_pagination_method=doc_row.pagination_method if doc_row else "heuristic",
    )


@router.get("/{check_id}", response_model=schemas.CheckRunDetailOut)
def get_check(
    check_id: int,
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    run = db.query(models.CheckRun).filter(models.CheckRun.id == check_id).first()
    if not run:
        raise HTTPException(status_code=404, detail="Проверка не найдена")
    if run.requested_by != current_user.id and current_user.role != "admin":
        raise HTTPException(status_code=403, detail="Нет доступа к этой проверке")
    return _check_detail(run, db)


@router.patch("/{check_id}/issues/{issue_id}", response_model=schemas.CheckRunDetailOut)
def set_issue_ignored(
    check_id: int,
    issue_id: int,
    payload: schemas.IssueIgnoreRequest,
    current_user: models.User = Depends(security.get_current_user),
    db: Session = Depends(get_db),
):
    run = db.query(models.CheckRun).filter(models.CheckRun.id == check_id).first()
    if not run:
        raise HTTPException(status_code=404, detail="Проверка не найдена")
    if run.requested_by != current_user.id and current_user.role != "admin":
        raise HTTPException(status_code=403, detail="Нет доступа к этой проверке")

    issue = db.query(models.Issue).filter(
        models.Issue.id == issue_id,
        models.Issue.check_run_id == run.id,
    ).first()
    if not issue:
        raise HTTPException(status_code=404, detail="Замечание не найдено")

    issue.ignored = payload.ignored
    issue.ignored_at = models.utcnow() if payload.ignored else None
    db.flush()

    active = db.query(models.Issue).filter(
        models.Issue.check_run_id == run.id,
        models.Issue.ignored.is_(False),
    ).all()
    summary = {"errors": 0, "warnings": 0, "info": 0}
    for active_issue in active:
        if active_issue.severity == "error":
            summary["errors"] += 1
        elif active_issue.severity == "warning":
            summary["warnings"] += 1
        else:
            summary["info"] += 1
    run.summary = summary
    run.result = "ok" if not active else "has_issues"
    db.commit()
    db.refresh(run)
    return _check_detail(run, db)
