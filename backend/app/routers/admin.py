from fastapi import APIRouter, Depends, HTTPException
from sqlalchemy.orm import Session

from .. import models, schemas, security
from ..database import get_db

router = APIRouter(prefix="/api/admin", tags=["admin"])


@router.get("/users", response_model=list[schemas.UserOut])
def list_users(
    db: Session = Depends(get_db),
    _admin: models.User = Depends(security.require_admin),
):
    return db.query(models.User).order_by(models.User.id).all()


@router.patch("/users/{user_id}", response_model=schemas.UserOut)
def update_user(
    user_id: int,
    payload: schemas.UserUpdateRequest,
    db: Session = Depends(get_db),
    admin: models.User = Depends(security.require_admin),
):
    user = db.query(models.User).filter(models.User.id == user_id).first()
    if not user:
        raise HTTPException(status_code=404, detail="Пользователь не найден")

    if payload.role is not None:
        if payload.role not in ("user", "admin"):
            raise HTTPException(status_code=400, detail="Недопустимая роль")
        if user.id == admin.id and payload.role != "admin":
            raise HTTPException(status_code=400, detail="Нельзя снять права администратора с самого себя")
        user.role = payload.role

    if payload.is_active is not None:
        if user.id == admin.id and not payload.is_active:
            raise HTTPException(status_code=400, detail="Нельзя отключить собственную учетную запись")
        user.is_active = payload.is_active

    db.commit()
    db.refresh(user)
    return user


@router.get("/rulesets", response_model=list[schemas.RuleSetWithRulesOut])
def list_rulesets_admin(
    db: Session = Depends(get_db),
    _admin: models.User = Depends(security.require_admin),
):
    return db.query(models.RuleSet).order_by(models.RuleSet.id).all()


@router.patch("/rules/{rule_id}", response_model=schemas.RuleOut)
def update_rule(
    rule_id: int,
    payload: schemas.RuleUpdateRequest,
    db: Session = Depends(get_db),
    _admin: models.User = Depends(security.require_admin),
):
    rule = db.query(models.Rule).filter(models.Rule.id == rule_id).first()
    if not rule:
        raise HTTPException(status_code=404, detail="Правило не найдено")

    if payload.is_enabled is not None:
        rule.is_enabled = payload.is_enabled
    if payload.default_severity is not None:
        if payload.default_severity not in ("error", "warning", "info"):
            raise HTTPException(status_code=400, detail="Недопустимая серьёзность")
        rule.default_severity = payload.default_severity

    db.commit()
    db.refresh(rule)
    return rule
