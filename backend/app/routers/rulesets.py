from fastapi import APIRouter, Depends
from sqlalchemy.orm import Session

from .. import models, schemas, security
from ..database import get_db

router = APIRouter(prefix="/api/rulesets", tags=["rulesets"])


@router.get("", response_model=list[schemas.RuleSetOut])
def list_rulesets(
    db: Session = Depends(get_db),
    current_user: models.User = Depends(security.get_current_user),
):
    rulesets = db.query(models.RuleSet).filter(models.RuleSet.is_active == True).all()  # noqa: E712
    return rulesets
