import datetime
from typing import List, Optional, Any, Dict

from pydantic import BaseModel, EmailStr, Field


class RegisterRequest(BaseModel):
    email: EmailStr
    password: str
    full_name: str = ""


class LoginRequest(BaseModel):
    email: EmailStr
    password: str


class UserOut(BaseModel):
    id: int
    email: str
    full_name: str
    role: str
    is_active: bool

    class Config:
        from_attributes = True


class TokenResponse(BaseModel):
    access_token: str
    token_type: str = "bearer"
    user: UserOut


class RuleSetOut(BaseModel):
    id: int
    code: str
    name: str
    description: str

    class Config:
        from_attributes = True


class RuleOut(BaseModel):
    id: int
    rule_set_id: int
    code: str
    name: str
    description: str
    default_severity: str
    is_enabled: bool

    class Config:
        from_attributes = True


class RuleSetWithRulesOut(RuleSetOut):
    is_active: bool
    rules: List[RuleOut] = []


class RuleUpdateRequest(BaseModel):
    is_enabled: Optional[bool] = None
    default_severity: Optional[str] = None


class UserUpdateRequest(BaseModel):
    role: Optional[str] = None
    is_active: Optional[bool] = None


class ParagraphOut(BaseModel):
    index: int
    text: str
    page_number: int
    is_heading: bool
    style_name: str
    issue_ids: List[int] = []
    boxes: List[List[float]] = []


class DocumentOut(BaseModel):
    id: int
    original_filename: str
    uploaded_at: datetime.datetime
    page_count_approx: int
    pagination_method: str = "heuristic"
    paragraphs: List[ParagraphOut] = []

    class Config:
        from_attributes = True


class DocumentListItemOut(BaseModel):
    id: int
    original_filename: str
    uploaded_at: datetime.datetime
    page_count_approx: int
    pagination_method: str = "heuristic"
    owner_id: int

    class Config:
        from_attributes = True


class CheckRequest(BaseModel):
    document_id: int
    ruleset_id: int
    excluded_pages: List[int] = Field(default_factory=list)


class IssueOut(BaseModel):
    id: int
    rule_code: str
    severity: str
    message: str
    paragraph_index: int
    page_number: Optional[int]
    excerpt: str
    ignored: bool = False
    ignored_at: Optional[datetime.datetime] = None

    class Config:
        from_attributes = True


class IssueIgnoreRequest(BaseModel):
    ignored: bool = True


class GoogleImportRequest(BaseModel):
    file_id: str


class GoogleSaveRequest(BaseModel):
    folder_id: str


class CheckRunOut(BaseModel):
    id: int
    document_id: int
    ruleset_id: int
    status: str
    created_at: datetime.datetime
    excluded_pages: List[int]
    result: str
    summary: Dict[str, Any]

    class Config:
        from_attributes = True


class CheckRunDetailOut(BaseModel):
    check_run: CheckRunOut
    issues: List[IssueOut]
    paragraphs: List[ParagraphOut]
    document_filename: str
    ruleset_name: str
    document_pagination_method: str = "heuristic"


class CheckHistoryItemOut(BaseModel):
    id: int
    document_filename: str
    ruleset_name: str
    result: str
    summary: Dict[str, Any]
    created_at: datetime.datetime
    requested_by_email: Optional[str] = None
