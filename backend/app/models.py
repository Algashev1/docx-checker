import datetime

from sqlalchemy import (
    Column, Integer, String, Boolean, DateTime, ForeignKey, JSON, Text
)
from sqlalchemy.orm import relationship

from .database import Base


def utcnow():
    return datetime.datetime.utcnow()


class User(Base):
    __tablename__ = "users"

    id = Column(Integer, primary_key=True, index=True)
    email = Column(String, unique=True, index=True, nullable=False)
    password_hash = Column(String, nullable=False)
    full_name = Column(String, nullable=False, default="")
    role = Column(String, nullable=False, default="user")  # user | admin
    is_active = Column(Boolean, nullable=False, default=True)
    created_at = Column(DateTime, default=utcnow)

    documents = relationship("Document", back_populates="owner")


class RuleSet(Base):
    __tablename__ = "rule_sets"

    id = Column(Integer, primary_key=True, index=True)
    code = Column(String, unique=True, index=True, nullable=False)
    name = Column(String, nullable=False)
    description = Column(String, default="")
    is_active = Column(Boolean, nullable=False, default=True)

    rules = relationship("Rule", back_populates="rule_set", cascade="all, delete-orphan")


class Rule(Base):
    __tablename__ = "rules"

    id = Column(Integer, primary_key=True, index=True)
    rule_set_id = Column(Integer, ForeignKey("rule_sets.id"), nullable=False)
    code = Column(String, nullable=False)
    name = Column(String, nullable=False)
    description = Column(String, default="")
    default_severity = Column(String, nullable=False, default="warning")  # error|warning|info
    is_enabled = Column(Boolean, nullable=False, default=True)

    rule_set = relationship("RuleSet", back_populates="rules")


class Document(Base):
    __tablename__ = "documents"

    id = Column(Integer, primary_key=True, index=True)
    owner_id = Column(Integer, ForeignKey("users.id"), nullable=False)
    original_filename = Column(String, nullable=False)
    stored_path = Column(String, nullable=False)
    uploaded_at = Column(DateTime, default=utcnow)
    page_count_approx = Column(Integer, default=1)
    paragraphs_json = Column(JSON, default=list)  # cached parsed paragraphs
    pagination_method = Column(String, nullable=False, default="heuristic")  # "rendered" | "heuristic"
    pdf_path = Column(String, nullable=True)  # path to rendered PDF, if LibreOffice conversion succeeded

    owner = relationship("User", back_populates="documents")


class CheckRun(Base):
    __tablename__ = "check_runs"

    id = Column(Integer, primary_key=True, index=True)
    document_id = Column(Integer, ForeignKey("documents.id"), nullable=False)
    ruleset_id = Column(Integer, ForeignKey("rule_sets.id"), nullable=False)
    requested_by = Column(Integer, ForeignKey("users.id"), nullable=False)
    status = Column(String, nullable=False, default="done")  # done|failed
    created_at = Column(DateTime, default=utcnow)
    excluded_pages = Column(JSON, default=list)
    result = Column(String, nullable=False, default="ok")  # ok|has_issues
    summary = Column(JSON, default=dict)

    document = relationship("Document")
    ruleset = relationship("RuleSet")
    requester = relationship("User")
    issues = relationship("Issue", back_populates="check_run", cascade="all, delete-orphan")


class Issue(Base):
    __tablename__ = "issues"

    id = Column(Integer, primary_key=True, index=True)
    check_run_id = Column(Integer, ForeignKey("check_runs.id"), nullable=False)
    rule_code = Column(String, nullable=False)
    severity = Column(String, nullable=False)
    message = Column(Text, nullable=False)
    paragraph_index = Column(Integer, default=-1)
    page_number = Column(Integer, nullable=True)
    excerpt = Column(Text, default="")
    ignored = Column(Boolean, nullable=False, default=False, server_default="0")
    ignored_at = Column(DateTime, nullable=True)

    check_run = relationship("CheckRun", back_populates="issues")


class GoogleCredential(Base):
    __tablename__ = "google_credentials"

    id = Column(Integer, primary_key=True, index=True)
    user_id = Column(Integer, ForeignKey("users.id"), unique=True, nullable=False)
    refresh_token = Column(Text, nullable=False)
    access_token = Column(Text, nullable=True)
    expires_at = Column(DateTime, nullable=True)
    email = Column(String, nullable=True)
    connected_at = Column(DateTime, default=utcnow)
