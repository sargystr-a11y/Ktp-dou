import hashlib
import hmac
import os
import re
import secrets
import uuid
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Generator

import boto3
import requests
from botocore.exceptions import BotoCoreError, ClientError
from fastapi import APIRouter, Depends, File, Form, HTTPException, Request, Response, UploadFile
from fastapi.responses import StreamingResponse
from pydantic import BaseModel, EmailStr, Field
from sqlalchemy import Boolean, DateTime, ForeignKey, Integer, String, create_engine, select
from sqlalchemy.orm import DeclarativeBase, Mapped, Session, mapped_column, sessionmaker

router = APIRouter()
MAX_UPLOAD = 15 * 1024 * 1024
ALLOWED_EXTENSIONS = {".docx", ".pdf", ".txt", ".xlsx"}
OTP_TTL_MINUTES = 10
SESSION_TTL_DAYS = 30


def utcnow():
    return datetime.now(timezone.utc)


class Base(DeclarativeBase):
    pass


class User(Base):
    __tablename__ = "users"
    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=lambda: str(uuid.uuid4()))
    email: Mapped[str] = mapped_column(String(320), unique=True, index=True)
    email_verified_at: Mapped[datetime | None] = mapped_column(DateTime(timezone=True), nullable=True)
    preschool_name: Mapped[str] = mapped_column(String(240), default="")
    age_group: Mapped[str] = mapped_column(String(120), default="")
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)


class EmailCode(Base):
    __tablename__ = "email_codes"
    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=lambda: str(uuid.uuid4()))
    email: Mapped[str] = mapped_column(String(320), index=True)
    code_hash: Mapped[str] = mapped_column(String(64))
    expires_at: Mapped[datetime] = mapped_column(DateTime(timezone=True))
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)
    attempts: Mapped[int] = mapped_column(Integer, default=0)
    consumed: Mapped[bool] = mapped_column(Boolean, default=False)


class LoginSession(Base):
    __tablename__ = "login_sessions"
    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=lambda: str(uuid.uuid4()))
    user_id: Mapped[str] = mapped_column(ForeignKey("users.id", ondelete="CASCADE"), index=True)
    token_hash: Mapped[str] = mapped_column(String(64), unique=True, index=True)
    expires_at: Mapped[datetime] = mapped_column(DateTime(timezone=True))
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)


class UserDocument(Base):
    __tablename__ = "user_documents"
    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=lambda: str(uuid.uuid4()))
    user_id: Mapped[str] = mapped_column(ForeignKey("users.id", ondelete="CASCADE"), index=True)
    kind: Mapped[str] = mapped_column(String(32), index=True)
    original_name: Mapped[str] = mapped_column(String(255))
    content_type: Mapped[str] = mapped_column(String(160), default="application/octet-stream")
    size_bytes: Mapped[int] = mapped_column(Integer)
    object_key: Mapped[str] = mapped_column(String(600), unique=True)
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)


class GeneratedPlan(Base):
    __tablename__ = "generated_plans"
    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=lambda: str(uuid.uuid4()))
    user_id: Mapped[str] = mapped_column(ForeignKey("users.id", ondelete="CASCADE"), index=True)
    week_start: Mapped[datetime] = mapped_column(DateTime(timezone=True))
    theme: Mapped[str] = mapped_column(String(240))
    file_name: Mapped[str] = mapped_column(String(255))
    object_key: Mapped[str] = mapped_column(String(600), unique=True)
    created_at: Mapped[datetime] = mapped_column(DateTime(timezone=True), default=utcnow)


_engine = None
_SessionLocal = None


def get_session_factory():
    global _engine, _SessionLocal
    url = os.getenv("DATABASE_URL", "").strip()
    if not url:
        raise HTTPException(status_code=503, detail="База данных личных кабинетов ещё не настроена.")
    if url.startswith("postgres://"):
        url = "postgresql+psycopg://" + url[len("postgres://"):]
    elif url.startswith("postgresql://") and "+psycopg" not in url:
        url = url.replace("postgresql://", "postgresql+psycopg://", 1)
    if _SessionLocal is None:
        _engine = create_engine(url, pool_pre_ping=True, pool_size=3, max_overflow=2)
        _SessionLocal = sessionmaker(bind=_engine, autoflush=False, expire_on_commit=False)
    return _SessionLocal


def init_account_database():
    if os.getenv("DATABASE_URL"):
        get_session_factory()
        Base.metadata.create_all(_engine)


def db_session() -> Generator[Session, None, None]:
    db = get_session_factory()()
    try:
        yield db
    finally:
        db.close()


def normalize_email(value: str) -> str:
    email = value.strip().lower()
    if len(email) > 320 or not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        raise HTTPException(status_code=422, detail="Укажите корректный адрес электронной почты.")
    return email


def code_digest(email: str, code: str) -> str:
    pepper = os.getenv("OTP_PEPPER") or os.getenv("SESSION_SECRET", "")
    if len(pepper) < 32:
        raise HTTPException(status_code=503, detail="Не настроена защита кодов подтверждения.")
    return hmac.new(pepper.encode(), f"{email}:{code}".encode(), hashlib.sha256).hexdigest()


def send_verification_email(email: str, code: str):
    api_key = os.getenv("UNISENDER_GO_API_KEY")
    sender = os.getenv("UNISENDER_FROM_EMAIL")
    if not api_key or not sender:
        raise HTTPException(status_code=503, detail="Отправка писем ещё не настроена.")
    plain = f"Ваш код подтверждения для Планера ДОУ: {code}. Код действует 10 минут. Никому не сообщайте его."
    html = "<div style='font-family:Arial,sans-serif;color:#37302f'><h2>Планер ДОУ</h2><p>Ваш код подтверждения:</p><strong style='font-size:30px;letter-spacing:7px'>" + code + "</strong><p>Код действует 10 минут.</p></div>"
    try:
        response = requests.post(
            "https://goapi.unisender.ru/ru/transactional/api/v1/email/send.json",
            headers={"X-API-KEY": api_key, "Content-Type": "application/json", "Accept": "application/json"},
            json={"message": {
                "recipients": [{"email": email}],
                "subject": "Код подтверждения — Планер ДОУ",
                "from_email": sender,
                "from_name": os.getenv("UNISENDER_FROM_NAME", "Планер ДОУ"),
                "body": {"html": html, "plaintext": plain},
                "track_links": 0, "track_read": 0
            }},
            timeout=15,
        )
        response.raise_for_status()
        result = response.json()
        if result.get("status") == "error" or result.get("error"):
            raise RuntimeError("Mail provider rejected message")
    except (requests.RequestException, ValueError, RuntimeError):
        raise HTTPException(status_code=502, detail="Не удалось отправить письмо. Попробуйте позже.")


def s3_client():
    required = ["S3_BUCKET", "S3_ACCESS_KEY_ID", "S3_SECRET_ACCESS_KEY"]
    if any(not os.getenv(k) for k in required):
        raise HTTPException(status_code=503, detail="Файловое хранилище ещё не настроено.")
    return boto3.client(
        "s3",
        endpoint_url=os.getenv("S3_ENDPOINT", "https://storage.yandexcloud.net"),
        region_name=os.getenv("S3_REGION", "ru-central1"),
        aws_access_key_id=os.environ["S3_ACCESS_KEY_ID"],
        aws_secret_access_key=os.environ["S3_SECRET_ACCESS_KEY"],
    )


def require_user(request: Request, db: Session = Depends(db_session)) -> User:
    raw = request.cookies.get("planner_session")
    if not raw:
        raise HTTPException(status_code=401, detail="Войдите в личный кабинет.")
    digest = hashlib.sha256(raw.encode()).hexdigest()
    row = db.scalar(select(LoginSession).where(LoginSession.token_hash == digest, LoginSession.expires_at > utcnow()))
    user = db.get(User, row.user_id) if row else None
    if not user or not user.email_verified_at:
        raise HTTPException(status_code=401, detail="Сессия завершилась. Войдите снова.")
    return user


class EmailRequest(BaseModel):
    email: EmailStr


class VerifyRequest(BaseModel):
    email: EmailStr
    code: str = Field(min_length=6, max_length=6, pattern=r"^[0-9]{6}$")


class ProfileRequest(BaseModel):
    preschool_name: str = Field(default="", max_length=240)
    age_group: str = Field(default="", max_length=120)


@router.post("/api/auth/request-code")
def request_code(payload: EmailRequest, db: Session = Depends(db_session)):
    email = normalize_email(str(payload.email))
    latest = db.scalar(select(EmailCode).where(EmailCode.email == email).order_by(EmailCode.created_at.desc()))
    if latest and latest.created_at > utcnow() - timedelta(seconds=60):
        raise HTTPException(status_code=429, detail="Новый код можно запросить через минуту.")
    code = f"{secrets.randbelow(1_000_000):06d}"
    db.add(EmailCode(email=email, code_hash=code_digest(email, code), expires_at=utcnow() + timedelta(minutes=OTP_TTL_MINUTES)))
    db.commit()
    send_verification_email(email, code)
    return {"status": "sent", "message": "Код отправлен. Проверьте входящие и папку «Спам»."}


@router.post("/api/auth/verify-code")
def verify_code(payload: VerifyRequest, response: Response, db: Session = Depends(db_session)):
    email = normalize_email(str(payload.email))
    row = db.scalar(select(EmailCode).where(EmailCode.email == email, EmailCode.consumed.is_(False)).order_by(EmailCode.created_at.desc()))
    if not row or row.expires_at < utcnow() or row.attempts >= 5:
        raise HTTPException(status_code=400, detail="Код истёк или неверен. Запросите новый.")
    row.attempts += 1
    if not hmac.compare_digest(row.code_hash, code_digest(email, payload.code)):
        db.commit()
        raise HTTPException(status_code=400, detail="Неверный код. Проверьте письмо.")
    row.consumed = True
    user = db.scalar(select(User).where(User.email == email))
    if not user:
        user = User(email=email, email_verified_at=utcnow())
        db.add(user)
        db.flush()
    elif not user.email_verified_at:
        user.email_verified_at = utcnow()
    token = secrets.token_urlsafe(48)
    db.add(LoginSession(user_id=user.id, token_hash=hashlib.sha256(token.encode()).hexdigest(), expires_at=utcnow() + timedelta(days=SESSION_TTL_DAYS)))
    db.commit()
    response.set_cookie("planner_session", token, max_age=SESSION_TTL_DAYS * 86400, httponly=True,
                        secure=os.getenv("COOKIE_SECURE", "true").lower() == "true", samesite="lax", path="/")
    return {"status": "verified", "email": user.email}


@router.post("/api/auth/logout")
def logout(request: Request, response: Response, db: Session = Depends(db_session)):
    token = request.cookies.get("planner_session")
    if token:
        row = db.scalar(select(LoginSession).where(LoginSession.token_hash == hashlib.sha256(token.encode()).hexdigest()))
        if row:
            db.delete(row)
            db.commit()
    response.delete_cookie("planner_session", path="/", httponly=True, secure=True, samesite="lax")
    return {"status": "ok"}


@router.get("/api/auth/me")
def me(user: User = Depends(require_user)):
    return {"email": user.email, "preschool_name": user.preschool_name, "age_group": user.age_group, "email_verified": bool(user.email_verified_at)}


@router.put("/api/profile")
def update_profile(payload: ProfileRequest, db: Session = Depends(db_session), user: User = Depends(require_user)):
    user.preschool_name = payload.preschool_name.strip()
    user.age_group = payload.age_group.strip()
    db.commit()
    return {"status": "saved"}


@router.get("/api/documents")
def list_documents(db: Session = Depends(db_session), user: User = Depends(require_user)):
    rows = db.scalars(select(UserDocument).where(UserDocument.user_id == user.id).order_by(UserDocument.created_at.desc())).all()
    return [{"id": r.id, "kind": r.kind, "name": r.original_name, "size": r.size_bytes, "created_at": r.created_at.isoformat()} for r in rows]


@router.post("/api/documents")
async def upload_document(kind: str = Form(...), file: UploadFile = File(...), db: Session = Depends(db_session), user: User = Depends(require_user)):
    if kind not in {"template", "perspective", "games", "other"}:
        raise HTTPException(status_code=400, detail="Неизвестный тип документа.")
    suffix = Path(file.filename or "").suffix.lower()
    if suffix not in ALLOWED_EXTENSIONS:
        raise HTTPException(status_code=400, detail="Поддерживаются DOCX, текстовый PDF, TXT и XLSX.")
    data = await file.read(MAX_UPLOAD + 1)
    if not data or len(data) > MAX_UPLOAD:
        raise HTTPException(status_code=413, detail="Файл пустой или превышает 15 МБ.")
    key = f"users/{user.id}/documents/{uuid.uuid4()}{suffix}"
    try:
        s3_client().put_object(Bucket=os.environ["S3_BUCKET"], Key=key, Body=data,
                               ContentType=file.content_type or "application/octet-stream", ServerSideEncryption="AES256")
    except (BotoCoreError, ClientError):
        raise HTTPException(status_code=502, detail="Не удалось сохранить документ.")
    row = UserDocument(user_id=user.id, kind=kind, original_name=Path(file.filename or "document").name[:255],
                       content_type=file.content_type or "application/octet-stream", size_bytes=len(data), object_key=key)
    db.add(row)
    db.commit()
    return {"id": row.id, "kind": row.kind, "name": row.original_name, "size": row.size_bytes}


@router.get("/api/documents/{document_id}/download")
def download_document(document_id: str, db: Session = Depends(db_session), user: User = Depends(require_user)):
    row = db.scalar(select(UserDocument).where(UserDocument.id == document_id, UserDocument.user_id == user.id))
    if not row:
        raise HTTPException(status_code=404, detail="Документ не найден.")
    try:
        obj = s3_client().get_object(Bucket=os.environ["S3_BUCKET"], Key=row.object_key)
        return StreamingResponse(obj["Body"], media_type=row.content_type,
                                 headers={"Content-Disposition": f'attachment; filename="{row.original_name}"'})
    except (BotoCoreError, ClientError):
        raise HTTPException(status_code=502, detail="Не удалось получить файл.")


@router.delete("/api/documents/{document_id}")
def delete_document(document_id: str, db: Session = Depends(db_session), user: User = Depends(require_user)):
    row = db.scalar(select(UserDocument).where(UserDocument.id == document_id, UserDocument.user_id == user.id))
    if not row:
        raise HTTPException(status_code=404, detail="Документ не найден.")
    try:
        s3_client().delete_object(Bucket=os.environ["S3_BUCKET"], Key=row.object_key)
    except (BotoCoreError, ClientError):
        raise HTTPException(status_code=502, detail="Не удалось удалить файл.")
    db.delete(row)
    db.commit()
    return {"status": "deleted"}


@router.get("/api/plans")
def list_plans(db: Session = Depends(db_session), user: User = Depends(require_user)):
    rows = db.scalars(select(GeneratedPlan).where(GeneratedPlan.user_id == user.id).order_by(GeneratedPlan.created_at.desc())).all()
    return [{"id": r.id, "week_start": r.week_start.isoformat(), "theme": r.theme, "file_name": r.file_name, "created_at": r.created_at.isoformat()} for r in rows]


@router.get("/api/plans/{plan_id}/download")
def download_plan(plan_id: str, db: Session = Depends(db_session), user: User = Depends(require_user)):
    row = db.scalar(select(GeneratedPlan).where(GeneratedPlan.id == plan_id, GeneratedPlan.user_id == user.id))
    if not row:
        raise HTTPException(status_code=404, detail="План не найден.")
    try:
        obj = s3_client().get_object(Bucket=os.environ["S3_BUCKET"], Key=row.object_key)
        return StreamingResponse(obj["Body"], media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                 headers={"Content-Disposition": f'attachment; filename="{row.file_name}"'})
    except (BotoCoreError, ClientError):
        raise HTTPException(status_code=502, detail="Не удалось получить документ.")
