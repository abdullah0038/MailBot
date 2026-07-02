"""
Mail Market Bot — Complete Version
Features: PostgreSQL, Payment System, Colorful Buttons, Custom Emoji,
          Owner/Admin system, Mail refresh + OTP, Deposit flow with admin approval
"""

from __future__ import annotations

import asyncio
import email as email_lib
import imaplib
import io
import logging
import math
import os
import re
import time
from datetime import datetime
from typing import Optional, Sequence

import openpyxl
from aiogram import BaseMiddleware, Bot, Dispatcher, F, Router
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.filters import BaseFilter, Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    CallbackQuery, Document, InlineKeyboardButton,
    InlineKeyboardMarkup, KeyboardButton, Message,
    ReplyKeyboardMarkup, Update,
)
from aiogram.utils.keyboard import InlineKeyboardBuilder, ReplyKeyboardBuilder
from dotenv import load_dotenv
from sqlalchemy import (
    BigInteger, Boolean, Column, DateTime, Float,
    ForeignKey, Integer, String, Text, UniqueConstraint, func, select,
)
from sqlalchemy.ext.asyncio import AsyncSession, async_sessionmaker, create_async_engine
from sqlalchemy.orm import DeclarativeBase, relationship
from sqlalchemy.pool import NullPool

load_dotenv()

# ══════════════════════════════════════════════════════════════════
#  CONFIG
# ══════════════════════════════════════════════════════════════════

def _require(key: str) -> str:
    val = os.getenv(key)
    if not val:
        raise RuntimeError(f"Missing required env var: {key}")
    return val

BOT_TOKEN: str = _require("BOT_TOKEN")
DATABASE_URL: str = os.getenv("DATABASE_URL", "")
SQLITE_PATH: str = os.getenv("SQLITE_PATH", "./mail_market.db")

_raw_admins = os.getenv("ADMIN_IDS", "")
INITIAL_ADMIN_IDS: list[int] = [
    int(x.strip()) for x in _raw_admins.split(",") if x.strip().isdigit()
]
_raw_owners = os.getenv("OWNER_IDS", "")
OWNER_IDS: list[int] = (
    [int(x.strip()) for x in _raw_owners.split(",") if x.strip().isdigit()]
    or INITIAL_ADMIN_IDS
)

SUPPORT_USERNAME: str = os.getenv("SUPPORT_USERNAME", "noxsms")
COOLDOWN_SECONDS: int = int(os.getenv("COOLDOWN_SECONDS", "3"))
LOG_LEVEL: str = os.getenv("LOG_LEVEL", "INFO").upper()
ADMIN_COMMAND: str = "/noxair"

logging.basicConfig(
    level=getattr(logging, LOG_LEVEL, logging.INFO),
    format="%(asctime)s | %(levelname)-8s | %(name)s: %(message)s",
)
logger = logging.getLogger("mail_market_bot")

# Default deposit info
DEFAULT_DEPOSIT_INFO = {
    "usdt":   {"label": "🪙 USDT (BEP-20)", "value": "0x9712169502c0b51fee2cf3ecb221037b29294b12"},
    "bkash":  {"label": "📱 Bkash",          "value": "01609287194"},
    "nagad":  {"label": "📱 Nagad",           "value": "01609287194"},
    "rocket": {"label": "📱 Rocket",          "value": "01603240486"},
}

def get_db_url() -> str:
    if DATABASE_URL:
        url = DATABASE_URL
        if url.startswith("postgres://"):
            url = url.replace("postgres://", "postgresql+asyncpg://", 1)
        elif url.startswith("postgresql://") and "asyncpg" not in url:
            url = url.replace("postgresql://", "postgresql+asyncpg://", 1)
        return url
    return f"sqlite+aiosqlite:///{SQLITE_PATH}"

# ══════════════════════════════════════════════════════════════════
#  DATABASE MODELS
# ══════════════════════════════════════════════════════════════════

class Base(DeclarativeBase):
    pass

class User(Base):
    __tablename__ = "users"
    user_id   = Column(BigInteger, primary_key=True, index=True)
    username  = Column(String(64), nullable=True)
    full_name = Column(String(128), nullable=True)
    balance   = Column(Float, default=0.0, nullable=False)
    join_date = Column(DateTime, default=datetime.utcnow, nullable=False)
    purchases = relationship("Account", back_populates="buyer", foreign_keys="Account.buyer_id")

class Service(Base):
    __tablename__ = "services"
    id           = Column(Integer, primary_key=True, autoincrement=True)
    mail_type    = Column(String(32), nullable=False)
    service_name = Column(String(64), nullable=False)
    price        = Column(Float, nullable=False, default=0.0)
    accounts     = relationship("Account", back_populates="service")
    __table_args__ = (UniqueConstraint("mail_type", "service_name", name="uq_service"),)

class Account(Base):
    __tablename__ = "accounts"
    id            = Column(Integer, primary_key=True, autoincrement=True)
    email         = Column(String(256), nullable=False)
    password      = Column(String(256), nullable=False)
    note          = Column(Text, nullable=True)
    mail_type     = Column(String(32), nullable=False)
    service_id    = Column(Integer, ForeignKey("services.id", ondelete="SET NULL"), nullable=True)
    status        = Column(String(16), default="available", nullable=False)
    buyer_id      = Column(BigInteger, ForeignKey("users.user_id", ondelete="SET NULL"), nullable=True)
    purchase_time = Column(DateTime, nullable=True)
    service       = relationship("Service", back_populates="accounts")
    buyer         = relationship("User", back_populates="purchases", foreign_keys=[buyer_id])

class Admin(Base):
    __tablename__ = "admins"
    admin_id = Column(BigInteger, primary_key=True)
    is_owner = Column(Boolean, default=False, nullable=False)

class Settings(Base):
    __tablename__ = "settings"
    key   = Column(String(64), primary_key=True)
    value = Column(Text, nullable=True)

class DepositRequest(Base):
    __tablename__ = "deposit_requests"
    id             = Column(Integer, primary_key=True, autoincrement=True)
    user_id        = Column(BigInteger, ForeignKey("users.user_id"), nullable=False)
    full_name      = Column(String(128), nullable=True)
    username       = Column(String(64), nullable=True)
    method         = Column(String(32), nullable=False)   # usdt / bkash / nagad / rocket
    amount         = Column(Float, nullable=False)
    txid           = Column(String(256), nullable=False)
    status         = Column(String(16), default="pending", nullable=False)  # pending/approved/rejected
    created_at     = Column(DateTime, default=datetime.utcnow, nullable=False)
    admin_msg_id   = Column(BigInteger, nullable=True)   # msg id in admin notification
    admin_chat_id  = Column(BigInteger, nullable=True)

# ── Engine ────────────────────────────────────────────────────────
_db_url = get_db_url()
_pool_cls = NullPool if "postgresql" in _db_url else None
engine = create_async_engine(
    _db_url, echo=False, pool_pre_ping=True,
    **({"poolclass": _pool_cls} if _pool_cls else {}),
)
AsyncSessionFactory: async_sessionmaker[AsyncSession] = async_sessionmaker(
    bind=engine, class_=AsyncSession,
    expire_on_commit=False, autoflush=False, autocommit=False,
)

async def init_db() -> None:
    async with engine.begin() as conn:
        await conn.run_sync(Base.metadata.create_all)

# ══════════════════════════════════════════════════════════════════
#  REPOSITORIES
# ══════════════════════════════════════════════════════════════════

class UserRepo:
    def __init__(self, s: AsyncSession): self.s = s

    async def get_or_create(self, user_id: int, username: Optional[str] = None, full_name: Optional[str] = None) -> User:
        user = await self.s.get(User, user_id)
        if user is None:
            user = User(user_id=user_id, username=username, full_name=full_name, balance=0.0)
            self.s.add(user)
            await self.s.commit()
            await self.s.refresh(user)
        else:
            changed = False
            if username and user.username != username:
                user.username = username; changed = True
            if full_name and user.full_name != full_name:
                user.full_name = full_name; changed = True
            if changed:
                await self.s.commit()
        return user

    async def get(self, user_id: int) -> Optional[User]:
        return await self.s.get(User, user_id)

    async def update_balance(self, user_id: int, delta: float) -> float:
        user = await self.s.get(User, user_id)
        if not user: raise ValueError(f"User {user_id} not found")
        user.balance = round(user.balance + delta, 6)
        await self.s.commit()
        return user.balance

    async def set_balance(self, user_id: int, amount: float) -> None:
        user = await self.s.get(User, user_id)
        if user:
            user.balance = round(amount, 6)
            await self.s.commit()

    async def count(self) -> int:
        r = await self.s.execute(select(func.count(User.user_id)))
        return r.scalar_one()

    async def all_ids(self) -> list[int]:
        r = await self.s.execute(select(User.user_id))
        return list(r.scalars().all())

    async def all_with_balance(self, offset: int = 0, limit: int = 20):
        cr = await self.s.execute(select(func.count(User.user_id)))
        total = cr.scalar_one()
        r = await self.s.execute(
            select(User).order_by(User.balance.desc()).offset(offset).limit(limit)
        )
        return r.scalars().all(), total


class ServiceRepo:
    def __init__(self, s: AsyncSession): self.s = s

    async def create(self, mail_type: str, name: str, price: float) -> Service:
        svc = Service(mail_type=mail_type, service_name=name, price=price)
        self.s.add(svc); await self.s.commit(); await self.s.refresh(svc)
        return svc

    async def get(self, sid: int) -> Optional[Service]:
        return await self.s.get(Service, sid)

    async def get_by_mail_type(self, mail_type: str) -> Sequence[Service]:
        r = await self.s.execute(
            select(Service).where(Service.mail_type == mail_type).order_by(Service.service_name)
        )
        return r.scalars().all()

    async def all(self) -> Sequence[Service]:
        r = await self.s.execute(select(Service).order_by(Service.mail_type, Service.service_name))
        return r.scalars().all()

    async def delete(self, sid: int) -> bool:
        svc = await self.s.get(Service, sid)
        if svc:
            await self.s.delete(svc); await self.s.commit(); return True
        return False

    async def update_price(self, sid: int, price: float) -> bool:
        svc = await self.s.get(Service, sid)
        if svc:
            svc.price = price; await self.s.commit(); return True
        return False

    async def stock_count(self, sid: int) -> int:
        r = await self.s.execute(
            select(func.count(Account.id)).where(Account.service_id == sid, Account.status == "available")
        )
        return r.scalar_one()


class AccountRepo:
    def __init__(self, s: AsyncSession): self.s = s

    async def bulk_insert(self, rows: list[dict], mail_type: str, service_id: int) -> int:
        objs = [
            Account(email=r["email"], password=r["password"], note=r.get("note"),
                    mail_type=mail_type, service_id=service_id, status="available")
            for r in rows
        ]
        self.s.add_all(objs); await self.s.commit()
        return len(objs)

    async def purchase(self, service_id: int, buyer_id: int) -> Optional[Account]:
        stmt = (
            select(Account)
            .where(Account.service_id == service_id, Account.status == "available")
            .order_by(Account.id).limit(1).with_for_update(skip_locked=True)
        )
        r = await self.s.execute(stmt)
        acc = r.scalar_one_or_none()
        if acc is None: return None
        acc.status = "sold"; acc.buyer_id = buyer_id; acc.purchase_time = datetime.utcnow()
        await self.s.commit(); await self.s.refresh(acc)
        return acc

    async def get_by_id(self, acc_id: int) -> Optional[Account]:
        return await self.s.get(Account, acc_id)

    async def get_user_purchases(self, user_id: int, offset: int = 0, limit: int = 5):
        cr = await self.s.execute(select(func.count(Account.id)).where(Account.buyer_id == user_id))
        total = cr.scalar_one()
        r = await self.s.execute(
            select(Account).where(Account.buyer_id == user_id)
            .order_by(Account.purchase_time.desc()).offset(offset).limit(limit)
        )
        return r.scalars().all(), total

    async def count_sold(self) -> int:
        r = await self.s.execute(select(func.count(Account.id)).where(Account.status == "sold"))
        return r.scalar_one()

    async def count_available(self) -> int:
        r = await self.s.execute(select(func.count(Account.id)).where(Account.status == "available"))
        return r.scalar_one()

    async def get_sold_accounts(self, offset: int = 0, limit: int = 20):
        cr = await self.s.execute(select(func.count(Account.id)).where(Account.status == "sold"))
        total = cr.scalar_one()
        r = await self.s.execute(
            select(Account).where(Account.status == "sold")
            .order_by(Account.purchase_time.desc()).offset(offset).limit(limit)
        )
        return r.scalars().all(), total


class AdminRepo:
    def __init__(self, s: AsyncSession): self.s = s

    async def is_admin(self, user_id: int) -> bool:
        return await self.s.get(Admin, user_id) is not None

    async def is_owner(self, user_id: int) -> bool:
        a = await self.s.get(Admin, user_id)
        return a is not None and a.is_owner

    async def add(self, user_id: int, is_owner: bool = False) -> None:
        a = await self.s.get(Admin, user_id)
        if a is None:
            self.s.add(Admin(admin_id=user_id, is_owner=is_owner))
        else:
            a.is_owner = is_owner
        await self.s.commit()

    async def remove(self, user_id: int) -> bool:
        a = await self.s.get(Admin, user_id)
        if a:
            await self.s.delete(a); await self.s.commit(); return True
        return False

    async def all_ids(self) -> list[int]:
        r = await self.s.execute(select(Admin.admin_id))
        return list(r.scalars().all())

    async def all_with_role(self):
        r = await self.s.execute(select(Admin))
        return r.scalars().all()


class SettingsRepo:
    def __init__(self, s: AsyncSession): self.s = s

    async def get(self, key: str, default: str = "") -> str:
        row = await self.s.get(Settings, key)
        return row.value if row else default

    async def set(self, key: str, value: str) -> None:
        row = await self.s.get(Settings, key)
        if row:
            row.value = value
        else:
            self.s.add(Settings(key=key, value=value))
        await self.s.commit()


class DepositRepo:
    def __init__(self, s: AsyncSession): self.s = s

    async def create(self, user_id: int, full_name: str, username: str,
                     method: str, amount: float, txid: str) -> DepositRequest:
        req = DepositRequest(
            user_id=user_id, full_name=full_name, username=username,
            method=method, amount=amount, txid=txid, status="pending",
        )
        self.s.add(req); await self.s.commit(); await self.s.refresh(req)
        return req

    async def get(self, req_id: int) -> Optional[DepositRequest]:
        return await self.s.get(DepositRequest, req_id)

    async def update_status(self, req_id: int, status: str) -> None:
        req = await self.s.get(DepositRequest, req_id)
        if req:
            req.status = status; await self.s.commit()

    async def set_admin_msg(self, req_id: int, msg_id: int, chat_id: int) -> None:
        req = await self.s.get(DepositRequest, req_id)
        if req:
            req.admin_msg_id = msg_id; req.admin_chat_id = chat_id
            await self.s.commit()

    async def pending_list(self, offset: int = 0, limit: int = 10):
        cr = await self.s.execute(
            select(func.count(DepositRequest.id)).where(DepositRequest.status == "pending")
        )
        total = cr.scalar_one()
        r = await self.s.execute(
            select(DepositRequest).where(DepositRequest.status == "pending")
            .order_by(DepositRequest.created_at.desc()).offset(offset).limit(limit)
        )
        return r.scalars().all(), total

    async def all_list(self, offset: int = 0, limit: int = 10):
        cr = await self.s.execute(select(func.count(DepositRequest.id)))
        total = cr.scalar_one()
        r = await self.s.execute(
            select(DepositRequest).order_by(DepositRequest.created_at.desc())
            .offset(offset).limit(limit)
        )
        return r.scalars().all(), total

# ══════════════════════════════════════════════════════════════════
#  MAIL / OTP
# ══════════════════════════════════════════════════════════════════

def _extract_otp(text: str) -> Optional[str]:
    patterns = [
        r'(?:code|otp|pin|verification)[:\s]+(\d{4,8})',
        r'(\d{4,8})(?:\s+is your)',
        r'\b(\d{6})\b',
        r'\b(\d{4})\b',
    ]
    for pat in patterns:
        m = re.search(pat, text, re.IGNORECASE)
        if m: return m.group(1)
    return None

def _imap_server(email_addr: str) -> tuple[str, int]:
    domain = email_addr.split("@")[-1].lower()
    mapping = {
        "gmail.com":   ("imap.gmail.com", 993),
        "hotmail.com": ("imap-mail.outlook.com", 993),
        "outlook.com": ("imap-mail.outlook.com", 993),
        "live.com":    ("imap-mail.outlook.com", 993),
        "msn.com":     ("imap-mail.outlook.com", 993),
    }
    return mapping.get(domain, (f"imap.{domain}", 993))

async def fetch_latest_emails(email_addr: str, password: str, count: int = 3) -> list[dict]:
    def _fetch():
        host, port = _imap_server(email_addr)
        try:
            mail = imaplib.IMAP4_SSL(host, port, timeout=15)
            mail.login(email_addr, password)
            mail.select("INBOX")
            _, data = mail.search(None, "ALL")
            ids = data[0].split()
            if not ids: return []
            latest = list(reversed(ids[-count:]))
            results = []
            for mid in latest:
                _, msg_data = mail.fetch(mid, "(RFC822)")
                msg = email_lib.message_from_bytes(msg_data[0][1])
                from email.header import decode_header
                raw_s, enc = decode_header(msg["Subject"] or "No Subject")[0]
                subject = raw_s.decode(enc or "utf-8", errors="replace") if isinstance(raw_s, bytes) else raw_s
                sender = msg.get("From", "Unknown")
                body = ""
                if msg.is_multipart():
                    for part in msg.walk():
                        if part.get_content_type() == "text/plain":
                            body = part.get_payload(decode=True).decode("utf-8", errors="ignore"); break
                else:
                    body = msg.get_payload(decode=True).decode("utf-8", errors="ignore")
                otp = _extract_otp(body) or _extract_otp(subject)
                results.append({"subject": subject[:90], "sender": sender[:70], "otp": otp})
            mail.logout()
            return results
        except Exception as e:
            return [{"error": str(e)}]
    return await asyncio.get_event_loop().run_in_executor(None, _fetch)

def parse_xlsx(file_data: bytes) -> list[dict]:
    wb = openpyxl.load_workbook(io.BytesIO(file_data), read_only=True, data_only=True)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(values_only=True):
        if not row: continue
        email    = str(row[0]).strip() if row[0] else ""
        password = str(row[1]).strip() if len(row) > 1 and row[1] else ""
        note     = str(row[2]).strip() if len(row) > 2 and row[2] else ""
        if not email or not password: continue
        if email.lower() in ("email", "e-mail", "mail"): continue
        rows.append({"email": email, "password": password, "note": note or None})
    wb.close()
    return rows

# ══════════════════════════════════════════════════════════════════
#  HELPERS
# ══════════════════════════════════════════════════════════════════

MAIL_LABELS = {"gmail": "📨 Gmail", "hotmail": "📧 Hotmail/Outlook"}

def mail_label(mt: str) -> str:
    return MAIL_LABELS.get(mt.lower(), mt.capitalize())

def total_pages(total: int, per_page: int) -> int:
    return max(1, math.ceil(total / per_page))

def format_delivery(acc: Account, svc: Optional[Service] = None) -> str:
    return (
        f"✅ <b>Purchase Successful!</b>\n\n"
        f"📌 Service: <b>{svc.service_name if svc else '—'}</b>  |  {mail_label(acc.mail_type)}\n\n"
        f"📧 Email:\n<code>{acc.email}</code>\n\n"
        f"🔑 Password:\n<code>{acc.password}</code>\n\n"
        f"📝 Note: <code>{acc.note or '—'}</code>\n\n"
        f"📬 <i>Tap below to check your inbox!</i>"
    )

def format_history(acc: Account, idx: int) -> str:
    date = acc.purchase_time.strftime("%Y-%m-%d %H:%M") if acc.purchase_time else "—"
    svc  = acc.service.service_name if acc.service else "—"
    return (
        f"<b>#{idx}  {svc}</b>  [{mail_label(acc.mail_type)}]\n"
        f"📧 <code>{acc.email}</code>\n"
        f"🔑 <code>{acc.password}</code>\n"
        f"📝 <code>{acc.note or '—'}</code>\n"
        f"🕐 {date}"
    )

METHOD_EMOJI = {
    "usdt":   "🪙",
    "bkash":  "📱",
    "nagad":  "📱",
    "rocket": "📱",
}

# ══════════════════════════════════════════════════════════════════
#  FSM STATES
# ══════════════════════════════════════════════════════════════════

class BuyFlow(StatesGroup):
    selecting_mail_type = State()
    selecting_service   = State()
    confirming          = State()

class DepositFlow(StatesGroup):
    selecting_method = State()
    entering_amount  = State()
    entering_txid    = State()

class AdminStates(StatesGroup):
    add_service_mail_type = State()
    add_service_name      = State()
    add_service_price     = State()
    delete_service_select = State()
    change_price_select   = State()
    change_price_value    = State()
    upload_service        = State()
    upload_xlsx           = State()
    broadcast_message     = State()
    add_admin_id          = State()
    add_owner_id          = State()
    remove_admin_select   = State()
    set_balance_user      = State()
    set_balance_amount    = State()
    edit_deposit_method   = State()
    edit_deposit_value    = State()
    approve_balance       = State()

# ══════════════════════════════════════════════════════════════════
#  FILTERS & MIDDLEWARE
# ══════════════════════════════════════════════════════════════════

class IsAdmin(BaseFilter):
    async def __call__(self, event: Message | CallbackQuery, session: AsyncSession) -> bool:
        uid = event.from_user.id if event.from_user else None
        return uid is not None and await AdminRepo(session).is_admin(uid)

class DbSessionMiddleware(BaseMiddleware):
    async def __call__(self, handler, event, data):
        async with AsyncSessionFactory() as session:
            data["session"] = session
            return await handler(event, data)

class AntiSpamMiddleware(BaseMiddleware):
    def __init__(self): self._last: dict[int, float] = {}
    async def __call__(self, handler, event: Update, data):
        user = data.get("event_from_user")
        if user and COOLDOWN_SECONDS > 0:
            now = time.monotonic()
            if now - self._last.get(user.id, 0) < COOLDOWN_SECONDS:
                return
            self._last[user.id] = now
        return await handler(event, data)

# ══════════════════════════════════════════════════════════════════
#  KEYBOARDS
# ══════════════════════════════════════════════════════════════════

def main_menu_kb() -> ReplyKeyboardMarkup:
    b = ReplyKeyboardBuilder()
    b.row(KeyboardButton(text="🛒 BUY MAIL"),   KeyboardButton(text="📦 MY ACCOUNTS"))
    b.row(KeyboardButton(text="💰 BALANCE"),     KeyboardButton(text="💳 DEPOSIT"))
    b.row(KeyboardButton(text="🆘 SUPPORT"))
    return b.as_markup(resize_keyboard=True)

def mail_type_kb() -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    b.button(text="📧 Hotmail / Outlook", callback_data="buy:hotmail")
    b.button(text="📨 Gmail",             callback_data="buy:gmail")
    b.button(text="❌ Cancel",            callback_data="back:main")
    b.adjust(1)
    return b.as_markup()

def services_kb(services: Sequence[Service]) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    for svc in services:
        b.button(text=f"📌 {svc.service_name}  —  ${svc.price:.2f}", callback_data=f"service:{svc.id}")
    b.button(text="⬅️ Back", callback_data="buy:back_mail")
    b.adjust(1)
    return b.as_markup()

def confirm_kb(service_id: int) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    b.button(text="✅ Confirm Purchase", callback_data=f"confirm:{service_id}")
    b.button(text="❌ Cancel",           callback_data="back:main")
    b.adjust(1)
    return b.as_markup()

def inbox_kb(acc_id: int) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    b.button(text="🔄 Refresh Inbox", callback_data=f"inbox:{acc_id}")
    b.adjust(1)
    return b.as_markup()

def otp_kb(otp: str, acc_id: int) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    b.button(text=f"📋 Copy OTP: {otp}", callback_data=f"copyotp:{otp}")
    b.button(text="🔄 Refresh Again",    callback_data=f"inbox:{acc_id}")
    b.adjust(1)
    return b.as_markup()

def accounts_page_kb(page: int, tp: int) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton(text="⬅️ Prev", callback_data=f"myacc:{page-1}"))
    nav.append(InlineKeyboardButton(text=f"{page+1}/{tp}", callback_data="noop"))
    if page < tp - 1:
        nav.append(InlineKeyboardButton(text="Next ➡️", callback_data=f"myacc:{page+1}"))
    b.row(*nav)
    return b.as_markup()

# ── Deposit Keyboards ─────────────────────────────────────────────

def deposit_method_kb(methods: dict) -> InlineKeyboardMarkup:
    """Colorful payment method buttons"""
    b = InlineKeyboardBuilder()
    for key, info in methods.items():
        b.button(text=f"{info['label']}", callback_data=f"dep_method:{key}")
    b.button(text="❌ Cancel", callback_data="back:main")
    b.adjust(2)
    return b.as_markup()

def deposit_confirm_kb(req_id: int) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    b.button(text="✅ Submit Payment", callback_data=f"dep_submit:{req_id}")
    b.button(text="❌ Cancel",         callback_data="back:main")
    b.adjust(1)
    return b.as_markup()

def admin_deposit_action_kb(req_id: int) -> InlineKeyboardMarkup:
    """Admin approve/reject buttons for deposit request"""
    b = InlineKeyboardBuilder()
    b.button(text="✅ Approve",        callback_data=f"dep_approve:{req_id}")
    b.button(text="❌ Reject",         callback_data=f"dep_reject:{req_id}")
    b.adjust(2)
    return b.as_markup()

def admin_approve_skip_kb(req_id: int) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    b.button(text="⬅️ Cancel Approve", callback_data=f"dep_reject:{req_id}")
    b.adjust(1)
    return b.as_markup()

# ── Admin Keyboards ───────────────────────────────────────────────

def admin_panel_kb(is_owner: bool = False) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    b.button(text="➕ Add Service",     callback_data="admin:add_service")
    b.button(text="🗑 Delete Service",  callback_data="admin:delete_service")
    b.button(text="💲 Change Price",    callback_data="admin:change_price")
    b.button(text="📤 Upload XLSX",     callback_data="admin:upload_xlsx")
    b.button(text="📦 View Stock",      callback_data="admin:view_stock")
    b.button(text="💸 Sold Accounts",   callback_data="admin:sold_accounts")
    b.button(text="💳 Payment Info",    callback_data="admin:payment_info")
    b.button(text="👥 Users",           callback_data="admin:users:0")
    b.button(text="📢 Broadcast",       callback_data="admin:broadcast")
    b.button(text="✏️ Edit Deposit",    callback_data="admin:edit_deposit")
    b.button(text="💰 Set Balance",     callback_data="admin:set_balance")
    b.button(text="📊 Statistics",      callback_data="admin:user_stats")
    if is_owner:
        b.button(text="👑 Manage Admins", callback_data="admin:manage_admins")
    b.adjust(2)
    return b.as_markup()

def admin_back_kb() -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    b.button(text="⬅️ Back", callback_data="admin:back")
    return b.as_markup()

def admin_services_kb(services: Sequence[Service], action: str) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    for svc in services:
        b.button(
            text=f"[{svc.mail_type.upper()}] {svc.service_name} — ${svc.price:.2f}",
            callback_data=f"{action}:{svc.id}",
        )
    b.button(text="⬅️ Back", callback_data="admin:back")
    b.adjust(1)
    return b.as_markup()

def admin_mail_type_kb(action: str) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    b.button(text="📧 Hotmail / Outlook", callback_data=f"{action}:hotmail")
    b.button(text="📨 Gmail",             callback_data=f"{action}:gmail")
    b.button(text="⬅️ Back",              callback_data="admin:back")
    b.adjust(1)
    return b.as_markup()

def manage_admins_kb() -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    b.button(text="➕ Add Admin",    callback_data="admin:add_admin")
    b.button(text="🗑 Remove Admin", callback_data="admin:remove_admin")
    b.button(text="👑 Add Owner",    callback_data="admin:add_owner")
    b.button(text="⬅️ Back",        callback_data="admin:back")
    b.adjust(2)
    return b.as_markup()

def sold_page_kb(page: int, tp: int) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton(text="⬅️ Prev", callback_data=f"sold:{page-1}"))
    nav.append(InlineKeyboardButton(text=f"{page+1}/{tp}", callback_data="noop"))
    if page < tp - 1:
        nav.append(InlineKeyboardButton(text="Next ➡️", callback_data=f"sold:{page+1}"))
    b.row(*nav)
    b.row(InlineKeyboardButton(text="⬅️ Back", callback_data="admin:back"))
    return b.as_markup()

def payment_info_page_kb(page: int, tp: int) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton(text="⬅️ Prev", callback_data=f"payinfo:{page-1}"))
    nav.append(InlineKeyboardButton(text=f"{page+1}/{tp}", callback_data="noop"))
    if page < tp - 1:
        nav.append(InlineKeyboardButton(text="Next ➡️", callback_data=f"payinfo:{page+1}"))
    b.row(*nav)
    b.row(InlineKeyboardButton(text="⬅️ Back", callback_data="admin:back"))
    return b.as_markup()

def users_page_kb(page: int, tp: int) -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton(text="⬅️ Prev", callback_data=f"admin:users:{page-1}"))
    nav.append(InlineKeyboardButton(text=f"{page+1}/{tp}", callback_data="noop"))
    if page < tp - 1:
        nav.append(InlineKeyboardButton(text="Next ➡️", callback_data=f"admin:users:{page+1}"))
    b.row(*nav)
    b.row(InlineKeyboardButton(text="⬅️ Back", callback_data="admin:back"))
    return b.as_markup()

def edit_deposit_methods_kb() -> InlineKeyboardMarkup:
    b = InlineKeyboardBuilder()
    b.button(text="🪙 USDT Address",  callback_data="edit_dep:usdt")
    b.button(text="📱 Bkash Number",  callback_data="edit_dep:bkash")
    b.button(text="📱 Nagad Number",  callback_data="edit_dep:nagad")
    b.button(text="📱 Rocket Number", callback_data="edit_dep:rocket")
    b.button(text="⬅️ Back",          callback_data="admin:back")
    b.adjust(2)
    return b.as_markup()

# ══════════════════════════════════════════════════════════════════
#  ROUTERS
# ══════════════════════════════════════════════════════════════════

router       = Router()
admin_router = Router()
admin_router.message.filter(IsAdmin())
admin_router.callback_query.filter(IsAdmin())

PER_PAGE      = 5
SOLD_PER_PAGE = 10
PAY_PER_PAGE  = 8
USER_PER_PAGE = 15

# ══════════════════════════════════════════════════════════════════
#  USER HANDLERS
# ══════════════════════════════════════════════════════════════════

@router.message(CommandStart())
async def cmd_start(message: Message, session: AsyncSession, state: FSMContext):
    await state.clear()
    u = message.from_user
    full_name = f"{u.first_name} {u.last_name or ''}".strip()
    await UserRepo(session).get_or_create(u.id, u.username, full_name)
    is_admin = await AdminRepo(session).is_admin(u.id)
    kb = main_menu_kb()
    await message.answer(
        f"👋 <b>Mail Market Bot</b> এ স্বাগতম, {u.first_name}!\n\n"
        f"{'⚙️ আপনি Admin হিসেবে লগইন করেছেন।\n' if is_admin else ''}"
        f"নিচের মেনু থেকে অপশন বেছে নিন 👇",
        reply_markup=kb,
    )

# ── Balance ───────────────────────────────────────────────────────

@router.message(F.text == "💰 BALANCE")
async def cmd_balance(message: Message, session: AsyncSession):
    user = await UserRepo(session).get(message.from_user.id)
    bal  = user.balance if user else 0.0
    await message.answer(
        f"💰 <b>আপনার ব্যালেন্স</b>\n\n"
        f"💵 Current Balance: <b>${bal:.2f}</b>\n\n"
        f"<i>Balance add করতে 💳 DEPOSIT বাটন চাপুন।</i>"
    )

# ── Support ───────────────────────────────────────────────────────

@router.message(F.text == "🆘 SUPPORT")
async def cmd_support(message: Message):
    b = InlineKeyboardBuilder()
    b.button(text="💬 Contact Support", url=f"https://t.me/{SUPPORT_USERNAME}")
    await message.answer(
        f"🆘 <b>সাপোর্ট</b>\n\n"
        f"যেকোনো সমস্যায় আমাদের সাপোর্ট টিমে যোগাযোগ করুন:\n"
        f"👉 @{SUPPORT_USERNAME}",
        reply_markup=b.as_markup(),
        disable_web_page_preview=True,
    )

# ── Deposit Flow ──────────────────────────────────────────────────

async def _get_deposit_methods(session: AsyncSession) -> dict:
    """Get deposit methods from DB or use defaults"""
    repo    = SettingsRepo(session)
    methods = {}
    for key, default in DEFAULT_DEPOSIT_INFO.items():
        value = await repo.get(f"dep_{key}", default["value"])
        methods[key] = {"label": default["label"], "value": value}
    return methods

@router.message(F.text == "💳 DEPOSIT")
async def cmd_deposit(message: Message, session: AsyncSession, state: FSMContext):
    await state.clear()
    methods = await _get_deposit_methods(session)
    text = (
        "💳 <b>Deposit Money</b>\n\n"
        "✅ পেমেন্ট পদ্ধতি বেছে নিন:\n\n"
        "১) পেমেন্ট করুন নিচের যেকোনো method এ\n"
        "২) Transaction ID সেভ রাখুন\n"
        "৩) নিচে method বেছে amount ও TxID দিন\n\n"
        "⚠️ Wrong TxID দিলে balance add হবে না।"
    )
    await state.set_state(DepositFlow.selecting_method)
    await message.answer(text, reply_markup=deposit_method_kb(methods))

@router.callback_query(F.data.startswith("dep_method:"), DepositFlow.selecting_method)
async def deposit_method_selected(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    method  = cb.data.split(":")[1]
    methods = await _get_deposit_methods(session)
    info    = methods.get(method)
    if not info:
        await cb.answer("❌ Invalid method.", show_alert=True); return

    await state.update_data(method=method, method_label=info["label"], method_value=info["value"])

    emoji = METHOD_EMOJI.get(method, "💳")
    text  = (
        f"{emoji} <b>{info['label']}</b>\n\n"
        f"📋 Address / Number:\n"
        f"<code>{info['value']}</code>\n\n"
        f"⬆️ উপরের address/number এ পেমেন্ট করুন।\n\n"
        f"এখন আপনি কত <b>$USD</b> deposit করেছেন লিখুন:\n"
        f"<i>(Example: 5 or 10.50)</i>"
    )
    await state.set_state(DepositFlow.entering_amount)
    await cb.message.edit_text(text)
    await cb.answer()

@router.message(DepositFlow.entering_amount)
async def deposit_amount_entered(message: Message, state: FSMContext):
    try:
        amount = float(message.text.strip().replace(",", "."))
        if amount <= 0: raise ValueError
    except ValueError:
        await message.answer("❌ সঠিক amount লিখুন। (যেমন: 5 বা 10.50)")
        return
    await state.update_data(amount=amount)
    await state.set_state(DepositFlow.entering_txid)
    await message.answer(
        f"✅ Amount: <b>${amount:.2f}</b>\n\n"
        f"এখন Transaction ID / TxID লিখুন:\n"
        f"<i>(Payment এর পর যে ID পেয়েছেন সেটা)</i>"
    )

@router.message(DepositFlow.entering_txid)
async def deposit_txid_entered(message: Message, state: FSMContext, session: AsyncSession):
    txid = message.text.strip()
    if len(txid) < 3:
        await message.answer("❌ Valid Transaction ID দিন।"); return

    data      = await state.get_data()
    u         = message.from_user
    full_name = f"{u.first_name} {u.last_name or ''}".strip()

    # Save to DB
    req = await DepositRepo(session).create(
        user_id=u.id, full_name=full_name,
        username=u.username or "—",
        method=data["method"], amount=data["amount"], txid=txid,
    )
    await state.clear()

    # Notify all admins
    admin_ids = await AdminRepo(session).all_ids()
    bot       = message.bot
    emoji     = METHOD_EMOJI.get(data["method"], "💳")

    notif_text = (
        f"🔔 <b>নতুন Deposit Request!</b>\n\n"
        f"👤 Name: <b>{full_name}</b>\n"
        f"🆔 User ID: <code>{u.id}</code>\n"
        f"📛 Username: @{u.username or '—'}\n\n"
        f"{emoji} Method: <b>{data['method_label']}</b>\n"
        f"💵 Amount: <b>${data['amount']:.2f}</b>\n"
        f"🧾 TxID: <code>{txid}</code>\n\n"
        f"🕐 Time: {datetime.utcnow().strftime('%Y-%m-%d %H:%M')} UTC\n"
        f"📋 Request ID: <b>#{req.id}</b>"
    )

    first_admin_msg = None
    for aid in admin_ids:
        try:
            sent = await bot.send_message(
                aid, notif_text,
                reply_markup=admin_deposit_action_kb(req.id),
            )
            if first_admin_msg is None:
                first_admin_msg = sent
        except Exception:
            pass

    if first_admin_msg:
        await DepositRepo(session).set_admin_msg(
            req.id, first_admin_msg.message_id, first_admin_msg.chat.id
        )

    await message.answer(
        f"✅ <b>Deposit Request পাঠানো হয়েছে!</b>\n\n"
        f"📋 Request ID: <b>#{req.id}</b>\n"
        f"💵 Amount: <b>${data['amount']:.2f}</b>\n"
        f"🧾 TxID: <code>{txid}</code>\n\n"
        f"Admin verify করার পর আপনার balance add হবে।\n"
        f"সাহায্যের জন্য: @{SUPPORT_USERNAME}"
    )

# ── Buy Flow ──────────────────────────────────────────────────────

@router.message(F.text == "🛒 BUY MAIL")
async def buy_start(message: Message, state: FSMContext):
    await state.set_state(BuyFlow.selecting_mail_type)
    await message.answer("📬 <b>Mail type বেছে নিন:</b>", reply_markup=mail_type_kb())

@router.callback_query(F.data == "buy:back_mail")
async def buy_back_mail(cb: CallbackQuery, state: FSMContext):
    await state.set_state(BuyFlow.selecting_mail_type)
    await cb.message.edit_text("📬 <b>Mail type বেছে নিন:</b>", reply_markup=mail_type_kb())
    await cb.answer()

@router.callback_query(F.data.startswith("buy:"), BuyFlow.selecting_mail_type)
async def buy_mail_type(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    mt       = cb.data.split(":")[1]
    services = await ServiceRepo(session).get_by_mail_type(mt)
    if not services:
        await cb.answer("❌ এই mail type এ কোনো service নেই।", show_alert=True); return
    await state.update_data(mail_type=mt)
    await state.set_state(BuyFlow.selecting_service)
    await cb.message.edit_text(
        f"📌 <b>{mail_label(mt)}</b>\n\nService বেছে নিন:",
        reply_markup=services_kb(services),
    )
    await cb.answer()

@router.callback_query(F.data.startswith("service:"), BuyFlow.selecting_service)
async def buy_select_service(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    sid   = int(cb.data.split(":")[1])
    svc   = await ServiceRepo(session).get(sid)
    if not svc:
        await cb.answer("❌ Service পাওয়া যায়নি।", show_alert=True); return
    stock = await ServiceRepo(session).stock_count(sid)
    if stock == 0:
        await cb.answer("❌ Stock শেষ!", show_alert=True); return
    user  = await UserRepo(session).get(cb.from_user.id)
    bal   = user.balance if user else 0.0
    if bal < svc.price:
        await cb.answer(
            f"❌ ব্যালেন্স কম!\nদরকার: ${svc.price:.2f} | আপনার: ${bal:.2f}",
            show_alert=True,
        ); return
    await state.update_data(service_id=sid)
    await state.set_state(BuyFlow.confirming)
    await cb.message.edit_text(
        f"🛒 <b>Purchase নিশ্চিত করুন</b>\n\n"
        f"📌 Service: <b>{svc.service_name}</b>  [{mail_label(svc.mail_type)}]\n"
        f"💲 দাম: <b>${svc.price:.2f}</b>\n"
        f"📦 Stock: <b>{stock}</b>\n\n"
        f"আপনার ব্যালেন্স: <b>${bal:.2f}</b>",
        reply_markup=confirm_kb(sid),
    )
    await cb.answer()

@router.callback_query(F.data.startswith("confirm:"), BuyFlow.confirming)
async def buy_confirm(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    sid       = int(cb.data.split(":")[1])
    uid       = cb.from_user.id
    svc       = await ServiceRepo(session).get(sid)
    if not svc:
        await cb.answer("❌ Service আর নেই।", show_alert=True)
        await state.clear(); return
    user_repo = UserRepo(session)
    user      = await user_repo.get(uid)
    if not user or user.balance < svc.price:
        await cb.answer("❌ ব্যালেন্স কম!", show_alert=True); return
    await user_repo.update_balance(uid, -svc.price)
    acc = await AccountRepo(session).purchase(sid, uid)
    if acc is None:
        await user_repo.update_balance(uid, svc.price)
        await cb.answer("❌ Stock শেষ! ব্যালেন্স ফেরত দেওয়া হয়েছে।", show_alert=True)
        await state.clear(); return
    await state.clear()
    await cb.message.edit_text(format_delivery(acc, svc), reply_markup=inbox_kb(acc.id))
    await cb.answer("✅ Account delivered!")

@router.callback_query(F.data == "back:main")
async def back_main(cb: CallbackQuery, state: FSMContext):
    await state.clear()
    try: await cb.message.delete()
    except: pass
    await cb.answer()

# ── Inbox / Mail Check ────────────────────────────────────────────

@router.callback_query(F.data.startswith("inbox:"))
async def check_inbox(cb: CallbackQuery, session: AsyncSession):
    acc_id = int(cb.data.split(":")[1])
    acc    = await AccountRepo(session).get_by_id(acc_id)
    if not acc or acc.buyer_id != cb.from_user.id:
        await cb.answer("❌ Account পাওয়া যায়নি।", show_alert=True); return

    await cb.answer("📬 Inbox refresh হচ্ছে…")
    emails = await fetch_latest_emails(acc.email, acc.password, count=3)

    if not emails:
        await cb.message.edit_text(
            format_delivery(acc) + "\n\n📭 Inbox খালি।",
            reply_markup=inbox_kb(acc_id),
        ); return

    if "error" in emails[0]:
        hint = "\n💡 Gmail হলে App Password ব্যবহার করুন।" if "gmail" in acc.email.lower() else ""
        await cb.message.edit_text(
            format_delivery(acc) + f"\n\n❌ Error: <code>{emails[0]['error']}</code>{hint}",
            reply_markup=inbox_kb(acc_id),
        ); return

    lines     = [format_delivery(acc), "\n\n📬 <b>Latest Emails:</b>\n"]
    otp_found = None
    for i, em in enumerate(emails, 1):
        lines.append(f"<b>{i}.</b> 📨 {em['subject']}\n   From: {em['sender']}")
        if em.get("otp"):
            lines.append(f"   🔐 OTP: <code>{em['otp']}</code>")
            if not otp_found: otp_found = em["otp"]
        lines.append("")

    kb = otp_kb(otp_found, acc_id) if otp_found else inbox_kb(acc_id)
    await cb.message.edit_text("\n".join(lines), reply_markup=kb)

@router.callback_query(F.data.startswith("copyotp:"))
async def copy_otp(cb: CallbackQuery):
    otp = cb.data.split(":")[1]
    await cb.answer(f"✅ OTP: {otp}", show_alert=True)

# ── My Accounts ───────────────────────────────────────────────────

@router.message(F.text == "📦 MY ACCOUNTS")
async def my_accounts(message: Message, session: AsyncSession):
    await _show_accounts(message, session, 0)

@router.callback_query(F.data.startswith("myacc:"))
async def accounts_paginate(cb: CallbackQuery, session: AsyncSession):
    page = int(cb.data.split(":")[1])
    await _show_accounts(cb, session, page, edit=True)
    await cb.answer()

async def _show_accounts(target, session, page, edit=False):
    uid      = target.from_user.id
    accs, total = await AccountRepo(session).get_user_purchases(uid, offset=page * PER_PAGE, limit=PER_PAGE)
    if total == 0:
        text, kb = "📦 <b>My Accounts</b>\n\nএখনো কোনো account কেনেননি।", None
    else:
        tp    = total_pages(total, PER_PAGE)
        lines = [f"📦 <b>My Accounts</b>  (Page {page+1}/{tp})\n"]
        for i, acc in enumerate(accs, start=page * PER_PAGE + 1):
            lines.append(format_history(acc, i)); lines.append("")
        text, kb = "\n".join(lines), accounts_page_kb(page, tp)
    msg = target if isinstance(target, Message) else target.message
    fn  = msg.edit_text if edit else msg.answer
    await fn(text, reply_markup=kb)

@router.callback_query(F.data == "noop")
async def noop(cb: CallbackQuery): await cb.answer()

# ══════════════════════════════════════════════════════════════════
#  ADMIN — ACCESS VIA /noxair COMMAND
# ══════════════════════════════════════════════════════════════════

@admin_router.message(Command("noxair"))
async def admin_panel_cmd(message: Message, state: FSMContext, session: AsyncSession):
    await state.clear()
    is_owner = await AdminRepo(session).is_owner(message.from_user.id)
    await message.answer("⚙️ <b>Admin Panel</b>", reply_markup=admin_panel_kb(is_owner))

@admin_router.callback_query(F.data == "admin:back")
async def admin_back(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    await state.clear()
    is_owner = await AdminRepo(session).is_owner(cb.from_user.id)
    await cb.message.edit_text("⚙️ <b>Admin Panel</b>", reply_markup=admin_panel_kb(is_owner))
    await cb.answer()

# ── Deposit Approve / Reject ──────────────────────────────────────

@admin_router.callback_query(F.data.startswith("dep_approve:"))
async def deposit_approve_start(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    req_id = int(cb.data.split(":")[1])
    req    = await DepositRepo(session).get(req_id)
    if not req:
        await cb.answer("❌ Request পাওয়া যায়নি।", show_alert=True); return
    if req.status != "pending":
        await cb.answer(f"⚠️ এই request ইতিমধ্যে {req.status}।", show_alert=True); return

    await state.update_data(approve_req_id=req_id, approve_user_id=req.user_id,
                            approve_default=req.amount)
    await state.set_state(AdminStates.approve_balance)
    await cb.message.reply(
        f"✅ <b>Approve Request #{req_id}</b>\n\n"
        f"👤 User: <code>{req.user_id}</code> ({req.full_name})\n"
        f"💵 Requested: <b>${req.amount:.2f}</b>\n\n"
        f"কত <b>$USD</b> balance add করবেন লিখুন:\n"
        f"<i>(Default: {req.amount:.2f} — অন্য amount ও দিতে পারেন)</i>",
        reply_markup=admin_approve_skip_kb(req_id),
    )
    await cb.answer()

@admin_router.message(AdminStates.approve_balance)
async def deposit_approve_amount(message: Message, state: FSMContext, session: AsyncSession):
    try:
        amount = float(message.text.strip().replace(",", "."))
        if amount <= 0: raise ValueError
    except ValueError:
        await message.answer("❌ সঠিক amount দিন।"); return

    data   = await state.get_data()
    req_id = data["approve_req_id"]
    uid    = data["approve_user_id"]

    req = await DepositRepo(session).get(req_id)
    if not req or req.status != "pending":
        await message.answer("⚠️ Request আর pending নেই।")
        await state.clear(); return

    await DepositRepo(session).update_status(req_id, "approved")
    new_bal = await UserRepo(session).update_balance(uid, amount)
    await state.clear()

    is_owner = await AdminRepo(session).is_owner(message.from_user.id)
    await message.answer(
        f"✅ <b>Approved!</b>\n\n"
        f"User <code>{uid}</code> এর balance এ <b>${amount:.2f}</b> add হয়েছে।\n"
        f"New Balance: <b>${new_bal:.2f}</b>",
        reply_markup=admin_panel_kb(is_owner),
    )

    # Notify user
    try:
        await message.bot.send_message(
            uid,
            f"🎉 <b>Deposit Approved!</b>\n\n"
            f"💵 <b>${amount:.2f}</b> আপনার wallet এ add হয়েছে।\n"
            f"💰 New Balance: <b>${new_bal:.2f}</b>\n\n"
            f"ধন্যবাদ! 🙏"
        )
    except Exception:
        pass

@admin_router.callback_query(F.data.startswith("dep_reject:"))
async def deposit_reject(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    req_id = int(cb.data.split(":")[1])
    req    = await DepositRepo(session).get(req_id)
    if not req:
        await cb.answer("❌ Request পাওয়া যায়নি।", show_alert=True); return
    if req.status != "pending":
        await cb.answer(f"⚠️ এই request ইতিমধ্যে {req.status}।", show_alert=True); return

    await DepositRepo(session).update_status(req_id, "rejected")
    await state.clear()
    await cb.message.edit_text(
        cb.message.text + "\n\n❌ <b>REJECTED</b>",
    )
    await cb.answer("❌ Rejected.")

    # Notify user
    try:
        await cb.bot.send_message(
            req.user_id,
            f"❌ <b>Deposit Rejected</b>\n\n"
            f"Request #{req_id} reject করা হয়েছে।\n"
            f"সমস্যা হলে যোগাযোগ করুন: @{SUPPORT_USERNAME}"
        )
    except Exception:
        pass

# ── Payment Info (Admin) ──────────────────────────────────────────

@admin_router.callback_query(F.data == "admin:payment_info")
async def payment_info(cb: CallbackQuery, session: AsyncSession):
    await _show_payment_info(cb, session, 0)

@admin_router.callback_query(F.data.startswith("payinfo:"))
async def payment_info_page(cb: CallbackQuery, session: AsyncSession):
    page = int(cb.data.split(":")[1])
    await _show_payment_info(cb, session, page)

async def _show_payment_info(cb: CallbackQuery, session: AsyncSession, page: int):
    reqs, total = await DepositRepo(session).all_list(offset=page * PAY_PER_PAGE, limit=PAY_PER_PAGE)
    tp = total_pages(total, PAY_PER_PAGE)
    if total == 0:
        await cb.message.edit_text("💳 কোনো Deposit Request নেই।", reply_markup=admin_back_kb())
        await cb.answer(); return

    lines = [f"💳 <b>Payment Info</b>  (Page {page+1}/{tp} | Total: {total})\n"]
    for req in reqs:
        status_emoji = {"pending": "🟡", "approved": "✅", "rejected": "❌"}.get(req.status, "❓")
        lines.append(
            f"{status_emoji} <b>#{req.id}</b>  {req.method.upper()}\n"
            f"   👤 {req.full_name} | <code>{req.user_id}</code>\n"
            f"   💵 ${req.amount:.2f} | 🧾 <code>{req.txid[:30]}...</code>\n"
            f"   🕐 {req.created_at.strftime('%m-%d %H:%M')}\n"
        )
    await cb.message.edit_text("\n".join(lines), reply_markup=payment_info_page_kb(page, tp))
    await cb.answer()

# ── Users List (Admin) ────────────────────────────────────────────

@admin_router.callback_query(F.data.startswith("admin:users:"))
async def users_list(cb: CallbackQuery, session: AsyncSession):
    page       = int(cb.data.split(":")[2])
    users, total = await UserRepo(session).all_with_balance(offset=page * USER_PER_PAGE, limit=USER_PER_PAGE)
    tp         = total_pages(total, USER_PER_PAGE)
    lines      = [f"👥 <b>Users</b>  (Page {page+1}/{tp} | Total: {total})\n"]
    for u in users:
        uname = f"@{u.username}" if u.username else "—"
        lines.append(
            f"👤 <b>{u.full_name or '—'}</b> ({uname})\n"
            f"   🆔 <code>{u.user_id}</code>  |  💰 <b>${u.balance:.2f}</b>\n"
        )
    await cb.message.edit_text("\n".join(lines), reply_markup=users_page_kb(page, tp))
    await cb.answer()

# ── Edit Deposit Methods ──────────────────────────────────────────

@admin_router.callback_query(F.data == "admin:edit_deposit")
async def edit_deposit_start(cb: CallbackQuery, session: AsyncSession):
    methods = await _get_deposit_methods(session)
    lines   = ["✏️ <b>Edit Deposit Methods</b>\n\nবর্তমান values:\n"]
    for key, info in methods.items():
        lines.append(f"{info['label']}: <code>{info['value']}</code>")
    await cb.message.edit_text(
        "\n".join(lines) + "\n\nকোনটা change করবেন?",
        reply_markup=edit_deposit_methods_kb(),
    )
    await cb.answer()

@admin_router.callback_query(F.data.startswith("edit_dep:"))
async def edit_deposit_method_select(cb: CallbackQuery, state: FSMContext):
    method = cb.data.split(":")[1]
    await state.update_data(edit_dep_method=method)
    await state.set_state(AdminStates.edit_deposit_value)
    label = DEFAULT_DEPOSIT_INFO.get(method, {}).get("label", method)
    await cb.message.edit_text(
        f"✏️ <b>{label}</b>\n\nনতুন address/number লিখুন:",
        reply_markup=admin_back_kb(),
    )
    await cb.answer()

@admin_router.message(AdminStates.edit_deposit_value)
async def edit_deposit_value_save(message: Message, state: FSMContext, session: AsyncSession):
    data   = await state.get_data()
    method = data["edit_dep_method"]
    value  = message.text.strip()
    await SettingsRepo(session).set(f"dep_{method}", value)
    await state.clear()
    is_owner = await AdminRepo(session).is_owner(message.from_user.id)
    label    = DEFAULT_DEPOSIT_INFO.get(method, {}).get("label", method)
    await message.answer(
        f"✅ <b>{label}</b> আপডেট হয়েছে:\n<code>{value}</code>",
        reply_markup=admin_panel_kb(is_owner),
    )

# ── Add Service ───────────────────────────────────────────────────

@admin_router.callback_query(F.data == "admin:add_service")
async def add_svc_start(cb: CallbackQuery, state: FSMContext):
    await state.set_state(AdminStates.add_service_mail_type)
    await cb.message.edit_text("➕ <b>Add Service</b>\n\nMail type বেছে নিন:", reply_markup=admin_mail_type_kb("addsvc"))
    await cb.answer()

@admin_router.callback_query(F.data.startswith("addsvc:"), AdminStates.add_service_mail_type)
async def add_svc_mail(cb: CallbackQuery, state: FSMContext):
    mt = cb.data.split(":")[1]
    await state.update_data(mail_type=mt)
    await state.set_state(AdminStates.add_service_name)
    await cb.message.edit_text(f"➕ <b>Add Service [{mt.upper()}]</b>\n\nService name লিখুন:", reply_markup=admin_back_kb())
    await cb.answer()

@admin_router.message(AdminStates.add_service_name)
async def add_svc_name(message: Message, state: FSMContext):
    name = message.text.strip()
    if not name: await message.answer("❌ Name দিন।"); return
    await state.update_data(service_name=name)
    await state.set_state(AdminStates.add_service_price)
    await message.answer(f"💲 <b>{name}</b> এর দাম লিখুন (যেমন: 2.50):")

@admin_router.message(AdminStates.add_service_price)
async def add_svc_price(message: Message, state: FSMContext, session: AsyncSession):
    try:
        price = float(message.text.strip().replace(",", "."))
        if price < 0: raise ValueError
    except ValueError:
        await message.answer("❌ সঠিক দাম লিখুন।"); return
    data = await state.get_data()
    svc  = await ServiceRepo(session).create(data["mail_type"], data["service_name"], price)
    await state.clear()
    is_owner = await AdminRepo(session).is_owner(message.from_user.id)
    await message.answer(f"✅ Service <b>{svc.service_name}</b> add হয়েছে।", reply_markup=admin_panel_kb(is_owner))

# ── Delete Service ────────────────────────────────────────────────

@admin_router.callback_query(F.data == "admin:delete_service")
async def del_svc_start(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    services = await ServiceRepo(session).all()
    if not services: await cb.answer("কোনো service নেই।", show_alert=True); return
    await state.set_state(AdminStates.delete_service_select)
    await cb.message.edit_text("🗑 <b>Delete Service</b>\n\nকোনটা delete করবেন?", reply_markup=admin_services_kb(services, "delsvc"))
    await cb.answer()

@admin_router.callback_query(F.data.startswith("delsvc:"), AdminStates.delete_service_select)
async def del_svc_confirm(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    sid = int(cb.data.split(":")[1])
    await ServiceRepo(session).delete(sid)
    await state.clear()
    await cb.message.edit_text("✅ Service delete হয়েছে।", reply_markup=admin_panel_kb())
    await cb.answer()

# ── Change Price ──────────────────────────────────────────────────

@admin_router.callback_query(F.data == "admin:change_price")
async def chprice_start(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    services = await ServiceRepo(session).all()
    if not services: await cb.answer("কোনো service নেই।", show_alert=True); return
    await state.set_state(AdminStates.change_price_select)
    await cb.message.edit_text("💲 <b>Change Price</b>\n\nService বেছে নিন:", reply_markup=admin_services_kb(services, "chprice"))
    await cb.answer()

@admin_router.callback_query(F.data.startswith("chprice:"), AdminStates.change_price_select)
async def chprice_selected(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    sid = int(cb.data.split(":")[1])
    svc = await ServiceRepo(session).get(sid)
    if not svc: await cb.answer("Service পাওয়া যায়নি।", show_alert=True); return
    await state.update_data(service_id=sid)
    await state.set_state(AdminStates.change_price_value)
    await cb.message.edit_text(f"💲 <b>{svc.service_name}</b> এর নতুন দাম লিখুন (বর্তমান: ${svc.price:.2f}):", reply_markup=admin_back_kb())
    await cb.answer()

@admin_router.message(AdminStates.change_price_value)
async def chprice_value(message: Message, state: FSMContext, session: AsyncSession):
    try:
        price = float(message.text.strip().replace(",", "."))
        if price < 0: raise ValueError
    except ValueError:
        await message.answer("❌ সঠিক দাম লিখুন।"); return
    data = await state.get_data()
    await ServiceRepo(session).update_price(data["service_id"], price)
    await state.clear()
    is_owner = await AdminRepo(session).is_owner(message.from_user.id)
    await message.answer(f"✅ দাম আপডেট: <b>${price:.2f}</b>", reply_markup=admin_panel_kb(is_owner))

# ── Upload XLSX ───────────────────────────────────────────────────

@admin_router.callback_query(F.data == "admin:upload_xlsx")
async def upload_start(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    services = await ServiceRepo(session).all()
    if not services: await cb.answer("আগে service তৈরি করুন।", show_alert=True); return
    await state.set_state(AdminStates.upload_service)
    b = InlineKeyboardBuilder()
    for svc in services:
        b.button(text=f"[{svc.mail_type.upper()}] {svc.service_name}", callback_data=f"upsvc:{svc.id}")
    b.button(text="⬅️ Back", callback_data="admin:back")
    b.adjust(1)
    await cb.message.edit_text("📤 <b>Upload XLSX</b>\n\nService বেছে নিন:", reply_markup=b.as_markup())
    await cb.answer()

@admin_router.callback_query(F.data.startswith("upsvc:"), AdminStates.upload_service)
async def upload_svc_selected(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    sid = int(cb.data.split(":")[1])
    svc = await ServiceRepo(session).get(sid)
    if not svc: await cb.answer("Service পাওয়া যায়নি।", show_alert=True); return
    await state.update_data(service_id=sid, mail_type=svc.mail_type)
    await state.set_state(AdminStates.upload_xlsx)
    await cb.message.edit_text(
        f"📤 <b>{svc.service_name}</b> [{svc.mail_type.upper()}] এর জন্য XLSX পাঠান।\n\n"
        f"<i>Column: A=Email, B=Password, C=Note (optional)</i>",
        reply_markup=admin_back_kb(),
    )
    await cb.answer()

@admin_router.message(AdminStates.upload_xlsx, F.document)
async def upload_xlsx_receive(message: Message, state: FSMContext, session: AsyncSession):
    doc: Document = message.document
    if not doc.file_name.lower().endswith(".xlsx"):
        await message.answer("❌ .xlsx ফাইল পাঠান।"); return
    data  = await state.get_data()
    file  = await message.bot.get_file(doc.file_id)
    fb    = await message.bot.download_file(file.file_path)
    raw   = fb.read()
    try:
        rows = parse_xlsx(raw)
    except Exception as e:
        await message.answer(f"❌ XLSX parse error: {e}"); return
    if not rows:
        await message.answer("⚠️ কোনো valid row পাওয়া যায়নি।"); return
    count = await AccountRepo(session).bulk_insert(rows, data["mail_type"], data["service_id"])
    await state.clear()
    is_owner = await AdminRepo(session).is_owner(message.from_user.id)
    await message.answer(f"✅ <b>{count}</b> টা account import হয়েছে।", reply_markup=admin_panel_kb(is_owner))

# ── View Stock ────────────────────────────────────────────────────

@admin_router.callback_query(F.data == "admin:view_stock")
async def view_stock(cb: CallbackQuery, session: AsyncSession):
    services = await ServiceRepo(session).all()
    if not services: await cb.answer("কোনো service নেই।", show_alert=True); return
    lines = ["📦 <b>Stock Overview</b>\n"]
    for svc in services:
        stock = await ServiceRepo(session).stock_count(svc.id)
        emoji = "🟢" if stock > 5 else ("🟡" if stock > 0 else "🔴")
        lines.append(f"{emoji} [{svc.mail_type.upper()}] <b>{svc.service_name}</b> — ${svc.price:.2f} | 📦 {stock}")
    await cb.message.edit_text("\n".join(lines), reply_markup=admin_back_kb())
    await cb.answer()

# ── Sold Accounts ─────────────────────────────────────────────────

@admin_router.callback_query(F.data == "admin:sold_accounts")
async def sold_accounts(cb: CallbackQuery, session: AsyncSession):
    await _show_sold(cb, session, 0)

@admin_router.callback_query(F.data.startswith("sold:"))
async def sold_paginate(cb: CallbackQuery, session: AsyncSession):
    page = int(cb.data.split(":")[1])
    await _show_sold(cb, session, page)

async def _show_sold(cb: CallbackQuery, session: AsyncSession, page: int):
    accs, total = await AccountRepo(session).get_sold_accounts(offset=page * SOLD_PER_PAGE, limit=SOLD_PER_PAGE)
    tp = total_pages(total, SOLD_PER_PAGE)
    if total == 0:
        await cb.message.edit_text("💸 এখনো কোনো account বিক্রি হয়নি।", reply_markup=admin_back_kb())
        await cb.answer(); return
    lines = [f"💸 <b>Sold Accounts</b>  (Page {page+1}/{tp} | Total: {total})\n"]
    for acc in accs:
        svc  = acc.service.service_name if acc.service else "—"
        date = acc.purchase_time.strftime("%Y-%m-%d %H:%M") if acc.purchase_time else "—"
        lines.append(f"🔹 <code>{acc.email}</code>\n   {svc} | {acc.buyer_id} | {date}\n")
    await cb.message.edit_text("\n".join(lines), reply_markup=sold_page_kb(page, tp))
    await cb.answer()

# ── Statistics ────────────────────────────────────────────────────

@admin_router.callback_query(F.data == "admin:user_stats")
async def user_stats(cb: CallbackQuery, session: AsyncSession):
    uc    = await UserRepo(session).count()
    sold  = await AccountRepo(session).count_sold()
    avail = await AccountRepo(session).count_available()
    dep_r = await DepositRepo(session).all_list(limit=1)
    await cb.message.edit_text(
        f"📊 <b>Statistics</b>\n\n"
        f"👥 Total Users: <b>{uc}</b>\n"
        f"💸 Accounts Sold: <b>{sold}</b>\n"
        f"📦 In Stock: <b>{avail}</b>\n"
        f"💳 Total Deposits: <b>{dep_r[1]}</b>",
        reply_markup=admin_back_kb(),
    )
    await cb.answer()

# ── Broadcast ─────────────────────────────────────────────────────

@admin_router.callback_query(F.data == "admin:broadcast")
async def broadcast_start(cb: CallbackQuery, state: FSMContext):
    await state.set_state(AdminStates.broadcast_message)
    await cb.message.edit_text("📢 <b>Broadcast</b>\n\nসব user এ পাঠাতে message লিখুন (HTML supported):", reply_markup=admin_back_kb())
    await cb.answer()

@admin_router.message(AdminStates.broadcast_message)
async def broadcast_send(message: Message, state: FSMContext, session: AsyncSession):
    ids     = await UserRepo(session).all_ids()
    ok = fail = 0
    for uid in ids:
        try:
            await message.bot.send_message(uid, message.text or "", parse_mode="HTML")
            ok += 1
        except Exception:
            fail += 1
    await state.clear()
    is_owner = await AdminRepo(session).is_owner(message.from_user.id)
    await message.answer(f"📢 Done!\n✅ Sent: {ok}  ❌ Failed: {fail}", reply_markup=admin_panel_kb(is_owner))

# ── Set Balance ───────────────────────────────────────────────────

@admin_router.callback_query(F.data == "admin:set_balance")
async def set_bal_start(cb: CallbackQuery, state: FSMContext):
    await state.set_state(AdminStates.set_balance_user)
    await cb.message.edit_text("💰 <b>Set Balance</b>\n\nUser এর Telegram ID লিখুন:", reply_markup=admin_back_kb())
    await cb.answer()

@admin_router.message(AdminStates.set_balance_user)
async def set_bal_user(message: Message, state: FSMContext, session: AsyncSession):
    try: uid = int(message.text.strip())
    except ValueError:
        await message.answer("❌ সঠিক User ID লিখুন।"); return
    user = await UserRepo(session).get(uid)
    if not user:
        await message.answer(f"❌ User <code>{uid}</code> পাওয়া যায়নি।"); return
    await state.update_data(target_user_id=uid)
    await state.set_state(AdminStates.set_balance_amount)
    await message.answer(f"User <code>{uid}</code> এর বর্তমান balance: <b>${user.balance:.2f}</b>\n\nনতুন balance লিখুন:")

@admin_router.message(AdminStates.set_balance_amount)
async def set_bal_amount(message: Message, state: FSMContext, session: AsyncSession):
    try:
        amount = float(message.text.strip().replace(",", "."))
        if amount < 0: raise ValueError
    except ValueError:
        await message.answer("❌ সঠিক amount লিখুন।"); return
    data = await state.get_data()
    await UserRepo(session).set_balance(data["target_user_id"], amount)
    await state.clear()
    is_owner = await AdminRepo(session).is_owner(message.from_user.id)
    await message.answer(
        f"✅ <code>{data['target_user_id']}</code> এর balance <b>${amount:.2f}</b> করা হয়েছে।",
        reply_markup=admin_panel_kb(is_owner),
    )

# ── Manage Admins (Owner only) ────────────────────────────────────

@admin_router.callback_query(F.data == "admin:manage_admins")
async def manage_admins(cb: CallbackQuery, session: AsyncSession):
    if not await AdminRepo(session).is_owner(cb.from_user.id):
        await cb.answer("❌ Owner only.", show_alert=True); return
    admins = await AdminRepo(session).all_with_role()
    lines  = ["🔑 <b>Admin List</b>\n"]
    for a in admins:
        role = "👑 Owner" if a.is_owner else "🛡 Admin"
        lines.append(f"{role}: <code>{a.admin_id}</code>")
    await cb.message.edit_text("\n".join(lines), reply_markup=manage_admins_kb())
    await cb.answer()

@admin_router.callback_query(F.data == "admin:add_admin")
async def add_admin_start(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    if not await AdminRepo(session).is_owner(cb.from_user.id):
        await cb.answer("❌ Owner only.", show_alert=True); return
    await state.set_state(AdminStates.add_admin_id)
    await cb.message.edit_text("➕ <b>Add Admin</b>\n\nTelegram User ID লিখুন:", reply_markup=admin_back_kb())
    await cb.answer()

@admin_router.message(AdminStates.add_admin_id)
async def add_admin_save(message: Message, state: FSMContext, session: AsyncSession):
    try: new_id = int(message.text.strip())
    except ValueError:
        await message.answer("❌ সঠিক User ID লিখুন।"); return
    await AdminRepo(session).add(new_id, is_owner=False)
    await state.clear()
    is_owner = await AdminRepo(session).is_owner(message.from_user.id)
    await message.answer(f"✅ <code>{new_id}</code> কে Admin করা হয়েছে।", reply_markup=admin_panel_kb(is_owner))

@admin_router.callback_query(F.data == "admin:add_owner")
async def add_owner_start(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    if not await AdminRepo(session).is_owner(cb.from_user.id):
        await cb.answer("❌ Owner only.", show_alert=True); return
    await state.set_state(AdminStates.add_owner_id)
    await cb.message.edit_text("👑 <b>Add Owner</b>\n\nTelegram User ID লিখুন:", reply_markup=admin_back_kb())
    await cb.answer()

@admin_router.message(AdminStates.add_owner_id)
async def add_owner_save(message: Message, state: FSMContext, session: AsyncSession):
    try: new_id = int(message.text.strip())
    except ValueError:
        await message.answer("❌ সঠিক User ID লিখুন।"); return
    await AdminRepo(session).add(new_id, is_owner=True)
    await state.clear()
    await message.answer(f"✅ <code>{new_id}</code> কে Owner করা হয়েছে।", reply_markup=admin_panel_kb(True))

@admin_router.callback_query(F.data == "admin:remove_admin")
async def remove_admin_start(cb: CallbackQuery, state: FSMContext, session: AsyncSession):
    if not await AdminRepo(session).is_owner(cb.from_user.id):
        await cb.answer("❌ Owner only.", show_alert=True); return
    await state.set_state(AdminStates.remove_admin_select)
    await cb.message.edit_text("🗑 <b>Remove Admin</b>\n\nTelegram User ID লিখুন:", reply_markup=admin_back_kb())
    await cb.answer()

@admin_router.message(AdminStates.remove_admin_select)
async def remove_admin_save(message: Message, state: FSMContext, session: AsyncSession):
    try: rem_id = int(message.text.strip())
    except ValueError:
        await message.answer("❌ সঠিক User ID লিখুন।"); return
    removed = await AdminRepo(session).remove(rem_id)
    await state.clear()
    is_owner = await AdminRepo(session).is_owner(message.from_user.id)
    msg = f"✅ <code>{rem_id}</code> কে remove করা হয়েছে।" if removed else f"❌ <code>{rem_id}</code> Admin ছিল না।"
    await message.answer(msg, reply_markup=admin_panel_kb(is_owner))

# ══════════════════════════════════════════════════════════════════
#  STARTUP & MAIN
# ══════════════════════════════════════════════════════════════════

async def on_startup(bot: Bot) -> None:
    await init_db()
    async with AsyncSessionFactory() as session:
        admin_repo = AdminRepo(session)
        for aid in INITIAL_ADMIN_IDS:
            await admin_repo.add(aid, is_owner=False)
        for oid in OWNER_IDS:
            await admin_repo.add(oid, is_owner=True)
        settings_repo = SettingsRepo(session)
        for key, info in DEFAULT_DEPOSIT_INFO.items():
            existing = await settings_repo.get(f"dep_{key}")
            if not existing:
                await settings_repo.set(f"dep_{key}", info["value"])
    logger.info("Bot started. DB ready.")

async def main() -> None:
    bot = Bot(token=BOT_TOKEN, default=DefaultBotProperties(parse_mode=ParseMode.HTML))
    dp  = Dispatcher(storage=MemoryStorage())
    dp.update.outer_middleware(AntiSpamMiddleware())
    dp.update.middleware(DbSessionMiddleware())
    dp.include_router(admin_router)
    dp.include_router(router)
    await on_startup(bot)
    logger.info("Starting polling…")
    await dp.start_polling(bot, allowed_updates=dp.resolve_used_update_types())

if __name__ == "__main__":
    asyncio.run(main())
