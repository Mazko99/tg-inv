#!/usr/bin/env python3
"""Import Telegram users from Excel and add them to a group and then to a channel."""

from __future__ import annotations

import argparse
import asyncio
import logging
import os
import re
import sqlite3
from pathlib import Path
from dataclasses import dataclass
from typing import Iterable, List, Optional

import pandas as pd
from telethon import TelegramClient
from telethon.errors import (
    FloodWaitError,
    PeerFloodError,
    RPCError,
    UserAlreadyParticipantError,
    UserPrivacyRestrictedError,
    UsernameInvalidError,
    UsernameNotOccupiedError,
)
from telethon.tl.functions.channels import InviteToChannelRequest
from telethon.tl.functions.contacts import AddContactRequest
from telethon.tl.types import InputPeerUser, InputUser, User

try:
    from dotenv import load_dotenv
except Exception:  # noqa: BLE001
    load_dotenv = None


@dataclass
class UserRow:
    """Single user row from excel."""

    username: Optional[str] = None
    user_id: Optional[int] = None
    phone: Optional[str] = None


class ExcelUserLoader:
    """Loads users from excel into normalized UserRow objects."""

    USERNAME_COLUMNS = {"username", "user", "нік", "нікнейм", "логін", "login", "telegram", "tg"}
    USER_ID_COLUMNS = {"user_id", "userid", "id", "telegram_id", "tg_id", "uid", "userid"}
    PHONE_COLUMNS = {"phone", "phone_number", "телефон", "номер", "mobile"}

    @classmethod
    def load(cls, excel_path: str, sheet_name: Optional[str]) -> List[UserRow]:
        df = pd.read_excel(excel_path, sheet_name=sheet_name)
        normalized = {cls._normalize_column_name(c): c for c in df.columns}

        username_col = cls._find_column(normalized, cls.USERNAME_COLUMNS)
        user_id_col = cls._find_column(normalized, cls.USER_ID_COLUMNS)
        phone_col = cls._find_column(normalized, cls.PHONE_COLUMNS)

        if not any([username_col, user_id_col, phone_col]):
            raise ValueError(
                "Не знайдено жодної колонки для користувачів. "
                f"Колонки у файлі: {list(df.columns)}. "
                "Додайте хоча б одну: username, user_id або phone."
            )

        users: List[UserRow] = []
        for _, row in df.iterrows():
            username = cls._normalize_username(row.get(username_col)) if username_col else None
            user_id = cls._normalize_user_id(row.get(user_id_col)) if user_id_col else None
            phone = cls._normalize_phone(row.get(phone_col)) if phone_col else None

            if username or user_id or phone:
                users.append(UserRow(username=username, user_id=user_id, phone=phone))

        return users

    @staticmethod
    def _normalize_column_name(value: object) -> str:
        text = str(value).strip().lower().replace("@", "")
        return re.sub(r"[^a-zа-яіїєґ0-9]+", "", text)

    @classmethod
    def _find_column(cls, columns_map: dict[str, str], candidates: Iterable[str]) -> Optional[str]:
        normalized_candidates = {cls._normalize_column_name(c) for c in candidates}
        for key, original in columns_map.items():
            if key in normalized_candidates:
                return original

        for key, original in columns_map.items():
            if any(key.startswith(candidate) or candidate.startswith(key) for candidate in normalized_candidates):
                return original
        return None

    @staticmethod
    def _is_empty(value: object) -> bool:
        return value is None or (isinstance(value, float) and pd.isna(value))

    @classmethod
    def _normalize_username(cls, value: object) -> Optional[str]:
        if cls._is_empty(value):
            return None

        username = str(value).strip()
        if not username:
            return None

        username = username.replace("https://", "").replace("http://", "")
        username = username.replace("t.me/", "").replace("telegram.me/", "")
        username = username.replace("https:@", "@").replace("https:", "")
        username = username.split("/")[0].strip()
        username = username[1:] if username.startswith("@") else username

        if not username:
            return None
        return username

    @classmethod
    def _normalize_user_id(cls, value: object) -> Optional[int]:
        if cls._is_empty(value):
            return None

        text = str(value).strip()
        if not text:
            return None

        if text.endswith(".0"):
            text = text[:-2]

        if text.lstrip("-").isdigit():
            return int(text)

        return None

    @classmethod
    def _normalize_phone(cls, value: object) -> Optional[str]:
        if cls._is_empty(value):
            return None

        phone = str(value).strip().replace(" ", "")
        if not phone:
            return None

        if phone.endswith(".0") and phone[:-2].isdigit():
            phone = phone[:-2]

        return phone




def prepare_session_path(session_value: str) -> str:
    """Prepare Telethon session path and ensure parent dirs exist."""

    session = session_value.strip()
    if not session:
        return "tg_inviter"

    session_path = Path(session)

    if session_path.parent != Path("."):
        session_path.parent.mkdir(parents=True, exist_ok=True)

    return str(session_path)


def normalize_target(value: str) -> str:
    """Normalize group/channel value from args or env."""

    target = value.strip()
    target = target.replace("https://", "").replace("http://", "")
    target = target.replace("t.me/", "").replace("telegram.me/", "")
    target = target.replace("https:@", "@").replace("https:", "")
    target = target.strip()
    if target and not target.startswith("@") and not target.lstrip("-").isdigit():
        target = f"@{target}"
    return target


async def resolve_user(client: TelegramClient, user: UserRow) -> InputUser:
    """Resolve row to InputUser for InviteToChannelRequest."""

    queries: list[object] = []
    if user.username:
        queries.append(user.username)
    if user.user_id:
        queries.append(user.user_id)
    if user.phone:
        queries.append(user.phone)

    errors: list[str] = []

    for query in queries:
        try:
            entity = await client.get_entity(query)
            if isinstance(entity, User) and entity.access_hash is not None:
                return InputUser(user_id=entity.id, access_hash=entity.access_hash)
            errors.append(f"{query}: not-user entity ({type(entity).__name__})")
        except Exception as e:  # noqa: BLE001
            errors.append(f"{query}: get_entity failed ({e})")

        try:
            peer = await client.get_input_entity(query)
            if isinstance(peer, InputPeerUser):
                return InputUser(user_id=peer.user_id, access_hash=peer.access_hash)
            if isinstance(peer, InputUser):
                return peer
            errors.append(f"{query}: not-user peer ({type(peer).__name__})")
        except Exception as e:  # noqa: BLE001
            errors.append(f"{query}: get_input_entity failed ({e})")

    raise ValueError("; ".join(errors) if errors else "Рядок не містить username, user_id або phone")




async def add_contact_with_retry(
    client: TelegramClient,
    participant: InputUser,
    *,
    phone: Optional[str],
    first_name: str,
    pause_s: float,
):
    """Add participant to Telegram contacts with retry handling."""

    safe_phone = phone or ""

    try:
        await client(
            AddContactRequest(
                id=participant,
                first_name=first_name[:64] or "Contact",
                last_name="",
                phone=safe_phone,
                add_phone_privacy_exception=False,
            )
        )
        return "contact_added"
    except FloodWaitError as e:
        wait_time = e.seconds + 3
        logging.warning("FloodWait %ss на додаванні контакту. Спимо і пробуємо ще раз.", wait_time)
        await asyncio.sleep(wait_time)
        await client(
            AddContactRequest(
                id=participant,
                first_name=first_name[:64] or "Contact",
                last_name="",
                phone=safe_phone,
                add_phone_privacy_exception=False,
            )
        )
        return "contact_added_after_wait"
    except RPCError as e:
        return f"contact_rpc_error:{e.__class__.__name__}"
    finally:
        if pause_s > 0:
            await asyncio.sleep(pause_s)


async def invite_with_retry(client: TelegramClient, target, participant, *, pause_s: float):
    """Invite one participant with error handling and flood-wait support."""

    try:
        await client(InviteToChannelRequest(channel=target, users=[participant]))
        return "invited"
    except UserAlreadyParticipantError:
        return "already"
    except UserPrivacyRestrictedError:
        return "privacy_restricted"
    except (UsernameInvalidError, UsernameNotOccupiedError):
        return "invalid_username"
    except PeerFloodError:
        return "peer_flood"
    except FloodWaitError as e:
        wait_time = e.seconds + 3
        logging.warning("FloodWait %ss. Спимо і пробуємо ще раз.", wait_time)
        await asyncio.sleep(wait_time)
        await client(InviteToChannelRequest(channel=target, users=[participant]))
        return "invited_after_wait"
    except RPCError as e:
        # Example: UserNotMutualContactError, UserChannelsTooMuchError, ChatAdminRequiredError, etc.
        return f"rpc_error:{e.__class__.__name__}"
    finally:
        if pause_s > 0:
            await asyncio.sleep(pause_s)


async def process_users(
    *,
    users: List[UserRow],
    api_id: int,
    api_hash: str,
    session: str,
    group: str,
    channel: str,
    pause_s: float,
    dry_run: bool,
):
    """Main workflow: add to group, then add to channel."""

    stats = {
        "loaded": len(users),
        "contacts_added": 0,
        "contacts_skipped": 0,
        "contact_failed": 0,
        "group_invited": 0,
        "group_skipped": 0,
        "channel_invited": 0,
        "channel_skipped": 0,
        "failed": 0,
    }

    try:
        async with TelegramClient(session, api_id, api_hash) as client:
            group_entity = await client.get_input_entity(group)
            channel_entity = await client.get_input_entity(channel)

            resolved_users: list[tuple[object, str, UserRow]] = []

            # Phase 1: add everyone from Excel to contacts first
            for idx, user in enumerate(users, start=1):
                label = user.username or user.user_id or user.phone
                try:
                    participant = await resolve_user(client, user)
                except Exception as e:  # noqa: BLE001
                    logging.error("[%s/%s] %s -> не вдалося знайти користувача: %s", idx, len(users), label, e)
                    stats["failed"] += 1
                    continue

                if dry_run:
                    logging.info("[%s/%s] DRY RUN(contact) -> %s", idx, len(users), label)
                    resolved_users.append((participant, str(label), user))
                    continue

                first_name = user.username or f"user_{idx}"
                contact_result = await add_contact_with_retry(
                    client,
                    participant,
                    phone=user.phone,
                    first_name=first_name,
                    pause_s=pause_s,
                )
                if contact_result in {"contact_added", "contact_added_after_wait"}:
                    stats["contacts_added"] += 1
                    resolved_users.append((participant, str(label), user))
                else:
                    stats["contacts_skipped"] += 1
                    stats["contact_failed"] += 1

                logging.info("[%s/%s] %s -> contact=%s", idx, len(users), label, contact_result)

            # Phase 2: invite contacts to group and then to channel
            for idx, (participant, label, _) in enumerate(resolved_users, start=1):
                if dry_run:
                    logging.info("[%s/%s] DRY RUN(invite) -> %s", idx, len(resolved_users), label)
                    continue

                group_result = await invite_with_retry(client, group_entity, participant, pause_s=pause_s)
                if group_result in {"invited", "invited_after_wait"}:
                    stats["group_invited"] += 1
                else:
                    stats["group_skipped"] += 1

                if group_result.startswith("rpc_error:"):
                    channel_result = "skipped_due_group_error"
                else:
                    channel_result = await invite_with_retry(client, channel_entity, participant, pause_s=pause_s)
                if channel_result in {"invited", "invited_after_wait"}:
                    stats["channel_invited"] += 1
                else:
                    stats["channel_skipped"] += 1

                logging.info(
                    "[%s/%s] %s -> group=%s, channel=%s",
                    idx,
                    len(resolved_users),
                    label,
                    group_result,
                    channel_result,
                )
    except sqlite3.OperationalError as e:
        raise RuntimeError(
            f"Не вдалося відкрити session-файл '{session}'. Перевір шлях TG_SESSION/--session і права доступу."
        ) from e

    return stats


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Додає користувачів з Excel в групу та канал Telegram автоматично.",
    )
    parser.add_argument("--excel", default=os.getenv("EXCEL_PATH", ""), help="Шлях до Excel-файлу")
    parser.add_argument("--sheet", default=None, help="Назва листа (опціонально)")
    parser.add_argument("--group", default=os.getenv("TG_GROUP", ""), help="@username або ID групи")
    parser.add_argument("--channel", default=os.getenv("TG_CHANNEL", ""), help="@username або ID каналу")
    parser.add_argument("--api-id", type=int, default=int(os.getenv("TG_API_ID", "0")))
    parser.add_argument("--api-hash", default=os.getenv("TG_API_HASH", ""))
    parser.add_argument("--session", default=os.getenv("TG_SESSION", "tg_inviter"), help="Ім'я або шлях до session-файлу Telethon")
    parser.add_argument("--pause", type=float, default=float(os.getenv("PAUSE_S", "1.5")), help="Пауза між інвайтами, секунди")
    parser.add_argument("--dry-run", action="store_true", help="Тільки перевірка, без інвайтів")
    parser.add_argument("--log-level", default="INFO", choices=["DEBUG", "INFO", "WARNING", "ERROR"])
    args = parser.parse_args()

    if not args.excel:
        parser.error("Потрібно передати --excel (або EXCEL_PATH в .env)")

    if args.api_id <= 0 or not args.api_hash:
        parser.error("Потрібно передати --api-id і --api-hash (або TG_API_ID/TG_API_HASH)")

    if not args.group or not args.channel:
        parser.error("Потрібно передати --group і --channel (або TG_GROUP/TG_CHANNEL в .env)")

    args.group = normalize_target(args.group)
    args.channel = normalize_target(args.channel)
    args.session = prepare_session_path(args.session)

    return args


def load_env_files() -> None:
    """Load .env from current dir and parent dirs (useful when script is in /app)."""

    if not load_dotenv:
        return

    cwd = Path.cwd()
    script_dir = Path(__file__).resolve().parent
    candidates = [
        cwd / ".env",
        cwd.parent / ".env",
        script_dir / ".env",
        script_dir.parent / ".env",
    ]

    for env_file in candidates:
        if env_file.exists():
            load_dotenv(env_file, override=False)


def main() -> None:
    load_env_files()

    args = parse_args()

    logging.basicConfig(
        level=getattr(logging, args.log_level),
        format="%(asctime)s | %(levelname)s | %(message)s",
    )

    users = ExcelUserLoader.load(args.excel, args.sheet)
    logging.info("Завантажено %s користувачів з %s", len(users), args.excel)
    logging.info("Цілі: group=%s, channel=%s", args.group, args.channel)
    logging.info("Session path: %s", args.session)

    stats = asyncio.run(
        process_users(
            users=users,
            api_id=args.api_id,
            api_hash=args.api_hash,
            session=args.session,
            group=args.group,
            channel=args.channel,
            pause_s=args.pause,
            dry_run=args.dry_run,
        )
    )

    logging.info("Результат: %s", stats)


if __name__ == "__main__":
    main()
