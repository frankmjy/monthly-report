from __future__ import annotations

import json
import logging
import sys
import time
from collections import OrderedDict
from dataclasses import dataclass
from datetime import datetime, timedelta
from threading import Lock, Thread
from typing import Any, Callable, Mapping

import requests


LARK_IMPORT_ERROR: Exception | None = None

LOGGER_NAME = "feishu_listener"
AUTH_URL = "https://open.feishu.cn/open-apis/auth/v3/tenant_access_token/internal"
LIST_MESSAGES_URL = "https://open.feishu.cn/open-apis/im/v1/messages"
DEFAULT_POLL_INTERVAL_SECONDS = 5
DEFAULT_MESSAGE_WINDOW_SECONDS = 60
DEFAULT_PAGE_SIZE = 50
MAX_PAGE_SIZE = 50
MAX_DEDUP_CACHE_SIZE = 4096
SUPPORTED_LOG_LEVELS = {"DEBUG", "INFO", "WARNING", "ERROR", "CRITICAL"}


class ConfigError(ValueError):
    pass


@dataclass(frozen=True)
class FeishuListenerSettings:
    app_id: str
    app_secret: str
    verification_token: str
    encrypt_key: str
    target_chat_ids: tuple[str, ...]
    log_level: str = "INFO"
    poll_interval_seconds: int = DEFAULT_POLL_INTERVAL_SECONDS
    message_window_seconds: int = DEFAULT_MESSAGE_WINDOW_SECONDS
    page_size: int = DEFAULT_PAGE_SIZE


@dataclass(frozen=True)
class FeishuMessageEvent:
    chat_id: str
    message_id: str
    sender_id: str
    sender_type: str
    message_type: str
    raw_content: str
    text_content: str
    event_time: datetime | None
    event_time_display: str


class MessageDeduplicator:
    def __init__(self, max_size: int = MAX_DEDUP_CACHE_SIZE) -> None:
        self._max_size = max_size
        self._seen: OrderedDict[str, None] = OrderedDict()
        self._lock = Lock()

    def is_duplicate(self, message_id: str) -> bool:
        if not message_id:
            return False

        with self._lock:
            if message_id in self._seen:
                self._seen.move_to_end(message_id)
                return True

            self._seen[message_id] = None
            if len(self._seen) > self._max_size:
                self._seen.popitem(last=False)
            return False


class FeishuApiClient:
    def __init__(self, settings: FeishuListenerSettings, timeout: int = 30) -> None:
        self._settings = settings
        self._timeout = timeout
        self._session = requests.Session()
        self._token_lock = Lock()
        self._tenant_access_token = ""
        self._tenant_access_token_expires_at = 0.0

    def get_tenant_access_token(self) -> str:
        now = time.time()
        with self._token_lock:
            if self._tenant_access_token and now < self._tenant_access_token_expires_at:
                return self._tenant_access_token

            response = self._session.post(
                AUTH_URL,
                headers={"Content-Type": "application/json"},
                json={"app_id": self._settings.app_id, "app_secret": self._settings.app_secret},
                timeout=self._timeout,
            )
            response.raise_for_status()
            result = safe_json(response)
            if result.get("code") != 0:
                raise ValueError(f"Failed to get Feishu tenant token: {extract_error_message(result, response.text)}")

            token = str(result.get("tenant_access_token", "")).strip()
            if not token:
                raise ValueError("Feishu tenant token response did not include tenant_access_token")

            expires_in = int(result.get("expire", 0) or 0)
            refresh_margin = 60
            self._tenant_access_token = token
            self._tenant_access_token_expires_at = now + max(60, expires_in - refresh_margin)
            return token

    def list_chat_messages(
        self,
        chat_id: str,
        start_time: datetime,
        end_time: datetime,
        page_size: int,
    ) -> list[dict[str, Any]]:
        token = self.get_tenant_access_token()
        items: list[dict[str, Any]] = []
        page_token = ""

        while True:
            params = {
                "container_id_type": "chat",
                "container_id": chat_id,
                "start_time": str(int(start_time.timestamp())),
                "end_time": str(int(end_time.timestamp())),
                "sort_type": "ByCreateTimeAsc",
                "page_size": str(page_size),
            }
            if page_token:
                params["page_token"] = page_token

            response = self._session.get(
                LIST_MESSAGES_URL,
                headers={"Authorization": f"Bearer {token}"},
                params=params,
                timeout=self._timeout,
            )
            result = safe_json(response)
            if response.status_code >= 400:
                raise ValueError(
                    f"Failed to list Feishu messages for chat {chat_id}: "
                    f"{extract_error_message(result, response.text)}"
                )
            if result.get("code") != 0:
                raise ValueError(
                    f"Failed to list Feishu messages for chat {chat_id}: "
                    f"{extract_error_message(result, response.text)}"
                )

            data = result.get("data", {}) or {}
            batch_items = data.get("items", []) or []
            items.extend(item for item in batch_items if isinstance(item, dict))

            if not data.get("has_more"):
                break
            page_token = str(data.get("page_token", "")).strip()
            if not page_token:
                break

        return items


class FeishuGroupMessagePoller:
    def __init__(
        self,
        settings: FeishuListenerSettings,
        logger: logging.Logger,
        on_message: Callable[[FeishuMessageEvent], None] | None = None,
    ) -> None:
        self._settings = settings
        self._logger = logger
        self._on_message = on_message
        self._target_chat_ids = set(settings.target_chat_ids)
        self._deduplicator = MessageDeduplicator()
        self._api_client = FeishuApiClient(settings)

    def poll_once(self, reference_time: datetime | None = None) -> int:
        end_time = reference_time or datetime.now().astimezone()
        start_time = end_time - timedelta(seconds=self._settings.message_window_seconds)
        processed_count = 0

        for chat_id in self._target_chat_ids:
            try:
                messages = self._api_client.list_chat_messages(
                    chat_id=chat_id,
                    start_time=start_time,
                    end_time=end_time,
                    page_size=self._settings.page_size,
                )
            except Exception:
                self._logger.exception("Failed to poll recent messages for chat_id=%s", chat_id)
                continue

            self._logger.info(
                "Polled %s message(s) from chat_id=%s in the last %ss.",
                len(messages),
                chat_id,
                self._settings.message_window_seconds,
            )

            for message in messages:
                if self._handle_message(chat_id, message):
                    processed_count += 1

        return processed_count

    def _handle_message(self, chat_id: str, message: Mapping[str, Any]) -> bool:
        message_id = str(message.get("message_id", "") or "")
        if self._deduplicator.is_duplicate(message_id):
            self._logger.debug("Ignored duplicate message_id=%s", message_id)
            return False

        if bool(message.get("deleted")):
            self._logger.debug("Ignored deleted message_id=%s", message_id)
            return False

        sender = message.get("sender") or {}
        sender_id = extract_sender_id(sender)
        sender_type = str(read_value(sender, "sender_type", "unknown") or "unknown")
        message_type = str(message.get("msg_type", "") or "unknown")
        raw_content = extract_message_body_content(message.get("body"))
        text_content = extract_text_content(raw_content)
        event_time = parse_event_time(message.get("create_time"))
        event_time_display = format_event_time(message.get("create_time"))

        self._logger.info(
            "Received message time=%s chat_id=%s message_id=%s sender_id=%s message_type=%s",
            event_time_display,
            chat_id or "<missing>",
            message_id or "<missing>",
            sender_id,
            message_type,
        )
        self._logger.info("Raw content: %s", raw_content)

        pretty_content = pretty_json(raw_content)
        if pretty_content is not None:
            self._logger.info("Pretty content:\n%s", pretty_content)

        if self._on_message is not None:
            event_payload = FeishuMessageEvent(
                chat_id=chat_id,
                message_id=message_id,
                sender_id=sender_id,
                sender_type=sender_type,
                message_type=message_type,
                raw_content=raw_content,
                text_content=text_content,
                event_time=event_time,
                event_time_display=event_time_display,
            )
            callback_thread = Thread(
                target=self._dispatch_callback,
                args=(event_payload,),
                name=f"feishu-message-{message_id or 'unknown'}",
                daemon=True,
            )
            callback_thread.start()

        return True

    def _dispatch_callback(self, message_event: FeishuMessageEvent) -> None:
        if self._on_message is None:
            return

        try:
            self._on_message(message_event)
        except Exception:
            self._logger.exception("Message callback failed for message_id=%s", message_event.message_id)


def normalize_chat_ids(value: Any) -> tuple[str, ...]:
    if isinstance(value, str):
        raw_items = value.split(",")
    elif isinstance(value, list):
        raw_items = value
    else:
        raw_items = []

    result: list[str] = []
    for item in raw_items:
        text = str(item).strip()
        if text and text not in result:
            result.append(text)

    if not result:
        raise ConfigError("listener_target_chat_ids cannot be empty.")
    return tuple(result)


def normalize_positive_int(value: Any, default: int, field_name: str, minimum: int = 1) -> int:
    if value in (None, ""):
        return default

    try:
        normalized = int(str(value).strip())
    except (TypeError, ValueError) as exc:
        raise ConfigError(f"{field_name} must be an integer.") from exc

    if normalized < minimum:
        raise ConfigError(f"{field_name} must be >= {minimum}.")
    return normalized


def normalize_page_size(value: Any) -> int:
    page_size = normalize_positive_int(value, DEFAULT_PAGE_SIZE, "listener_page_size")
    if page_size > MAX_PAGE_SIZE:
        return MAX_PAGE_SIZE
    return page_size


def build_settings(config: Mapping[str, Any]) -> FeishuListenerSettings:
    app_id = str(config.get("feishu_app_id", "")).strip()
    app_secret = str(config.get("feishu_app_secret", "")).strip()
    if not app_id or not app_secret:
        raise ConfigError("Missing Feishu listener credentials: feishu_app_id / feishu_app_secret.")

    log_level = str(config.get("listener_log_level", "INFO")).strip().upper() or "INFO"
    if log_level not in SUPPORTED_LOG_LEVELS:
        raise ConfigError(f"Unsupported listener_log_level: {log_level}")

    return FeishuListenerSettings(
        app_id=app_id,
        app_secret=app_secret,
        verification_token=str(config.get("feishu_verification_token", "")).strip(),
        encrypt_key=str(config.get("feishu_encrypt_key", "")).strip(),
        target_chat_ids=normalize_chat_ids(config.get("listener_target_chat_ids")),
        log_level=log_level,
        poll_interval_seconds=normalize_positive_int(
            config.get("listener_poll_interval_seconds"),
            DEFAULT_POLL_INTERVAL_SECONDS,
            "listener_poll_interval_seconds",
        ),
        message_window_seconds=normalize_positive_int(
            config.get("listener_message_window_seconds"),
            DEFAULT_MESSAGE_WINDOW_SECONDS,
            "listener_message_window_seconds",
        ),
        page_size=normalize_page_size(config.get("listener_page_size")),
    )


def configure_logger(log_level_name: str) -> logging.Logger:
    logger = logging.getLogger(LOGGER_NAME)
    logger.handlers.clear()
    logger.propagate = False

    handler = logging.StreamHandler(sys.stdout)
    handler.setFormatter(logging.Formatter("[FEISHU] [%(asctime)s] [%(levelname)s] %(message)s"))
    logger.addHandler(handler)
    logger.setLevel(getattr(logging, log_level_name, logging.INFO))
    return logger


def start_listener_thread(
    config: Mapping[str, Any],
    on_message: Callable[[FeishuMessageEvent], None] | None = None,
) -> Thread | None:
    logger = configure_logger(str(config.get("listener_log_level", "INFO")).strip().upper() or "INFO")

    if LARK_IMPORT_ERROR is not None:
        logger.warning("Feishu listener disabled because dependency import failed: %s", LARK_IMPORT_ERROR)
        return None

    try:
        settings = build_settings(config)
    except ConfigError as exc:
        logger.warning("Feishu listener disabled: %s", exc)
        return None

    thread = Thread(
        target=run_listener_forever,
        args=(settings, on_message),
        name="feishu-listener",
        daemon=True,
    )
    thread.start()
    logger.info("Feishu polling listener thread started.")
    return thread


def run_listener_forever(
    settings: FeishuListenerSettings,
    on_message: Callable[[FeishuMessageEvent], None] | None = None,
) -> None:
    logger = configure_logger(settings.log_level)
    logger.info("Target chat_ids: %s", ", ".join(settings.target_chat_ids))
    logger.info(
        "Starting Feishu polling listener. interval=%ss window=%ss page_size=%s",
        settings.poll_interval_seconds,
        settings.message_window_seconds,
        settings.page_size,
    )

    poller = FeishuGroupMessagePoller(settings, logger, on_message=on_message)

    try:
        while True:
            poller.poll_once()
            time.sleep(settings.poll_interval_seconds)
    except KeyboardInterrupt:
        logger.info("Listener stopped by user.")
    except Exception:
        logger.exception("Listener exited with an error.")


def read_value(value: Any, key: str, default: Any = None) -> Any:
    if isinstance(value, Mapping):
        return value.get(key, default)
    return getattr(value, key, default)


def extract_sender_id(sender: Any) -> str:
    direct_id = read_value(sender, "id")
    if direct_id:
        return str(direct_id)

    sender_id = read_value(sender, "sender_id")
    for field_name in ("open_id", "user_id", "union_id"):
        value = read_value(sender_id, field_name)
        if value:
            return str(value)
    return "unknown"


def extract_message_body_content(body: Any) -> str:
    content = read_value(body, "content", "")
    return str(content or "")


def parse_event_time(value: Any) -> datetime | None:
    if value in (None, ""):
        return None

    try:
        timestamp = float(value)
    except (TypeError, ValueError):
        return None

    if timestamp > 10_000_000_000:
        timestamp /= 1000

    return datetime.fromtimestamp(timestamp).astimezone()


def format_event_time(value: Any) -> str:
    event_time = parse_event_time(value)
    if event_time is not None:
        return event_time.strftime("%Y-%m-%d %H:%M:%S%z")
    return str(value) if value not in (None, "") else "unknown"


def safe_json(response: requests.Response) -> dict[str, Any]:
    try:
        payload = response.json()
    except ValueError:
        return {}
    return payload if isinstance(payload, dict) else {}


def extract_error_message(result: Mapping[str, Any], fallback_text: str) -> str:
    message = str(result.get("msg", "")).strip()
    if message:
        return message
    compact = str(fallback_text or "").strip()
    return compact or "unknown error"


def pretty_json(value: str) -> str | None:
    try:
        parsed = json.loads(value)
    except (TypeError, json.JSONDecodeError):
        return None
    return json.dumps(parsed, ensure_ascii=False, indent=2)


def extract_text_content(raw_content: str) -> str:
    try:
        parsed = json.loads(raw_content)
    except (TypeError, json.JSONDecodeError):
        return str(raw_content or "").strip()

    parts: list[str] = []
    _collect_text_parts(parsed, parts)
    return "\n".join(part for part in parts if part).strip()


def _collect_text_parts(value: Any, parts: list[str]) -> None:
    if isinstance(value, str):
        text = value.strip()
        if text:
            parts.append(text)
        return

    if isinstance(value, list):
        for item in value:
            _collect_text_parts(item, parts)
        return

    if not isinstance(value, dict):
        return

    text_value = value.get("text")
    if isinstance(text_value, str) and text_value.strip():
        parts.append(text_value.strip())

    title = value.get("title")
    if isinstance(title, str) and title.strip():
        parts.append(title.strip())

    for key, nested in value.items():
        if key in {"text", "title"}:
            continue
        if isinstance(nested, (dict, list)):
            _collect_text_parts(nested, parts)
