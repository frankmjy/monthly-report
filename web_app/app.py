from __future__ import annotations

import argparse
import json
import logging
import sys
from collections import OrderedDict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from threading import Lock
from typing import Any

import yaml
from lark_oapi import EventDispatcherHandler
from lark_oapi.api.im.v1.model.p2_im_message_receive_v1 import P2ImMessageReceiveV1
from lark_oapi.core.enum import LogLevel
from lark_oapi.ws.client import Client as LarkWSClient

LOGGER_NAME = "feishu_listener"
DEFAULT_CONFIG_PATH = Path("config.yaml")
DEFAULT_PRINT_MODE = "summary_raw"
MAX_DEDUP_CACHE_SIZE = 2048
SUPPORTED_LOG_LEVELS = {level.name: level for level in LogLevel}


class ConfigError(ValueError):
    pass


@dataclass(frozen=True)
class FeishuConfig:
    app_id: str
    app_secret: str
    verification_token: str
    encrypt_key: str


@dataclass(frozen=True)
class ListenerConfig:
    target_chat_ids: tuple[str, ...]
    print_mode: str
    log_level: str


@dataclass(frozen=True)
class AppConfig:
    feishu: FeishuConfig
    listener: ListenerConfig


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


class FeishuGroupMessageListener:
    def __init__(self, config: AppConfig, logger: logging.Logger) -> None:
        self._config = config
        self._logger = logger
        self._target_chat_ids = set(config.listener.target_chat_ids)
        self._deduplicator = MessageDeduplicator()

    def build_event_handler(self) -> EventDispatcherHandler:
        log_level = SUPPORTED_LOG_LEVELS[self._config.listener.log_level]
        return (
            EventDispatcherHandler.builder(
                self._config.feishu.encrypt_key,
                self._config.feishu.verification_token,
                log_level,
            )
            .register_p2_im_message_receive_v1(self._handle_message_receive)
            .build()
        )

    def _handle_message_receive(self, data: P2ImMessageReceiveV1) -> None:
        event = data.event if data else None
        message = event.message if event else None
        sender = event.sender if event else None

        if message is None:
            self._logger.warning("Ignored event with no message payload.")
            return

        chat_id = message.chat_id or ""
        message_id = message.message_id or ""

        if chat_id not in self._target_chat_ids:
            self._logger.debug(
                "Ignored message from non-target chat_id=%s message_id=%s",
                chat_id,
                message_id or "<missing>",
            )
            return

        if self._deduplicator.is_duplicate(message_id):
            self._logger.debug("Ignored duplicate message_id=%s", message_id)
            return

        sender_id = _extract_sender_id(sender)
        event_time = _format_event_time(message.create_time)
        message_type = message.message_type or "unknown"
        raw_content = message.content or ""

        self._logger.info(
            "Message received time=%s chat_id=%s message_id=%s sender_id=%s message_type=%s",
            event_time,
            chat_id or "<missing>",
            message_id or "<missing>",
            sender_id,
            message_type,
        )
        self._logger.info("Raw content: %s", raw_content)

        pretty_content = _pretty_json(raw_content)
        if pretty_content is not None:
            self._logger.info("Pretty content:\n%s", pretty_content)


def load_config(path: Path) -> AppConfig:
    raw_config = _read_yaml(path)

    feishu_section = _require_mapping(raw_config, "feishu")
    listener_section = _require_mapping(raw_config, "listener")

    app_id = _require_non_empty_string(feishu_section, "app_id")
    app_secret = _require_non_empty_string(feishu_section, "app_secret")
    verification_token = _optional_string(feishu_section, "verification_token")
    encrypt_key = _optional_string(feishu_section, "encrypt_key")

    target_chat_ids = _require_non_empty_string_list(listener_section, "target_chat_ids")
    print_mode = _optional_string(listener_section, "print_mode", DEFAULT_PRINT_MODE) or DEFAULT_PRINT_MODE
    if print_mode != DEFAULT_PRINT_MODE:
        raise ConfigError(f"Unsupported listener.print_mode: {print_mode}")

    log_level = (_optional_string(listener_section, "log_level", "INFO") or "INFO").upper()
    if log_level not in SUPPORTED_LOG_LEVELS:
        supported = ", ".join(SUPPORTED_LOG_LEVELS.keys())
        raise ConfigError(f"Unsupported listener.log_level: {log_level}. Expected one of: {supported}")

    return AppConfig(
        feishu=FeishuConfig(
            app_id=app_id,
            app_secret=app_secret,
            verification_token=verification_token,
            encrypt_key=encrypt_key,
        ),
        listener=ListenerConfig(
            target_chat_ids=tuple(dict.fromkeys(target_chat_ids)),
            print_mode=print_mode,
            log_level=log_level,
        ),
    )


def main(argv: list[str] | None = None) -> int:
    args = _parse_args(argv)
    config_path = Path(args.config).expanduser()

    try:
        config = load_config(config_path)
    except ConfigError as exc:
        print(f"Config error: {exc}", file=sys.stderr)
        return 2

    logger = _configure_logging(config.listener.log_level)
    logger.info("Loaded config from %s", config_path.resolve())
    logger.info("Target chat_ids: %s", ", ".join(config.listener.target_chat_ids))
    logger.info("Starting Feishu long-connection listener.")

    listener = FeishuGroupMessageListener(config, logger)
    event_handler = listener.build_event_handler()
    log_level = SUPPORTED_LOG_LEVELS[config.listener.log_level]
    client = LarkWSClient(
        config.feishu.app_id,
        config.feishu.app_secret,
        log_level=log_level,
        event_handler=event_handler,
        auto_reconnect=True,
    )

    try:
        client.start()
    except KeyboardInterrupt:
        logger.info("Listener stopped by user.")
        return 0
    except Exception:
        logger.exception("Listener exited with an error.")
        return 1

    return 0


def _parse_args(argv: list[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Listen to Feishu group messages via long connection.",
    )
    parser.add_argument(
        "--config",
        default=str(DEFAULT_CONFIG_PATH),
        help="Path to the YAML config file. Defaults to ./config.yaml",
    )
    return parser.parse_args(argv)


def _configure_logging(log_level_name: str) -> logging.Logger:
    logger = logging.getLogger(LOGGER_NAME)
    logger.handlers.clear()
    logger.propagate = False

    handler = logging.StreamHandler(sys.stdout)
    handler.setFormatter(logging.Formatter("[APP] [%(asctime)s] [%(levelname)s] %(message)s"))
    logger.addHandler(handler)
    logger.setLevel(getattr(logging, log_level_name, logging.INFO))
    return logger


def _read_yaml(path: Path) -> dict[str, Any]:
    if not path.exists():
        raise ConfigError(f"Config file not found: {path}")

    try:
        content = path.read_text(encoding="utf-8")
    except OSError as exc:
        raise ConfigError(f"Failed to read config file {path}: {exc}") from exc

    try:
        data = yaml.safe_load(content) or {}
    except yaml.YAMLError as exc:
        raise ConfigError(f"Invalid YAML in config file {path}: {exc}") from exc

    if not isinstance(data, dict):
        raise ConfigError("Config root must be a mapping.")
    return data


def _require_mapping(data: dict[str, Any], key: str) -> dict[str, Any]:
    value = data.get(key)
    if not isinstance(value, dict):
        raise ConfigError(f"Config section '{key}' must be a mapping.")
    return value


def _require_non_empty_string(data: dict[str, Any], key: str) -> str:
    value = data.get(key)
    if not isinstance(value, str) or not value.strip():
        raise ConfigError(f"Config value '{key}' must be a non-empty string.")
    return value.strip()


def _optional_string(data: dict[str, Any], key: str, default: str = "") -> str:
    value = data.get(key, default)
    if value is None:
        return default
    if not isinstance(value, str):
        raise ConfigError(f"Config value '{key}' must be a string.")
    return value.strip()


def _require_non_empty_string_list(data: dict[str, Any], key: str) -> list[str]:
    value = data.get(key)
    if not isinstance(value, list) or not value:
        raise ConfigError(f"Config value '{key}' must be a non-empty list.")

    result: list[str] = []
    for index, item in enumerate(value):
        if not isinstance(item, str) or not item.strip():
            raise ConfigError(f"Config value '{key}[{index}]' must be a non-empty string.")
        result.append(item.strip())
    return result


def _extract_sender_id(sender: Any) -> str:
    sender_id = getattr(sender, "sender_id", None)
    for field_name in ("open_id", "user_id", "union_id"):
        value = getattr(sender_id, field_name, None)
        if value:
            return value
    return "unknown"


def _format_event_time(value: Any) -> str:
    if value in (None, ""):
        return "unknown"

    try:
        timestamp = float(value)
    except (TypeError, ValueError):
        return str(value)

    if timestamp > 10_000_000_000:
        timestamp /= 1000

    return datetime.fromtimestamp(timestamp).astimezone().strftime("%Y-%m-%d %H:%M:%S%z")


def _pretty_json(value: str) -> str | None:
    try:
        parsed = json.loads(value)
    except (TypeError, json.JSONDecodeError):
        return None
    return json.dumps(parsed, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    raise SystemExit(main())
