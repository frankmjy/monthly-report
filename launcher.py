"""
Launcher for the web app and Feishu listener.
"""

from __future__ import annotations

import logging
import os
import sys
import threading
import time
import webbrowser
from pathlib import Path


class SuppressApiLogsFilter(logging.Filter):
    """Hide noisy polling endpoints from the Flask dev server console output."""

    def filter(self, record: logging.LogRecord) -> bool:
        message = record.getMessage()
        return "GET /api/logs" not in message


def start_browser(host: str, port: int) -> None:
    """Open the browser after the web server starts."""
    time.sleep(2)
    url = f"http://{host}:{port}"
    print(f"Opening browser: {url}")
    webbrowser.open(url)


def print_auto_log(message: str, level: str = "info") -> None:
    """Print automation logs to the console window."""
    print(f"[AUTO] [{level.upper()}] {message}", flush=True)


def run_web_server(flask_app, host: str, port: int) -> None:
    """Run the Flask dev server in a background thread."""
    werkzeug_logger = logging.getLogger("werkzeug")
    if not any(isinstance(current_filter, SuppressApiLogsFilter) for current_filter in werkzeug_logger.filters):
        werkzeug_logger.addFilter(SuppressApiLogsFilter())
    flask_app.run(host=host, port=port, debug=False, use_reloader=False)


def keep_process_alive() -> None:
    """Keep the process alive when the listener is not running."""
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        print("Stopping service...")


def main() -> None:
    print("=" * 60)
    print("  Monthly Report Web Tool")
    print("=" * 60)
    print()

    if getattr(sys, "frozen", False):
        current_dir = Path(sys.executable).resolve().parent
    else:
        current_dir = Path(__file__).resolve().parent
    os.chdir(current_dir)

    print(f"Working directory: {current_dir}")
    print()

    try:
        from app import (
            APP_HOST,
            APP_PORT,
            app,
            get_previous_year_month,
            handle_monthly_report_trigger,
            load_config,
            try_send_feishu_feedback,
        )
        from feishu_listener import (
            ConfigError,
            FeishuMessageEvent,
            LARK_IMPORT_ERROR,
            build_settings,
            configure_logger,
            run_listener_forever,
        )

        config = load_config()

        def on_feishu_message(message_event: FeishuMessageEvent) -> None:
            if str(message_event.sender_type).lower() == "app":
                print_auto_log(f"Ignored app feedback message: {message_event.message_id}", "info")
                return

            try:
                triggered = handle_monthly_report_trigger(
                    message_event.text_content or message_event.raw_content,
                    reference_time=message_event.event_time,
                    source_chat_id=message_event.chat_id,
                    external_log=print_auto_log,
                )
            except Exception as exc:
                print_auto_log(f"Automatic monthly report flow failed: {exc}", "error")
                return

            if triggered:
                year, month_number, _month_label = get_previous_year_month(message_event.event_time)
                success_message = f"自动报表任务成功：{year}年{month_number}月邮件已发送。"
                try_send_feishu_feedback(
                    message_event.chat_id,
                    success_message,
                    config=load_config(),
                    external_log=print_auto_log,
                )
                print_auto_log(f"Processed trigger message: {message_event.message_id}")
            else:
                preview_text = (message_event.text_content or message_event.raw_content or "").strip()
                if len(preview_text) > 80:
                    preview_text = preview_text[:77] + "..."
                print_auto_log(
                    f"Target group message did not match trigger rule, skipped: {preview_text or '<empty>'}",
                    "info",
                )

        server_thread = threading.Thread(
            target=run_web_server,
            args=(app, APP_HOST, APP_PORT),
            name="web-server",
            daemon=True,
        )
        server_thread.start()

        browser_thread = threading.Thread(target=start_browser, args=(APP_HOST, APP_PORT), daemon=True)
        browser_thread.start()

        print(f"Server address: http://{APP_HOST}:{APP_PORT}")
        print()
        print("Tips:")
        print("  - The browser will open automatically")
        print("  - The console will poll the target Feishu group every 5 seconds")
        print("  - Keyword matching checks messages from the last 1 minute")
        print("  - Press Ctrl+C to stop the service")
        print()
        print("=" * 60)

        if LARK_IMPORT_ERROR is not None:
            print_auto_log(f"Feishu listener disabled because dependency import failed: {LARK_IMPORT_ERROR}", "error")
            keep_process_alive()
            return

        try:
            settings = build_settings(config)
        except ConfigError as exc:
            print_auto_log(f"Feishu listener disabled: {exc}", "error")
            keep_process_alive()
            return

        logger = configure_logger(settings.log_level)
        logger.info("Feishu polling listener is running in the main thread.")
        logger.info("Target chat_ids: %s", ", ".join(settings.target_chat_ids))
        run_listener_forever(settings, on_message=on_feishu_message)
        print_auto_log("Feishu listener exited. The web service is still running.", "error")
        keep_process_alive()
    except Exception as exc:
        print(f"Error: {exc}")
        input("Press Enter to exit...")
        sys.exit(1)


if __name__ == "__main__":
    main()
