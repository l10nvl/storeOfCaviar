from __future__ import annotations

import json
import os
from dataclasses import dataclass
from pathlib import Path
from typing import List, Optional

from pydantic import BaseModel, ValidationError


class AppConfig(BaseModel):
	token: str
	excel_path: str = "bot/data/products.xlsx"
	storage_path: str = "bot/data/orders.json"  # не используется, оставлено для совместимости
	counter_path: str = "bot/data/booking_counter.json"
	orders_xlsx_path: str = "bot/data/orders.xlsx"
	summary_xlsx_path: str = "bot/data/summary.xlsx"
	owner_chat_ids: List[int] = []
	notifications_enabled: bool = True
	timezone: str = "Europe/Moscow"
	greeting_text: str = (
		"Здравствуйте! Я помогу оформить заказ на икру и рыбу. "
		"Выберите доступную дату, добавьте товары в корзину, укажите телефон и подтвердите."
	)
	admin_notify_outdated_on_startup: bool = True
	admin_notify_no_dates: bool = True


def _read_json_if_exists(path: Path) -> dict:
	if path.exists():
		with path.open("r", encoding="utf-8") as f:
			try:
				return json.load(f)
			except json.JSONDecodeError:
				# Пустой или битый файл конфигурации игнорируем
				return {}
	return {}


def load_config() -> AppConfig:
	"""Load config from `bot/config.json` or `config.json`, then overlay env vars."""
	# Base defaults
	base: dict = {}

	# JSON files (project-local overrides)
	json_candidates = [
		Path("bot/config.json"),
		Path("config.json"),
	]
	for candidate in json_candidates:
		base.update(_read_json_if_exists(candidate))

	# Environment overlays
	env_token = os.getenv("TELEGRAM_TOKEN") or os.getenv("BOT_TOKEN")
	if env_token:
		base["token"] = env_token

	for key in [
		("excel_path", "EXCEL_PATH"),
		("storage_path", "STORAGE_PATH"),
		("counter_path", "COUNTER_PATH"),
		("timezone", "TIMEZONE"),
		("greeting_text", "GREETING_TEXT"),
	]:
		val = os.getenv(key[1])
		if val:
			base[key[0]] = val

	env_owner_ids = os.getenv("OWNER_CHAT_IDS")
	if env_owner_ids:
		try:
			owner_ids = [int(x.strip()) for x in env_owner_ids.split(",") if x.strip()]
			base["owner_chat_ids"] = owner_ids
		except ValueError:
			pass

	env_notify = os.getenv("NOTIFICATIONS_ENABLED")
	if env_notify is not None:
		base["notifications_enabled"] = env_notify.lower() in {"1", "true", "yes", "on"}

	env_outdated = os.getenv("ADMIN_NOTIFY_OUTDATED_ON_STARTUP")
	if env_outdated is not None:
		base["admin_notify_outdated_on_startup"] = env_outdated.lower() in {"1", "true", "yes", "on"}

	env_no_dates = os.getenv("ADMIN_NOTIFY_NO_DATES")
	if env_no_dates is not None:
		base["admin_notify_no_dates"] = env_no_dates.lower() in {"1", "true", "yes", "on"}

	try:
		config = AppConfig(**base)
	except ValidationError as ve:
		raise RuntimeError(f"Config validation error: {ve}")

	# Ensure data directories exist
	for path_key in ["excel_path", "storage_path", "counter_path"]:
		p = Path(getattr(config, path_key)).parent
		p.mkdir(parents=True, exist_ok=True)
	# ensure excel outputs dirs
	for path_key in ["orders_xlsx_path", "summary_xlsx_path"]:
		p = Path(getattr(config, path_key)).parent
		p.mkdir(parents=True, exist_ok=True)

	# Initialize storage files if missing
	storage_file = Path(config.storage_path)
	if not storage_file.exists():
		storage_file.write_text("[]", encoding="utf-8")

	counter_file = Path(config.counter_path)
	if not counter_file.exists():
		counter_file.write_text("{}", encoding="utf-8")

	return config 