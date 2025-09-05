from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


def _read_json(path: Path, default):
	if not path.exists():
		return default
	with path.open("r", encoding="utf-8") as f:
		try:
			return json.load(f)
		except json.JSONDecodeError:
			return default


def _write_json(path: Path, data) -> None:
	path.parent.mkdir(parents=True, exist_ok=True)
	with path.open("w", encoding="utf-8") as f:
		json.dump(data, f, ensure_ascii=False, indent=2)


class OrderStorage:
	def __init__(self, orders_path: str, counter_path: str) -> None:
		self.orders_file = Path(orders_path)
		self.counter_file = Path(counter_path)
		self.orders_file.parent.mkdir(parents=True, exist_ok=True)
		self.counter_file.parent.mkdir(parents=True, exist_ok=True)
		if not self.orders_file.exists():
			self.orders_file.write_text("[]", encoding="utf-8")
		if not self.counter_file.exists():
			self.counter_file.write_text("{}", encoding="utf-8")

	def _load_orders(self) -> List[Dict[str, Any]]:
		return _read_json(self.orders_file, default=[])

	def _save_orders(self, orders: List[Dict[str, Any]]) -> None:
		_write_json(self.orders_file, orders)

	def _load_counters(self) -> Dict[str, int]:
		return _read_json(self.counter_file, default={})

	def _save_counters(self, counters: Dict[str, int]) -> None:
		_write_json(self.counter_file, counters)

	def get_next_booking_id(self, now: datetime) -> int:
		year_key = str(now.year)
		counters = self._load_counters()
		next_value = int(counters.get(year_key, 0)) + 1
		counters[year_key] = next_value
		self._save_counters(counters)
		return next_value

	def create_order(self, order: Dict[str, Any]) -> Dict[str, Any]:
		orders = self._load_orders()
		orders.append(order)
		self._save_orders(orders)
		return order

	def update_order(self, booking_id: int, updater) -> Optional[Dict[str, Any]]:
		orders = self._load_orders()
		updated: Optional[Dict[str, Any]] = None
		for idx, o in enumerate(orders):
			if int(o.get("booking_id", -1)) == int(booking_id) and o.get("status", "active") != "cancelled":
				new_o = updater(dict(o))
				orders[idx] = new_o
				updated = new_o
				break
		if updated is not None:
			self._save_orders(orders)
		return updated

	def cancel_order(self, booking_id: int) -> Optional[Dict[str, Any]]:
		def _cancel(existing: Dict[str, Any]) -> Dict[str, Any]:
			if existing.get("status") == "cancelled":
				return existing
			return {
				**existing,
				"status": "cancelled",
				"cancelled_at": datetime.now(timezone.utc).isoformat(),
			}
		return self.update_order(booking_id, _cancel)

	def get_order(self, booking_id: int) -> Optional[Dict[str, Any]]:
		orders = self._load_orders()
		for o in orders:
			if int(o.get("booking_id", -1)) == int(booking_id):
				return o
		return None

	def list_orders(self) -> List[Dict[str, Any]]:
		return self._load_orders() 