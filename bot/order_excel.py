from __future__ import annotations

import logging
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from openpyxl import Workbook, load_workbook

try:
	from .storage import OrderStorage
except ImportError:
	from storage import OrderStorage


ORDERS_HEADERS = [
	"booking_id",
	"user_id",
	"customer_name",
	"phone",
	"product_name",
	"qty",
	"date_sheet",
	"created_at",
]


def _ensure_workbook(path: Path) -> None:
	if not path.exists():
		wb = Workbook()
		ws = wb.active
		ws.title = "orders"
		ws.append(ORDERS_HEADERS)
		wb.save(path)


def append_order_positions(orders_xlsx_path: str, booking_id: int, user_id: int, customer_name: str, phone: str, date_sheet: str, items: List[Dict], created_at: datetime) -> None:
	path = Path(orders_xlsx_path)
	_ensure_workbook(path)
	
	try:
		wb = load_workbook(path)
		ws = wb["orders"] if "orders" in wb.sheetnames else wb.active
		for it in items:
			ws.append([
				booking_id,
				user_id,
				customer_name,
				phone,
				it.get("name"),
				int(it.get("qty", 0)),
				date_sheet,
				created_at.isoformat(),
			])
		wb.save(path)
	except PermissionError:
		raise Exception(f"Не удается сохранить заказ в файл {orders_xlsx_path}. Закройте Excel файл и попробуйте снова.")
	except Exception as e:
		raise Exception(f"Ошибка при сохранении заказа: {e}")


def delete_booking(orders_xlsx_path: str, booking_id: int) -> None:
	path = Path(orders_xlsx_path)
	if not path.exists():
		return
	
	try:
		wb = load_workbook(path)
		ws = wb["orders"] if "orders" in wb.sheetnames else wb.active
		rows_to_keep = []
		for idx, row in enumerate(ws.iter_rows(values_only=True)):
			if idx == 0:
				rows_to_keep.append(row)
				continue
			try:
				# Проверяем booking_id (колонка 0)
				if int(row[0]) != int(booking_id):
					rows_to_keep.append(row)
			except Exception:
				rows_to_keep.append(row)
		# rewrite sheet
		ws.delete_rows(1, ws.max_row)
		for r in rows_to_keep:
			ws.append(list(r))
		wb.save(path)
	except PermissionError:
		raise Exception(f"Не удается удалить заказ из файла {orders_xlsx_path}. Закройте Excel файл и попробуйте снова.")
	except Exception as e:
		raise Exception(f"Ошибка при удалении заказа: {e}")


def read_booking(orders_xlsx_path: str, booking_id: int) -> Dict:
	"""Return booking meta and positions from orders.xlsx.
	Returns {"booking_id", "customer_name", "phone", "date_sheet", "items": [{"product_name", "qty"}, ...]}
	If not found, returns {}.
	"""
	path = Path(orders_xlsx_path)
	if not path.exists():
		return {}
	wb = load_workbook(path, read_only=True, data_only=True)
	ws = wb["orders"] if "orders" in wb.sheetnames else wb.active
	items: List[Dict] = []
	meta: Dict = {}
	first = True
	for row in ws.iter_rows(values_only=True):
		if first:
			first = False
			continue
		try:
			b_id = int(row[0])
		except Exception:
			continue
		if b_id == int(booking_id):
			meta.setdefault("booking_id", b_id)
			meta.setdefault("user_id", row[1])
			meta.setdefault("customer_name", row[2])
			meta.setdefault("phone", row[3])
			meta.setdefault("date_sheet", row[6])
			items.append({"product_name": row[4], "qty": int(row[5]) if row[5] is not None else 0})
	if not meta:
		return {}
	meta["items"] = items
	return meta


def write_summary_from_orders(orders_xlsx_path: str, summary_xlsx_path: str, products: List[Product] = None) -> None:
	"""Создает сводку по заказам для поставщика: товар, единица, количество, дата."""
	orders_path = Path(orders_xlsx_path)
	if not orders_path.exists():
		# create empty summary
		try:
			wb_s = Workbook()
			ws_s = wb_s.active
			ws_s.title = "summary"
			ws_s.append(["product_name", "unit", "total_qty", "date"])
			wb_s.save(summary_xlsx_path)
		except PermissionError:
			raise Exception(f"Не удается создать файл сводки {summary_xlsx_path}. Закройте Excel файл и попробуйте снова.")
		return
	
	# Создаем словарь товаров для быстрого поиска единиц
	products_dict = {}
	if products:
		products_dict = {p.name: p.units or "" for p in products}
	
	try:
		wb = load_workbook(orders_path, read_only=True, data_only=True)
		ws = wb["orders"] if "orders" in wb.sheetnames else wb.active
		
		# Группируем по товару + единице + дате
		summary_data = {}
		first = True
		
		for row in ws.iter_rows(values_only=True):
			if first:
				first = False
				continue
			
			try:
				product_name = str(row[4])  # product_name в колонке 4
				qty = int(row[5]) if row[5] is not None else 0  # qty в колонке 5
				date_sheet = str(row[6])  # date_sheet в колонке 6
				
				# Получаем единицу из products или используем пустую строку
				unit = products_dict.get(product_name, "")
				
				# Ключ для группировки: товар + единица + дата
				key = (product_name, unit, date_sheet)
				
				if key not in summary_data:
					summary_data[key] = {
						"product_name": product_name,
						"unit": unit,
						"date": date_sheet,
						"total_qty": 0
					}
				
				summary_data[key]["total_qty"] += qty
				
			except Exception as e:
				logging.warning(f"Error processing row in summary: {e}, row: {row}")
				continue
		
		# Записываем сводку в Excel
		s_path = Path(summary_xlsx_path)
		wb_s = Workbook()
		ws_s = wb_s.active
		ws_s.title = "summary"
		
		# Заголовки: товар, единица, количество, дата
		ws_s.append(["product_name", "unit", "total_qty", "date"])
		
		# Сортируем по дате, затем по названию товара
		sorted_items = sorted(summary_data.items(), key=lambda x: (x[1]["date"], x[1]["product_name"]))
		
		for key, data in sorted_items:
			ws_s.append([
				data["product_name"],
				data["unit"],
				data["total_qty"],
				data["date"]
			])
		
		wb_s.save(s_path)
		logging.info(f"Summary updated successfully with {len(sorted_items)} items")
		
	except PermissionError:
		raise Exception(f"Не удается обновить файл сводки {summary_xlsx_path}. Закройте Excel файл и попробуйте снова.")
	except Exception as e:
		raise Exception(f"Ошибка при обновлении сводки: {e}")


class OrderExcelStorage:
	"""Excel-based order storage that integrates with existing functions."""
	
	def __init__(self, orders_excel_path: str, summary_excel_path: str, counter_path: str) -> None:
		self.orders_excel_path = orders_excel_path
		self.summary_excel_path = summary_excel_path
		self.counter_storage = OrderStorage("", counter_path)  # Only use for counter
		
		# Ensure directories exist
		Path(orders_excel_path).parent.mkdir(parents=True, exist_ok=True)
		Path(summary_excel_path).parent.mkdir(parents=True, exist_ok=True)
	
	def get_next_booking_id(self, now: datetime) -> int:
		"""Get next booking ID using the counter storage."""
		return self.counter_storage.get_next_booking_id(now)
	
	def _load_products_for_summary(self) -> List[Product]:
		"""Загружает продукты для создания сводки."""
		try:
			# Пытаемся загрузить продукты из config.excel_path
			# Для этого нужно получить доступ к config
			from excel_loader import load_products_for_sheet
			import os
			
			# Ищем файл products.xlsx в той же папке, что и orders.xlsx
			products_path = os.path.join(os.path.dirname(self.orders_excel_path), "products.xlsx")
			if os.path.exists(products_path):
				# Загружаем все активные листы
				from excel_loader import get_available_dates
				dates = get_available_dates(products_path)
				all_products = []
				for date in dates:
					products = load_products_for_sheet(products_path, date.name)
					all_products.extend(products)
				return all_products
			else:
				logging.warning(f"Products file not found: {products_path}")
				return []
		except Exception as e:
			logging.error(f"Failed to load products for summary: {e}")
			return []
	
	def create_order(self, order: Dict[str, Any]) -> Dict[str, Any]:
		"""Create a new order and save to Excel."""
		booking_id = order["booking_id"]
		# Формируем customer_name: имя + username (если есть)
		name = order.get("name", "")
		username = order.get("username", "")
		if name and username:
			customer_name = f"{name} @{username}"
		elif name:
			customer_name = name
		elif username:
			customer_name = f"@{username}"
		else:
			customer_name = "Неизвестный пользователь"
		phone = order.get("phone", "")
		date_sheet = order.get("date_sheet", "")
		positions = order.get("positions", [])
		created_at = datetime.fromisoformat(order["created_at"]) if isinstance(order["created_at"], str) else order["created_at"]
		
		logging.info(f"Creating order: booking_id={booking_id}, customer_name='{customer_name}', username={order.get('username')}, phone={phone}")
		
		# Save to Excel
		append_order_positions(
			self.orders_excel_path,
			booking_id,
			order.get("user_id", 0),  # Добавляем user_id
			customer_name,
			phone,
			date_sheet,
			positions,
			created_at
		)
		
		# Update summary
		products = self._load_products_for_summary()
		write_summary_from_orders(self.orders_excel_path, self.summary_excel_path, products)
		
		return order
	
	def get_order_by_id(self, booking_id: int) -> Optional[Dict[str, Any]]:
		"""Get order by booking ID from Excel."""
		return read_booking(self.orders_excel_path, booking_id) or None
	
	def delete_order_by_id(self, booking_id: int) -> Optional[Dict[str, Any]]:
		"""Delete order by booking ID from Excel."""
		# First try to get the order info before deleting
		order_info = self.get_order_by_id(booking_id)
		if order_info:
			delete_booking(self.orders_excel_path, booking_id)
			# Update summary after deletion
			products = self._load_products_for_summary()
			write_summary_from_orders(self.orders_excel_path, self.summary_excel_path, products)
			return {"booking_id": booking_id, "status": "deleted"}
		return None
	
	def get_orders_by_phone(self, phone: str) -> List[Dict[str, Any]]:
		"""Get all orders by phone number from Excel."""
		path = Path(self.orders_excel_path)
		if not path.exists():
			return []
		
		try:
			wb = load_workbook(path, read_only=True, data_only=True)
			ws = wb["orders"] if "orders" in wb.sheetnames else wb.active
			
			orders_by_id = {}  # Group by booking_id
			first = True
			
			for row in ws.iter_rows(values_only=True):
				if first:
					first = False
					continue
				
				try:
					row_phone = str(row[3]).strip()  # Phone is in column 4 (index 3)
					if row_phone == phone:
						booking_id = int(row[0])
						user_id = int(row[1])
						product_name = str(row[4])
						qty = int(row[5]) if row[5] is not None else 0
						date_sheet = str(row[6])
						
						if booking_id not in orders_by_id:
							orders_by_id[booking_id] = {
								"booking_id": booking_id,
								"user_id": user_id,
								"date_sheet": date_sheet,
								"items": []
							}
						
						orders_by_id[booking_id]["items"].append({
							"product_name": product_name,
							"qty": qty
						})
				except Exception:
					continue
			
			return list(orders_by_id.values())
			
		except Exception as e:
			logging.error(f"Failed to read orders by phone: {e}")
			return []
	
	def get_orders_by_username(self, username: str) -> List[Dict[str, Any]]:
		"""Get all orders by username from Excel."""
		path = Path(self.orders_excel_path)
		if not path.exists():
			logging.warning(f"Orders file not found: {self.orders_excel_path}")
			return []
		
		try:
			wb = load_workbook(path, read_only=True, data_only=True)
			ws = wb["orders"] if "orders" in wb.sheetnames else wb.active
			
			logging.info(f"Searching for username: '{username}' in orders file")
			
			orders_by_id = {}  # Group by booking_id
			first = True
			
			for row in ws.iter_rows(values_only=True):
				if first:
					first = False
					continue
				
				try:
					# Ищем username в customer_name (колонка 3, индекс 2)
					customer_name = str(row[2]).strip()
					logging.info(f"Checking row: booking_id={row[0]}, user_id={row[1]}, customer_name='{customer_name}', phone={row[3]}")
					
					# Проверяем разные варианты поиска username
					username_found = (
						username in customer_name or 
						f"@{username}" in customer_name or
						customer_name.endswith(f" @{username}") or
						customer_name.startswith(f"@{username}")
					)
					
					if username_found:
						logging.info(f"Found match for username '{username}' in customer_name '{customer_name}'")
						booking_id = int(row[0])
						user_id = int(row[1])
						product_name = str(row[4])
						qty = int(row[5]) if row[5] is not None else 0
						date_sheet = str(row[6])
						
						if booking_id not in orders_by_id:
							orders_by_id[booking_id] = {
								"booking_id": booking_id,
								"user_id": user_id,
								"date_sheet": date_sheet,
								"items": []
							}
						
						orders_by_id[booking_id]["items"].append({
							"product_name": product_name,
							"qty": qty
						})
				except Exception as e:
					logging.error(f"Error processing row: {e}, row: {row}")
					continue
			
			logging.info(f"Total orders found for username '{username}': {len(orders_by_id)}")
			return list(orders_by_id.values())
			
		except Exception as e:
			logging.error(f"Failed to read orders by username: {e}")
			return []
	
	def get_orders_by_chat_id(self, chat_id: int) -> List[Dict[str, Any]]:
		"""Get all orders by chat_id from Excel."""
		path = Path(self.orders_excel_path)
		if not path.exists():
			return []
		
		try:
			wb = load_workbook(path, read_only=True, data_only=True)
			ws = wb["orders"] if "orders" in wb.sheetnames else wb.active
			
			orders_by_id = {}  # Group by booking_id
			first = True
			
			for row in ws.iter_rows(values_only=True):
				if first:
					first = False
					continue
				
				try:
					# Ищем chat_id в customer_name (колонка 3, индекс 2)
					# Это запасной вариант, если username не найден
					customer_name = str(row[2]).strip()
					if str(chat_id) in customer_name:
						booking_id = int(row[0])
						user_id = int(row[1])
						product_name = str(row[4])
						qty = int(row[5]) if row[5] is not None else 0
						date_sheet = str(row[6])
						
						if booking_id not in orders_by_id:
							orders_by_id[booking_id] = {
								"booking_id": booking_id,
								"user_id": user_id,
								"date_sheet": date_sheet,
								"items": []
							}
						
						orders_by_id[booking_id]["items"].append({
							"product_name": product_name,
							"qty": qty
						})
				except Exception:
					continue
			
			return list(orders_by_id.values())
			
		except Exception as e:
			logging.error(f"Failed to read orders by chat_id: {e}")
			return []
	
	def get_orders_by_user_id(self, user_id: int) -> List[Dict[str, Any]]:
		"""Get all orders by Telegram user_id from Excel. This is the most secure method."""
		path = Path(self.orders_excel_path)
		if not path.exists():
			logging.warning(f"Orders file not found: {self.orders_excel_path}")
			return []
		
		try:
			wb = load_workbook(path, read_only=True, data_only=True)
			ws = wb["orders"] if "orders" in wb.sheetnames else wb.active
			
			logging.info(f"Searching for user_id: {user_id} in orders file")
			
			orders_by_id = {}  # Group by booking_id
			first = True
			
			for row in ws.iter_rows(values_only=True):
				if first:
					first = False
					continue
				
				try:
					# Проверяем user_id (колонка 1, индекс 1)
					row_user_id = int(row[1])
					if row_user_id == user_id:
						logging.info(f"Found match for user_id {user_id}")
						booking_id = int(row[0])
						product_name = str(row[4])
						qty = int(row[5]) if row[5] is not None else 0
						date_sheet = str(row[6])
						
						if booking_id not in orders_by_id:
							orders_by_id[booking_id] = {
								"booking_id": booking_id,
								"user_id": user_id,
								"date_sheet": date_sheet,
								"items": []
							}
						
						orders_by_id[booking_id]["items"].append({
							"product_name": product_name,
							"qty": qty
						})
				except Exception as e:
					logging.error(f"Error processing row: {e}, row: {row}")
					continue
			
			logging.info(f"Total orders found for user_id {user_id}: {len(orders_by_id)}")
			return list(orders_by_id.values())
			
		except Exception as e:
			logging.error(f"Failed to read orders by user_id: {e}")
			return []


