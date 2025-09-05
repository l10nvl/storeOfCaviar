from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from dateutil import parser as dateparser
from openpyxl import load_workbook


DATE_PATTERN = re.compile(r"(\d{1,2}[\.\-/]\d{1,2}(?:[\.\-/]\d{2,4})?)")


@dataclass
class SheetDate:
	name: str
	order_date: Optional[date]
	is_active_marked: bool
	is_past: bool


@dataclass
class Product:
	id: str
	name: str
	price: Optional[float]
	price_type: str  # 'fixed' or 'by_fact'
	units: str
	in_stock: bool
	photo: Optional[str] = None


def _parse_sheet_date(sheet_name: str, today: date) -> Optional[date]:
	match = DATE_PATTERN.search(sheet_name)
	if not match:
		return None
	text = match.group(1)
	# Try parsing with dayfirst; if year is missing, assume current year
	try:
		dt = dateparser.parse(text, dayfirst=True, default=datetime(today.year, 1, 1))
		return dt.date()
	except Exception:
		return None


def list_sheet_dates(excel_path: str, today: Optional[date] = None) -> List[SheetDate]:
	p = Path(excel_path)
	if not p.exists():
		raise FileNotFoundError(f"Excel file not found: {excel_path}")
	wb = load_workbook(p, read_only=True, data_only=True)
	if today is None:
		today = date.today()
	result: List[SheetDate] = []
	for ws in wb.worksheets:
		name = ws.title
		is_active = name.strip().startswith("-")
		od = _parse_sheet_date(name, today)
		is_past = False
		if od is not None and od < today:
			is_past = True
		result.append(SheetDate(name=name, order_date=od, is_active_marked=is_active, is_past=is_past))
	return result


def get_available_dates(excel_path: str, today: Optional[date] = None) -> List[SheetDate]:
	sheets = list_sheet_dates(excel_path, today=today)
	available: List[SheetDate] = []
	for sd in sheets:
		if sd.is_active_marked and sd.order_date is not None and not sd.is_past:
			available.append(sd)
	return available


def get_outdated_marked_sheets(excel_path: str, today: Optional[date] = None) -> List[SheetDate]:
	sheets = list_sheet_dates(excel_path, today=today)
	return [sd for sd in sheets if sd.is_active_marked and sd.order_date is not None and sd.is_past]


def _normalize_header(cell_value: Optional[str]) -> str:
	if cell_value is None:
		return ""
	return str(cell_value).strip().lower().replace(" ", "_")


def load_products_for_sheet(excel_path: str, sheet_name: str) -> List[Product]:
	p = Path(excel_path)
	if not p.exists():
		raise FileNotFoundError(f"Excel file not found: {excel_path}")
	wb = load_workbook(p, read_only=True, data_only=True)
	if sheet_name not in wb.sheetnames:
		raise ValueError(f"Sheet not found: {sheet_name}")
	ws = wb[sheet_name]

	rows = list(ws.iter_rows(values_only=True))
	if not rows:
		return []
	headers = {idx: _normalize_header(val) for idx, val in enumerate(rows[0])}

	idx_id = _find_header_index(headers, ["id"]) 
	idx_name = _find_header_index(headers, ["name", "товар", "product"]) 
	idx_price = _find_header_index(headers, ["price", "цена"]) 
	idx_price_type = _find_header_index(headers, ["price_type", "тип_цены", "price-type"]) 
	idx_units = _find_header_index(headers, ["units", "расфасовка", "упаковка"]) 
	idx_in_stock = _find_header_index(headers, ["in_stock", "в_наличии", "доступен"]) 
	idx_photo = _find_header_index(headers, ["photo", "фото", "image", "картинка"]) 

	products: List[Product] = []
	for r in rows[1:]:
		if all(v is None for v in r):
			continue
		try:
			pid = str(r[idx_id]).strip() if idx_id is not None and r[idx_id] is not None else ""
			name = str(r[idx_name]).strip() if idx_name is not None and r[idx_name] is not None else ""
			units = str(r[idx_units]).strip() if idx_units is not None and r[idx_units] is not None else ""
			price_raw = r[idx_price] if idx_price is not None else None
			price_type_raw = (str(r[idx_price_type]).strip().lower() if idx_price_type is not None and r[idx_price_type] is not None else "").replace(" ", "_")
			in_stock_raw = r[idx_in_stock] if idx_in_stock is not None else None
			photo_val = (str(r[idx_photo]).strip() if idx_photo is not None and r[idx_photo] is not None else None)

			price_type = "fixed" if price_type_raw in {"fixed", "фикс", "фиксированная", "фиксированная_цена"} else "by_fact"

			price: Optional[float]
			if price_type == "fixed":
				try:
					price = float(price_raw)
				except (TypeError, ValueError):
					price = None
			else:
				price = None

			in_stock = _to_bool(in_stock_raw)

			if not in_stock:
				continue

			if not name:
				continue

			if not pid:
				pid = f"ROW{len(products)+1}"

			products.append(Product(
				id=pid,
				name=name,
				price=price,
				price_type=price_type,
				units=units,
				in_stock=True,
				photo=photo_val or None,
			))
		except Exception:
			# Skip malformed rows
			continue
	return products


def _find_header_index(headers: Dict[int, str], candidates: List[str]) -> Optional[int]:
	for idx, name in headers.items():
		if name in candidates:
			return idx
	return None


def _to_bool(value) -> bool:
	if isinstance(value, bool):
		return value
	if value is None:
		return False
	text = str(value).strip().lower()
	return text in {"true", "1", "да", "+", "y", "yes"} 