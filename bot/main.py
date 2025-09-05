from __future__ import annotations

import asyncio
from dataclasses import asdict
import logging
from datetime import datetime
from typing import Any, Dict, List, Optional

from telegram import (
	InlineKeyboardButton,
	InlineKeyboardMarkup,
	ReplyKeyboardMarkup,
	Update,
	CallbackQuery,
)
from telegram.constants import ParseMode
from telegram.ext import (
	Application,
	ApplicationBuilder,
	CallbackContext,
	CallbackQueryHandler,
	CommandHandler,
	MessageHandler,
	filters,
)

try:
	from .config import load_config, AppConfig
	from .excel_loader import get_available_dates, get_outdated_marked_sheets, load_products_for_sheet, Product, SheetDate
	from .storage import OrderStorage
	from .validators import validate_and_normalize_ru_phone
	from .order_excel import OrderExcelStorage
except ImportError:
	# Fallback for direct script execution: python bot/main.py
	import os, sys
	sys.path.append(os.path.dirname(os.path.abspath(__file__)))
	from config import load_config, AppConfig  # type: ignore
	from excel_loader import get_available_dates, get_outdated_marked_sheets, load_products_for_sheet, Product, SheetDate  # type: ignore
	from storage import OrderStorage  # type: ignore
	from validators import validate_and_normalize_ru_phone  # type: ignore
	from order_excel import OrderExcelStorage  # type: ignore

try:
	from zoneinfo import ZoneInfo
except Exception:  # pragma: no cover
	ZoneInfo = None  # type: ignore


MAIN_NEW = "main_new"
MAIN_EDIT = "main_edit"
MAIN_HISTORY = "main_history"
MAIN_MENU = "main_menu"
DATE_PREFIX = "date_"
PROD_PREFIX = "prod_"
GO_PHONE = "go_phone"
CONFIRM_ORDER = "confirm_order"
CANCEL_FLOW = "cancel_flow"
ADD_MORE = "add_more"
CLEAR_CART = "clear_cart"

EDIT_START = "edit_start"
EDIT_CANCEL = "edit_cancel"
CONFIRM_EDIT = "confirm_edit"
GO_BACK = "go_back"

# Quantity selection constants
QTY_PREFIX = "qty_"
QTY_MORE = "qty_more"

# Edit order constants
EDIT_ORDER_PREFIX = "edit_order_"

# Reply Keyboard constants
REPLY_NEW_ORDER = "🛒 Оформить заказ"
REPLY_EDIT_ORDER = "✏️ Редактировать заказ"
REPLY_MY_ORDERS = "📋 Мои заказы"
REPLY_MAIN_MENU = "🏠 Главное меню"
REPLY_BACK = "⏪ Назад"
REPLY_CANCEL = "❌ Отмена"
REPLY_CONFIRM = "✅ Подтвердить"
REPLY_ADD_MORE = "➕ Добавить товары"
REPLY_CLEAR_CART = "🗑️ Очистить корзину"
REPLY_READY = "✅ Готово"


def _tz_now(config: AppConfig) -> datetime:
	if ZoneInfo is not None:
		try:
			return datetime.now(ZoneInfo(config.timezone))
		except Exception:
			return datetime.now()
	return datetime.now()




def _build_main_menu() -> InlineKeyboardMarkup:
	keyboard = [
		[
			InlineKeyboardButton(text="Оформить новый заказ", callback_data=MAIN_NEW),
		],
		[
			InlineKeyboardButton(text="Редактировать заказ", callback_data=MAIN_EDIT),
		],
		[
			InlineKeyboardButton(text="Мои заказы", callback_data=MAIN_HISTORY),
		],
	]
	return InlineKeyboardMarkup(keyboard)

def _add_main_menu_button(keyboard: List[List[InlineKeyboardButton]]) -> List[List[InlineKeyboardButton]]:
	"""Добавляет кнопку 'В главное меню' к существующей клавиатуре."""
	result = keyboard.copy()
	result.append([InlineKeyboardButton(text="В главное меню", callback_data=MAIN_MENU)])
	return result


def _add_back_button(keyboard: List[List[InlineKeyboardButton]]) -> List[List[InlineKeyboardButton]]:
	"""Добавляет кнопку 'Назад⏪' к существующей клавиатуре."""
	result = keyboard.copy()
	result.append([InlineKeyboardButton(text="Назад⏪", callback_data=GO_BACK)])
	return result


def _build_main_reply_keyboard() -> ReplyKeyboardMarkup:
	"""Строит основную Reply клавиатуру."""
	keyboard = [
		[REPLY_NEW_ORDER, REPLY_EDIT_ORDER],
		[REPLY_MY_ORDERS]
	]
	return ReplyKeyboardMarkup(keyboard, resize_keyboard=True, one_time_keyboard=False)


def _build_dates_reply_keyboard(dates: List[str]) -> ReplyKeyboardMarkup:
	"""Строит Reply клавиатуру для выбора даты."""
	keyboard = []
	# Разбиваем даты на ряды по 2
	for i in range(0, len(dates), 2):
		row = dates[i:i+2]
		keyboard.append(row)
	
	# Добавляем кнопки навигации
	keyboard.append([REPLY_BACK, REPLY_MAIN_MENU])
	return ReplyKeyboardMarkup(keyboard, resize_keyboard=True, one_time_keyboard=False, input_field_placeholder="Выберите дату")


def _build_products_reply_keyboard(products: List[Any], cart: List[Dict[str, Any]]) -> ReplyKeyboardMarkup:
	"""Строит Reply клавиатуру для выбора товаров."""
	keyboard = []
	
	# Кнопки товаров (по 2 в ряд)
	for i in range(0, len(products), 2):
		row = []
		for j in range(2):
			if i + j < len(products):
				product = products[i + j]
				# Обрабатываем как Product объект или Dict
				if hasattr(product, 'name'):
					# Product объект
					label = f"{product.name} ({product.units or ''})"
					logging.info(f"Building keyboard: Product {i+j}: '{label}'")
				else:
					# Dict
					label = f"{product['name']} ({product.get('units', '')})"
					logging.info(f"Building keyboard: Product {i+j}: '{label}'")
				row.append(label)
		if row:
			keyboard.append(row)
	
	# Кнопки действий
	if cart:
		keyboard.append([REPLY_READY, REPLY_BACK])
	else:
		keyboard.append([REPLY_BACK])
	
	keyboard.append([REPLY_MAIN_MENU])
	return ReplyKeyboardMarkup(keyboard, resize_keyboard=True, one_time_keyboard=False)


def _build_cart_reply_keyboard() -> ReplyKeyboardMarkup:
	"""Строит Reply клавиатуру для работы с корзиной."""
	keyboard = [
		[REPLY_ADD_MORE, REPLY_CLEAR_CART],
		[REPLY_READY, REPLY_BACK],
		[REPLY_MAIN_MENU]
	]
	return ReplyKeyboardMarkup(keyboard, resize_keyboard=True, one_time_keyboard=False)


def _build_confirm_reply_keyboard() -> ReplyKeyboardMarkup:
	"""Строит Reply клавиатуру для подтверждения заказа."""
	keyboard = [
		[REPLY_CONFIRM, REPLY_BACK],
		[REPLY_MAIN_MENU]
	]
	return ReplyKeyboardMarkup(keyboard, resize_keyboard=True, one_time_keyboard=False)


def _build_edit_reply_keyboard() -> ReplyKeyboardMarkup:
	"""Создает клавиатуру для редактирования заказа."""
	keyboard = [
		[REPLY_ADD_MORE, REPLY_CLEAR_CART],
		[REPLY_READY, REPLY_BACK],
		[REPLY_MAIN_MENU]
	]
	return ReplyKeyboardMarkup(keyboard, resize_keyboard=True, one_time_keyboard=False)


async def _safe_edit_text(query, text: str, reply_markup=None) -> None:
	"""Edit message text, ignoring 'Message is not modified' errors."""
	try:
		await query.edit_message_text(text, reply_markup=reply_markup)
	except Exception as e:
		# Suppress only if it's the known 'Message is not modified' case
		if "Message is not modified" in str(e):
			return
		raise


async def _clean_and_respond(update_obj: Update, context: CallbackContext, text: str, reply_markup=None, section_name: str = None) -> None:
	"""Удаляет сообщение пользователя и отправляет ответ с указанием раздела."""
	# Проверяем, является ли update_obj CallbackQuery или Update
	if hasattr(update_obj, 'message') and hasattr(update_obj, 'from_user'):
		# Это CallbackQuery
		message = update_obj.message
		user_id = update_obj.from_user.id
	else:
		# Это Update
		message = update_obj.message
		user_id = update_obj.effective_user.id if update_obj.effective_user else None
	
	try:
		# Удаляем сообщение пользователя (если это не CallbackQuery)
		if not hasattr(update_obj, 'from_user'):
			await message.delete()
	except Exception as e:
		logging.warning(f"Failed to delete user message: {e}")
	
	# Проверяем, что текст не пустой
	if not text and not section_name:
		logging.warning("Attempting to send empty message, skipping")
		return
	
	# Логируем для отладки
	logging.info(f"_clean_and_respond: text='{text}', section_name='{section_name}'")
	
	# Формируем текст с указанием раздела
	if section_name and text:
		response_text = f"📍 {section_name}\n\n{text}"
	elif section_name:
		response_text = f"📍 {section_name}"
	elif text:
		response_text = text
	else:
		response_text = "Выберите действие:"
	
	# Отправляем ответ
	if hasattr(update_obj, 'from_user'):
		# Это CallbackQuery - редактируем сообщение
		await message.edit_text(response_text, reply_markup=reply_markup)
	else:
		# Это Update - отправляем новое сообщение
		await message.reply_text(response_text, reply_markup=reply_markup)


def _notify_owners_if_enabled(context: CallbackContext, text: str) -> None:
	config: AppConfig = context.bot_data.get("config")
	if not config.notifications_enabled:
		return
	chat_ids: List[int] = config.owner_chat_ids or []
	for cid in chat_ids:
		asyncio.create_task(context.bot.send_message(chat_id=cid, text=text))


def _format_product_line(p: Dict[str, Any]) -> str:
	"""Форматирует строку товара для отображения. Работает как с Product, так и с Dict."""
	if isinstance(p, dict):
		# Если это словарь (из context.user_data)
		price_type = p.get("price_type", "fixed")
		price = p.get("price")
		name = p.get("name", "Неизвестный товар")
		units = p.get("units", "")
		
		if price_type == "fixed" and price is not None:
			return f"{name} ({units}) — {price:.0f}₽"
		return f"{name} ({units}) — по факту"
	else:
		# Если это объект Product (для обратной совместимости)
		if p.price_type == "fixed" and p.price is not None:
			return f"{p.name} ({p.units}) — {p.price:.0f}₽"
		return f"{p.name} ({p.units}) — по факту"


def _format_cart_summary(cart: List[Dict[str, Any]]) -> Dict[str, str]:
	fixed_lines: List[str] = []
	fact_lines: List[str] = []
	total = 0.0
	for item in cart:
		name = item["name"]
		units = item.get("units", "")
		qty = int(item.get("qty", 0))
		price = item.get("price")
		ptype = item.get("price_type", "fixed")
		if ptype == "fixed" and price is not None:
			line = f"{name} ({units}) × {qty} = {price:.0f}₽ × {qty} = {price * qty:.0f}₽"
			fixed_lines.append(line)
			total += float(price) * qty
		else:
			line = f"{name} ({units}) × {qty} — по факту"
			fact_lines.append(line)

	parts: List[str] = []
	if fixed_lines:
		parts.append("\n".join(fixed_lines))
	if fact_lines:
		if parts:
			parts.append("")
		parts.append("Товары по факту доставки:")
		parts.append("\n".join(fact_lines))

	text = "\n".join(parts) if parts else "Корзина пуста."
	return {
		"text": text,
		"total": f"{total:.0f}",
	}


async def cmd_start(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик команды /start."""
	config: AppConfig = context.bot_data.get("config")
	first_time = not context.user_data.get("has_started")
	context.user_data["has_started"] = True
	
	if first_time:
		# Первый запуск - приветствие
		welcome_text = (
			f"Привет! 👋\n\n"
			"Добро пожаловать в бот для заказа икры и рыбы! 🐟\n\n"
			"Здесь вы можете:\n"
			"• Оформить новый заказ\n"
			"• Редактировать существующий заказ\n"
			"• Просмотреть историю заказов\n\n"
			"Выберите действие:"
		)
		await update_obj.effective_message.reply_text(welcome_text, reply_markup=_build_main_reply_keyboard())
	else:
		# Повторный запуск - показываем главное меню
		await update_obj.effective_message.reply_text("Выберите действие:", reply_markup=_build_main_reply_keyboard())




async def on_main_menu(update_obj: Update, context: CallbackContext) -> None:
	query = update_obj.callback_query
	if not query:
		return
	await query.answer()
	data = query.data or ""
	if data == MAIN_NEW:
		await start_new_order(query, context)
	elif data == MAIN_EDIT:
		await start_edit_order(query, context)
	elif data == MAIN_HISTORY:
		await show_user_orders(query, context)
	elif data == MAIN_MENU:
		# Очищаем все данные пользователя и возвращаемся в главное меню
		context.user_data.clear()
		context.user_data["has_started"] = True
		await _safe_edit_text(query, "Выберите действие:", reply_markup=_build_main_menu())


async def start_new_order(query, context: CallbackContext) -> None:
	config: AppConfig = context.bot_data.get("config")
	context.user_data.clear()
	context.user_data["flow"] = "new"
	try:
		dates = get_available_dates(config.excel_path)
	except FileNotFoundError:
		msg = (
			f"Не найден файл Excel по пути: {config.excel_path}.\n"
			"Создайте файл и листы-даты (название начинается с '- '), затем попробуйте снова."
		)
		await _safe_edit_text(query, msg, reply_markup=_build_main_menu())
		logging.warning("Excel file not found at %s", config.excel_path)
		return
	except Exception as e:
		await _safe_edit_text(query, "Ошибка при чтении Excel. Сообщите владельцу.", reply_markup=_build_main_menu())
		logging.exception("Failed to load available dates: %s", e)
		_notify_owners_if_enabled(context, f"[Бот] Ошибка чтения Excel: {e}")
		return
	if not dates:
		await _safe_edit_text(query, "В настоящее время заказ вкусняшек не доступен")
		if config.admin_notify_no_dates:
			_notify_owners_if_enabled(context, "[Бот] Доступных дат нет для оформления заказа.")
		return
	# Save mapping index -> sheet
	context.user_data["available_dates"] = [d.name for d in dates]
	keyboard = [
		[
			InlineKeyboardButton(text=(d.order_date.strftime("%d.%m.%Y") if d.order_date else d.name).lstrip("-"), callback_data=DATE_PREFIX + str(i))
		]
		for i, d in enumerate(dates)
	]
	keyboard.append([InlineKeyboardButton(text="Отмена", callback_data=CANCEL_FLOW)])
	# Добавляем кнопку "Назад⏪" (возврат к главному меню)
	keyboard = _add_back_button(keyboard)
	# Добавляем кнопку "В главное меню"
	keyboard = _add_main_menu_button(keyboard)
	# отправляем новое сообщение, чтобы история сохранялась
	await query.message.reply_text("Выберите дату заказа:", reply_markup=InlineKeyboardMarkup(keyboard))


async def on_date_choice(update_obj: Update, context: CallbackContext) -> None:
	query = update_obj.callback_query
	if not query:
		return
	await query.answer()
	data = query.data or ""
	if not data.startswith(DATE_PREFIX):
		return
	idx = int(data[len(DATE_PREFIX):])
	available = context.user_data.get("available_dates") or []
	if idx < 0 or idx >= len(available):
		await _safe_edit_text(query, "Некорректный выбор даты.")
		return
	sheet_name = available[idx]
	context.user_data["sheet_name"] = sheet_name
	await show_products(query, context, sheet_name)


def _build_products_keyboard(products: List[Dict[str, Any]], cart: List[Dict[str, Any]]) -> InlineKeyboardMarkup:
	"""Строит клавиатуру для выбора продуктов с учетом содержимого корзины."""
	keyboard: List[List[InlineKeyboardButton]] = []
	
	logging.info(f"Building products keyboard with {len(products)} products and cart size {len(cart)}")
	
	# Кнопки товаров
	for i, p in enumerate(products):
		label = _format_product_line(p)
		keyboard.append([InlineKeyboardButton(text=label, callback_data=PROD_PREFIX + str(i))])
	
	# Кнопка "Готово, перейти к телефону" активна только если в корзине есть товары
	if cart:
		keyboard.append([InlineKeyboardButton(text="Готово, перейти к телефону ✅", callback_data=GO_PHONE)])
		logging.info("Added 'Готово, перейти к телефону' button")
	else:
		logging.info("Cart is empty, not adding 'Готово, перейти к телефону' button")
	
	keyboard.append([InlineKeyboardButton(text="Отмена", callback_data=CANCEL_FLOW)])
	# Добавляем кнопку "Назад⏪" (возврат к выбору даты)
	keyboard = _add_back_button(keyboard)
	# Добавляем кнопку "В главное меню"
	keyboard = _add_main_menu_button(keyboard)
	
	logging.info(f"Final keyboard has {len(keyboard)} rows")
	
	return InlineKeyboardMarkup(keyboard)

async def show_products(query, context: CallbackContext, sheet_name: str) -> None:
	config: AppConfig = context.bot_data.get("config")
	products = load_products_for_sheet(config.excel_path, sheet_name)
	context.user_data["products"] = [asdict(p) for p in products]
	context.user_data.setdefault("cart", [])
	if not products:
		await _safe_edit_text(query, "Товары не найдены для выбранной даты.", reply_markup=_build_main_menu())
		return
	
	# Получаем текущую корзину
	cart = context.user_data.get("cart", [])
	
	# Строим клавиатуру с учетом содержимого корзины
	keyboard = _build_products_keyboard(products, cart)
	
	# отправляем новое сообщение
	await query.message.reply_text("Выберите товары (по одному), затем укажите количество:", reply_markup=keyboard)


async def on_product_choice(update_obj: Update, context: CallbackContext) -> None:
	query = update_obj.callback_query
	if not query:
		return
	await query.answer()
	data = query.data or ""
	if not data.startswith(PROD_PREFIX):
		return
	idx = int(data[len(PROD_PREFIX):])
	products: List[Dict[str, Any]] = context.user_data.get("products") or []
	if idx < 0 or idx >= len(products):
		await _safe_edit_text(query, "Некорректный выбор товара.")
		return
	context.user_data["pending_product_index"] = idx
	logging.info(f"Set pending_product_index to {idx} for product: {products[idx].get('name', 'Unknown')}")
	# Клавиатура выбора количества
	qty_kb = InlineKeyboardMarkup([
		[
			InlineKeyboardButton("1", callback_data=QTY_PREFIX + "1"),
			InlineKeyboardButton("2", callback_data=QTY_PREFIX + "2"),
			InlineKeyboardButton("3", callback_data=QTY_PREFIX + "3"),
		],
		[
			InlineKeyboardButton("4", callback_data=QTY_PREFIX + "4"),
			InlineKeyboardButton("5", callback_data=QTY_PREFIX + "5"),
			InlineKeyboardButton(">", callback_data=QTY_MORE),
		],
		[InlineKeyboardButton(text="Отмена", callback_data=CANCEL_FLOW)],
		[InlineKeyboardButton(text="Назад⏪", callback_data=GO_BACK)],
		[InlineKeyboardButton(text="В главное меню", callback_data=MAIN_MENU)],
	])
	# Отправка фото товара, если есть
	p = context.user_data.get("products")[idx]
	caption = _format_product_line(p)
	try:
		photo = p.get("photo")
		if photo:
			await update_obj.effective_message.reply_photo(photo=photo, caption=caption, reply_markup=qty_kb)
		else:
			await update_obj.effective_message.reply_text(caption + "\nВыберите количество:", reply_markup=qty_kb)
	except Exception:
		await update_obj.effective_message.reply_text(caption + "\nВыберите количество:", reply_markup=qty_kb)
	context.user_data["state"] = "await_qty"


async def on_text_message(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик всех текстовых сообщений."""
	text = update_obj.message.text.strip()
	state = context.user_data.get("state")
	
	# Добавляем логирование для отладки
	logging.info(f"Received text message: '{text}', state: {state}, flow: {context.user_data.get('flow')}")
	
	# Обработка Reply Keyboard кнопок (приоритет над состояниями)
	if text == REPLY_NEW_ORDER:
		await handle_new_order_reply(update_obj, context)
		return
	elif text == REPLY_EDIT_ORDER:
		await handle_edit_order_reply(update_obj, context)
		return
	elif text == REPLY_MY_ORDERS:
		await handle_my_orders_reply(update_obj, context)
		return
	elif text == REPLY_MAIN_MENU:
		await handle_main_menu_reply(update_obj, context)
		return
	elif text == REPLY_BACK:
		await handle_back_reply(update_obj, context)
		return
	elif text == REPLY_CANCEL:
		await handle_cancel_reply(update_obj, context)
		return
	elif text == REPLY_CONFIRM:
		await handle_confirm_reply(update_obj, context)
		return
	elif text == REPLY_ADD_MORE:
		await handle_add_more_reply(update_obj, context)
		return
	elif text == REPLY_CLEAR_CART:
		await handle_clear_cart_reply(update_obj, context)
		return
	elif text == REPLY_READY:
		await handle_ready_reply(update_obj, context)
		return
	
	# Обработка состояний ожидания ввода (только если не нажата кнопка)
	if state == "await_qty":
		await handle_quantity_input(update_obj, context)
		return
	if state == "await_phone":
		await handle_phone_input(update_obj, context)
		return
	if state == "await_edit_id":
		await handle_edit_id_input(update_obj, context, text)
		return
	if state == "await_phone_for_edit":
		await handle_phone_for_edit(update_obj, context)
		return
	if state == "editing_order":
		# В состоянии редактирования заказа обрабатываем как выбор продукта
		await handle_product_selection(update_obj, context, text)
		return
	
	# Обработка выбора даты
	if context.user_data.get("flow") == "new" and context.user_data.get("awaiting_date"):
		await handle_date_selection(update_obj, context, text)
		return
	
	# Обработка выбора товара
	if context.user_data.get("awaiting_product"):
		await handle_product_selection(update_obj, context, text)
		return
	
	# Fallback: показываем главное меню
	await update_obj.message.reply_text("Выберите действие:", reply_markup=_build_main_reply_keyboard())


async def handle_quantity_input(update_obj: Update, context: CallbackContext) -> None:
	text = (update_obj.message.text or "").strip()
	try:
		qty = int(text)
		if qty <= 0 or qty > 999:
			raise ValueError
		# Если пользователь вводит количество <= 5, предлагаем использовать кнопки
		if qty <= 5:
			await update_obj.message.reply_text(
				"Для количества от 1 до 5 используйте кнопки выше. Введите количество > 5:"
			)
			return
	except ValueError:
		await update_obj.message.reply_text("Пожалуйста, введите целое число от 6 до 999.")
		return
	idx = context.user_data.get("pending_product_index")
	products: List[Dict[str, Any]] = context.user_data.get("products") or []
	if idx is None or idx < 0 or idx >= len(products):
		await update_obj.message.reply_text("Произошла ошибка выбора товара. Повторите выбор.")
		context.user_data.pop("state", None)
		return
	p = products[idx]
	# Обрабатываем как Product объект или Dict
	if hasattr(p, 'id'):
		# Product объект
		item = {
			"id": p.id,
			"name": p.name,
			"units": p.units or "",
			"price": p.price,
			"price_type": p.price_type,
			"qty": qty,
		}
	else:
		# Dict
		item = {
			"id": p["id"],
			"name": p["name"],
			"units": p.get("units", ""),
			"price": p.get("price"),
			"price_type": p.get("price_type", "fixed"),
			"qty": qty,
		}
	cart: List[Dict[str, Any]] = context.user_data.setdefault("cart", [])
	cart.append(item)
	context.user_data.pop("pending_product_index", None)
	context.user_data.pop("state", None)

	summary = _format_cart_summary(cart)
	
	# Показываем обновленную корзину и предлагаем продолжить выбор товаров
	await update_obj.message.reply_text(
		f"✅ Товар добавлен в корзину!\n\n"
		f"Текущая корзина:\n{summary['text']}\n\n"
		f"Итого: {summary['total']}₽\n\n"
		f"Выберите дополнительные товары или нажмите 'Готово':"
	)
	
	# Показываем обновленную Reply клавиатуру
	sheet_name = context.user_data.get("sheet_name")
	if sheet_name:
		products = context.user_data.get("products", [])
		context.user_data["awaiting_product"] = True  # Восстанавливаем состояние выбора товара
		await update_obj.message.reply_text("Выберите товары:", reply_markup=_build_products_reply_keyboard(products, cart))


async def on_simple_actions(update_obj: Update, context: CallbackContext) -> None:
	query = update_obj.callback_query
	if not query:
		return
	await query.answer()
	data = query.data or ""
	
	# Добавляем логирование для отладки
	logging.info(f"on_simple_actions called with data: {data}")
	
	if data.startswith(QTY_PREFIX):
		logging.info(f"Processing QTY_PREFIX callback: {data}")
		val = data[len(QTY_PREFIX):]
		if val == "more":
			await _safe_edit_text(query, "Введите количество (целое число > 5):")
			context.user_data["state"] = "await_qty"
			return
		try:
			qty = int(val)
			logging.info(f"Quantity selected: {qty}")
		except Exception as e:
			logging.error(f"Error parsing quantity: {e}")
			qty = 1
		
		# Добавляем товар сразу в корзину для кнопок 1-5
		idx = context.user_data.get("pending_product_index")
		logging.info(f"Processing quantity button, pending_product_index: {idx}")
		products: List[Dict[str, Any]] = context.user_data.get("products") or []
		logging.info(f"Available products count: {len(products)}")
		if idx is None or idx < 0 or idx >= len(products):
			logging.error(f"Invalid pending_product_index: {idx}, products count: {len(products)}")
			await query.message.reply_text("Произошла ошибка выбора товара. Повторите выбор.")
			context.user_data.pop("pending_product_index", None)
			return
		
		p = products[idx]
		item = {
			"id": p["id"],
			"name": p["name"],
			"units": p.get("units", ""),
			"price": p.get("price"),
			"price_type": p.get("price_type", "fixed"),
			"qty": qty,
		}
		cart: List[Dict[str, Any]] = context.user_data.setdefault("cart", [])
		cart.append(item)
		context.user_data.pop("pending_product_index", None)

		summary = _format_cart_summary(cart)
		
		# Показываем обновленную корзину и предлагаем продолжить выбор товаров
		await query.message.reply_text(f"Товар добавлен в корзину!\n\nТекущая корзина:\n{summary['text']}\n\nИтого: {summary['total']}₽\n\nВыберите дополнительные товары или перейдите к оформлению:")
		
		# Показываем обновленную клавиатуру продуктов с кнопкой "Готово, перейти к телефону"
		sheet_name = context.user_data.get("sheet_name")
		logging.info(f"Sheet name: {sheet_name}")
		if sheet_name:
			products = context.user_data.get("products", [])
			logging.info(f"Products from context: {len(products)} items")
			if products:
				keyboard = _build_products_keyboard(products, cart)
				await query.message.reply_text("Выберите товары:", reply_markup=keyboard)
			else:
				logging.error("No products found in context.user_data")
				await query.message.reply_text("Ошибка: товары не найдены. Попробуйте выбрать товар снова.")
		else:
			logging.error("No sheet_name found in context.user_data")
		
		return
		
	if data == ADD_MORE:
		# back to product list
		sheet_name = context.user_data.get("sheet_name")
		if not sheet_name:
			await _safe_edit_text(query, "Сначала выберите дату.")
			return
		await show_products(query, context, sheet_name)
		return
	if data == CLEAR_CART:
		context.user_data["cart"] = []
		await _safe_edit_text(query, "Корзина очищена. Выберите товары снова:")
		return
	
	if data == CONFIRM_EDIT:
		# При редактировании сразу переходим к подтверждению заказа
		await finalize_order(query, context)
		return
	
	if data == GO_BACK:
		# Возврат на один этап назад
		await handle_go_back(query, context)
		return
	
	if data == GO_PHONE:
		await _safe_edit_text(query, "Пожалуйста, отправьте номер телефона в формате РФ (+7 999 123-45-67):")
		context.user_data["state"] = "await_phone"
		return
	
	# Обработка новых кнопок количества
	if data.startswith("qty:"):
		await handle_quantity_button(query, context)
		return
	
	# Обработка кнопки "Назад"
	if data == "back":
		await handle_back_button(query, context)
		return
		context.user_data["state"] = "await_phone"
		return

	if data == CONFIRM_ORDER:
		await finalize_order(query, context)
		return
	if data == CANCEL_FLOW:
		context.user_data.clear()
		await _safe_edit_text(query, "Действие отменено.", reply_markup=_build_main_menu())
		return
	if data == EDIT_CANCEL:
		await perform_cancel_edit(query, context)
		return
	if data.startswith(EDIT_ORDER_PREFIX):
		booking_id = int(data[len(EDIT_ORDER_PREFIX):])
		await start_edit_specific_order(query, context, booking_id)
		return


async def handle_go_back(query, context: CallbackContext) -> None:
	"""Обработка кнопки 'Назад⏪' - возврат на один этап назад."""
	flow = context.user_data.get("flow")
	
	if flow == "new":
		# Если это новый заказ, возвращаемся к выбору даты
		await start_new_order(query, context)
	elif flow == "edit":
		# Если это редактирование, возвращаемся к списку заказов
		await start_edit_order(query, context)
	else:
		# По умолчанию возвращаемся в главное меню
		await _safe_edit_text(query, "Выберите действие:", reply_markup=_build_main_menu())


async def start_edit_specific_order(query, context: CallbackContext, booking_id: int) -> None:
	"""Начать редактирование конкретного заказа по ID."""
	storage = context.bot_data.get("storage")
	config: AppConfig = context.bot_data.get("config")
	
	# Читаем заказ из Excel
	order = storage.get_order_by_id(booking_id)
	if not order:
		await _safe_edit_text(query, "Заказ с таким ID не найден.", reply_markup=_build_main_menu())
		return
	
	# Проверяем доступность даты
	sheet_name = order.get("date_sheet")
	all_dates = get_available_dates(config.excel_path)
	active_sheet_names = {d.name for d in all_dates}
	
	if sheet_name not in active_sheet_names:
		await _safe_edit_text(
			query, 
			f"Заказ #{booking_id} нельзя редактировать - дата '{sheet_name}' больше недоступна (лист не помечен '-').",
			reply_markup=_build_main_menu()
		)
		return
	
	# Загружаем заказ для редактирования
	context.user_data["edit_booking_id"] = booking_id
	context.user_data["sheet_name"] = sheet_name
	context.user_data["cart"] = [
		{"id": "", "name": it["product_name"], "units": "", "price": None, "price_type": "by_fact", "qty": it["qty"]}
		for it in order.get("items", [])
	]
	
	# Показываем текущую корзину и кнопки действий
	cart = context.user_data.get("cart", [])
	if cart:
		summary = _format_cart_summary(cart)
		cart_text = f"Текущая корзина:\n{summary['text']}\n\nИтого: {summary['total']}₽"
	else:
		cart_text = "Корзина пуста."
	
	keyboard = [
		[InlineKeyboardButton(text="Добавить товары", callback_data=ADD_MORE)],
		[InlineKeyboardButton(text="Очистить корзину", callback_data=CLEAR_CART)],
		[InlineKeyboardButton(text="Подтвердить изменения ✅", callback_data=CONFIRM_EDIT)],
		[InlineKeyboardButton(text="Отмена", callback_data=CANCEL_FLOW)],
	]
	
	# Добавляем кнопку "Назад⏪" (возврат к списку заказов)
	keyboard = _add_back_button(keyboard)
	# Добавляем кнопку "В главное меню"
	keyboard = _add_main_menu_button(keyboard)
	
	await _safe_edit_text(
		query,
		f"Редактирование заказа #{booking_id}\n\n{cart_text}\n\nВыберите действие:",
		reply_markup=InlineKeyboardMarkup(keyboard)
	)


async def handle_phone_input(update_obj: Update, context: CallbackContext) -> None:
	phone_raw = (update_obj.message.text or "").strip()
	normalized = validate_and_normalize_ru_phone(phone_raw)
	if not normalized:
		await update_obj.message.reply_text("Некорректный телефон. Пример: +7 999 123-45-67")
		return
	context.user_data["phone"] = normalized
	context.user_data.pop("state", None)
	# Show final summary
	cart: List[Dict[str, Any]] = context.user_data.get("cart") or []
	sum_parts = _format_cart_summary(cart)
	text = f"Проверьте заказ:\n\n{sum_parts['text']}\n\nИтого к оплате: {sum_parts['total']}₽\nТелефон: {normalized}"
	
	# Убираем состояние ожидания телефона
	context.user_data.pop("state", None)
	
	await _clean_and_respond(update_obj, context, text, _build_confirm_reply_keyboard(), "✅ Подтверждение заказа")


async def finalize_order(query, context: CallbackContext) -> None:
	config: AppConfig = context.bot_data.get("config")
	cart: List[Dict[str, Any]] = context.user_data.get("cart") or []
	phone = context.user_data.get("phone")
	sheet_name = context.user_data.get("sheet_name")
	if not cart or not phone or not sheet_name:
		await _safe_edit_text(query, "Недостаточно данных для оформления. Начните заново.", reply_markup=_build_main_menu())
		return
	
	# Проверяем, редактируем ли мы существующий заказ
	is_editing = "edit_booking_id" in context.user_data
	old_booking_id = context.user_data.get("edit_booking_id")
	
	sum_parts = _format_cart_summary(cart)
	now = _tz_now(config)
	storage = context.bot_data.get("storage")
	booking_id = storage.get_next_booking_id(now)
	order = {
		"booking_id": booking_id,
		"status": "active",
		"created_at": now.isoformat(),
		"sum_total": float(sum_parts["total"]),
		"positions": cart,
		"date_sheet": sheet_name,
		"phone": phone,
		"user_id": query.from_user.id if query.from_user else 0,  # Добавляем user_id
		"username": query.from_user.username if query.from_user else None,
		"name": query.from_user.full_name if query.from_user else None,
		"chat_id": query.message.chat.id if query.message else None,
		"source": "telegram",
	}
	
	# Запись в Excel через OrderExcelStorage
	try:
		storage.create_order(order)
	except Exception as e:
		await _safe_edit_text(
			query,
			f"Ошибка при сохранении заказа: {e}\n\nПопробуйте еще раз или обратитесь к администратору.",
			reply_markup=_build_main_menu()
		)
		return
	
	# Если редактируем заказ, удаляем старый
	if is_editing and old_booking_id:
		try:
			storage.delete_order_by_id(int(old_booking_id))
			message = f"✅ Заказ отредактирован! Новая бронь: #{booking_id}. Старая бронь #{old_booking_id} удалена. Мы свяжемся с вами для подтверждения."
		except Exception as e:
			logging.warning(f"Failed to delete old order {old_booking_id}: {e}")
			message = f"✅ Заказ отредактирован! Новая бронь: #{booking_id}. Мы свяжемся с вами для подтверждения."
	else:
		message = f"✅ Спасибо! Ваш заказ принят. ID брони: {booking_id}. Мы свяжемся с вами для подтверждения."
	
	context.user_data.clear()
	await query.message.reply_text(message, reply_markup=_build_main_reply_keyboard())
	
	try:
		_notify_owners_if_enabled(
			context,
			f"Новый заказ #{booking_id}: @{order['username']} {order['phone']} на листе '{sheet_name}'. Сумма: {sum_parts['total']}₽",
		)
	except Exception as e:
		logging.warning(f"Failed to send owner notification: {e}")


async def start_edit_order(query, context: CallbackContext) -> None:
	"""Начать процесс редактирования заказа, показывая пользователю его активные заказы."""
	context.user_data.clear()
	context.user_data["flow"] = "edit"
	
	# Получаем информацию о пользователе
	user = query.from_user
	username = user.username if user else None
	chat_id = query.message.chat.id if query.message else None
	
	logging.info(f"User {username} (chat_id: {chat_id}) wants to edit orders")
	
	# Показываем сообщение о поиске заказов
	await _safe_edit_text(query, "Ищу ваши активные заказы...")
	
	# Ищем заказы пользователя по user_id (самый безопасный способ)
	storage = context.bot_data.get("storage")
	user_orders = []
	
	try:
		# Получаем user_id текущего пользователя
		current_user_id = user.id if user else None
		
		if current_user_id:
			# Ищем заказы только по user_id - это гарантирует безопасность
			user_orders = storage.get_orders_by_user_id(current_user_id)
			logging.info(f"Found {len(user_orders)} orders by user_id: {current_user_id}")
			
			if user_orders:
				# Показываем найденные заказы
				await show_user_orders_for_edit(query, context, user_orders)
				return
		
		# Если по user_id не нашли заказы, предлагаем ввести телефон
		await query.message.reply_text(
			"Не удалось найти ваши заказы автоматически. Пожалуйста, введите номер телефона для поиска заказов:",
			reply_markup=InlineKeyboardMarkup([
				[InlineKeyboardButton(text="Назад⏪", callback_data=GO_BACK)],
				[InlineKeyboardButton(text="В главное меню", callback_data=MAIN_MENU)]
			])
		)
		context.user_data["state"] = "await_phone_for_edit"
		
	except Exception as e:
		logging.error(f"Error finding user orders: {e}")
		await query.message.reply_text(
			"Произошла ошибка при поиске заказов. Попробуйте ввести номер телефона вручную:",
			reply_markup=InlineKeyboardMarkup([
				[InlineKeyboardButton(text="Назад⏪", callback_data=GO_BACK)],
				[InlineKeyboardButton(text="В главное меню", callback_data=MAIN_MENU)]
			])
		)
		context.user_data["state"] = "await_phone_for_edit"


async def show_user_orders_for_edit(query, context: CallbackContext, user_orders: List[Dict[str, Any]]) -> None:
	"""Показать пользователю его заказы для выбора редактирования."""
	config: AppConfig = context.bot_data.get("config")
	
	# Проверяем доступность дат для каждого заказа
	available_dates = get_available_dates(config.excel_path)
	active_sheet_names = {d.name for d in available_dates}
	
	# Фильтруем заказы по доступности даты
	editable_orders = []
	for order in user_orders:
		date_sheet = order.get("date_sheet")
		if date_sheet and date_sheet in active_sheet_names:
			editable_orders.append(order)
	
	if not editable_orders:
		await query.message.reply_text(
			"У вас нет активных заказов для редактирования (все даты недоступны).",
			reply_markup=_build_main_menu()
		)
		return
	
	# Показываем доступные для редактирования заказы
	text = f"Найдено {len(editable_orders)} ваших заказов, доступных для редактирования:\n\n"
	
	# Сохраняем заказы в context для последующего выбора
	context.user_data["editable_orders"] = editable_orders
	
	for i, order in enumerate(editable_orders):
		booking_id = order.get("booking_id")
		date_sheet = order.get("date_sheet")
		items_count = len(order.get("items", []))
		text += f"#{booking_id} - {date_sheet} ({items_count} позиций)\n"
	
	text += "\nВведите номер брони для редактирования:"
	
	# Устанавливаем состояние ожидания ввода ID брони
	context.user_data["state"] = "await_edit_id"
	
	await _clean_and_respond(query, context, text, _build_main_reply_keyboard(), "✏️ Выбор заказа для редактирования")


async def handle_phone_for_edit(update_obj: Update, context: CallbackContext) -> None:
	"""Обработка телефона для поиска заказов при редактировании."""
	phone_raw = (update_obj.message.text or "").strip()
	normalized = validate_and_normalize_ru_phone(phone_raw)
	if not normalized:
		await update_obj.message.reply_text("Некорректный телефон. Пример: +7 999 123-45-67")
		return
	
	context.user_data.pop("state", None)
	
	# Ищем заказы по телефону
	storage = context.bot_data.get("storage")
	orders = storage.get_orders_by_phone(normalized)
	
	if not orders:
		await update_obj.message.reply_text(
			f"По телефону {normalized} заказов не найдено.",
			reply_markup=_build_main_menu()
		)
		return
	
	# Показываем список заказов для редактирования
	await show_user_orders_for_edit(update_obj, context, orders)


async def handle_edit_id_input(update_obj: Update, context: CallbackContext, text: str) -> None:
	text = text.strip()
	try:
		booking_id = int(text)
	except ValueError:
		await update_obj.message.reply_text("Введите корректный числовой ID брони.")
		return
	storage = context.bot_data.get("storage")
	config: AppConfig = context.bot_data.get("config")
	# читаем старый заказ из Excel
	order = storage.get_order_by_id(booking_id)
	if order:
		# адаптируем к внутреннему формату для редактирования
		order = {
			"booking_id": booking_id,
			"status": "active",
			"date_sheet": order.get("date_sheet"),
			"positions": [
				{"id": "", "name": it["product_name"], "units": "", "price": None, "price_type": "by_fact", "qty": it["qty"]}
				for it in order.get("items", [])
			],
		}
	if not order:
		await update_obj.message.reply_text("Заказ с таким ID не найден.")
		context.user_data.pop("state", None)
		return
	if order.get("status") == "cancelled":
		await update_obj.message.reply_text("Этот заказ уже отменён.")
		context.user_data.pop("state", None)
		return
	# Check date availability (sheet still marked with '-')
	sheet_name = order.get("date_sheet")
	all_dates = get_available_dates(config.excel_path)
	active_sheet_names = {d.name for d in all_dates}
	if sheet_name not in active_sheet_names:
		await update_obj.message.reply_text("Дата заказа больше недоступна для изменений. Вы можете отменить заказ.")
		keyboard = [[InlineKeyboardButton(text="Отменить заказ", callback_data=EDIT_CANCEL)]]
		context.user_data["edit_booking_id"] = booking_id
		await update_obj.message.reply_text("Выберите действие:", reply_markup=InlineKeyboardMarkup(keyboard))
		context.user_data.pop("state", None)
		return
	# Allow editing: preload cart and proceed to product selection
	context.user_data["edit_booking_id"] = booking_id
	context.user_data["sheet_name"] = sheet_name
	context.user_data["cart"] = list(order.get("positions", []))
	# При редактировании берем телефон из существующего заказа
	context.user_data["phone"] = order.get("phone", "")
	
	# Показываем текущую корзину и кнопки действий
	cart = context.user_data.get("cart", [])
	if cart:
		summary = _format_cart_summary(cart)
		cart_text = f"Текущая корзина:\n{summary['text']}\n\nИтого: {summary['total']}₽"
	else:
		cart_text = "Корзина пуста."
	
	# Устанавливаем состояние редактирования
	context.user_data["state"] = "editing_order"
	context.user_data["awaiting_product"] = True
	
	# Загружаем товары для выбранной даты
	config: AppConfig = context.bot_data.get("config")
	products = load_products_for_sheet(config.excel_path, sheet_name)
	context.user_data["products"] = products
	
	await _clean_and_respond(update_obj, context, 
		f"Редактирование заказа #{booking_id}\n\n{cart_text}\n\nВыберите действие:",
		_build_edit_reply_keyboard(), "✏️ Редактирование заказа"
	)


async def perform_cancel_edit(query, context: CallbackContext) -> None:
	storage = context.bot_data.get("storage")
	booking_id = context.user_data.get("edit_booking_id")
	if not booking_id:
		await _safe_edit_text(query, "Нет ID брони для отмены.")
		return
	# удаляем заказ из Excel
	res = storage.delete_order_by_id(int(booking_id))
	if res:
		await _safe_edit_text(query, f"Заказ #{booking_id} отменён.", reply_markup=_build_main_menu())
		_notify_owners_if_enabled(
			context,
			f"Отмена заказа #{booking_id}",
		)
	else:
		await _safe_edit_text(query, f"Заказ #{booking_id} не найден.", reply_markup=_build_main_menu())
	context.user_data.clear()


async def on_post_init(app: Application) -> None:
	config: AppConfig = app.bot_data.get("config")
	if not config.admin_notify_outdated_on_startup:
		return
	try:
		outdated = get_outdated_marked_sheets(config.excel_path)
		if outdated:
			names = ", ".join([d.name for d in outdated])
			text = f"[Бот] Обнаружены устаревшие помеченные листы (с - в прошлом): {names}"
			for cid in config.owner_chat_ids or []:
				await app.bot.send_message(chat_id=cid, text=text)
	except Exception:
		return


async def show_user_orders(query, context: CallbackContext) -> None:
	"""Показать заказы пользователя по user_id (безопасно)."""
	user = query.from_user
	if not user:
		await _safe_edit_text(query, "Не удалось определить пользователя.")
		return
	
	# Ищем заказы по user_id (самый безопасный способ)
	storage = context.bot_data.get("storage")
	user_orders = storage.get_orders_by_user_id(user.id)
	
	if not user_orders:
		await _safe_edit_text(query, "У вас пока нет заказов.", reply_markup=_build_main_menu())
		return
	
	# Показываем список заказов
	text = f"Найдено {len(user_orders)} ваших заказов:\n\n"
	
	for order in user_orders:
		booking_id = order.get("booking_id")
		date_sheet = order.get("date_sheet")
		items_count = len(order.get("items", []))
		text += f"#{booking_id} - {date_sheet} ({items_count} позиций)\n"
	
	await _safe_edit_text(
		query, 
		text + "\nДля редактирования заказа используйте кнопку 'Редактировать заказ' в главном меню.",
		reply_markup=_build_main_menu()
	)


def _get_orders_by_phone(storage, phone: str) -> List[Dict[str, Any]]:
	"""Получить все заказы по номеру телефона."""
	return storage.get_orders_by_phone(phone)


async def show_orders_list_for_edit(update_obj: Update, context: CallbackContext, orders: List[Dict[str, Any]], phone: str) -> None:
	"""Показать список заказов для выбора редактирования."""
	config: AppConfig = context.bot_data.get("config")
	
	# Проверяем доступность дат для каждого заказа
	available_dates = get_available_dates(config.excel_path)
	active_sheet_names = {d.name for d in available_dates}
	
	# Фильтруем заказы по доступности даты
	editable_orders = []
	for order in orders:
		date_sheet = order.get("date_sheet")
		if date_sheet and date_sheet in active_sheet_names:
			editable_orders.append(order)
	
	if not editable_orders:
		await update_obj.message.reply_text(
			f"По телефону {phone} найдено {len(orders)} заказов, но ни один из них нельзя редактировать (даты недоступны).",
			reply_markup=_build_main_menu()
		)
		return
	
	# Показываем доступные для редактирования заказы
	text = f"По телефону {phone} найдено {len(editable_orders)} заказов, доступных для редактирования:\n\n"
	
	keyboard = []
	for i, order in enumerate(editable_orders):
		booking_id = order.get("booking_id")
		date_sheet = order.get("date_sheet")
		items_count = len(order.get("items", []))
		text += f"#{booking_id} - {date_sheet} ({items_count} позиций)\n"
		keyboard.append([InlineKeyboardButton(
			text=f"Редактировать #{booking_id}",
			callback_data=f"edit_order_{booking_id}"
		)])
	
	keyboard.append([InlineKeyboardButton(text="Отмена", callback_data=CANCEL_FLOW)])
	
	# Добавляем кнопку "В главное меню"
	keyboard = _add_main_menu_button(keyboard)
	
	await update_obj.message.reply_text(
		text + "\nВыберите заказ для редактирования:",
		reply_markup=InlineKeyboardMarkup(keyboard)
	)


# ============================================================================
# Reply Keyboard обработчики
# ============================================================================

async def handle_new_order_reply(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик кнопки 'Оформить заказ'."""
	config: AppConfig = context.bot_data.get("config")
	context.user_data.clear()
	context.user_data["flow"] = "new"
	
	try:
		dates = get_available_dates(config.excel_path)
	except FileNotFoundError:
		msg = (
			f"Не найден файл Excel по пути: {config.excel_path}.\n"
			"Создайте файл и листы-даты (название начинается с '- '), затем попробуйте снова."
		)
		await update_obj.message.reply_text(msg, reply_markup=_build_main_reply_keyboard())
		logging.warning("Excel file not found at %s", config.excel_path)
		return
	except Exception as e:
		await update_obj.message.reply_text("Ошибка при чтении Excel. Сообщите владельцу.", reply_markup=_build_main_reply_keyboard())
		logging.exception("Failed to load available dates: %s", e)
		_notify_owners_if_enabled(context, f"[Бот] Ошибка чтения Excel: {e}")
		return
	
	if not dates:
		await update_obj.message.reply_text("В настоящее время заказ вкусняшек не доступен", reply_markup=_build_main_reply_keyboard())
		if config.admin_notify_no_dates:
			_notify_owners_if_enabled(context, "[Бот] Доступных дат нет для оформления заказа.")
		return
	
	# Сохраняем доступные даты и оригинальные названия листов
	available_dates = []
	sheet_names = []
	for d in dates:
		date_str = d.order_date.strftime("%d.%m.%Y") if d.order_date else d.name.lstrip("-")
		available_dates.append(date_str)
		sheet_names.append(d.name)  # Сохраняем оригинальное название листа
	
	context.user_data["available_dates"] = available_dates
	context.user_data["sheet_names"] = sheet_names  # Сохраняем названия листов
	context.user_data["awaiting_date"] = True
	
	text = "Выберите дату заказа:\n\n" + "\n".join([f"• {date}" for date in available_dates])
	await _clean_and_respond(update_obj, context, text, _build_dates_reply_keyboard(available_dates), "📅 Выбор даты заказа")


async def handle_edit_order_reply(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик кнопки 'Редактировать заказ'."""
	context.user_data.clear()
	context.user_data["flow"] = "edit"
	
	user = update_obj.effective_user
	if not user:
		await update_obj.message.reply_text("Не удалось определить пользователя.", reply_markup=_build_main_reply_keyboard())
		return
	
	# Ищем заказы по user_id
	storage = context.bot_data.get("storage")
	user_orders = storage.get_orders_by_user_id(user.id)
	
	if not user_orders:
		await update_obj.message.reply_text("У вас пока нет заказов для редактирования.", reply_markup=_build_main_reply_keyboard())
		return
	
	# Показываем список заказов
	text = f"Найдено {len(user_orders)} ваших заказов:\n\n"
	for order in user_orders:
		booking_id = order.get("booking_id")
		date_sheet = order.get("date_sheet")
		items_count = len(order.get("items", []))
		text += f"#{booking_id} - {date_sheet} ({items_count} позиций)\n"
	
	text += "\nВыберите заказ для редактирования (введите номер брони):"
	
	# Устанавливаем состояние ожидания ввода ID брони
	context.user_data["state"] = "await_edit_id"
	
	await _clean_and_respond(update_obj, context, text, _build_main_reply_keyboard(), "✏️ Редактирование заказа")


async def handle_my_orders_reply(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик кнопки 'Мои заказы'."""
	user = update_obj.effective_user
	if not user:
		await update_obj.message.reply_text("Не удалось определить пользователя.", reply_markup=_build_main_reply_keyboard())
		return
	
	# Ищем заказы по user_id
	storage = context.bot_data.get("storage")
	user_orders = storage.get_orders_by_user_id(user.id)
	
	if not user_orders:
		await update_obj.message.reply_text("У вас пока нет заказов.", reply_markup=_build_main_reply_keyboard())
		return
	
	# Показываем список заказов
	text = f"Найдено {len(user_orders)} ваших заказов:\n\n"
	for order in user_orders:
		booking_id = order.get("booking_id")
		date_sheet = order.get("date_sheet")
		items_count = len(order.get("items", []))
		text += f"#{booking_id} - {date_sheet} ({items_count} позиций)\n"
	
	text += "\nДля редактирования заказа используйте кнопку 'Редактировать заказ' в главном меню."
	await _clean_and_respond(update_obj, context, text, _build_main_reply_keyboard(), "📋 Мои заказы")


async def handle_main_menu_reply(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик кнопки 'Главное меню'."""
	context.user_data.clear()
	context.user_data["has_started"] = True
	await update_obj.message.reply_text("Выберите действие:", reply_markup=_build_main_reply_keyboard())


async def handle_back_reply(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик кнопки 'Назад'."""
	flow = context.user_data.get("flow")
	state = context.user_data.get("state")
	
	logging.info(f"handle_back_reply: flow={flow}, state={state}")
	
	if flow == "new":
		if state == "await_qty":
			# Возвращаемся к выбору товаров
			context.user_data.pop("state", None)
			context.user_data.pop("pending_product_index", None)
			sheet_name = context.user_data.get("sheet_name")
			if sheet_name:
				config: AppConfig = context.bot_data.get("config")
				products = load_products_for_sheet(config.excel_path, sheet_name)
				context.user_data["products"] = products
				context.user_data["awaiting_product"] = True
				
				cart = context.user_data.get("cart", [])
				text = "Выберите товар для добавления в корзину:\n\n" + "\n".join([f"• {p.name} ({p.units or ''})" for p in products])
				await _clean_and_respond(update_obj, context, text, _build_products_reply_keyboard(products, cart), "🛍️ Выбор товаров")
				return
		elif context.user_data.get("awaiting_product"):
			# Возвращаемся к выбору даты
			await handle_new_order_reply(update_obj, context)
			return
		elif context.user_data.get("awaiting_date"):
			# Возвращаемся к главному меню
			await handle_main_menu_reply(update_obj, context)
			return
		else:
			# Возвращаемся к главному меню
			await handle_main_menu_reply(update_obj, context)
	elif flow == "edit":
		# Возвращаемся к главному меню
		await handle_main_menu_reply(update_obj, context)
	else:
		# По умолчанию возвращаемся в главное меню
		await handle_main_menu_reply(update_obj, context)


async def handle_cancel_reply(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик кнопки 'Отмена'."""
	context.user_data.clear()
	await update_obj.message.reply_text("Действие отменено.", reply_markup=_build_main_reply_keyboard())


async def handle_confirm_reply(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик кнопки 'Подтвердить'."""
	# Создаем фиктивный query объект для finalize_order
	class FakeQuery:
		def __init__(self, update_obj):
			self.from_user = update_obj.effective_user
			self.message = update_obj.message
	
	fake_query = FakeQuery(update_obj)
	await finalize_order(fake_query, context)


async def handle_add_more_reply(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик кнопки 'Добавить товары'."""
	sheet_name = context.user_data.get("sheet_name")
	if not sheet_name:
		await update_obj.message.reply_text("Сначала выберите дату.", reply_markup=_build_main_reply_keyboard())
		return
	
	config: AppConfig = context.bot_data.get("config")
	products = load_products_for_sheet(config.excel_path, sheet_name)
	context.user_data["products"] = products  # Сохраняем как объекты Product
	context.user_data["awaiting_product"] = True
	
	text = "Выберите товар для добавления:\n\n" + "\n".join([f"• {p.name} ({p.units or ''})" for p in products])
	await update_obj.message.reply_text(text, reply_markup=_build_products_reply_keyboard(products, context.user_data.get("cart", [])))


async def handle_clear_cart_reply(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик кнопки 'Очистить корзину'."""
	context.user_data["cart"] = []
	await update_obj.message.reply_text("Корзина очищена. Выберите товары снова.", reply_markup=_build_cart_reply_keyboard())


async def handle_ready_reply(update_obj: Update, context: CallbackContext) -> None:
	"""Обработчик кнопки 'Готово'."""
	cart = context.user_data.get("cart", [])
	if not cart:
		await update_obj.message.reply_text("Корзина пуста. Сначала добавьте товары.", reply_markup=_build_products_reply_keyboard([], []))
		return
	
	# Показываем корзину и запрашиваем телефон
	summary = _format_cart_summary(cart)
	text = f"Ваша корзина:\n{summary['text']}\n\nИтого: {summary['total']}₽\n\nПожалуйста, отправьте номер телефона в формате РФ (+7 999 123-45-67):"
	
	# Убираем состояние выбора товара
	context.user_data.pop("awaiting_product", None)
	context.user_data["state"] = "await_phone"
	
	await _clean_and_respond(update_obj, context, text, _build_main_reply_keyboard(), "📱 Ввод телефона")


async def handle_date_selection(update_obj: Update, context: CallbackContext, date_text: str) -> None:
	"""Обработчик выбора даты."""
	available_dates = context.user_data.get("available_dates", [])
	sheet_names = context.user_data.get("sheet_names", [])
	
	if date_text not in available_dates:
		await update_obj.message.reply_text("Пожалуйста, выберите дату из списка выше.", reply_markup=_build_dates_reply_keyboard(available_dates))
		return
	
	# Находим индекс выбранной даты и получаем соответствующее название листа
	date_index = available_dates.index(date_text)
	sheet_name = sheet_names[date_index]
	
	# Сохраняем название листа (не отформатированную дату)
	context.user_data["sheet_name"] = sheet_name
	context.user_data["awaiting_date"] = False
	context.user_data["awaiting_product"] = True
	
	# Загружаем товары для выбранной даты
	config: AppConfig = context.bot_data.get("config")
	products = load_products_for_sheet(config.excel_path, sheet_name)
	context.user_data["products"] = products  # Сохраняем как объекты Product
	context.user_data.setdefault("cart", [])
	
	text = "Выберите товар для добавления в корзину:\n\n" + "\n".join([f"• {p.name} ({p.units or ''})" for p in products])
	await _clean_and_respond(update_obj, context, text, _build_products_reply_keyboard(products, []), "🛍️ Выбор товаров")


async def handle_product_selection(update_obj: Update, context: CallbackContext, product_text: str) -> None:
	"""Обработчик выбора товара."""
	products = context.user_data.get("products", [])
	cart = context.user_data.get("cart", [])
	
	logging.info(f"handle_product_selection: product_text='{product_text}', products count={len(products)}")
	
	# Ищем товар по названию
	selected_product = None
	for i, p in enumerate(products):
		# Обрабатываем как Product объект или Dict
		if hasattr(p, 'name'):
			# Product объект
			product_label = f"{p.name} ({p.units or ''})"
			logging.info(f"Product {i}: {p.name} ({p.units or ''}) - label: '{product_label}'")
		else:
			# Dict
			product_label = f"{p['name']} ({p.get('units', '')})"
			logging.info(f"Product {i}: {p['name']} ({p.get('units', '')}) - label: '{product_label}'")
		
		if product_label == product_text:
			selected_product = p
			logging.info(f"Found matching product: {product_label}")
			break
	
	if not selected_product:
		await update_obj.message.reply_text("Пожалуйста, выберите товар из списка выше.", reply_markup=_build_products_reply_keyboard(products, cart))
		return
	
	# Сохраняем выбранный товар
	context.user_data["pending_product_index"] = products.index(selected_product)
	context.user_data["awaiting_product"] = False
	
	# Запрашиваем количество с кнопками
	product_name = selected_product.name if hasattr(selected_product, 'name') else selected_product['name']
	product_units = selected_product.units if hasattr(selected_product, 'units') else selected_product.get('units', '')
	
	# Создаем клавиатуру с кнопками количества
	keyboard = [
		[InlineKeyboardButton("1", callback_data=f"qty:1"),
		 InlineKeyboardButton("2", callback_data=f"qty:2"),
		 InlineKeyboardButton("3", callback_data=f"qty:3")],
		[InlineKeyboardButton("4", callback_data=f"qty:4"),
		 InlineKeyboardButton("5", callback_data=f"qty:5"),
		 InlineKeyboardButton(">", callback_data="qty:more")],
		[InlineKeyboardButton("⏪ Назад", callback_data="back")]
	]
	
	reply_markup = InlineKeyboardMarkup(keyboard)
	
	# Отправляем фото товара, если есть
	caption = f"Вы выбрали: {product_name} ({product_units})\n\nВыберите количество:"
	
	if hasattr(selected_product, 'photo') and selected_product.photo:
		# Отправляем фото по ссылке с подписью и клавиатурой
		await _clean_and_respond(update_obj, context, "Выберите количество:", None, "📦 Выбор количества")
		await update_obj.message.reply_photo(
			photo=selected_product.photo,
			caption=caption,
			reply_markup=reply_markup
		)
	else:
		# Отправляем текст с клавиатурой
		await _clean_and_respond(update_obj, context, caption, reply_markup, "📦 Выбор количества")
	
	context.user_data["state"] = "await_qty"


async def handle_quantity_button(query: CallbackQuery, context: CallbackContext) -> None:
	"""Обработчик кнопок количества."""
	data = query.data or ""
	await query.answer()
	
	if data == "qty:more":
		await query.message.reply_text("Введите количество (целое число > 5):")
		context.user_data["state"] = "await_qty"
		return
	
	# Извлекаем количество из callback_data (например, "qty:3" -> 3)
	try:
		qty = int(data.split(":")[1])
	except (ValueError, IndexError):
		await query.answer("Ошибка: неверное количество")
		return
	
	# Добавляем товар в корзину
	idx = context.user_data.get("pending_product_index")
	if idx is None:
		await query.answer("Ошибка: товар не выбран")
		return
	
	products = context.user_data.get("products", [])
	if idx >= len(products):
		await query.answer("Ошибка: товар не найден")
		return
	
	selected_product = products[idx]
	
	# Создаем элемент корзины
	item = {
		"id": selected_product.id if hasattr(selected_product, 'id') else selected_product.get('id'),
		"name": selected_product.name if hasattr(selected_product, 'name') else selected_product['name'],
		"units": selected_product.units if hasattr(selected_product, 'units') else selected_product.get('units', ''),
		"price": selected_product.price if hasattr(selected_product, 'price') else selected_product.get('price'),
		"price_type": selected_product.price_type if hasattr(selected_product, 'price_type') else selected_product.get('price_type', 'fixed'),
		"qty": qty,
	}
	
	cart = context.user_data.setdefault("cart", [])
	cart.append(item)
	context.user_data.pop("pending_product_index", None)
	context.user_data.pop("state", None)
	
	# Показываем обновленную корзину
	summary = _format_cart_summary(cart)
	logging.info(f"Cart summary: {summary}")
	logging.info(f"Cart items: {cart}")
	
	await query.message.reply_text(
		f"✅ Товар добавлен в корзину!\n\n"
		f"Текущая корзина:\n{summary['text']}\n\n"
		f"Итого: {summary['total']}₽\n\n"
		f"Выберите дополнительные товары или нажмите '✅ Готово':"
	)
	
	# Показываем клавиатуру для выбора товаров
	sheet_name = context.user_data.get("sheet_name")
	if sheet_name:
		products = context.user_data.get("products", [])
		context.user_data["awaiting_product"] = True
		await query.message.reply_text("Выберите товары:", reply_markup=_build_products_reply_keyboard(products, cart))


async def handle_back_button(query: CallbackQuery, context: CallbackContext) -> None:
	"""Обработчик кнопки 'Назад' в выборе количества."""
	await query.answer()
	
	# Возвращаемся к выбору товаров
	context.user_data.pop("state", None)
	context.user_data.pop("pending_product_index", None)
	
	sheet_name = context.user_data.get("sheet_name")
	if sheet_name:
		config: AppConfig = context.bot_data.get("config")
		products = load_products_for_sheet(config.excel_path, sheet_name)
		context.user_data["products"] = products
		context.user_data["awaiting_product"] = True
		
		cart = context.user_data.get("cart", [])
		text = "Выберите товар для добавления в корзину:\n\n" + "\n".join([f"• {p.name} ({p.units or ''})" for p in products])
		await query.message.reply_text(text, reply_markup=_build_products_reply_keyboard(products, cart))


def main() -> None:
	config = load_config()
	storage = OrderExcelStorage(config.orders_xlsx_path, config.summary_xlsx_path, config.counter_path)

	application = ApplicationBuilder().token(config.token).post_init(on_post_init).build()
	# Inject shared objects
	application.bot_data["config"] = config
	application.bot_data["storage"] = storage

	# Basic logging so the terminal shows status
	logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
	logging.info("Бот запускается… Нажмите Ctrl+C для остановки.")

	application.add_handler(CommandHandler("start", cmd_start))
	# Обработчик для всех текстовых сообщений (включая Reply Keyboard)
	application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, on_text_message))
	# Обработчик для inline кнопок (кнопки количества)
	application.add_handler(CallbackQueryHandler(on_simple_actions))

	application.run_polling(close_loop=False)


if __name__ == "__main__":
	main()
