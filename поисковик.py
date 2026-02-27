#!/usr/bin/env python
# -*- coding: utf-8 -*-

"""
ФИНАЛ2502 - Бот для анализа товаров на Ozon
ФИНАЛЬНАЯ ВЕРСИЯ:
- Кнопка Завершить при отсутствии результатов
- Убрана кнопка Изменить критерии после анализа
- Навигация ◀️ ▶️ по страницам
- Кнопки -100 и +100 для быстрого перехода
- Текстовые ссылки в Excel

"""

import os
import logging
from datetime import datetime, timedelta
from typing import List, Dict, Any
import io
import pickle
import requests
import pandas as pd
import time
from dotenv import load_dotenv
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, CallbackQueryHandler,
    ContextTypes, ConversationHandler, MessageHandler, filters
)

# Загружаем токены
load_dotenv()
BOT_TOKEN = os.getenv('BOT_TOKEN')
MPSTATS_TOKEN = os.getenv('MPSTATS_TOKEN')

if not BOT_TOKEN or not MPSTATS_TOKEN:
    raise ValueError("❌ Проверьте файл .env (нужны BOT_TOKEN и MPSTATS_TOKEN)")

# Настройка логирования
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(message)s')
logger = logging.getLogger(__name__)

# Состояния для диалога настройки критериев
(
    CRITERIA_CHOICE,
    CRITERIA_REVENUE,
    CRITERIA_PRICE,
    CRITERIA_COMPETITORS,
    CRITERIA_VOLUME
) = range(5)

# API настройки
MPSTATS_API_URL = "https://mpstats.io/api"
HEADERS = {
    "X-Mpstats-TOKEN": MPSTATS_TOKEN,
    "Content-Type": "application/json"
}

# Файлы для кэширования
CATEGORIES_FILE = "ozon_categories.pkl"
CATEGORIES_TXT = "ozon_categories.txt"
HISTORY_FILE = "viewed_categories.pkl"

# ========== РАСШИРЕННЫЙ СПИСОК ИСКЛЮЧЕНИЙ ==========

EXCLUDED = [
    # Туалетная бумага (ЖЕСТКО ИСКЛЮЧАЕМ)
    "туалетная бумага", "туалетная", "бумага туалетная", "туалетные",

    # Одежда и ткани
    "одежда", "ткани", "постельное", "белье", "платье", "юбка", "брюки",
    "джинсы", "футболка", "рубашка", "кофта", "свитер", "куртка", "пальто",
    "пуховик", "костюм", "пиджак", "жилет", "шорты", "топ", "блуза",
    "туника", "комбинезон", "пижама", "халат", "носки", "колготки",
    "перчатки", "варежки", "шапка", "шарф", "кепка", "бейсболка",

    # Продукты питания
    "продукты", "еда", "питание", "продуктовый", "гастроном",
    "напитки", "вода", "сок", "газировка", "лимонад", "квас", "чай", "кофе",
    "молоко", "кефир", "йогурт", "ряженка", "творог", "сыр",
    "масло", "сметана", "сливки", "маргарин",
    "мясо", "курица", "индейка", "рыба", "морепродукты",
    "колбаса", "сосиски", "пельмени", "вареники", "котлеты",
    "овощи", "фрукты", "ягоды", "грибы", "зелень",
    "консервы", "тушенка", "крупы", "гречка", "рис", "макароны",
    "мука", "сахар", "соль", "специи", "майонез", "кетчуп", "соус",
    "шоколад", "конфеты", "печенье", "пряники", "вафли", "зефир",
    "хлеб", "булка", "батон", "лаваш", "торт", "пирожное", "выпечка",
    "завтрак", "обед", "ужин", "перекус", "снеки", "чипсы", "сухарики",
    "орехи", "семечки", "сухофрукты", "батончик", "мюсли",
    "готовая еда", "кулинария", "полуфабрикаты", "заморозка",
    "пицца", "бургер", "хот-дог", "шаурма", "суши", "роллы",
    "азбука вкуса", "ozon fresh", "вкусвилл",
    "бакалея", "гастрономия", "консервация",

    # Аптека
    "лекарство", "таблетки", "витамины", "бады", "аптека", "гомеопатия",
]

# Крупные товары
LARGE_CATEGORIES = [
    "мебель", "шкаф", "стол", "стул", "кровать", "диван", "кресло",
    "холодильник", "стиральная", "машина", "пылесос", "телевизор",
    "велосипед", "самокат", "лыжи", "сноуборд", "ковер", "палас",
    "стройматериалы", "доска", "брус", "гипсокартон", "цемент",
]


def is_allowed_category(name: str, path: str) -> bool:
    """Проверка категории"""
    if not name and not path:
        return False

    text = f"{name or ''} {path or ''}".lower()

    # Специальная проверка для туалетной бумаги
    if "туалет" in text and "бумаг" in text:
        return False

    for word in EXCLUDED:
        if word.lower() in text:
            return False

    for word in LARGE_CATEGORIES:
        if word in text:
            return False

    return True


def load_viewed_categories():
    """Загружает историю просмотренных категорий"""
    try:
        if os.path.exists(HISTORY_FILE):
            with open(HISTORY_FILE, 'rb') as f:
                return pickle.load(f)
        return set()
    except:
        return set()


def save_viewed_categories(viewed_set):
    """Сохраняет историю просмотренных категорий"""
    try:
        with open(HISTORY_FILE, 'wb') as f:
            pickle.dump(viewed_set, f)
    except Exception as e:
        logger.error(f"Ошибка сохранения истории: {e}")


async def update_progress_message(message, text, percent):
    """Обновляет сообщение с прогрессом"""
    bar_length = 20
    filled = int(bar_length * percent / 100)
    bar = '█' * filled + '░' * (bar_length - filled)
    await message.edit_text(f"{text}\n\nПрогресс: [{bar}] {percent:.0f}%")


# ========== СБОР КАТЕГОРИЙ ==========

async def collect_categories(update: Update, context: ContextTypes.DEFAULT_TYPE) -> bool:
    """Сбор категорий из API"""
    status_msg = await update.message.reply_text(
        "🔄 Загружаю категории из MPSTATS...\nЭто займет 1-2 минуты."
    )

    try:
        response = requests.get(
            "https://mpstats.io/api/oz/get/categories",
            headers=HEADERS,
            timeout=120
        )

        if response.status_code != 200:
            await status_msg.edit_text(f"❌ Ошибка API: {response.status_code}")
            return False

        all_cats = response.json()
        total = len(all_cats)

        await status_msg.edit_text(f"✅ Получено {total} категорий. Фильтрую...")

        filtered = []
        excluded = 0

        for cat in all_cats:
            name = cat.get('name', '')
            path = cat.get('path', '')

            if is_allowed_category(name, path):
                filtered.append(cat)
            else:
                excluded += 1

        with open(CATEGORIES_FILE, 'wb') as f:
            pickle.dump(filtered, f)

        await status_msg.edit_text(
            f"✅ **Категории готовы!**\n\n"
            f"📊 Всего в API: {total}\n"
            f"✅ После фильтра: {len(filtered)}\n"
            f"❌ Исключено всего: {excluded}\n\n"
            f"Теперь можно:\n"
            f"🔧 /criteria - настроить параметры\n"
            f"📋 /list - выбрать категории"
        )
        return True

    except Exception as e:
        await status_msg.edit_text(f"❌ Ошибка: {str(e)}")
        return False


def load_cached_categories():
    """Загружает категории из кэша"""
    try:
        if not os.path.exists(CATEGORIES_FILE):
            return None
        with open(CATEGORIES_FILE, 'rb') as f:
            return pickle.load(f)
    except Exception as e:
        logger.error(f"Ошибка загрузки: {e}")
        return None


# ========== НАСТРОЙКА КРИТЕРИЕВ ==========

async def criteria_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начало настройки критериев"""

    if 'criteria' not in context.user_data:
        context.user_data['criteria'] = {
            'min_revenue': 1000000,
            'max_price': 1000,
            'competitors': '2-3',
            'max_volume': 2.0
        }

    criteria = context.user_data['criteria']

    if criteria['competitors'] == 'any':
        comp_text = "не важно"
    else:
        comp_text = criteria['competitors']

    text = (
        "🔧 **Текущие настройки анализа**\n\n"
        f"📊 **Минимальная выручка:** {criteria['min_revenue']:,} руб\n"
        f"💰 **Максимальная цена:** {criteria['max_price']} руб\n"
        f"👥 **Количество конкурентов:** {comp_text}\n"
        f"📦 **Максимальный объем:** {criteria['max_volume']} л\n\n"
        "❓ Хотите изменить настройки?"
    )

    keyboard = [
        [InlineKeyboardButton("✅ Да, изменить", callback_data="change_yes")],
        [InlineKeyboardButton("❌ Нет, оставить", callback_data="change_no")]
    ]

    await update.message.reply_text(text, reply_markup=InlineKeyboardMarkup(keyboard))
    return CRITERIA_CHOICE


async def criteria_choice_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработка ответа"""
    query = update.callback_query
    await query.answer()

    if query.data == "change_no":
        await query.edit_message_text(
            "✅ Настройки сохранены.\n\n📋 /list - выбрать категории"
        )
        return ConversationHandler.END

    elif query.data == "change_yes":
        await query.edit_message_text(
            "💰 Введите **минимальную выручку** в рублях:\n"
            "Например: 500000"
        )
        return CRITERIA_REVENUE


async def criteria_revenue_input(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Ввод выручки"""
    try:
        value = int(update.message.text.replace(' ', ''))
        context.user_data['criteria']['min_revenue'] = value

        await update.message.reply_text(
            f"✅ Минимальная выручка: {value:,} руб\n\n"
            f"🏷️ Введите **максимальную цену** в рублях:\n"
            f"Например: 1500"
        )
        return CRITERIA_PRICE
    except:
        await update.message.reply_text("❌ Введите число")
        return CRITERIA_REVENUE


async def criteria_price_input(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Ввод цены"""
    try:
        value = int(update.message.text)
        context.user_data['criteria']['max_price'] = value

        await update.message.reply_text(
            f"✅ Максимальная цена: {value} руб\n\n"
            f"👥 Введите **количество конкурентов**:\n"
            f"• Диапазон: 2-3\n"
            f"• Или: не важно"
        )
        return CRITERIA_COMPETITORS
    except:
        await update.message.reply_text("❌ Введите число")
        return CRITERIA_PRICE


async def criteria_competitors_input(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Ввод конкурентов"""
    text = update.message.text.lower().strip()

    if text in ['не важно', 'любое', 'any', 'нет', '0']:
        context.user_data['criteria']['competitors'] = 'any'
        comp_text = "не важно"
    else:
        try:
            text = text.replace(' ', '-')
            if '-' in text:
                parts = text.split('-')
                if len(parts) == 2:
                    min_val = int(parts[0])
                    max_val = int(parts[1])
                    if min_val <= max_val:
                        context.user_data['criteria']['competitors'] = f"{min_val}-{max_val}"
                        comp_text = f"от {min_val} до {max_val}"
                    else:
                        raise ValueError
                else:
                    raise ValueError
            else:
                val = int(text)
                context.user_data['criteria']['competitors'] = f"{val}-{val}"
                comp_text = str(val)
        except:
            await update.message.reply_text("❌ Введите диапазон (2-3) или 'не важно'")
            return CRITERIA_COMPETITORS

    await update.message.reply_text(
        f"✅ Конкуренты: {comp_text}\n\n"
        f"📦 Введите **максимальный объем** в литрах:\n"
        f"Например: 3.5"
    )
    return CRITERIA_VOLUME


async def criteria_volume_input(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Ввод объема"""
    try:
        value = float(update.message.text.replace(',', '.'))
        context.user_data['criteria']['max_volume'] = value

        criteria = context.user_data['criteria']

        if criteria['competitors'] == 'any':
            comp_text = "не важно"
        else:
            comp_text = criteria['competitors']

        await update.message.reply_text(
            f"✅ **Настройки сохранены!**\n\n"
            f"📊 Выручка > {criteria['min_revenue']:,} руб\n"
            f"💰 Цена ≤ {criteria['max_price']} руб\n"
            f"👥 Конкуренты: {comp_text}\n"
            f"📦 Объем ≤ {criteria['max_volume']} л\n\n"
            f"📋 /list - выбрать категории"
        )
        return ConversationHandler.END
    except:
        await update.message.reply_text("❌ Введите число")
        return CRITERIA_VOLUME


async def criteria_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Отмена"""
    await update.message.reply_text("❌ Настройка отменена")
    return ConversationHandler.END


# ========== ВЫБОР КАТЕГОРИЙ ==========

async def list_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Показывает категории"""
    await show_categories_page(update, context, 0)


async def show_categories_page(update: Update, context: ContextTypes.DEFAULT_TYPE, page: int):
    """Показывает страницу категорий"""
    categories = load_cached_categories()

    if not categories:
        text = "❌ Категории не найдены.\nИспользуйте /update"
        if update.callback_query:
            await update.callback_query.edit_message_text(text)
        else:
            await update.message.reply_text(text)
        return

    viewed = load_viewed_categories()
    context.user_data['all_categories'] = categories

    if 'selected' not in context.user_data:
        context.user_data['selected'] = []

    items_per_page = 10
    total_pages = (len(categories) + items_per_page - 1) // items_per_page
    page = max(0, min(page, total_pages - 1))

    start = page * items_per_page
    end = min(start + items_per_page, len(categories))
    current = categories[start:end]
    context.user_data['current_page'] = page

    text = f"📋 **Категории (стр {page + 1}/{total_pages})**\n"
    text += f"✅ Выбрано: {len(context.user_data['selected'])}\n\n"

    for i, cat in enumerate(current, start + 1):
        name = cat.get('name', 'Без названия')
        sel = "✅" if i in context.user_data['selected'] else "⬜"
        vi = "🟣" if i in viewed else "⚪"
        text += f"{sel}{vi} {i}. {name}\n"

    text += f"\n🔍 {start + 1}-{end} из {len(categories)}"
    text += "\n🟣 - просмотрено | ⚪ - нет"

    keyboard = []

    # Кнопки выбора (по 5 в ряд)
    row = []
    for i, cat in enumerate(current, start + 1):
        btn = f"{i}" if i not in context.user_data['selected'] else f"✅{i}"
        row.append(InlineKeyboardButton(btn, callback_data=f"sel_{i}"))
        if len(row) == 5:
            keyboard.append(row)
            row = []
    if row:
        keyboard.append(row)

    # Кнопки навигации по страницам (◀️ и ▶️)
    nav_row = []
    if page > 0:
        nav_row.append(InlineKeyboardButton("◀️", callback_data=f"page_{page - 1}"))
    if page < total_pages - 1:
        nav_row.append(InlineKeyboardButton("▶️", callback_data=f"page_{page + 1}"))
    if nav_row:
        keyboard.append(nav_row)

    # Кнопки быстрого перехода на 100 категорий
    jump_row = []
    jump_row.append(InlineKeyboardButton("🔽 -100", callback_data="jump_minus_100"))
    jump_row.append(InlineKeyboardButton("🔼 +100", callback_data="jump_plus_100"))
    keyboard.append(jump_row)

    # Кнопка анализа
    if context.user_data['selected']:
        keyboard.append([InlineKeyboardButton("🚀 Анализировать", callback_data="do_analyze")])

    markup = InlineKeyboardMarkup(keyboard)

    if update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=markup, parse_mode='Markdown')
    else:
        await update.message.reply_text(text, reply_markup=markup, parse_mode='Markdown')


async def button_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик кнопок"""
    query = update.callback_query
    await query.answer()

    data = query.data

    if data.startswith('page_'):
        page = int(data.replace('page_', ''))
        await show_categories_page(update, context, page)

    elif data == 'jump_minus_100':
        # Переход на 100 категорий назад (10 страниц)
        current_page = context.user_data.get('current_page', 0)
        items_per_page = 10
        categories_per_jump = 100
        pages_to_jump = categories_per_jump // items_per_page  # 10 страниц

        new_page = max(0, current_page - pages_to_jump)
        await show_categories_page(update, context, new_page)

    elif data == 'jump_plus_100':
        # Переход на 100 категорий вперед (10 страниц)
        current_page = context.user_data.get('current_page', 0)
        items_per_page = 10
        categories_per_jump = 100
        pages_to_jump = categories_per_jump // items_per_page  # 10 страниц

        categories = load_cached_categories()
        total_pages = (len(categories) + items_per_page - 1) // items_per_page
        new_page = min(total_pages - 1, current_page + pages_to_jump)
        await show_categories_page(update, context, new_page)

    elif data.startswith('sel_'):
        num = int(data.replace('sel_', ''))
        if 'selected' not in context.user_data:
            context.user_data['selected'] = []
        if num in context.user_data['selected']:
            context.user_data['selected'].remove(num)
        else:
            context.user_data['selected'].append(num)
        await show_categories_page(update, context, context.user_data['current_page'])

    elif data == 'do_analyze':
        await analyze_command(update, context)


# ========== АНАЛИЗ ==========

async def analyze_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Запуск анализа"""
    if update.callback_query:
        chat_id = update.callback_query.message.chat_id
        msg = update.callback_query.message
    else:
        chat_id = update.message.chat_id
        msg = update.message

    selected = context.user_data.get('selected', [])
    categories = context.user_data.get('all_categories', [])
    criteria = context.user_data.get('criteria', {
        'min_revenue': 1000000,
        'max_price': 1000,
        'competitors': '2-3',
        'max_volume': 2.0
    })

    if not selected or not categories:
        await msg.reply_text("❌ Сначала выберите категории")
        return

    status = await context.bot.send_message(chat_id, f"🚀 Анализ {len(selected)} категорий...")

    all_results = []
    good = 0
    bad = 0
    errors = []
    viewed = load_viewed_categories()

    for idx, num in enumerate(sorted(selected), 1):
        cat = categories[num - 1]
        name = cat.get('name', '')
        path = cat.get('path', '')

        viewed.add(num)

        await status.edit_text(f"📌 {idx}/{len(selected)}: {name}\n⏳ Получение товаров...")

        try:
            products = await get_category_items(path)
            if not products:
                bad += 1
                errors.append(f"❌ #{num}: нет товаров")
                continue

            filtered = filter_products(products, criteria)
            if not filtered:
                bad += 1
                errors.append(f"❌ #{num}: нет по критериям")
                continue

            results = analyze_competitors(filtered, criteria)
            if results:
                for r in results:
                    r['category'] = name
                all_results.extend(results)
                good += 1
            else:
                bad += 1
                comp = criteria['competitors'] if criteria['competitors'] != 'any' else 'любые'
                errors.append(f"❌ #{num}: нет с {comp} конкурентами")
        except Exception as e:
            bad += 1
            errors.append(f"❌ #{num}: ошибка")
            logger.error(f"Ошибка: {e}")

    save_viewed_categories(viewed)

    if not all_results:
        # ИСПРАВЛЕНИЕ: Добавляем кнопку Завершить при отсутствии результатов
        error_text = "❌ **Нет результатов**\n\n" + "\n".join(errors[:10])
        if len(errors) > 10:
            error_text += f"\n... и еще {len(errors) - 10} ошибок"

        kb = [[InlineKeyboardButton("✅ Завершить", callback_data="after_end")]]
        await status.edit_text(
            error_text,
            reply_markup=InlineKeyboardMarkup(kb)
        )
        return

    await status.edit_text("📊 Создаю Excel...")

    excel = create_excel_report(all_results)
    fname = f"ozon_{len(selected)}cats_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    await status.delete()

    comp = criteria['competitors'] if criteria['competitors'] != 'any' else 'не важно'

    await context.bot.send_document(
        chat_id=chat_id,
        document=excel,
        filename=fname,
        caption=f"📊 Результаты: {len(all_results)} товаров"
    )

    # ИСПРАВЛЕНИЕ: Убрана кнопка "Изменить критерии", оставлены только две кнопки
    kb = [
        [InlineKeyboardButton("📋 К списку категорий", callback_data="after_list")],
        [InlineKeyboardButton("✅ Завершить", callback_data="after_end")]
    ]

    await context.bot.send_message(
        chat_id=chat_id,
        text=(
            f"✅ **Анализ завершен!**\n\n"
            f"📊 **Категории:** {', '.join(map(str, sorted(selected)))}\n"
            f"📈 **Критерии:**\n"
            f"• Выручка > {criteria['min_revenue']:,} руб\n"
            f"• Цена ≤ {criteria['max_price']} руб\n"
            f"• Конкуренты: {comp}\n"
            f"• Объем ≤ {criteria['max_volume']} л\n\n"
            f"📦 Найдено: {len(all_results)} товаров\n\n"
            f"❓ **Что дальше?**"
        ),
        reply_markup=InlineKeyboardMarkup(kb)
    )


async def after_analysis_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик кнопок после анализа"""
    query = update.callback_query
    await query.answer()

    if query.data == "after_list":
        await query.edit_message_text("📋 Перехожу к списку...")
        context.user_data['selected'] = []
        await list_command(update, context)

    elif query.data == "after_end":
        await query.edit_message_text(
            "✅ Хорошо! Для продолжения:\n"
            "📋 /list - выбрать категории\n"
            "🔧 /criteria - изменить настройки"
        )


# ========== ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ==========

async def get_category_items(path: str) -> List[Dict]:
    """Получает товары"""
    try:
        url = f"{MPSTATS_API_URL}/oz/get/category"
        d2 = datetime.now()
        d1 = d2 - timedelta(days=30)

        params = {
            "path": path,
            "d1": d1.strftime("%Y-%m-%d"),
            "d2": d2.strftime("%Y-%m-%d"),
            "fbs": 0
        }

        payload = {
            "startRow": 0,
            "endRow": 100,
            "sortModel": [{"colId": "revenue", "sort": "desc"}]
        }

        resp = requests.post(url, headers=HEADERS, params=params, json=payload, timeout=45)

        if resp.status_code == 200:
            return resp.json().get('data', [])
        return []
    except:
        return []


def filter_products(products: List[Dict], criteria: Dict) -> List[Dict]:
    """Фильтрует товары"""
    filtered = []
    for p in products:
        price = p.get('final_price', 0) or p.get('price', 0)
        if price > criteria['max_price']:
            continue
        rev = p.get('revenue', 0)
        if rev < criteria['min_revenue']:
            continue
        filtered.append({
            'name': p.get('name', '')[:100],
            'price': price,
            'revenue': rev,
            'brand': p.get('brand', ''),
            'seller': p.get('seller', ''),
            'url': f"https://www.ozon.ru/product/{p.get('id', '')}/"
        })
        if len(filtered) >= 50:
            break
    return filtered


def analyze_competitors(products: List[Dict], criteria: Dict) -> List[Dict]:
    """Анализирует конкурентов"""
    if criteria['competitors'] == 'any':
        for p in products:
            p['competitors'] = 'любое'
        return products

    try:
        rng = criteria['competitors'].split('-')
        min_c = int(rng[0])
        max_c = int(rng[1])
    except:
        min_c, max_c = 2, 3

    if len(products) < min_c:
        return []

    sorted_p = sorted(products, key=lambda x: x['revenue'], reverse=True)
    res = []
    tol = 0.3

    for i, p in enumerate(sorted_p):
        rev = p['revenue']
        min_r = rev * (1 - tol)
        max_r = rev * (1 + tol)

        start = max(0, i - 5)
        end = min(len(sorted_p), i + 6)

        comp = 0
        for j in range(start, end):
            if i == j:
                continue
            if min_r <= sorted_p[j]['revenue'] <= max_r:
                comp += 1
                if comp > max_c:
                    break

        if min_c <= comp <= max_c:
            p['competitors'] = str(comp)
            res.append(p)

    return res


def create_excel_report(results: List[Dict]) -> io.BytesIO:
    """Создает Excel с красивыми колонками и текстовыми ссылками"""
    if not results:
        df = pd.DataFrame([{'Статус': 'Нет данных'}])
    else:
        df = pd.DataFrame(results)

        # Переименовываем колонки для красоты
        df = df.rename(columns={
            'category': 'Категория',
            'name': 'Название товара',
            'price': 'Цена (руб)',
            'revenue': 'Выручка за 30 дней',
            'competitors': 'Количество конкурентов',
            'brand': 'Бренд',
            'seller': 'Продавец',
        })

        # Оставляем просто текстовую ссылку (без HYPERLINK)
        if 'url' in df.columns:
            df['Ссылка на Ozon'] = df['url']
            # Удаляем исходную колонку url
            df = df.drop(columns=['url'])

        # Форматируем выручку с разделителями
        if 'Выручка за 30 дней' in df.columns:
            df['Выручка за 30 дней'] = df['Выручка за 30 дней'].apply(
                lambda x: f"{x:,.0f}".replace(',', ' ')
            )

    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Результаты анализа')

        # Настраиваем ширину колонок
        worksheet = writer.sheets['Результаты анализа']

        # Словарь с рекомендуемой шириной для каждой колонки
        column_widths = {
            'A': 15,  # Категория
            'B': 50,  # Название товара
            'C': 12,  # Цена
            'D': 20,  # Выручка
            'E': 18,  # Конкуренты
            'F': 20,  # Бренд
            'G': 25,  # Продавец
            'H': 50,  # Ссылка (широкая, чтобы видно было)
        }

        for col, width in column_widths.items():
            if col in worksheet.column_dimensions:
                worksheet.column_dimensions[col].width = width

    out.seek(0)
    return out


# ========== КОМАНДЫ ==========

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Старт"""
    cats = load_cached_categories()
    viewed = load_viewed_categories()

    text = (
        "👋 **Анализ товаров на Ozon**\n\n"
        "🔍 **Что ищем:**\n"
        "• Выручка > настраиваемая\n"
        "• Цена ≤ настраиваемая\n"
        "• Конкуренты настраиваемые\n"
        "• Объем ≤ настраиваемый\n"
        
        "📋 **Команды:**\n"
        "• /update - загрузить категории\n"
        "• /criteria - настроить параметры\n"
        "• /list - выбрать категории\n"
        "• /help - справка\n\n"
    )

    if cats:
        text += f"✅ Категорий: {len(cats)}\n🟣 Просмотрено: {len(viewed)}"
    else:
        text += "🔄 Сначала /update"

    await update.message.reply_text(text, parse_mode='Markdown')


async def update_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обновление"""
    await collect_categories(update, context)


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Помощь"""
    await update.message.reply_text(
        "📚 **Как работать:**\n\n"
        "1️⃣ /update - загрузить категории\n"
        "2️⃣ /criteria - настроить поиск\n"
        "3️⃣ /list - выбрать категории\n"
        "   🟣 - уже смотрели\n"
        "   ✅ - выбрали сейчас\n"
        "4️⃣ /analyze - запустить анализ\n\n"
        "После анализа можно вернуться к списку\n"
        "или завершить работу",
        parse_mode='Markdown'
    )


# ========== ЗАПУСК ==========

def main():
    """Запуск"""
    print("=" * 60)
    print("ФИНАЛЬНЫЙ БОТ - ВСЕ ИСПРАВЛЕНО")
    print("=" * 60)
    print("✅ Кнопка Завершить при отсутствии результатов")
    print("✅ Убрана кнопка Изменить критерии после анализа")
    print("✅ Навигация ◀️ ▶️ по страницам")
    print("✅ Кнопки -100 и +100 для быстрого перехода")
    print("✅ Текстовые ссылки в Excel")
    print("✅ Без туалетной бумаги")
    print("=" * 60)

    app = Application.builder().token(BOT_TOKEN).build()

    # Диалог критериев
    crit_conv = ConversationHandler(
        entry_points=[CommandHandler('criteria', criteria_start)],
        states={
            CRITERIA_CHOICE: [CallbackQueryHandler(criteria_choice_handler)],
            CRITERIA_REVENUE: [MessageHandler(filters.TEXT & ~filters.COMMAND, criteria_revenue_input)],
            CRITERIA_PRICE: [MessageHandler(filters.TEXT & ~filters.COMMAND, criteria_price_input)],
            CRITERIA_COMPETITORS: [MessageHandler(filters.TEXT & ~filters.COMMAND, criteria_competitors_input)],
            CRITERIA_VOLUME: [MessageHandler(filters.TEXT & ~filters.COMMAND, criteria_volume_input)],
        },
        fallbacks=[CommandHandler('cancel', criteria_cancel)],
    )

    # Команды
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("help", help_command))
    app.add_handler(CommandHandler("update", update_command))
    app.add_handler(CommandHandler("list", list_command))
    app.add_handler(CommandHandler("analyze", analyze_command))
    app.add_handler(crit_conv)

    # Кнопки
    app.add_handler(CallbackQueryHandler(button_handler, pattern="^(page_|jump_|sel_|do_)"))
    app.add_handler(CallbackQueryHandler(after_analysis_handler, pattern="^after_"))

    print("🚀 Бот запущен! Отправьте /start")
    print("🍺 ")
    print("=" * 60)

    app.run_polling()


if __name__ == "__main__":
    main()