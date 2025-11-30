import logging
import os
import json
from collections import defaultdict
from datetime import datetime
import openpyxl
from openpyxl import Workbook
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup, InputMediaPhoto
from telegram.ext import Application, CommandHandler, CallbackQueryHandler, MessageHandler, filters, ContextTypes, ConversationHandler

# Настройка логирования
logging.basicConfig(format='%(asctime)s - %(name)s - %(levelname)s - %(message)s', level=logging.INFO)
logger = logging.getLogger(__name__)

# Загрузка конфигурации из config.txt
def load_config():
    config = {}
    config_path = os.path.join(os.path.dirname(__file__), 'config.txt')
    try:
        with open(config_path, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if '=' in line and not line.startswith('#'):
                    key, value = line.split('=', 1)
                    config[key.strip()] = value.strip()
    except Exception as e:
        logger.error(f"Ошибка загрузки config.txt: {e}")
        print(f"ОШИБКА: Не найден файл config.txt в папке с ботом!")
    return config

config = load_config()
TELEGRAM_BOT_TOKEN = config.get('BOT_TOKEN')
ADMIN_USERNAME = config.get('ADMIN_USERNAME', '').replace('@', '')
ADMIN_PASSWORD = config.get('ADMIN_PASSWORD', 'admin123')  # Секретный пароль для входа
EXCEL_FILE_PATH = 'orders.xlsx'

# Список ID администраторов (после успешного входа)
admin_users = set()

# Вывод конфигурации при запуске
if ADMIN_USERNAME:
    logger.info(f"Админ username настроен: @{ADMIN_USERNAME}")

# Путь к заглушке для товаров без фото
# Положите файл placeholder.png или placeholder.jpg в папку telegram-3d-print-bot/
PLACEHOLDER_PHOTO_PATH = os.path.join(os.path.dirname(__file__), 'placeholder.png')
# Если файл не найден, используем URL
PLACEHOLDER_PHOTO_URL = "https://i.imgur.com/yJNG784.png"

# Каталог продукции (с фотографиями)
PRODUCTS = {
    '1': {
        'name': 'Фигурка дракона',
        'price': 500,
        'photo': None,
        'description': 'Детализированная фигурка дракона, высота 15см'
    },
    '2': {
        'name': 'Подставка для телефона',
        'price': 300,
        'photo': None,
        'description': 'Удобная подставка для смартфона'
    },
    '3': {
        'name': 'Брелок',
        'price': 150,
        'photo': None,
        'description': 'Стильный брелок для ключей'
    },
    '4': {
        'name': 'Ваза декоративная',
        'price': 800,
        'photo': None,
        'description': 'Элегантная ваза для интерьера'
    },
    '5': {
        'name': 'Шестерёнка механизма',
        'price': 250,
        'photo': None,
        'description': 'Функциональная шестерёнка'
    },
}

# Путь к файлу базы данных товаров
PRODUCTS_DB_PATH = os.path.join(os.path.dirname(__file__), 'products_db.json')
PRODUCTS_EXCEL_PATH = os.path.join(os.path.dirname(__file__), 'products.xlsx')

# Функции для работы с базой данных товаров
def load_products():
    """Загрузка товаров из JSON файла"""
    global PRODUCTS
    if os.path.exists(PRODUCTS_DB_PATH):
        try:
            with open(PRODUCTS_DB_PATH, 'r', encoding='utf-8') as f:
                loaded_products = json.load(f)
                PRODUCTS.update(loaded_products)
                logger.info(f"✅ Загружено {len(loaded_products)} товаров из базы данных")
        except Exception as e:
            logger.error(f"❌ Ошибка загрузки товаров: {e}")
    else:
        logger.info("ℹ️ Файл базы данных товаров не найден, используются товары по умолчанию")
        save_products()  # Сохраняем товары по умолчанию

def save_products():
    """Сохранение товаров в JSON файл и Excel"""
    try:
        # Сохраняем в JSON
        with open(PRODUCTS_DB_PATH, 'w', encoding='utf-8') as f:
            json.dump(PRODUCTS, f, ensure_ascii=False, indent=2)
        logger.info(f"✅ Товары сохранены в JSON ({len(PRODUCTS)} шт.)")
        
        # Сохраняем в Excel
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Products"
            
            # Заголовки
            ws.append(['ID', 'Название', 'Цена (₽)', 'Описание', 'Есть фото'])
            
            # Данные товаров
            for product_id, product_info in PRODUCTS.items():
                ws.append([
                    product_id,
                    product_info['name'],
                    product_info['price'],
                    product_info.get('description', ''),
                    'Да' if product_info.get('photo') else 'Нет'
                ])
            
            wb.save(PRODUCTS_EXCEL_PATH)
            wb.close()
            logger.info(f"✅ Товары сохранены в Excel: {PRODUCTS_EXCEL_PATH}")
        except Exception as excel_error:
            logger.error(f"⚠️ Ошибка сохранения товаров в Excel: {excel_error}")
        
        return True
    except Exception as e:
        logger.error(f"❌ Ошибка сохранения товаров: {e}")
        return False

# Функции для работы с базой данных товаров
def save_products():
    """Сохранить товары в файл"""
    try:
        with open(PRODUCTS_DB_PATH, 'w', encoding='utf-8') as f:
            json.dump(PRODUCTS, f, ensure_ascii=False, indent=2)
        logger.info(f"✅ Товары сохранены в {PRODUCTS_DB_PATH}")
        return True
    except Exception as e:
        logger.error(f"❌ Ошибка сохранения товаров: {e}")
        return False

def load_products():
    """Загрузить товары из файла"""
    global PRODUCTS
    try:
        if os.path.exists(PRODUCTS_DB_PATH):
            with open(PRODUCTS_DB_PATH, 'r', encoding='utf-8') as f:
                loaded_products = json.load(f)
                PRODUCTS.update(loaded_products)
            logger.info(f"✅ Загружено {len(PRODUCTS)} товаров из базы данных")
            return True
        else:
            logger.info("ℹ️ Файл базы данных не найден, используются товары по умолчанию")
            save_products()  # Сохраняем товары по умолчанию
            return False
    except Exception as e:
        logger.error(f"❌ Ошибка загрузки товаров: {e}")
        return False

# Загружаем товары при старте
load_products()

# Настройки отображения для пользователей
user_settings = defaultdict(lambda: {'show_photos': False})

# Хранилище данных
user_carts = defaultdict(dict)
order_queue = []
order_counter = 0

# Состояния для ConversationHandler
WAITING_QUANTITY = 1
WAITING_ADMIN_PASSWORD = 2
WAITING_PRODUCT_NAME = 3
WAITING_PRODUCT_PRICE = 4
WAITING_PRODUCT_PHOTO = 5
WAITING_EDIT_PRODUCT_ID = 6
WAITING_EDIT_PRODUCT_NAME = 7
WAITING_EDIT_PRODUCT_PRICE = 8
WAITING_DELETE_PRODUCT_ID = 9
WAITING_SEARCH_QUERY = 10
WAITING_PRODUCT_DESCRIPTION = 11
WAITING_PHONE_NUMBER = 12

# Функции работы с продуктами
def get_product(product_id):
    return PRODUCTS.get(product_id)

def get_all_products():
    return PRODUCTS

# Функции работы с корзиной и заказами
def add_to_cart(user_id, product_id, quantity):
    user_carts[user_id][product_id] = quantity

def get_cart(user_id):
    return user_carts.get(user_id, {})

def remove_from_cart(user_id, product_id):
    if user_id in user_carts and product_id in user_carts[user_id]:
        del user_carts[user_id][product_id]

def clear_cart(user_id):
    user_carts[user_id] = {}

def create_order(user_id, user_name, username, cart_items):
    global order_counter
    order_counter += 1
    
    order = {
        'order_number': order_counter,
        'date': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'user_name': user_name,
        'username': username,
        'items': cart_items.copy()
    }
    
    order_queue.append(order)
    clear_cart(user_id)
    
    return order

# Функция экспорта в Excel (формат согласно ТЗ)
def export_order_to_excel(order):
    """
    Экспортирует заказ в Excel файл согласно формату ТЗ:
    Колонка 1: Дата
    Колонка 2: Имя и Фамилия
    Колонка 3: Товар 1
    Колонка 4: Количество 1
    Колонка 5: Товар 2
    Колонка 6: Количество 2
    И т.д.
    """
    try:
        # Открываем существующий файл или создаём новый
        if os.path.exists(EXCEL_FILE_PATH):
            try:
                wb = openpyxl.load_workbook(EXCEL_FILE_PATH)
                ws = wb.active
                logger.info(f"✅ Excel файл загружен: {EXCEL_FILE_PATH}")
            except PermissionError:
                logger.error(f"❌ Файл {EXCEL_FILE_PATH} открыт в другой программе. Закройте файл и попробуйте снова.")
                return False
            except Exception as load_error:
                logger.error(f"❌ Не удалось загрузить Excel файл: {load_error}")
                return False
        else:
            try:
                wb = Workbook()
                ws = wb.active
                ws.title = "Orders"
                logger.info(f"✅ Создан новый Excel файл: {EXCEL_FILE_PATH}")
            except Exception as create_error:
                logger.error(f"❌ Не удалось создать Excel файл: {create_error}")
                return False
        
        # Подготавливаем данные строки согласно ТЗ
        row_data = []
        
        # Колонка 1: Дата заказа
        row_data.append(order['date'])
        
        # Колонка 2: Имя и Фамилия заказчика
        row_data.append(order['user_name'])
        
        # Колонки 3,4,5,6...: Товары и количества
        for product_name, product_data in order['items'].items():
            row_data.append(product_name)              # Название товара
            row_data.append(product_data['quantity'])  # Количество
        
        # Добавляем строку в Excel
        ws.append(row_data)
        logger.info(f"✅ Добавлен заказ #{order['order_number']}: {len(order['items'])} товар(ов)")
        
        # Сохраняем файл
        try:
            wb.save(EXCEL_FILE_PATH)
            wb.close()
            logger.info(f"✅ Excel файл успешно сохранён: {EXCEL_FILE_PATH}")
        except PermissionError:
            logger.error(f"❌ Не удалось сохранить файл {EXCEL_FILE_PATH}. Файл открыт в другой программе.")
            wb.close()
            return False
        except Exception as save_error:
            logger.error(f"❌ Ошибка при сохранении Excel файла: {save_error}")
            wb.close()
            return False
        
        return True
        
    except Exception as e:
        logger.error(f"❌ Критическая ошибка при экспорте в Excel: {e}")
        logger.error(f"Детали ошибки: {type(e).__name__}")
        return False

# Обработчики команд бота
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    logger.info(f"🔔 Команда /start от пользователя: {user.id} (@{user.username}) {user.first_name}")
    
    keyboard = [
        [InlineKeyboardButton("📦 Каталог товаров", callback_data='catalog')],
        [InlineKeyboardButton("🛒 Моя корзина", callback_data='view_cart')],
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    welcome_message = (
        "🖨️ МАГАЗИН 3D ПЕЧАТИ\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Добро пожаловать! 👋\n\n"
        "Здесь вы можете заказать качественную\n"
        "печатную продукцию с 3D принтеров.\n\n"
        "🎯 Выберите действие:"
    )
    
    await update.message.reply_text(
        welcome_message,
        reply_markup=reply_markup
    )
    logger.info(f"✅ Отправлено приветственное сообщение пользователю {user.id}")

async def show_catalog(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    
    user_id = update.effective_user.id
    show_photos = user_settings[user_id]['show_photos']
    
    all_products = get_all_products()
    
    # Если включены фото - показываем карусель (по одному товару)
    if show_photos:
        # Получаем текущий индекс товара
        current_index = context.user_data.get('catalog_index', 0)
        product_ids = list(all_products.keys())
        
        if current_index >= len(product_ids):
            current_index = 0
        
        product_id = product_ids[current_index]
        product = all_products[product_id]
        
        # Кнопки навигации
        keyboard = []
        nav_buttons = []
        
        if len(product_ids) > 1:
            if current_index > 0:
                nav_buttons.append(InlineKeyboardButton("◀️ Назад", callback_data=f'catalog_prev'))
            nav_buttons.append(InlineKeyboardButton(f"{current_index + 1}/{len(product_ids)}", callback_data='catalog_info'))
            if current_index < len(product_ids) - 1:
                nav_buttons.append(InlineKeyboardButton("Вперёд ▶️", callback_data=f'catalog_next'))
            keyboard.append(nav_buttons)
        
        keyboard.append([InlineKeyboardButton("➕ Добавить в корзину", callback_data=f'add_{product_id}')])
        keyboard.append([InlineKeyboardButton("📷 Скрыть фото", callback_data='toggle_photos')])
        keyboard.append([InlineKeyboardButton("◀️ В меню", callback_data='back_to_menu')])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        caption = (
            f"📦 {product['name']}\n\n"
            f"{product.get('description', '')}\n\n"
            f"💰 Цена: {product['price']}₽ за единицу"
        )
        
        # Получаем фото или заглушку
        photo = product.get('photo')
        use_file = False
        
        if not photo:
            # Используем заглушку
            if os.path.exists(PLACEHOLDER_PHOTO_PATH):
                photo = open(PLACEHOLDER_PHOTO_PATH, 'rb')
                use_file = True
            else:
                photo = PLACEHOLDER_PHOTO_URL
        # Если photo это строка (file_id или URL) - используем как есть
        
        # Отправляем фото
        try:
            await query.message.delete()
            await context.bot.send_photo(
                chat_id=update.effective_chat.id,
                photo=photo,
                caption=caption,
                reply_markup=reply_markup
            )
        except Exception as e:
            logger.error(f"Ошибка отправки фото: {e}")
            # Отправляем новое сообщение вместо редактирования удалённого
            await context.bot.send_message(
                chat_id=update.effective_chat.id,
                text=caption,
                reply_markup=reply_markup
            )
        finally:
            # Закрываем файл если открывали
            if use_file and hasattr(photo, 'close'):
                photo.close()
    
    else:
        # Обычный список без фото
        keyboard = []
        
        for product_id, product_info in all_products.items():
            button_text = f"🎨 {product_info['name']} — {product_info['price']}₽"
            keyboard.append([InlineKeyboardButton(button_text, callback_data=f'product_{product_id}')])
        
        keyboard.append([InlineKeyboardButton("� Поиск товара", callback_data='search_product')])
        keyboard.append([InlineKeyboardButton("📷 Показать фото", callback_data='toggle_photos')])
        keyboard.append([InlineKeyboardButton("◀️ Назад в меню", callback_data='back_to_menu')])
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        catalog_message = (
            "📦 КАТАЛОГ ТОВАРОВ\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
            "Выберите товар для просмотра\n"
            "подробной информации:"
        )
        
        # Проверяем есть ли текст в сообщении (если было фото - текста нет)
        try:
            await query.edit_message_text(catalog_message, reply_markup=reply_markup)
        except:
            # Если не можем редактировать (было фото) - отправляем новое
            await context.bot.send_message(
                chat_id=update.effective_chat.id,
                text=catalog_message,
                reply_markup=reply_markup
            )

async def catalog_navigation(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Навигация по карусели товаров - плавное переключение"""
    query = update.callback_query
    # Быстрый ответ для улучшения отзывчивости
    await query.answer()
    
    user_id = update.effective_user.id
    current_index = context.user_data.get('catalog_index', 0)
    all_products = get_all_products()
    product_ids = list(all_products.keys())
    
    # Обновляем индекс
    if query.data == 'catalog_next':
        current_index = min(current_index + 1, len(product_ids) - 1)
    elif query.data == 'catalog_prev':
        current_index = max(current_index - 1, 0)
    
    context.user_data['catalog_index'] = current_index
    
    # Получаем данные товара
    product_id = product_ids[current_index]
    product = all_products[product_id]
    
    # Формируем кнопки
    keyboard = []
    nav_buttons = []
    
    if len(product_ids) > 1:
        if current_index > 0:
            nav_buttons.append(InlineKeyboardButton("◀️ Назад", callback_data='catalog_prev'))
        nav_buttons.append(InlineKeyboardButton(f"{current_index + 1}/{len(product_ids)}", callback_data='catalog_info'))
        if current_index < len(product_ids) - 1:
            nav_buttons.append(InlineKeyboardButton("Вперёд ▶️", callback_data='catalog_next'))
        keyboard.append(nav_buttons)
    
    keyboard.append([InlineKeyboardButton("➕ Добавить в корзину", callback_data=f'add_{product_id}')])
    keyboard.append([InlineKeyboardButton("📷 Скрыть фото", callback_data='toggle_photos')])
    keyboard.append([InlineKeyboardButton("◀️ В меню", callback_data='back_to_menu')])
    
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    caption = (
        f"📦 {product['name']}\n\n"
        f"{product.get('description', '')}\n\n"
        f"💰 Цена: {product['price']}₽ за единицу"
    )
    
    # Получаем фото или заглушку
    photo = product.get('photo')
    use_file = False
    
    if not photo:
        # Используем заглушку
        if os.path.exists(PLACEHOLDER_PHOTO_PATH):
            photo = open(PLACEHOLDER_PHOTO_PATH, 'rb')
            use_file = True
        else:
            photo = PLACEHOLDER_PHOTO_URL
    
    # Плавное обновление - редактируем медиа вместо удаления
    try:
        await query.edit_message_media(
            media=InputMediaPhoto(media=photo, caption=caption),
            reply_markup=reply_markup
        )
    except Exception as e:
        logger.error(f"Ошибка редактирования медиа: {e}")
        # Если не получилось - используем старый метод
        try:
            await query.message.delete()
            await context.bot.send_photo(
                chat_id=update.effective_chat.id,
                photo=photo,
                caption=caption,
                reply_markup=reply_markup
            )
        except Exception as e2:
            logger.error(f"Ошибка отправки фото: {e2}")
    finally:
        # Закрываем файл если открывали
        if use_file and hasattr(photo, 'close'):
            photo.close()

async def toggle_photos(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Переключение режима отображения фото"""
    query = update.callback_query
    await query.answer()
    
    user_id = update.effective_user.id
    user_settings[user_id]['show_photos'] = not user_settings[user_id]['show_photos']
    context.user_data['catalog_index'] = 0  # Сбрасываем индекс
    
    # Если переключаемся с фото на список - удаляем сообщение с фото
    if not user_settings[user_id]['show_photos']:
        try:
            await query.message.delete()
        except:
            pass
    
    await show_catalog(update, context)

async def show_product(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    
    product_id = query.data.split('_')[1]
    product = get_product(product_id)
    
    if product:
        keyboard = [
            [InlineKeyboardButton("➕ Добавить в корзину", callback_data=f'add_{product_id}')],
            [InlineKeyboardButton("📷 Посмотреть фото", callback_data=f'view_photo_{product_id}')],
            [InlineKeyboardButton("◀️ К каталогу", callback_data='catalog')]
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        product_card = (
            f"🎨 КАРТОЧКА ТОВАРА\n"
            f"━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
            f"📦 {product['name']}\n\n"
            f"{product.get('description', '')}\n\n"
            f"💰 Цена: {product['price']}₽ за единицу\n\n"
            f"━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            f"✨ Качественная 3D печать\n"
            f"🚀 Быстрое изготовление\n"
            f"📦 Аккуратная упаковка"
        )
        
        # Проверяем, можем ли редактировать сообщение (если было фото - не можем)
        try:
            await query.edit_message_text(product_card, reply_markup=reply_markup)
        except:
            # Если не можем редактировать (было фото) - удаляем и отправляем новое
            try:
                await query.message.delete()
            except:
                pass
            await context.bot.send_message(
                chat_id=update.effective_chat.id,
                text=product_card,
                reply_markup=reply_markup
            )

async def view_product_photo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Показать фото конкретного товара - плавный переход"""
    query = update.callback_query
    await query.answer()
    
    product_id = query.data.split('_')[2]  # view_photo_1 -> 1
    product = get_product(product_id)
    
    if product:
        caption = (
            f"📦 {product['name']}\n\n"
            f"{product.get('description', '')}\n\n"
            f"💰 Цена: {product['price']}₽ за единицу"
        )
        
        keyboard = [
            [InlineKeyboardButton("➕ Добавить в корзину", callback_data=f'add_{product_id}')],
            [InlineKeyboardButton("◀️ К карточке товара", callback_data=f'product_{product_id}')],
            [InlineKeyboardButton("◀️ К каталогу", callback_data='catalog')]
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        # Получаем фото или заглушку
        photo = product.get('photo')
        use_file = False
        
        if not photo:
            if os.path.exists(PLACEHOLDER_PHOTO_PATH):
                photo = open(PLACEHOLDER_PHOTO_PATH, 'rb')
                use_file = True
            else:
                photo = PLACEHOLDER_PHOTO_URL
        
        # Пробуем плавно редактировать медиа (если уже есть фото)
        try:
            await query.edit_message_media(
                media=InputMediaPhoto(media=photo, caption=caption),
                reply_markup=reply_markup
            )
        except:
            # Если не получилось (текстовое сообщение) - удаляем и отправляем фото
            try:
                await query.message.delete()
                await context.bot.send_photo(
                    chat_id=update.effective_chat.id,
                    photo=photo,
                    caption=caption,
                    reply_markup=reply_markup
                )
            except Exception as e:
                logger.error(f"Ошибка отправки фото товара: {e}")
                # В крайнем случае отправляем текстом
                await context.bot.send_message(
                    chat_id=update.effective_chat.id,
                    text=caption,
                    reply_markup=reply_markup
                )
        finally:
            # Закрываем файл если открывали
            if use_file and hasattr(photo, 'close'):
                photo.close()

async def add_to_cart_prompt(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    
    product_id = query.data.split('_')[1]
    context.user_data['adding_product_id'] = product_id
    
    product = get_product(product_id)
    quantity_prompt = (
        "\n"
        "   🔢 УКАЖИТЕ КОЛИЧЕСТВО   \n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        f"📦 Товар: {product['name']}\n"
        f"💰 Цена: {product['price']}₽ за шт.\n\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Введите количество (целое число):\n"
        "Например: 1, 2, 5, 10"
    )
    
    try:
        await query.edit_message_text(quantity_prompt)
    except:
        # Если не можем редактировать (было фото) - удаляем и отправляем новое
        try:
            await query.message.delete()
        except:
            pass
        await context.bot.send_message(
            chat_id=update.effective_chat.id,
            text=quantity_prompt
        )
    
    return WAITING_QUANTITY

async def process_quantity(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        quantity = int(update.message.text)
        
        if quantity <= 0:
            error_message = (
                "❌ Ошибка ввода!\n\n"
                "Количество должно быть больше нуля.\n\n"
                "Попробуйте ещё раз или используйте /start\n"
                "для возврата в главное меню."
            )
            await update.message.reply_text(error_message)
            return WAITING_QUANTITY
        
        product_id = context.user_data.get('adding_product_id')
        user_id = update.effective_user.id
        
        add_to_cart(user_id, product_id, quantity)
        product = get_product(product_id)
        
        keyboard = [
            [InlineKeyboardButton("📦 Продолжить покупки", callback_data='catalog')],
            [InlineKeyboardButton("🛒 Перейти в корзину", callback_data='view_cart')],
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        total_price = product['price'] * quantity
        success_message = (
            "✅ Товар добавлен в корзину!\n\n"
            f"📦 {product['name']}\n"
            f"🔢 Количество: {quantity} шт.\n"
            f"💰 Сумма: {total_price}₽\n\n"
            "Что делаем дальше?"
        )
        
        await update.message.reply_text(
            success_message,
            reply_markup=reply_markup
        )
        
        return ConversationHandler.END
        
    except ValueError:
        error_message = (
            "❌ Ошибка ввода!\n\n"
            "Пожалуйста, введите целое число.\n"
            "Например: 1, 2, 5, 10\n\n"
            "Попробуйте ещё раз или используйте /start\n"
            "для возврата в главное меню."
        )
        await update.message.reply_text(error_message)
        return WAITING_QUANTITY

async def view_cart(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    
    user_id = update.effective_user.id
    cart = get_cart(user_id)
    
    if not cart:
        keyboard = [[InlineKeyboardButton("◀️ Назад в меню", callback_data='back_to_menu')]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        empty_cart_message = (
            "\n"
            "       🛒 КОРЗИНА          \n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
            "Ваша корзина пуста 📭\n\n"
            "Добавьте товары из каталога!"
        )
        try:
            await query.edit_message_text(empty_cart_message, reply_markup=reply_markup)
        except:
            # Если было фото - удаляем и отправляем новое
            try:
                await query.message.delete()
            except:
                pass
            await context.bot.send_message(
                chat_id=update.effective_chat.id,
                text=empty_cart_message,
                reply_markup=reply_markup
            )
        return
    
    cart_header = (
        "\n"
        "       🛒 КОРЗИНА          \n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
    )
    
    items_text = ""
    total = 0
    keyboard = []
    
    for product_id, quantity in cart.items():
        product = get_product(product_id)
        if product:
            item_total = product['price'] * quantity
            total += item_total
            items_text += f"📦 {product['name']}\n"
            items_text += f"   🔢 {quantity} шт. × {product['price']}₽ = {item_total}₽\n\n"
            keyboard.append([InlineKeyboardButton(f"❌ Удалить {product['name']}", callback_data=f'remove_{product_id}')])
    
    total_text = (
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n"
        f"💰 ИТОГО: {total}₽\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━"
    )
    
    full_message = cart_header + items_text + total_text
    
    keyboard.append([InlineKeyboardButton("🗑️ Очистить корзину", callback_data='clear_cart')])
    keyboard.append([InlineKeyboardButton("✅ Оформить заказ", callback_data='place_order')])
    keyboard.append([InlineKeyboardButton("◀️ Назад в меню", callback_data='back_to_menu')])
    
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    try:
        await query.edit_message_text(full_message, reply_markup=reply_markup)
    except:
        # Если было фото - удаляем и отправляем новое
        try:
            await query.message.delete()
        except:
            pass
        await context.bot.send_message(
            chat_id=update.effective_chat.id,
            text=full_message,
            reply_markup=reply_markup
        )

async def remove_from_cart_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    
    product_id = query.data.split('_')[1]
    user_id = update.effective_user.id
    
    product = get_product(product_id)
    product_name = product['name'] if product else "Товар"
    
    await query.answer(f"✅ {product_name} удалён из корзины")
    
    remove_from_cart(user_id, product_id)
    logger.info(f"Пользователь {user_id} удалил товар {product_id} из корзины")
    
    await view_cart(update, context)

async def clear_cart_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer("🗑️ Корзина очищена")
    
    user_id = update.effective_user.id
    cart_size = len(get_cart(user_id))
    clear_cart(user_id)
    logger.info(f"Пользователь {user_id} очистил корзину ({cart_size} товаров)")
    
    await view_cart(update, context)

async def place_order(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    
    user_id = update.effective_user.id
    cart = get_cart(user_id)
    
    if not cart:
        error_message = (
            "❌ Ошибка!\n\n"
            "Корзина пуста.\n"
            "Добавьте товары перед оформлением заказа."
        )
        try:
            await query.edit_message_text(error_message)
        except:
            await context.bot.send_message(
                chat_id=update.effective_chat.id,
                text=error_message
            )
        return ConversationHandler.END
    
    # Запрашиваем номер телефона
    phone_prompt = (
        "\n"
        "   📱 КОНТАКТНЫЕ ДАННЫЕ    \n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Для завершения оформления заказа\n"
        "укажите ваш номер телефона:\n\n"
        "Формат: +7XXXXXXXXXX или 8XXXXXXXXXX\n"
        "Например: +79991234567\n\n"
        "Или отправьте /skip чтобы пропустить"
    )
    
    try:
        await query.edit_message_text(phone_prompt)
    except:
        try:
            await query.message.delete()
        except:
            pass
        await context.bot.send_message(
            chat_id=update.effective_chat.id,
            text=phone_prompt
        )
    
    return WAITING_PHONE_NUMBER

async def process_phone_and_complete_order(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработка номера телефона и завершение заказа"""
    user_id = update.effective_user.id
    cart = get_cart(user_id)
    
    if not cart:
        await update.message.reply_text("❌ Корзина пуста!")
        return ConversationHandler.END
    
    # Получаем номер телефона
    phone_number = update.message.text.strip()
    if phone_number.lower() == '/skip':
        phone_number = "Не указан"
    else:
        # Простая валидация
        import re
        phone_clean = re.sub(r'[^\d+]', '', phone_number)
        if len(phone_clean) < 10:
            await update.message.reply_text(
                "❌ Некорректный номер телефона.\n"
                "Попробуйте ещё раз или отправьте /skip"
            )
            return WAITING_PHONE_NUMBER
    
    user = update.effective_user
    user_name = f"{user.first_name or ''} {user.last_name or ''}".strip() or "Неизвестный пользователь"
    username = f"@{user.username}" if user.username else "Нет username"
    
    cart_items = {}
    total_order_price = 0
    for product_id, quantity in cart.items():
        product = get_product(product_id)
        if product:
            cart_items[product['name']] = {
                'quantity': quantity,
                'price': product['price']
            }
            total_order_price += product['price'] * quantity
    
    order = create_order(user_id, user_name, username, cart_items)
    export_success = export_order_to_excel(order)
    
    # Отправка уведомления админу
    if ADMIN_USERNAME:
        admin_message = (
            "\n"
            "    🔔 НОВЫЙ ЗАКАЗ!        \n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
            f"📋 Заказ #{order['order_number']}\n"
            f"📅 Дата: {order['date']}\n"
            f"👤 Заказчик: {user_name}\n"
            f"📱 Username: {username}\n"
            f"☎️ Телефон: {phone_number}\n\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            "📦 ТОВАРЫ:\n\n"
        )
        
        for product_name, product_data in cart_items.items():
            quantity = product_data['quantity']
            price = product_data['price']
            total = quantity * price
            admin_message += f"• {product_name}\n  {quantity} шт. × {price}₽ = {total}₽\n\n"
        
        admin_message += (
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n"
            f"💰 ИТОГО: {total_order_price}₽"
        )
        
        try:
            try:
                await context.bot.send_message(chat_id=f"@{ADMIN_USERNAME}", text=admin_message)
                logger.info(f"Уведомление отправлено админу @{ADMIN_USERNAME}")
                
                if export_success and os.path.exists(EXCEL_FILE_PATH):
                    with open(EXCEL_FILE_PATH, 'rb') as excel_file:
                        await context.bot.send_document(
                            chat_id=f"@{ADMIN_USERNAME}",
                            document=excel_file,
                            filename='orders.xlsx',
                            caption=f"📊 Обновлённая таблица заказов"
                        )
                    logger.info("Excel файл отправлен админу")
            except Exception as username_error:
                logger.error(f"Не удалось отправить по username @{ADMIN_USERNAME}: {username_error}")
                logger.info("Бот должен сначала получить сообщение от админа, чтобы отправлять ему уведомления")
        except Exception as e:
            logger.error(f"Ошибка отправки админу: {e}")
    
    if export_success:
        success_message = (
            "\n"
            "   ✅ ЗАКАЗ ОФОРМЛЕН!      \n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
            f"📋 Номер заказа: #{order['order_number']}\n"
            f"📅 Дата: {order['date']}\n"
            f"👤 Заказчик: {user_name}\n"
            f"💰 Сумма: {total_order_price}₽\n\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
            "Спасибо за заказ! 🎉\n"
            "Мы свяжемся с вами в ближайшее время."
        )
    else:
        success_message = (
            "\n"
            "   ⚠️ ВНИМАНИЕ!            \n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
            f"Заказ #{order['order_number']} создан,\n"
            "но возникла ошибка при сохранении.\n\n"
            "Пожалуйста, свяжитесь с администратором."
        )
    
    keyboard = [[InlineKeyboardButton("◀️ В главное меню", callback_data='back_to_menu')]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(success_message, reply_markup=reply_markup)
    
    clear_cart(user_id)
    logger.info(f"Заказ #{order['order_number']} оформлен пользователем {user_id}, телефон: {phone_number}")
    
    return ConversationHandler.END

async def back_to_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    
    keyboard = [
        [InlineKeyboardButton("📦 Каталог товаров", callback_data='catalog')],
        [InlineKeyboardButton("🛒 Моя корзина", callback_data='view_cart')],
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    menu_message = (
        "🏠 ГЛАВНОЕ МЕНЮ\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "🎯 Выберите действие:"
    )
    
    try:
        await query.edit_message_text(menu_message, reply_markup=reply_markup)
    except:
        # Если не можем редактировать (было фото) - удаляем и отправляем новое
        try:
            await query.message.delete()
        except:
            pass
        await context.bot.send_message(
            chat_id=update.effective_chat.id,
            text=menu_message,
            reply_markup=reply_markup
        )

async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    cancel_message = (
        "❌ Операция отменена\n\n"
        "Используйте /start для возврата в меню."
    )
    await update.message.reply_text(cancel_message)
    logger.info(f"Пользователь {update.effective_user.id} отменил операцию")
    return ConversationHandler.END

# ═══════════════════════════════════════════════════════════
# ПОИСК ТОВАРОВ
# ═══════════════════════════════════════════════════════════

async def search_product_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начало поиска товара"""
    query = update.callback_query
    await query.answer()
    
    await query.edit_message_text(
        "\n"
        "     🔍 ПОИСК ТОВАРА       \n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Введите название товара или его часть:"
    )
    return WAITING_SEARCH_QUERY

async def search_product_results(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Показать результаты поиска"""
    search_query = update.message.text.strip().lower()
    logger.info(f"🔍 Поиск товара: '{search_query}' от пользователя {update.effective_user.id}")
    
    # Ищем товары
    found_products = {}
    for product_id, product_info in PRODUCTS.items():
        if search_query in product_info['name'].lower():
            found_products[product_id] = product_info
    
    if not found_products:
        keyboard = [[InlineKeyboardButton("🔍 Новый поиск", callback_data='search_product')],
                    [InlineKeyboardButton("◀️ К каталогу", callback_data='catalog')]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await update.message.reply_text(
            "❌ Товары не найдены\n\n"
            f"По запросу '{search_query}' ничего не найдено.\n"
            "Попробуйте другой запрос.",
            reply_markup=reply_markup
        )
        return ConversationHandler.END
    
    # Показываем результаты
    keyboard = []
    results_text = (
        "\n"
        "   🔍 РЕЗУЛЬТАТЫ ПОИСКА    \n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        f"Найдено товаров: {len(found_products)}\n\n"
    )
    
    for product_id, product_info in found_products.items():
        button_text = f"🎨 {product_info['name']} — {product_info['price']}₽"
        keyboard.append([InlineKeyboardButton(button_text, callback_data=f'product_{product_id}')])
    
    keyboard.append([InlineKeyboardButton("🔍 Новый поиск", callback_data='search_product')])
    keyboard.append([InlineKeyboardButton("◀️ К каталогу", callback_data='catalog')])
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(results_text, reply_markup=reply_markup)
    return ConversationHandler.END

async def handle_any_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик любых текстовых сообщений - показывает главное меню"""
    user = update.effective_user
    logger.info(f"📨 Получено сообщение от пользователя: {user.id} - '{update.message.text}'")
    
    keyboard = [
        [InlineKeyboardButton("📦 Каталог товаров", callback_data='catalog')],
        [InlineKeyboardButton("🛒 Моя корзина", callback_data='view_cart')],
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    menu_message = (
        "🏠 ГЛАВНОЕ МЕНЮ\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "🎯 Выберите действие:"
    )
    
    await update.message.reply_text(menu_message, reply_markup=reply_markup)
    logger.info(f"✅ Отправлено меню пользователю {user.id}")

async def search_products_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начало поиска товаров"""
    query = update.callback_query
    await query.answer()
    
    await query.edit_message_text(
        "🔍 ПОИСК ТОВАРОВ\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Введите название товара или его часть:"
    )
    return WAITING_SEARCH_QUERY

    """Показать результаты поиска"""
    search_query = update.message.text.strip().lower()
    
    # Поиск товаров по вхождению символов
    found_products = {}
    for product_id, product_info in PRODUCTS.items():
        if search_query in product_info['name'].lower():
            found_products[product_id] = product_info
    
    if not found_products:
        keyboard = [[InlineKeyboardButton("🔍 Новый поиск", callback_data='search_product')],
                    [InlineKeyboardButton("◀️ К каталогу", callback_data='catalog')]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await update.message.reply_text(
            f"❌ Товары не найдены\n\n"
            f"По запросу '{search_query}' ничего не найдено.\n"
            f"Попробуйте другой запрос.",
            reply_markup=reply_markup
        )
        return ConversationHandler.END
    
    # Показываем найденные товары
    keyboard = []
    results_text = (
        f"🔍 РЕЗУЛЬТАТЫ ПОИСКА\n"
        f"━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        f"Найдено товаров: {len(found_products)}\n\n"
    )
    
    for product_id, product_info in found_products.items():
        button_text = f"🎨 {product_info['name']} — {product_info['price']}₽"
        keyboard.append([InlineKeyboardButton(button_text, callback_data=f'product_{product_id}')])
    
    keyboard.append([InlineKeyboardButton("◀️ В меню", callback_data='back_to_menu')])
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(results_text, reply_markup=reply_markup)
    return ConversationHandler.END

# ═══════════════════════════════════════════════════════════
# АДМИН-ПАНЕЛЬ
# ═══════════════════════════════════════════════════════════

def is_admin(user_id: int) -> bool:
    """Проверка является ли пользователь администратором"""
    return user_id in admin_users

async def admin_login(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Команда /admin - вход в админ-панель"""
    user = update.effective_user
    logger.info(f"🔐 Попытка входа в админ-панель от пользователя: {user.id}")
    
    if is_admin(user.id):
        await show_admin_panel(update, context)
        return ConversationHandler.END
    
    await update.message.reply_text(
        "🔐 ВХОД В АДМИН-ПАНЕЛЬ\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Введите пароль администратора:"
    )
    return WAITING_ADMIN_PASSWORD

async def check_admin_password(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Проверка пароля администратора"""
    user = update.effective_user
    password = update.message.text.strip()
    
    if password == ADMIN_PASSWORD:
        admin_users.add(user.id)
        logger.info(f"✅ Пользователь {user.id} успешно вошёл в админ-панель")
        
        await update.message.reply_text(
            "✅ Вход выполнен успешно!\n\n"
            "Добро пожаловать в админ-панель!"
        )
        
        await show_admin_panel(update, context)
        return ConversationHandler.END
    else:
        logger.warning(f"❌ Неверный пароль от пользователя {user.id}")
        await update.message.reply_text(
            "❌ Неверный пароль!\n\n"
            "Попробуйте ещё раз или используйте /start"
        )
        return WAITING_ADMIN_PASSWORD

async def show_admin_panel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Показать админ-панель"""
    keyboard = [
        [InlineKeyboardButton("➕ Добавить товар", callback_data='admin_add_product')],
        [InlineKeyboardButton("✏️ Редактировать товар", callback_data='admin_edit_product')],
        [InlineKeyboardButton("❌ Удалить товар", callback_data='admin_delete_product')],
        [InlineKeyboardButton("📋 Список товаров", callback_data='admin_list_products')],
    ]
    
    # Проверяем есть ли новые заказы (для примера - если есть заказы)
    if len(order_queue) > 0:
        keyboard.insert(0, [InlineKeyboardButton("🔔 Новые заказы", callback_data='admin_view_orders')])
    
    keyboard.append([InlineKeyboardButton("◀️ Выход", callback_data='back_to_menu')])
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    admin_message = (
        "👑 АДМИН-ПАНЕЛЬ\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Выберите действие:"
    )
    
    if update.callback_query:
        try:
            await update.callback_query.edit_message_text(admin_message, reply_markup=reply_markup)
        except:
            # Если было фото - удаляем и отправляем новое
            try:
                await update.callback_query.message.delete()
            except:
                pass
            await context.bot.send_message(
                chat_id=update.effective_chat.id,
                text=admin_message,
                reply_markup=reply_markup
            )
    else:
        await update.message.reply_text(admin_message, reply_markup=reply_markup)

async def admin_list_products(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Показать список всех товаров"""
    query = update.callback_query
    await query.answer()
    
    if not is_admin(update.effective_user.id):
        await query.edit_message_text("❌ Доступ запрещён!")
        return
    
    user_id = update.effective_user.id
    show_photos = user_settings[user_id].get('show_photos', False)
    
    # Если включены фото - показываем карусель
    if show_photos:
        all_products = get_all_products()
        current_index = context.user_data.get('admin_catalog_index', 0)
        product_ids = list(all_products.keys())
        
        if current_index >= len(product_ids):
            current_index = 0
        
        product_id = product_ids[current_index]
        product = all_products[product_id]
        
        # Кнопки навигации
        keyboard = []
        nav_buttons = []
        
        if len(product_ids) > 1:
            if current_index > 0:
                nav_buttons.append(InlineKeyboardButton("◀️ Назад", callback_data='admin_catalog_prev'))
            nav_buttons.append(InlineKeyboardButton(f"{current_index + 1}/{len(product_ids)}", callback_data='admin_catalog_info'))
            if current_index < len(product_ids) - 1:
                nav_buttons.append(InlineKeyboardButton("Вперёд ▶️", callback_data='admin_catalog_next'))
            keyboard.append(nav_buttons)
        
        keyboard.append([InlineKeyboardButton("🔍 Поиск товара", callback_data='admin_search_product')])
        keyboard.append([InlineKeyboardButton("📷 Скрыть фото", callback_data='admin_toggle_photos')])
        keyboard.append([InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        caption = (
            f"ID: {product_id}\n"
            f"📦 {product['name']}\n"
            f"💰 {product['price']}₽\n\n"
            f"📸 Фото: {'Да' if product.get('photo') else 'Нет (заглушка)'}"
        )
        
        photo = product.get('photo')
        if not photo:
            # Проверяем есть ли локальный файл заглушки
            if os.path.exists(PLACEHOLDER_PHOTO_PATH):
                photo = open(PLACEHOLDER_PHOTO_PATH, 'rb')
            else:
                photo = PLACEHOLDER_PHOTO_URL
        
        try:
            await query.message.delete()
            await context.bot.send_photo(
                chat_id=update.effective_chat.id,
                photo=photo,
                caption=caption,
                reply_markup=reply_markup
            )
            # Закрываем файл если открывали
            if hasattr(photo, 'close'):
                photo.close()
        except Exception as e:
            logger.error(f"Ошибка отправки фото админу: {e}")
            await query.edit_message_text(caption, reply_markup=reply_markup)
    else:
        # Обычный список без фото
        products_text = (
            "📋 СПИСОК ТОВАРОВ\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        )
        
        for product_id, product_info in PRODUCTS.items():
            products_text += f"ID: {product_id}\n"
            products_text += f"📦 {product_info['name']}\n"
            products_text += f"💰 {product_info['price']}₽\n\n"
        
        keyboard = [
            [InlineKeyboardButton("🔍 Поиск товара", callback_data='admin_search_product')],
            [InlineKeyboardButton("📷 Показать фото", callback_data='admin_toggle_photos')],
            [InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')]
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        try:
            await query.edit_message_text(products_text, reply_markup=reply_markup)
        except:
            # Если было фото - удаляем и отправляем новое
            try:
                await query.message.delete()
            except:
                pass
            await context.bot.send_message(
                chat_id=update.effective_chat.id,
                text=products_text,
                reply_markup=reply_markup
            )

async def admin_add_product_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начало добавления товара"""
    query = update.callback_query
    await query.answer()
    
    if not is_admin(update.effective_user.id):
        await query.edit_message_text("❌ Доступ запрещён!")
        return ConversationHandler.END
    
    await query.edit_message_text(
        "➕ ДОБАВИТЬ ТОВАР\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Введите название товара:"
    )
    return WAITING_PRODUCT_NAME

async def admin_add_product_name(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Получение названия товара"""
    context.user_data['new_product_name'] = update.message.text.strip()
    
    await update.message.reply_text(
        f"✅ Название: {context.user_data['new_product_name']}\n\n"
        "Теперь введите цену товара (только число):"
    )
    return WAITING_PRODUCT_PRICE

async def admin_add_product_price(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Получение цены товара"""
    try:
        price = int(update.message.text.strip())
        
        if price <= 0:
            await update.message.reply_text(
                "❌ Цена должна быть больше нуля!\n"
                "Попробуйте ещё раз:"
            )
            return WAITING_PRODUCT_PRICE
        
        context.user_data['new_product_price'] = price
        
        keyboard = [[InlineKeyboardButton("⏭️ Пропустить (без фото)", callback_data='skip_photo')]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await update.message.reply_text(
            f"✅ Цена: {price}₽\n\n"
            "Теперь отправьте фото товара:",
            reply_markup=reply_markup
        )
        return WAITING_PRODUCT_PHOTO
        
    except ValueError:
        await update.message.reply_text(
            "❌ Введите корректное число!\n"
            "Попробуйте ещё раз:"
        )
        return WAITING_PRODUCT_PRICE

async def skip_photo_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик кнопки 'Пропустить фото'"""
    query = update.callback_query
    await query.answer()
    
    # Создаём товар без фото
    max_id = max([int(pid) for pid in PRODUCTS.keys()]) if PRODUCTS else 0
    new_id = str(max_id + 1)
    
    PRODUCTS[new_id] = {
        'name': context.user_data['new_product_name'],
        'price': context.user_data['new_product_price'],
        'photo': None,
        'description': ''
    }
    
    logger.info(f"✅ Добавлен новый товар ID:{new_id} без фото - {PRODUCTS[new_id]['name']}")
    
    keyboard = [[InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    success_message = (
        "✅ Товар успешно добавлен!\n\n"
        f"ID: {new_id}\n"
        f"📦 {PRODUCTS[new_id]['name']}\n"
        f"💰 {PRODUCTS[new_id]['price']}₽\n"
        f"📸 Фото: Нет (будет заглушка)"
    )
    
    await query.edit_message_text(success_message, reply_markup=reply_markup)
    return ConversationHandler.END

async def admin_add_product_photo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Получение фото и создание товара"""
    photo_id = None
    
    # Проверяем есть ли фото
    if update.message.photo:
        # Берём фото наибольшего размера и сохраняем file_id
        photo = update.message.photo[-1]
        photo_id = photo.file_id  # Используем file_id вместо file_path
        logger.info(f"📸 Получено фото товара, file_id: {photo_id}")
    elif update.message.text and update.message.text.strip().lower() in ['пропустить', 'skip', 'нет']:
        photo_id = None
        logger.info("📸 Товар добавляется без фото")
    else:
        await update.message.reply_text(
            "❌ Пожалуйста, отправьте фото или напишите 'пропустить'"
        )
        return WAITING_PRODUCT_PHOTO
    
    # Находим следующий свободный ID
    max_id = max([int(pid) for pid in PRODUCTS.keys()]) if PRODUCTS else 0
    new_id = str(max_id + 1)
    
    # Добавляем товар
    PRODUCTS[new_id] = {
        'name': context.user_data['new_product_name'],
        'price': context.user_data['new_product_price'],
        'photo': photo_id,  # Сохраняем file_id
        'description': ''
    }
    
    # Сохраняем в базу данных
    save_products()
    
    logger.info(f"✅ Добавлен новый товар ID:{new_id} - {PRODUCTS[new_id]['name']}")
    
    keyboard = [[InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    success_message = (
        "✅ Товар успешно добавлен!\n\n"
        f"ID: {new_id}\n"
        f"📦 {PRODUCTS[new_id]['name']}\n"
        f"💰 {PRODUCTS[new_id]['price']}₽\n"
        f"📸 Фото: {'Да' if photo_id else 'Нет (будет заглушка)'}"
    )
    
    await update.message.reply_text(success_message, reply_markup=reply_markup)
    
    return ConversationHandler.END

async def admin_edit_product_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начало редактирования товара"""
    query = update.callback_query
    await query.answer()
    
    if not is_admin(update.effective_user.id):
        await query.edit_message_text("❌ Доступ запрещён!")
        return ConversationHandler.END
    
    products_list = "\n".join([f"ID: {pid} - {p['name']}" for pid, p in PRODUCTS.items()])
    
    keyboard = [
        [InlineKeyboardButton("🔍 Поиск товара", callback_data='admin_search_product')],
        [InlineKeyboardButton("❌ Отменить", callback_data='admin_panel')]
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    try:
        await query.edit_message_text(
            "✏️ РЕДАКТИРОВАТЬ ТОВАР\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
            f"Список товаров:\n{products_list}\n\n"
            "Введите ID товара для редактирования\n"
            "или используйте поиск:",
            reply_markup=reply_markup
        )
    except:
        try:
            await query.message.delete()
        except:
            pass
        await context.bot.send_message(
            chat_id=update.effective_chat.id,
            text="✏️ РЕДАКТИРОВАТЬ ТОВАР\n"
                 "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
                 f"Список товаров:\n{products_list}\n\n"
                 "Введите ID товара для редактирования:",
            reply_markup=reply_markup
        )
    return WAITING_EDIT_PRODUCT_ID

async def admin_edit_product_select(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Выбор что редактировать"""
    product_id = update.message.text.strip()
    
    if product_id not in PRODUCTS:
        await update.message.reply_text(
            "❌ Товар с таким ID не найден!\n"
            "Попробуйте ещё раз или используйте /admin"
        )
        return WAITING_EDIT_PRODUCT_ID
    
    context.user_data['editing_product_id'] = product_id
    product = PRODUCTS[product_id]
    
    keyboard = [
        [InlineKeyboardButton("📝 Изменить название", callback_data='edit_name')],
        [InlineKeyboardButton("💰 Изменить цену", callback_data='edit_price')],
        [InlineKeyboardButton("📸 Изменить фото", callback_data='edit_photo')],
        [InlineKeyboardButton("❌ Отменить", callback_data='admin_panel')],
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(
        f"✏️ РЕДАКТИРОВАНИЕ ТОВАРА\n"
        f"━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        f"ID: {product_id}\n"
        f"📦 {product['name']}\n"
        f"💰 {product['price']}₽\n"
        f"📸 Фото: {'Да' if product.get('photo') else 'Нет'}\n\n"
        f"Что хотите изменить?",
        reply_markup=reply_markup
    )
    return WAITING_EDIT_PRODUCT_NAME  # Ждем выбора действия

async def admin_edit_name_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начало изменения названия"""
    query = update.callback_query
    await query.answer()
    
    await query.edit_message_text(
        "📝 ИЗМЕНИТЬ НАЗВАНИЕ\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Введите новое название товара:"
    )
    return WAITING_EDIT_PRODUCT_NAME

async def admin_edit_name_process(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработка нового названия"""
    product_id = context.user_data.get('editing_product_id')
    new_name = update.message.text.strip()
    
    if product_id and product_id in PRODUCTS:
        PRODUCTS[product_id]['name'] = new_name
        save_products()
        
        keyboard = [[InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await update.message.reply_text(
            f"✅ Название изменено!\n\n"
            f"ID: {product_id}\n"
            f"📦 Новое название: {new_name}",
            reply_markup=reply_markup
        )
    
    return ConversationHandler.END

async def admin_edit_price_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начало изменения цены"""
    query = update.callback_query
    await query.answer()
    
    await query.edit_message_text(
        "💰 ИЗМЕНИТЬ ЦЕНУ\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Введите новую цену (только число):"
    )
    return WAITING_EDIT_PRODUCT_PRICE

async def admin_edit_price_process(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработка новой цены"""
    product_id = context.user_data.get('editing_product_id')
    
    try:
        new_price = int(update.message.text.strip())
        
        if product_id and product_id in PRODUCTS:
            PRODUCTS[product_id]['price'] = new_price
            save_products()
            
            keyboard = [[InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')]]
            reply_markup = InlineKeyboardMarkup(keyboard)
            
            await update.message.reply_text(
                f"✅ Цена изменена!\n\n"
                f"ID: {product_id}\n"
                f"💰 Новая цена: {new_price}₽",
                reply_markup=reply_markup
            )
        
        return ConversationHandler.END
    except ValueError:
        await update.message.reply_text(
            "❌ Ошибка! Введите корректное число.\n"
            "Попробуйте ещё раз:"
        )
        return WAITING_EDIT_PRODUCT_PRICE

async def admin_edit_photo_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начало изменения фото"""
    query = update.callback_query
    await query.answer()
    
    keyboard = [[InlineKeyboardButton("🗑️ Удалить фото", callback_data='delete_photo')]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await query.edit_message_text(
        "📸 ИЗМЕНИТЬ ФОТО\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        "Отправьте новое фото товара\n"
        "или нажмите кнопку для удаления:",
        reply_markup=reply_markup
    )
    return WAITING_PRODUCT_PHOTO

async def admin_edit_photo_process(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработка нового фото"""
    product_id = context.user_data.get('editing_product_id')
    
    if update.message.photo:
        photo = update.message.photo[-1]
        photo_id = photo.file_id
        
        if product_id and product_id in PRODUCTS:
            PRODUCTS[product_id]['photo'] = photo_id
            save_products()
            
            keyboard = [[InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')]]
            reply_markup = InlineKeyboardMarkup(keyboard)
            
            await update.message.reply_text(
                f"✅ Фото изменено!\n\n"
                f"ID: {product_id}\n"
                f"📸 Новое фото загружено",
                reply_markup=reply_markup
            )
    else:
        await update.message.reply_text(
            "❌ Пожалуйста, отправьте фото"
        )
        return WAITING_PRODUCT_PHOTO
    
    return ConversationHandler.END

async def admin_delete_photo_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Удаление фото товара"""
    query = update.callback_query
    await query.answer()
    
    product_id = context.user_data.get('editing_product_id')
    
    if product_id and product_id in PRODUCTS:
        PRODUCTS[product_id]['photo'] = None
        save_products()
        
        keyboard = [[InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await query.edit_message_text(
            f"✅ Фото удалено!\n\n"
            f"ID: {product_id}\n"
            f"📸 Теперь будет показываться заглушка",
            reply_markup=reply_markup
        )
    
    return ConversationHandler.END

async def admin_delete_product_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начало удаления товара"""
    query = update.callback_query
    await query.answer()
    
    if not is_admin(update.effective_user.id):
        await query.edit_message_text("❌ Доступ запрещён!")
        return ConversationHandler.END
    
    products_list = "\n".join([f"ID: {pid} - {p['name']}" for pid, p in PRODUCTS.items()])
    
    keyboard = [[InlineKeyboardButton("❌ Отменить", callback_data='admin_panel')]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    try:
        await query.edit_message_text(
            "❌ УДАЛИТЬ ТОВАР\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
            f"Список товаров:\n{products_list}\n\n"
            "Введите ID товара для удаления\n"
            "или нажмите кнопку отмены:",
            reply_markup=reply_markup
        )
    except:
        try:
            await query.message.delete()
        except:
            pass
        await context.bot.send_message(
            chat_id=update.effective_chat.id,
            text="❌ УДАЛИТЬ ТОВАР\n"
                 "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
                 f"Список товаров:\n{products_list}\n\n"
                 "Введите ID товара для удаления\n"
                 "или нажмите кнопку отмены:",
            reply_markup=reply_markup
        )
    return WAITING_DELETE_PRODUCT_ID

async def admin_delete_product_confirm(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Подтверждение удаления товара"""
    product_id = update.message.text.strip()
    
    if product_id not in PRODUCTS:
        await update.message.reply_text(
            "❌ Товар с таким ID не найден!\n"
            "Попробуйте ещё раз или используйте /admin"
        )
        return WAITING_DELETE_PRODUCT_ID
    
    product_name = PRODUCTS[product_id]['name']
    del PRODUCTS[product_id]
    
    # Сохраняем в базу данных
    save_products()
    
    logger.info(f"🗑️ Удалён товар ID:{product_id} - {product_name}")
    
    keyboard = [[InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(
        f"✅ Товар удалён!\n\n"
        f"ID: {product_id}\n"
        f"📦 {product_name}",
        reply_markup=reply_markup
    )
    
    return ConversationHandler.END

async def admin_view_orders(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Просмотр новых заказов"""
    query = update.callback_query
    await query.answer()
    
    if not is_admin(update.effective_user.id):
        await query.edit_message_text("❌ Доступ запрещён!")
        return
    
    if not order_queue:
        await query.edit_message_text(
            "📭 Новых заказов нет\n\n"
            "Все заказы обработаны!",
            reply_markup=InlineKeyboardMarkup([[InlineKeyboardButton("◀️ Назад", callback_data='admin_panel')]])
        )
        return
    
    orders_text = "🔔 НОВЫЕ ЗАКАЗЫ\n━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
    
    for order in order_queue[-10:]:  # Показываем последние 10 заказов
        orders_text += f"📋 Заказ #{order['order_number']}\n"
        orders_text += f"📅 {order['date']}\n"
        orders_text += f"👤 {order['user_name']}\n"
        orders_text += f"📱 {order['username']}\n\n"
    
    keyboard = [[InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    try:
        await query.edit_message_text(orders_text, reply_markup=reply_markup)
    except:
        try:
            await query.message.delete()
        except:
            pass
        await context.bot.send_message(
            chat_id=update.effective_chat.id,
            text=orders_text,
            reply_markup=reply_markup
        )

async def admin_search_product_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начало поиска товара для админа"""
    query = update.callback_query
    await query.answer()
    
    if not is_admin(update.effective_user.id):
        await query.edit_message_text("❌ Доступ запрещён!")
        return ConversationHandler.END
    
    keyboard = [[InlineKeyboardButton("❌ Отменить", callback_data='admin_panel')]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    try:
        await query.edit_message_text(
            "🔍 ПОИСК ТОВАРА\n"
            "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
            "Введите название товара для поиска:",
            reply_markup=reply_markup
        )
    except:
        try:
            await query.message.delete()
        except:
            pass
        await context.bot.send_message(
            chat_id=update.effective_chat.id,
            text="🔍 ПОИСК ТОВАРА\n"
                 "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
                 "Введите название товара для поиска:",
            reply_markup=reply_markup
        )
    
    return WAITING_SEARCH_QUERY

async def admin_search_product_results(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Результаты поиска товара для админа"""
    search_query = update.message.text.strip().lower()
    
    # Поиск товаров
    found_products = {}
    for product_id, product_info in PRODUCTS.items():
        if search_query in product_info['name'].lower():
            found_products[product_id] = product_info
    
    if not found_products:
        keyboard = [[InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.message.reply_text(
            f"❌ Товары не найдены\n\n"
            f"По запросу '{search_query}' ничего не найдено.",
            reply_markup=reply_markup
        )
        return ConversationHandler.END
    
    # Показываем найденные товары
    keyboard = []
    results_text = (
        f"🔍 РЕЗУЛЬТАТЫ ПОИСКА\n"
        f"━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        f"Найдено товаров: {len(found_products)}\n\n"
    )
    
    for product_id, product_info in found_products.items():
        results_text += f"ID: {product_id}\n📦 {product_info['name']}\n💰 {product_info['price']}₽\n\n"
    
    keyboard.append([InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')])
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(results_text, reply_markup=reply_markup)
    return ConversationHandler.END

async def admin_stats(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Показать статистику заказов"""
    query = update.callback_query
    await query.answer()
    
    if not is_admin(update.effective_user.id):
        await query.edit_message_text("❌ Доступ запрещён!")
        return
    
    stats_text = (
        "📊 СТАТИСТИКА\n"
        "━━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        f"📦 Всего товаров: {len(PRODUCTS)}\n"
        f"� Всего тзаказов: {len(order_queue)}\n"
        f"� Следу ющий номер заказа: #{order_counter + 1}\n"
    )
    
    keyboard = [[InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await query.edit_message_text(stats_text, reply_markup=reply_markup)

async def admin_toggle_photos(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Переключение режима просмотра фото для админа"""
    query = update.callback_query
    await query.answer()
    
    user_id = update.effective_user.id
    user_settings[user_id]['show_photos'] = not user_settings[user_id].get('show_photos', False)
    context.user_data['admin_catalog_index'] = 0
    
    await admin_list_products(update, context)

async def admin_catalog_navigation(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Навигация по карусели товаров для админа - плавное переключение"""
    query = update.callback_query
    await query.answer()
    
    current_index = context.user_data.get('admin_catalog_index', 0)
    all_products = get_all_products()
    product_ids = list(all_products.keys())
    
    # Обновляем индекс
    if query.data == 'admin_catalog_next':
        current_index = min(current_index + 1, len(product_ids) - 1)
    elif query.data == 'admin_catalog_prev':
        current_index = max(current_index - 1, 0)
    
    context.user_data['admin_catalog_index'] = current_index
    
    # Получаем данные товара
    product_id = product_ids[current_index]
    product = all_products[product_id]
    
    # Формируем кнопки
    keyboard = []
    nav_buttons = []
    
    if len(product_ids) > 1:
        if current_index > 0:
            nav_buttons.append(InlineKeyboardButton("◀️ Назад", callback_data='admin_catalog_prev'))
        nav_buttons.append(InlineKeyboardButton(f"{current_index + 1}/{len(product_ids)}", callback_data='admin_catalog_info'))
        if current_index < len(product_ids) - 1:
            nav_buttons.append(InlineKeyboardButton("Вперёд ▶️", callback_data='admin_catalog_next'))
        keyboard.append(nav_buttons)
    
    keyboard.append([InlineKeyboardButton("📷 Скрыть фото", callback_data='admin_toggle_photos')])
    keyboard.append([InlineKeyboardButton("◀️ Назад в админ-панель", callback_data='admin_panel')])
    
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    caption = (
        f"ID: {product_id}\n"
        f"📦 {product['name']}\n"
        f"💰 {product['price']}₽\n\n"
        f"📸 Фото: {'Да' if product.get('photo') else 'Нет (заглушка)'}"
    )
    
    # Получаем фото или заглушку
    photo = product.get('photo')
    use_file = False
    
    if not photo:
        if os.path.exists(PLACEHOLDER_PHOTO_PATH):
            photo = open(PLACEHOLDER_PHOTO_PATH, 'rb')
            use_file = True
        else:
            photo = PLACEHOLDER_PHOTO_URL
    
    # Плавное обновление - редактируем медиа вместо удаления
    try:
        await query.edit_message_media(
            media=InputMediaPhoto(media=photo, caption=caption),
            reply_markup=reply_markup
        )
    except Exception as e:
        logger.error(f"Ошибка редактирования медиа админа: {e}")
        # Если не получилось - используем старый метод
        try:
            await query.message.delete()
            await context.bot.send_photo(
                chat_id=update.effective_chat.id,
                photo=photo,
                caption=caption,
                reply_markup=reply_markup
            )
        except Exception as e2:
            logger.error(f"Ошибка отправки фото админу: {e2}")
    finally:
        # Закрываем файл если открывали
        if use_file and hasattr(photo, 'close'):
            photo.close()

async def admin_panel_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Возврат в админ-панель через callback"""
    query = update.callback_query
    await query.answer()
    # Сбрасываем режим фото при выходе
    user_id = update.effective_user.id
    user_settings[user_id]['show_photos'] = False
    await show_admin_panel(update, context)

def main():
    if not TELEGRAM_BOT_TOKEN:
        logger.error("BOT_TOKEN не установлен! Проверьте config.txt")
        return
    
    # Загружаем товары из базы данных
    load_products()
    
    application = Application.builder().token(TELEGRAM_BOT_TOKEN).build()
    
    add_to_cart_handler = ConversationHandler(
        entry_points=[CallbackQueryHandler(add_to_cart_prompt, pattern='^add_')],
        states={
            WAITING_QUANTITY: [MessageHandler(filters.TEXT & ~filters.COMMAND, process_quantity)],
        },
        fallbacks=[CommandHandler('cancel', cancel), CommandHandler('start', start)],
    )
    
    # Админ-панель - ConversationHandler для входа
    admin_login_handler = ConversationHandler(
        entry_points=[CommandHandler('admin', admin_login)],
        states={
            WAITING_ADMIN_PASSWORD: [MessageHandler(filters.TEXT & ~filters.COMMAND, check_admin_password)],
        },
        fallbacks=[CommandHandler('start', start)],
    )
    
    # Админ-панель - ConversationHandler для добавления товара
    admin_add_product_handler = ConversationHandler(
        entry_points=[CallbackQueryHandler(admin_add_product_start, pattern='^admin_add_product$')],
        states={
            WAITING_PRODUCT_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, admin_add_product_name)],
            WAITING_PRODUCT_PRICE: [MessageHandler(filters.TEXT & ~filters.COMMAND, admin_add_product_price)],
            WAITING_PRODUCT_PHOTO: [
                CallbackQueryHandler(skip_photo_callback, pattern='^skip_photo$'),
                MessageHandler((filters.PHOTO | filters.TEXT) & ~filters.COMMAND, admin_add_product_photo)
            ],
        },
        fallbacks=[CommandHandler('admin', admin_login)],
    )
    
    # Поиск товаров - ConversationHandler
    search_product_handler = ConversationHandler(
        entry_points=[CallbackQueryHandler(search_product_start, pattern='^search_product$')],
        states={
            WAITING_SEARCH_QUERY: [MessageHandler(filters.TEXT & ~filters.COMMAND, search_product_results)],
        },
        fallbacks=[CommandHandler('start', start)],
    )
    
    # Админ-панель - ConversationHandler для удаления товара
    admin_delete_product_handler = ConversationHandler(
        entry_points=[CallbackQueryHandler(admin_delete_product_start, pattern='^admin_delete_product$')],
        states={
            WAITING_DELETE_PRODUCT_ID: [MessageHandler(filters.TEXT & ~filters.COMMAND, admin_delete_product_confirm)],
        },
        fallbacks=[CommandHandler('admin', admin_login), CallbackQueryHandler(admin_panel_callback, pattern='^admin_panel$')],
    )
    
    # Админ-панель - ConversationHandler для редактирования товара
    admin_edit_product_handler = ConversationHandler(
        entry_points=[CallbackQueryHandler(admin_edit_product_start, pattern='^admin_edit_product$')],
        states={
            WAITING_EDIT_PRODUCT_ID: [MessageHandler(filters.TEXT & ~filters.COMMAND, admin_edit_product_select)],
            WAITING_EDIT_PRODUCT_NAME: [
                CallbackQueryHandler(admin_edit_name_callback, pattern='^edit_name$'),
                CallbackQueryHandler(admin_edit_price_callback, pattern='^edit_price$'),
                CallbackQueryHandler(admin_edit_photo_callback, pattern='^edit_photo$'),
                MessageHandler(filters.TEXT & ~filters.COMMAND, admin_edit_name_process),
            ],
            WAITING_EDIT_PRODUCT_PRICE: [MessageHandler(filters.TEXT & ~filters.COMMAND, admin_edit_price_process)],
            WAITING_PRODUCT_PHOTO: [
                CallbackQueryHandler(admin_delete_photo_callback, pattern='^delete_photo$'),
                MessageHandler(filters.PHOTO, admin_edit_photo_process),
            ],
        },
        fallbacks=[CommandHandler('admin', admin_login), CallbackQueryHandler(admin_panel_callback, pattern='^admin_panel$')],
    )
    
    # Админ-панель - ConversationHandler для поиска товара
    admin_search_product_handler = ConversationHandler(
        entry_points=[CallbackQueryHandler(admin_search_product_start, pattern='^admin_search_product$')],
        states={
            WAITING_SEARCH_QUERY: [MessageHandler(filters.TEXT & ~filters.COMMAND, admin_search_product_results)],
        },
        fallbacks=[CommandHandler('admin', admin_login), CallbackQueryHandler(admin_panel_callback, pattern='^admin_panel$')],
    )
    
    # ConversationHandler для оформления заказа с запросом телефона
    place_order_handler = ConversationHandler(
        entry_points=[CallbackQueryHandler(place_order, pattern='^place_order$')],
        states={
            WAITING_PHONE_NUMBER: [MessageHandler(filters.TEXT & ~filters.COMMAND, process_phone_and_complete_order)],
        },
        fallbacks=[CommandHandler('start', start), CommandHandler('cancel', cancel)],
    )
    
    application.add_handler(CommandHandler("start", start))
    application.add_handler(admin_login_handler)
    application.add_handler(admin_add_product_handler)
    application.add_handler(admin_edit_product_handler)
    application.add_handler(admin_delete_product_handler)
    application.add_handler(admin_search_product_handler)
    application.add_handler(search_product_handler)
    application.add_handler(add_to_cart_handler)
    application.add_handler(place_order_handler)
    application.add_handler(CallbackQueryHandler(show_catalog, pattern='^catalog$'))
    application.add_handler(CallbackQueryHandler(catalog_navigation, pattern='^catalog_(next|prev|info)$'))
    application.add_handler(CallbackQueryHandler(toggle_photos, pattern='^toggle_photos$'))
    application.add_handler(CallbackQueryHandler(show_product, pattern='^product_'))
    application.add_handler(CallbackQueryHandler(view_product_photo, pattern='^view_photo_'))
    application.add_handler(CallbackQueryHandler(view_cart, pattern='^view_cart$'))
    application.add_handler(CallbackQueryHandler(remove_from_cart_handler, pattern='^remove_'))
    application.add_handler(CallbackQueryHandler(clear_cart_handler, pattern='^clear_cart$'))
    application.add_handler(CallbackQueryHandler(back_to_menu, pattern='^back_to_menu$'))
    
    # Админ-панель callbacks
    application.add_handler(CallbackQueryHandler(admin_panel_callback, pattern='^admin_panel$'))
    application.add_handler(CallbackQueryHandler(admin_list_products, pattern='^admin_list_products$'))
    application.add_handler(CallbackQueryHandler(admin_view_orders, pattern='^admin_view_orders$'))
    application.add_handler(CallbackQueryHandler(admin_toggle_photos, pattern='^admin_toggle_photos$'))
    application.add_handler(CallbackQueryHandler(admin_catalog_navigation, pattern='^admin_catalog_(prev|next)$'))
    
    # Обработчик любых текстовых сообщений (должен быть последним!)
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_any_message))
    
    logger.info("Бот запущен...")
    application.run_polling(allowed_updates=Update.ALL_TYPES)

if __name__ == '__main__':
    main()

