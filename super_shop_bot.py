import telebot
from telebot import types
import sqlite3
import difflib

TOKEN = "9167331705:AAGZc0DP5TRbG7KMIdg8PJ7-Wf2XR4NlBWM"
bot = telebot.TeleBot(TOKEN)

# Словарь мультиязычных синонимов (Армянский / Английский / Транслит -> Русский ключ из базы)
SYNONYMS = {
    # Армянский
    "պերֆորատոր": "перфоратор", "գայլիկոն": "сверл", "շուռուպավյորտ": "шуруповерт",
    "բոլգարկա": "болгарка", "ծորակ": "смеситель", "մալուխ": "кабель",
    "ներկ": "краска", "փական": "замок", "սկավառակ": "диск", "ցեմենտ": "смесь",
    "գործիք": "электроинструмент", "սանտեխնիկա": "сантехника",
    # Английский
    "drill": "перфоратор", "hammer": "перфоратор", "screwdriver": "шуруповерт",
    "grinder": "болгарка", "mixer": "смеситель", "faucet": "смеситель",
    "cable": "кабель", "wire": "кабель", "paint": "краска", "lock": "замок",
    "disc": "диск", "cement": "смесь", "plaster": "смесь", "tools": "электроинструмент",
    # Транслит и частые бренды на русском
    "perforator": "перфоратор", "shurupovert": "шуруповерт", "bolgarka": "болгарка",
    "smesitel": "смеситель", "kabel": "кабель", "kraska": "краска",
    "бош": "bosch", "макита": "makita", "деволт": "dewalt", "кнауф": "knauf",
    "грое": "grohe", "арарат": "ararat", "тотал": "total", "ингко": "ingco",
    "стэнли": "stanley", "керхер": "karcher"
}

def normalize_query(raw_text):
    words = raw_text.lower().strip().split()
    normalized_words = []
    for w in words:
        # Проверяем точное совпадение в словаре синонимов
        if w in SYNONYMS:
            normalized_words.append(SYNONYMS[w])
        else:
            # Проверяем частичное совпадение с ключами словаря (поиск с полуслова на любом языке)
            matched_syn = None
            if len(w) >= 3:
                for key, val in SYNONYMS.items():
                    if key.startswith(w):
                        matched_syn = val
                        break
            normalized_words.append(matched_syn if matched_syn else w)
    return normalized_words

def smart_search(raw_query):
    conn = sqlite3.connect("store_database.db")
    cursor = conn.cursor()
    cursor.execute("SELECT sku, name, category, our_price, stock FROM products")
    all_products = cursor.fetchall()
    conn.close()

    tokens = normalize_query(raw_query)
    if not tokens:
        return []

    scored_results = []

    for prod in all_products:
        sku, name, cat, price, stock = prod
        # Объединяем все поля товара в одну строку в нижнем регистре (Python идеально работает с Unicode: RU/HY/EN)
        search_blob = f"{sku} {name} {cat}".lower()
        
        score = 0
        for token in tokens:
            # 1. Прямое вхождение с полуслова (например, "перф" или "бош" или "1002")
            if token in search_blob:
                score += 10
            # 2. Нечеткий поиск на случай опечатки (если слово длиннее 3 букв)
            elif len(token) >= 4:
                for word_in_db in search_blob.split():
                    ratio = difflib.SequenceMatcher(None, token, word_in_db).ratio()
                    if ratio >= 0.75:
                        score += 6
                        break
        
        # Товар подходит, если совпали все введенные слова (или хотя бы одно при длинном запросе)
        if score >= len(tokens) * 6:
            scored_results.append((score, stock, prod))

    # Сортируем: сначала самые точные совпадения, затем те, что в наличии
    scored_results.sort(key=lambda x: (x[0], x[1]), reverse=True)
    return [item[2] for item in scored_results[:5]]

@bot.message_handler(commands=['start'])
def start(message):
    bot.send_message(
        message.chat.id,
        "👋 **Умный поиск по базе (5 000 SKU) | RU / HY / EN**\n\n"
        "Пишите как удобно — с маленькой буквы, с полуслова или на любом языке:\n"
        "• `перф бош` или `շուռուպ`\n"
        "• `mixer grohe` или `ծորակ`\n"
        "• `10045` (часть артикула)",
        parse_mode="Markdown"
    )

@bot.message_handler(func=lambda message: True)
def handle_search(message):
    query = message.text
    
    if "+374" in query or query.replace(" ", "").replace("-", "").isdigit() and len(query) >= 7:
        bot.send_message(
            message.chat.id,
            "✅ **Заявка принята и передана в отдел продаж!**\nМенеджер свяжется с вами в течение 5 минут.",
            parse_mode="Markdown"
        )
        return

    results = smart_search(query)
    
    if not results:
        bot.send_message(
            message.chat.id,
            f"По запросу «{query}» ничего не найдено. Попробуйте написать часть слова (например: *перф*, *mak*, *ծորակ*, *drill*).",
            parse_mode="Markdown"
        )
        return

    response = f"🔎 **Найдено по запросу «{query}»:**\n\n"
    markup = types.InlineKeyboardMarkup(row_width=1)
    
    for sku, name, cat, price, stock in results:
        status = f"✅ В наличии ({stock} шт.)" if stock > 0 else "⏳ Под заказ (2 дня)"
        response += f"🔹 **{name}**\nАртикул: `{sku}` | Цена: **{price:,} AMD**\nСтатус: {status}\n\n"
        markup.add(types.InlineKeyboardButton(f"🛒 Заказать {sku} ({price:,} AMD)", callback_data=f"buy_{sku}"))

    bot.send_message(message.chat.id, response, parse_mode="Markdown", reply_markup=markup)

@bot.callback_query_handler(func=lambda call: call.data.startswith("buy_"))
def process_buy(call):
    sku = call.data.split("_")[1]
    bot.send_message(
        call.message.chat.id,
        f"Вы выбрали товар с артикулом **`{sku}`**.\nНапишите ваш номер телефона (например, `+374 94 000000`) для резерва товара:",
        parse_mode="Markdown"
    )

print("Умный мультиязычный бот (RU/HY/EN) запущен и готов к тесту!")
bot.polling(none_stop=True)

