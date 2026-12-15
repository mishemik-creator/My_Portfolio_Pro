import telebot
from telebot import types
import time

TOKEN = "9167331705:AAGZc0DP5TRbG7KMIdg8PJ7-Wf2XR4NlBWM"
bot = telebot.TeleBot(TOKEN)

@bot.message_handler(commands=['start'])
def start(message):
    bot.send_message(
        message.chat.id,
        "Здравствуйте! Я ИИ-консультант магазина. Напишите, что ищете и на какой бюджет (например: «Нужен подарок коллеге до 20 000 драмов»)."
    )

@bot.message_handler(func=lambda message: True)
def handle_query(message):
    text = message.text.lower()
    
    # Имитация "печатает..." для реалистичности на видео
    bot.send_chat_action(message.chat.id, 'typing')
    time.sleep(1.2)

    if "оформить" in text or "адрес" in text or "ереван" in text or "иджеван" in text or "+374" in text:
        bot.send_message(
            message.chat.id,
            "✅ **Заказ №408 успешно оформлен!**\n\n"
            "📦 Товар: Подарочный набор «Кофе + Чай Премиум»\n"
            "💰 Сумма: 16 500 AMD\n"
            "🚚 Доставка: Курьером сегодня до 19:00\n\n"
            "Заявка уже передана менеджеру. Спасибо за покупку!",
            parse_mode="Markdown"
        )
        return

    markup = types.InlineKeyboardMarkup(row_width=1)
    btn1 = types.InlineKeyboardButton("🛒 Заказать вариант №1 (16 500 AMD)", callback_data="order_1")
    btn2 = types.InlineKeyboardButton("🛒 Заказать вариант №2 (19 000 AMD)", callback_data="order_2")
    markup.add(btn1, btn2)

    response = (
        "Подобрал для вас 2 лучших варианта из наличия под ваш бюджет:\n\n"
        "1️⃣ **Подарочный набор «Кофе + Чай Премиум»**\n"
        "— В составе: зерновой кофе Arabica (500г), элитный чай и деревянная шкатулка.\n"
        "— Цена: **16 500 AMD** (в наличии: 7 шт.)\n\n"
        "2️⃣ **Термокружка Smart + набор специй для кофе**\n"
        "— Держит тепло до 12 часов, стильный матовый корпус.\n"
        "— Цена: **19 000 AMD** (в наличии: 4 шт.)\n\n"
        "Нажмите на кнопку ниже, чтобы оформить заказ:"
    )
    bot.send_message(message.chat.id, response, parse_mode="Markdown", reply_markup=markup)

@bot.callback_query_handler(func=lambda call: True)
def callback_inline(call):
    bot.send_chat_action(call.message.chat.id, 'typing')
    time.sleep(0.8)
    bot.send_message(
        call.message.chat.id,
        "Отличный выбор! Напишите в одном сообщении ваш **номер телефона и адрес доставки** (Ереван / регионы):",
        parse_mode="Markdown"
    )

print("Демо-бот запущен! Откройте его в Telegram и запишите видео.")
bot.polling(none_stop=True)
