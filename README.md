# 📚 Kitobxonlik Tanlov Boti — O'rnatish Yo'riqnomasi

## 🚀 Boshlashdan Oldin Kerakli Narsalar

1. **Python 3.10+** o'rnatilgan bo'lishi kerak
2. **Telegram Bot Token** — @BotFather dan olinadi
3. **Kanal yaratilgan** bo'lishi va bot kanal admini bo'lishi kerak

---

## ⚙️ 1-Qadam: Sozlamalarni Kiriting

`bot.py` faylini oching va quyidagi qatorlarni tahrirlang:

```python
BOT_TOKEN = "YOUR_BOT_TOKEN_HERE"   # @BotFather dan olingan token
CHANNEL_ID = "@your_channel"         # Kanalingiz username (@bilan)
ADMIN_IDS = [123456789]              # Sizning Telegram ID raqamingiz
```

### Telegram ID ni qanday bilish mumkin?
@userinfobot botiga /start yuboring — u sizning ID raqamingizni ko'rsatadi.

---

## 📦 2-Qadam: Kutubxonalarni O'rnatish

```bash
pip install -r requirements.txt
```

---

## ▶️ 3-Qadam: Botni Ishga Tushirish

```bash
python bot.py
```

---

## 🤖 Botni Kanal Admini Qilish (MUHIM!)

Bot kanalga a'zolikni tekshira olishi uchun:
1. Kanalga kiring → Boshqarish → Adminlar
2. Botni qo'shing (faqat "A'zolarni ko'rish" huquqi yetarli)

---

## 📋 Foydalanuvchi Buyruqlari

| Buyruq | Vazifasi |
|--------|----------|
| `/start` | Ro'yxatdan o'tishni boshlash |
| `/cancel` | Ro'yxatdan o'tishni bekor qilish |

---

## 🔧 Admin Buyruqlari

| Buyruq | Vazifasi |
|--------|----------|
| `/yukla` | Excel ro'yxatni yuklab olish |
| `/stat` | Statistikani ko'rish |
| `/muddat 2025-01-01 2025-02-28` | Ro'yxatdan o'tish muddatini o'zgartirish |

---

## 🌟 Botning Xususiyatlari

- ✅ Ism-familiya, yosh, telefon raqami yig'ish
- 📱 Kontakt tugmasi orqali telefon yuborish imkoni
- 🔐 Kanalga a'zolikni avtomatik tekshirish
- 🚫 Takroriy ro'yxatdan o'tishni oldini olish
- 📅 Ro'yxatdan o'tish muddatini boshqarish
- 🔔 Har yangi ro'yxatdan o'tganda adminga xabar
- 📊 Chiroyli Excel fayl (ranglar, sarlavhalar, jami qator)
- 📈 Statistika ko'rish imkoni

---

## 🖥️ Serverda Ishlatish (Ixtiyoriy)

Botni doim yoqib turish uchun `systemd` service yarating:

```ini
[Unit]
Description=Kitobxonlik Tanlov Boti
After=network.target

[Service]
Type=simple
User=ubuntu
WorkingDirectory=/home/ubuntu/bot
ExecStart=/usr/bin/python3 /home/ubuntu/bot/bot.py
Restart=always

[Install]
WantedBy=multi-user.target
```

Saqlang: `/etc/systemd/system/kitobbot.service`

```bash
sudo systemctl enable kitobbot
sudo systemctl start kitobbot
```

---

## ❓ Muammolar Bo'lsa

- Bot ishlamasa: Token to'g'ri kiritilganini tekshiring
- Kanal tekshiruvi ishlamasa: Bot kanal admini ekanligini tekshiring
- Excel yuklanmasa: `openpyxl` kutubxonasi o'rnatilganligini tekshiring
