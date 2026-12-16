# SamDPI — Ta'lim sifati boti

Telegram bot: talabalar o'qituvchilarni anonim baholaydi va anonim murojaat yuboradi. Ta'lim sifatini nazorat qilish bo'limi statistika va Excel hisobot oladi.

## Imkoniyatlar
**Talaba uchun**
- 📝 O'qituvchini baholash: fakultet → kurs → o'qituvchi → 10 ta mezon (1–5 ball) → ixtiyoriy izoh
- Bitta o'qituvchini bir semestrda faqat bir marta baholash mumkin
- 📩 Anonim murojaat: korrupsiya, dars sifati, sharoit, imtihon, taklif (rasm ham yuborsa bo'ladi)
- 🔒 Telegram ID saqlanmaydi, faqat shifrlangan (xesh) kod saqlanadi

**Admin uchun** (`⚙️ Admin panel` tugmasi yoki `/admin`)
- 📊 Statistika, 🏆 reyting (eng yuqori 10 ta, eng past 5 ta)
- 📥 Excel hisobot: umumiy natija (mezonlar bo'yicha), barcha javoblar, murojaatlar
- O'qituvchilarni boshqarish: `/add_teacher`, `/del_teacher`, `/teachers`, `/reload`, CSV fayl yuborish
- Yangi murojaatlar darhol admin guruhiga keladi

## O'rnatish
1. @BotFather'da yangi bot yarating va tokenni oling.
2. [uv](https://docs.astral.sh/uv/) ni o'rnating, so'ng:
   ```bash
   cp .env.example .env      # .env ni to'ldiring
   ```
3. `data/teachers.csv` faylini haqiqiy ro'yxat bilan almashtiring (namuna qatorlarini o'chiring):
   ```
   fakultet,oqituvchi,fan
   Boshlang'ich ta'lim,Aliyev Akmal,Ona tili o'qitish metodikasi
   ```
   Excel'da tayyorlab, "CSV UTF-8" formatida saqlang.
4. Ishga tushiring:
   ```bash
   uv run bot.py
   ```

## Deploy (Ubuntu/Debian server)
Loyiha papkasini serverga ko'chiring (Mac/Linux'dan):
```bash
rsync -av --exclude .venv --exclude '*.db*' --exclude __pycache__ ./ user@server:~/samdpi_sifat_bot/
```
Serverda:
```bash
cd ~/samdpi_sifat_bot
./deploy.sh
```
Skript uv va Python'ni o'rnatadi, sozlamalarni `.env` dan oladi (bo'lmasa, shablonini yaratib to'xtaydi) va botni `sifatbot` systemd xizmati sifatida ishga tushiradi. Yangilashda ham shu ikki qadamni takrorlang.

Loglar: `sudo journalctl -u sifatbot -f`

## Sozlash
- Savollar `bot.py` dagi `QUESTIONS` ro'yxatida, murojaat mavzulari `APPEAL_CATEGORIES` da. Ularni bemalol o'zgartirish mumkin. Savollar soni o'zgarsa, eski baholar bilan aralashmasligi uchun yangi semestrdan boshlang.
- Semestrlar avtomatik: sentabr–yanvar — kuzgi, fevral–avgust — bahorgi.
- `SECRET_SALT` ni ishga tushirgandan keyin o'zgartirmang, aks holda "bir marta baholash" cheklovi yangilanib ketadi.
- Ma'lumotlar `data/sifat.db` (SQLite) faylida. Uni muntazam zaxiralab turing.
# edutbot2
