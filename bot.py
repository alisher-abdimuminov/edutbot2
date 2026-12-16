"""
SamDPI — Ta'lim sifati boti (Telegram)

Imkoniyatlar:
  • Talabalar o'qituvchilarni 10 mezon bo'yicha ANONIM baholaydi (1–5 ball)
  • Bitta talaba bitta o'qituvchini bir semestrda faqat bir marta baholaydi
  • Anonim murojaat yuborish (korrupsiya, dars sifati, sharoit, taklif ...)
  • Admin panel: statistika, reyting, Excel hisobot, o'qituvchilar ro'yxatini boshqarish
"""
import asyncio
import csv
import hashlib
import html
import json
import logging
import os
import sqlite3
from datetime import datetime
from io import BytesIO, StringIO
from pathlib import Path

import aiosqlite
from aiogram import Bot, Dispatcher, F, Router
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.filters import Command, CommandObject, CommandStart
from aiogram.filters.callback_data import CallbackData
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (BotCommand, BufferedInputFile, CallbackQuery,
                           KeyboardButton, Message, ReplyKeyboardMarkup)
from aiogram.utils.keyboard import InlineKeyboardBuilder
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# ───────────────────────────── Sozlamalar ─────────────────────────────
load_dotenv()
BASE_DIR = Path(__file__).resolve().parent
BOT_TOKEN = os.getenv("BOT_TOKEN", "")
ADMIN_IDS = {int(x) for x in os.getenv("ADMIN_IDS", "").replace(" ", "").split(",") if x}
ADMIN_CHAT_ID = int(os.getenv("ADMIN_CHAT_ID") or 0)   # murojaatlar yuboriladigan guruh
SECRET_SALT = os.getenv("SECRET_SALT", "o'zgartiring")
INSTITUTE = os.getenv("INSTITUTE_NAME", "Samarqand davlat pedagogika instituti")
DB_PATH = BASE_DIR / os.getenv("DB_PATH", "data/sifat.db")
TEACHERS_CSV = BASE_DIR / "data" / "teachers.csv"
MIN_VOTES = int(os.getenv("MIN_VOTES", "5"))  # reytingga kirish uchun minimal ovoz
PAGE_SIZE = 8

# (qisqa nom — Excel ustuni uchun, to'liq savol)
QUESTIONS = [
    ("Vaqtga rioya", "O'qituvchi darsga o'z vaqtida keladi va darsni to'liq o'tadimi?"),
    ("Tushuntirish", "Mavzuni tushunarli va izchil tushuntiradimi?"),
    ("Zamonaviy usullar", "Zamonaviy pedagogik va axborot texnologiyalaridan foydalanadimi?"),
    ("Hurmat", "Talabalarga hurmat bilan, xolis munosabatda bo'ladimi?"),
    ("Adolatli baholash", "Baholash adolatli va shaffofmi?"),
    ("Maslahat", "Savollarga javob beradi, qo'shimcha maslahat beradimi?"),
    ("O'quv materiallari", "Fan bo'yicha o'quv materiallari (ma'ruza, adabiyot) bilan ta'minlaydimi?"),
    ("Amaliyot", "Nazariyani amaliyot va kelajakdagi kasbingiz bilan bog'laydimi?"),
    ("Faollik", "Darsda talabalarning faolligi va fikrlashini rag'batlantiradimi?"),
    ("Umumiy qoniqish", "Umuman olganda, o'qituvchi faoliyatidan qoniqasizmi?"),
]
SCALE_HINT = "1 — umuman yo'q · 2 — kam · 3 — o'rtacha · 4 — yaxshi · 5 — a'lo"
COURSES = {1: "1-kurs", 2: "2-kurs", 3: "3-kurs", 4: "4-kurs", 5: "Magistratura"}
APPEAL_CATEGORIES = [
    "🚫 Korrupsiya holati",
    "📚 Dars sifati",
    "🏫 Ta'lim sharoiti (bino, jihozlar)",
    "📝 Imtihon va baholash",
    "💡 Taklif",
    "❓ Boshqa",
]

BTN_RATE = "📝 O'qituvchini baholash"
BTN_APPEAL = "📩 Murojaat yo'llash"
BTN_ABOUT = "ℹ️ Bot haqida"
BTN_ADMIN = "⚙️ Admin panel"


def user_hash(uid: int) -> str:
    """Telegram ID o'rniga tuzlangan xesh saqlanadi — javoblar anonim."""
    return hashlib.sha256(f"{SECRET_SALT}:{uid}".encode()).hexdigest()[:32]


def current_semester(now: datetime | None = None) -> str:
    now = now or datetime.now()
    if now.month >= 9:
        return f"{now.year}-{now.year + 1} kuzgi"
    if now.month == 1:
        return f"{now.year - 1}-{now.year} kuzgi"
    return f"{now.year - 1}-{now.year} bahorgi"


def esc(s) -> str:
    return html.escape(str(s or ""))


# ───────────────────────────── Ma'lumotlar bazasi ─────────────────────────────
SCHEMA = """
CREATE TABLE IF NOT EXISTS faculties(
    id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL);
CREATE TABLE IF NOT EXISTS teachers(
    id INTEGER PRIMARY KEY,
    faculty_id INTEGER NOT NULL REFERENCES faculties(id) ON DELETE CASCADE,
    name TEXT NOT NULL, subject TEXT NOT NULL DEFAULT '', active INTEGER NOT NULL DEFAULT 1,
    UNIQUE(faculty_id, name, subject));
CREATE TABLE IF NOT EXISTS ratings(
    id INTEGER PRIMARY KEY,
    teacher_id INTEGER NOT NULL REFERENCES teachers(id) ON DELETE CASCADE,
    user_hash TEXT NOT NULL, course INTEGER, semester TEXT NOT NULL,
    answers TEXT NOT NULL, avg REAL NOT NULL, comment TEXT, created_at TEXT NOT NULL,
    UNIQUE(teacher_id, user_hash, semester));
CREATE TABLE IF NOT EXISTS appeals(
    id INTEGER PRIMARY KEY, user_hash TEXT NOT NULL, category TEXT NOT NULL,
    text TEXT NOT NULL, created_at TEXT NOT NULL);
"""


class DB:
    def __init__(self, path: Path):
        self.path = path
        self.conn: aiosqlite.Connection | None = None

    async def connect(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = await aiosqlite.connect(self.path)
        self.conn.row_factory = aiosqlite.Row
        await self.conn.execute("PRAGMA foreign_keys=ON")
        await self.conn.executescript(SCHEMA)
        await self.conn.commit()

    async def close(self):
        if self.conn:
            await self.conn.close()

    async def fetchall(self, sql, args=()):
        async with self.conn.execute(sql, args) as cur:
            return await cur.fetchall()

    async def fetchone(self, sql, args=()):
        async with self.conn.execute(sql, args) as cur:
            return await cur.fetchone()

    # — Fakultet va o'qituvchilar —
    async def add_faculty(self, name: str) -> int:
        name = name.strip()
        await self.conn.execute("INSERT OR IGNORE INTO faculties(name) VALUES(?)", (name,))
        row = await self.fetchone("SELECT id FROM faculties WHERE name=?", (name,))
        await self.conn.commit()
        return row["id"]

    async def add_teacher(self, faculty: str, name: str, subject: str = "",
                          reactivate: bool = True) -> bool:
        fid = await self.add_faculty(faculty)
        cur = await self.conn.execute(
            "INSERT OR IGNORE INTO teachers(faculty_id,name,subject) VALUES(?,?,?)",
            (fid, name.strip(), subject.strip()))
        if cur.rowcount == 0 and reactivate:  # avval o'chirilgan bo'lsa — qayta faollashtiramiz
            await self.conn.execute(
                "UPDATE teachers SET active=1 WHERE faculty_id=? AND name=? AND subject=?",
                (fid, name.strip(), subject.strip()))
        await self.conn.commit()
        return cur.rowcount > 0

    async def import_csv_text(self, text: str, reactivate: bool = True) -> int:
        added = 0
        for row in csv.reader(StringIO(text)):
            row = [c.strip() for c in row]
            if len(row) < 2 or not row[0] or not row[1]:
                continue
            if row[0].lower().startswith("fakultet"):  # sarlavha qatori
                continue
            if await self.add_teacher(row[0], row[1], row[2] if len(row) > 2 else "", reactivate):
                added += 1
        return added

    async def faculties(self):
        return await self.fetchall(
            "SELECT f.id, f.name FROM faculties f WHERE EXISTS "
            "(SELECT 1 FROM teachers t WHERE t.faculty_id=f.id AND t.active=1) ORDER BY f.name")

    async def faculty(self, fid: int):
        return await self.fetchone("SELECT * FROM faculties WHERE id=?", (fid,))

    async def teachers_page(self, fid: int, page: int):
        total = (await self.fetchone(
            "SELECT COUNT(*) c FROM teachers WHERE faculty_id=? AND active=1", (fid,)))["c"]
        rows = await self.fetchall(
            "SELECT * FROM teachers WHERE faculty_id=? AND active=1 ORDER BY name, subject "
            "LIMIT ? OFFSET ?", (fid, PAGE_SIZE, page * PAGE_SIZE))
        return rows, total

    async def all_teachers(self):
        return await self.fetchall(
            "SELECT t.id, t.name, t.subject, f.name faculty FROM teachers t "
            "JOIN faculties f ON f.id=t.faculty_id WHERE t.active=1 ORDER BY f.name, t.name")

    async def teacher(self, tid: int):
        return await self.fetchone(
            "SELECT t.*, f.name faculty FROM teachers t JOIN faculties f ON f.id=t.faculty_id "
            "WHERE t.id=?", (tid,))

    async def deactivate_teacher(self, tid: int) -> bool:
        cur = await self.conn.execute("UPDATE teachers SET active=0 WHERE id=?", (tid,))
        await self.conn.commit()
        return cur.rowcount > 0

    # — Baholar —
    async def has_rated(self, tid: int, uh: str, sem: str) -> bool:
        return await self.fetchone(
            "SELECT 1 FROM ratings WHERE teacher_id=? AND user_hash=? AND semester=?",
            (tid, uh, sem)) is not None

    async def save_rating(self, tid, uh, course, sem, answers, comment) -> bool:
        try:
            await self.conn.execute(
                "INSERT INTO ratings(teacher_id,user_hash,course,semester,answers,avg,comment,created_at)"
                " VALUES(?,?,?,?,?,?,?,?)",
                (tid, uh, course, sem, json.dumps(answers), sum(answers) / len(answers),
                 comment, datetime.now().strftime("%Y-%m-%d %H:%M")))
            await self.conn.commit()
            return True
        except sqlite3.IntegrityError:
            return False

    async def ratings(self, sem: str | None):
        sql = ("SELECT r.*, t.name teacher, t.subject, f.name faculty FROM ratings r "
               "JOIN teachers t ON t.id=r.teacher_id JOIN faculties f ON f.id=t.faculty_id")
        args = ()
        if sem:
            sql += " WHERE r.semester=?"
            args = (sem,)
        return await self.fetchall(sql + " ORDER BY r.id", args)

    async def summary(self, sem: str | None):
        """O'qituvchi kesimida har bir mezon bo'yicha o'rtacha ball."""
        agg: dict[int, dict] = {}
        for r in await self.ratings(sem):
            a = agg.setdefault(r["teacher_id"], {
                "faculty": r["faculty"], "teacher": r["teacher"], "subject": r["subject"],
                "n": 0, "sums": [0] * len(QUESTIONS), "comments": 0})
            a["n"] += 1
            for i, v in enumerate(json.loads(r["answers"])):
                a["sums"][i] += v
            if r["comment"]:
                a["comments"] += 1
        out = []
        for tid, a in agg.items():
            avgs = [s / a["n"] for s in a["sums"]]
            out.append({**a, "id": tid, "avgs": avgs, "avg": sum(avgs) / len(avgs)})
        return sorted(out, key=lambda x: (x["faculty"], -x["avg"]))

    # — Murojaatlar —
    async def save_appeal(self, uh, category, text) -> int:
        cur = await self.conn.execute(
            "INSERT INTO appeals(user_hash,category,text,created_at) VALUES(?,?,?,?)",
            (uh, category, text, datetime.now().strftime("%Y-%m-%d %H:%M")))
        await self.conn.commit()
        return cur.lastrowid

    async def appeals(self):
        return await self.fetchall("SELECT id, category, text, created_at FROM appeals ORDER BY id")

    async def stats(self, sem: str):
        q = lambda sql, a=(): self.fetchone(sql, a)
        return {
            "teachers": (await q("SELECT COUNT(*) c FROM teachers WHERE active=1"))["c"],
            "faculties": len(await self.faculties()),
            "ratings_sem": (await q("SELECT COUNT(*) c FROM ratings WHERE semester=?", (sem,)))["c"],
            "users_sem": (await q("SELECT COUNT(DISTINCT user_hash) c FROM ratings WHERE semester=?", (sem,)))["c"],
            "avg_sem": (await q("SELECT AVG(avg) a FROM ratings WHERE semester=?", (sem,)))["a"],
            "ratings_all": (await q("SELECT COUNT(*) c FROM ratings"))["c"],
            "appeals": (await q("SELECT COUNT(*) c FROM appeals"))["c"],
        }


db = DB(DB_PATH)
router = Router()


# ───────────────────────────── Holatlar va callbacklar ─────────────────────────────
class Survey(StatesGroup):
    choosing = State()
    answering = State()
    comment = State()


class Appeal(StatesGroup):
    category = State()
    text = State()


class Fac(CallbackData, prefix="fac"):
    id: int


class Crs(CallbackData, prefix="crs"):
    n: int


class Tch(CallbackData, prefix="tch"):
    id: int


class Pg(CallbackData, prefix="pg"):
    p: int


class Sc(CallbackData, prefix="sc"):
    q: int
    v: int


class Cat(CallbackData, prefix="cat"):
    i: int


class Nav(CallbackData, prefix="nav"):
    to: str


class Adm(CallbackData, prefix="adm"):
    a: str


def is_admin(uid: int) -> bool:
    return uid in ADMIN_IDS


# ───────────────────────────── Klaviaturalar ─────────────────────────────
def main_kb(uid: int) -> ReplyKeyboardMarkup:
    rows = [[KeyboardButton(text=BTN_RATE)],
            [KeyboardButton(text=BTN_APPEAL), KeyboardButton(text=BTN_ABOUT)]]
    if is_admin(uid):
        rows.append([KeyboardButton(text=BTN_ADMIN)])
    return ReplyKeyboardMarkup(keyboard=rows, resize_keyboard=True)


def cancel_btn(b: InlineKeyboardBuilder):
    b.button(text="❌ Bekor qilish", callback_data=Nav(to="cancel"))


async def faculties_markup():
    b = InlineKeyboardBuilder()
    for f in await db.faculties():
        b.button(text=f["name"], callback_data=Fac(id=f["id"]))
    cancel_btn(b)
    b.adjust(1)
    return b.as_markup()


def courses_markup():
    b = InlineKeyboardBuilder()
    for n, label in COURSES.items():
        b.button(text=label, callback_data=Crs(n=n))
    b.button(text="⬅️ Orqaga", callback_data=Nav(to="faculties"))
    cancel_btn(b)
    b.adjust(2, 2, 1, 2)
    return b.as_markup()


async def teachers_markup(fid: int, page: int):
    rows, total = await db.teachers_page(fid, page)
    b = InlineKeyboardBuilder()
    for t in rows:
        label = t["name"] + (f" — {t['subject']}" if t["subject"] else "")
        b.button(text=label[:60], callback_data=Tch(id=t["id"]))
    sizes = [1] * len(rows)
    pages = (total + PAGE_SIZE - 1) // PAGE_SIZE
    nav = 0
    if page > 0:
        b.button(text="◀️", callback_data=Pg(p=page - 1)); nav += 1
    if page < pages - 1:
        b.button(text="▶️", callback_data=Pg(p=page + 1)); nav += 1
    if nav:
        sizes.append(nav)
    b.button(text="⬅️ Orqaga", callback_data=Nav(to="courses"))
    cancel_btn(b)
    sizes.append(2)
    b.adjust(*sizes)
    return b.as_markup(), total, pages


def score_markup(q: int):
    b = InlineKeyboardBuilder()
    for v, emoji in zip(range(1, 6), ["1️⃣", "2️⃣", "3️⃣", "4️⃣", "5️⃣"]):
        b.button(text=emoji, callback_data=Sc(q=q, v=v))
    cancel_btn(b)
    b.adjust(5, 1)
    return b.as_markup()


def question_text(data: dict, q: int) -> str:
    done = "🟩" * q + "⬜️" * (len(QUESTIONS) - q)
    subj = f" — {esc(data['subject'])}" if data.get("subject") else ""
    return (f"👨‍🏫 <b>{esc(data['teacher_name'])}</b>{subj}\n{done}\n\n"
            f"<b>{q + 1}/{len(QUESTIONS)}.</b> {QUESTIONS[q][1]}\n\n<i>{SCALE_HINT}</i>")


def admin_markup():
    b = InlineKeyboardBuilder()
    b.button(text="📊 Statistika", callback_data=Adm(a="stats"))
    b.button(text="🏆 Reyting", callback_data=Adm(a="top"))
    b.button(text="📥 Excel (joriy semestr)", callback_data=Adm(a="xls_sem"))
    b.button(text="📥 Excel (barcha davr)", callback_data=Adm(a="xls_all"))
    b.button(text="👥 O'qituvchilar ro'yxati", callback_data=Adm(a="list"))
    b.button(text="❔ Buyruqlar", callback_data=Adm(a="help"))
    b.adjust(2, 1, 1, 2)
    return b.as_markup()


# ───────────────────────────── Umumiy ─────────────────────────────
@router.message(CommandStart())
async def cmd_start(m: Message, state: FSMContext):
    await state.clear()
    await m.answer(
        f"Assalomu alaykum, <b>{esc(m.from_user.first_name)}</b>!\n\n"
        f"Bu — <b>{esc(INSTITUTE)}</b> ta'lim sifatini nazorat qilish boti.\n\n"
        "• O'qituvchilaringiz faoliyatini <b>anonim</b> baholang\n"
        "• Muammo yoki taklif bo'lsa, <b>anonim murojaat</b> yo'llang\n\n"
        "🔒 Ismingiz va Telegram ma'lumotlaringiz saqlanmaydi.",
        reply_markup=main_kb(m.from_user.id))


@router.message(Command("cancel"))
async def cmd_cancel(m: Message, state: FSMContext):
    await state.clear()
    await m.answer("Bekor qilindi.", reply_markup=main_kb(m.from_user.id))


@router.message(F.text == BTN_ABOUT)
async def about(m: Message, state: FSMContext):
    await state.clear()
    await m.answer(
        "ℹ️ <b>Bot haqida</b>\n\n"
        f"Bot {esc(INSTITUTE)} ta'lim sifati monitoringi uchun mo'ljallangan.\n\n"
        f"• Har bir o'qituvchi {len(QUESTIONS)} ta mezon bo'yicha 1–5 ballik shkalada baholanadi.\n"
        "• Bitta o'qituvchini bir semestrda bir marta baholash mumkin.\n"
        "• Javoblar anonim: Telegram ID o'rniga shifrlangan kod saqlanadi, "
        "hisobotlarda kim baholagani ko'rinmaydi.\n"
        "• Natijalar faqat umumlashtirilgan holda ta'lim sifatini nazorat qilish bo'limiga taqdim etiladi.\n\n"
        f"Joriy davr: <b>{current_semester()}</b> semestr")


@router.callback_query(Nav.filter(F.to == "cancel"))
async def cb_cancel(c: CallbackQuery, state: FSMContext):
    await state.clear()
    await c.message.edit_text("❌ Bekor qilindi.")
    await c.answer()


# ───────────────────────────── Baholash ─────────────────────────────
@router.message(F.text == BTN_RATE)
async def rate_start(m: Message, state: FSMContext):
    await state.clear()
    if not await db.faculties():
        return await m.answer("Hozircha o'qituvchilar ro'yxati kiritilmagan. Keyinroq urinib ko'ring.")
    await state.set_state(Survey.choosing)
    await m.answer("🏛 Fakultetingizni tanlang:", reply_markup=await faculties_markup())


@router.callback_query(Nav.filter(F.to == "faculties"), Survey.choosing)
async def back_faculties(c: CallbackQuery):
    await c.message.edit_text("🏛 Fakultetingizni tanlang:", reply_markup=await faculties_markup())
    await c.answer()


@router.callback_query(Fac.filter(), Survey.choosing)
async def pick_faculty(c: CallbackQuery, callback_data: Fac, state: FSMContext):
    f = await db.faculty(callback_data.id)
    if not f:
        return await c.answer("Topilmadi", show_alert=True)
    await state.update_data(faculty_id=f["id"], faculty_name=f["name"])
    await c.message.edit_text(f"🏛 {esc(f['name'])}\n\n🎓 Kursingizni tanlang:",
                              reply_markup=courses_markup())
    await c.answer()


@router.callback_query(Nav.filter(F.to == "courses"), Survey.choosing)
async def back_courses(c: CallbackQuery, state: FSMContext):
    d = await state.get_data()
    await c.message.edit_text(f"🏛 {esc(d.get('faculty_name'))}\n\n🎓 Kursingizni tanlang:",
                              reply_markup=courses_markup())
    await c.answer()


async def show_teachers(c: CallbackQuery, state: FSMContext, page: int):
    d = await state.get_data()
    markup, total, pages = await teachers_markup(d["faculty_id"], page)
    await state.update_data(page=page)
    pg = f" (sahifa {page + 1}/{pages})" if pages > 1 else ""
    await c.message.edit_text(
        f"🏛 {esc(d['faculty_name'])} · {COURSES[d['course']]}\n\n"
        f"👨‍🏫 Baholamoqchi bo'lgan o'qituvchini tanlang{pg}:", reply_markup=markup)
    await c.answer()


@router.callback_query(Crs.filter(), Survey.choosing)
async def pick_course(c: CallbackQuery, callback_data: Crs, state: FSMContext):
    await state.update_data(course=callback_data.n)
    await show_teachers(c, state, 0)


@router.callback_query(Pg.filter(), Survey.choosing)
async def pick_page(c: CallbackQuery, callback_data: Pg, state: FSMContext):
    await show_teachers(c, state, callback_data.p)


@router.callback_query(Tch.filter(), Survey.choosing)
async def pick_teacher(c: CallbackQuery, callback_data: Tch, state: FSMContext):
    t = await db.teacher(callback_data.id)
    if not t or not t["active"]:
        return await c.answer("O'qituvchi topilmadi", show_alert=True)
    if await db.has_rated(t["id"], user_hash(c.from_user.id), current_semester()):
        return await c.answer("Siz bu o'qituvchini ushbu semestrda allaqachon baholagansiz ✅",
                              show_alert=True)
    await state.update_data(teacher_id=t["id"], teacher_name=t["name"],
                            subject=t["subject"], answers=[])
    await state.set_state(Survey.answering)
    await c.message.edit_text(question_text(await state.get_data(), 0), reply_markup=score_markup(0))
    await c.answer()


@router.callback_query(Sc.filter(), Survey.answering)
async def answer_q(c: CallbackQuery, callback_data: Sc, state: FSMContext):
    d = await state.get_data()
    answers = d["answers"]
    if callback_data.q != len(answers):  # ikki marta bosilgan tugma
        return await c.answer()
    answers.append(callback_data.v)
    await state.update_data(answers=answers)
    if len(answers) < len(QUESTIONS):
        await c.message.edit_text(question_text(d, len(answers)),
                                  reply_markup=score_markup(len(answers)))
    else:
        await state.set_state(Survey.comment)
        b = InlineKeyboardBuilder()
        b.button(text="⏭ O'tkazib yuborish", callback_data=Nav(to="skip"))
        await c.message.edit_text(
            f"✍️ <b>{esc(d['teacher_name'])}</b> haqida qo'shimcha fikr, taklif yoki "
            "e'tirozingiz bo'lsa, yozib yuboring (ixtiyoriy):", reply_markup=b.as_markup())
    await c.answer()


async def finish_survey(uid: int, state: FSMContext, comment: str | None) -> str:
    d = await state.get_data()
    await state.clear()
    ok = await db.save_rating(d["teacher_id"], user_hash(uid), d["course"], current_semester(),
                              d["answers"], comment)
    if not ok:
        return "Siz bu o'qituvchini ushbu semestrda allaqachon baholagansiz ✅"
    avg = sum(d["answers"]) / len(d["answers"])
    return (f"✅ Rahmat! Bahoingiz qabul qilindi.\n\n"
            f"👨‍🏫 {esc(d['teacher_name'])}\n⭐️ Siz qo'ygan o'rtacha ball: <b>{avg:.1f}</b> / 5\n\n"
            f"Boshqa o'qituvchini ham baholash uchun «{BTN_RATE}» tugmasini bosing.")


@router.callback_query(Nav.filter(F.to == "skip"), Survey.comment)
async def skip_comment(c: CallbackQuery, state: FSMContext):
    await c.message.edit_text(await finish_survey(c.from_user.id, state, None))
    await c.answer()


MENU = {BTN_RATE, BTN_APPEAL, BTN_ABOUT, BTN_ADMIN}


@router.message(Survey.comment, F.text, ~F.text.in_(MENU))
async def got_comment(m: Message, state: FSMContext):
    await m.answer(await finish_survey(m.from_user.id, state, m.text[:2000]),
                   reply_markup=main_kb(m.from_user.id))


@router.message(Survey.answering, ~F.text.in_(MENU))
@router.message(Survey.choosing, ~F.text.in_(MENU))
async def use_buttons(m: Message):
    await m.answer("Iltimos, yuqoridagi tugmalardan foydalaning yoki /cancel bosing.")


# ───────────────────────────── Murojaat ─────────────────────────────
@router.message(F.text == BTN_APPEAL)
async def appeal_start(m: Message, state: FSMContext):
    await state.clear()
    await state.set_state(Appeal.category)
    b = InlineKeyboardBuilder()
    for i, cat in enumerate(APPEAL_CATEGORIES):
        b.button(text=cat, callback_data=Cat(i=i))
    cancel_btn(b)
    b.adjust(1)
    await m.answer("📩 Murojaat mavzusini tanlang:\n\n🔒 Murojaatlar anonim qabul qilinadi.",
                   reply_markup=b.as_markup())


@router.callback_query(Cat.filter(), Appeal.category)
async def appeal_cat(c: CallbackQuery, callback_data: Cat, state: FSMContext):
    cat = APPEAL_CATEGORIES[callback_data.i]
    await state.update_data(category=cat)
    await state.set_state(Appeal.text)
    await c.message.edit_text(
        f"{cat}\n\n✍️ Murojaatingizni batafsil yozing (fakultet, fan, sana kabi ma'lumotlar "
        "ko'rib chiqishni tezlashtiradi). Rasm ham yuborishingiz mumkin — izohini qo'shing.\n\n"
        "Bekor qilish: /cancel")
    await c.answer()


@router.message(Appeal.text, F.text | F.photo)
async def appeal_text(m: Message, state: FSMContext, bot: Bot):
    text = (m.text or m.caption or "").strip()
    if len(text) < 10:
        return await m.answer("Murojaat juda qisqa. Iltimos, batafsilroq yozing (kamida 10 belgi).")
    d = await state.get_data()
    await state.clear()
    aid = await db.save_appeal(user_hash(m.from_user.id), d["category"], text[:4000])
    await m.answer(f"✅ Murojaatingiz qabul qilindi. Raqami: <b>№{aid}</b>\n"
                   "Ta'lim sifatini nazorat qilish bo'limi tomonidan ko'rib chiqiladi.",
                   reply_markup=main_kb(m.from_user.id))
    note = (f"📩 <b>Yangi anonim murojaat №{aid}</b>\n🏷 {esc(d['category'])}\n"
            f"🕒 {datetime.now():%Y-%m-%d %H:%M}\n\n{esc(text[:3500])}")
    targets = [ADMIN_CHAT_ID] if ADMIN_CHAT_ID else list(ADMIN_IDS)
    for chat in targets:
        try:
            if m.photo:  # forward emas, nusxa — yuboruvchi ko'rinmaydi
                await bot.send_photo(chat, m.photo[-1].file_id, caption=note[:1024])
            else:
                await bot.send_message(chat, note)
        except Exception as e:  # noqa: BLE001
            logging.warning("Murojaatni %s ga yuborib bo'lmadi: %s", chat, e)


@router.message(Appeal.text)
async def appeal_wrong(m: Message):
    await m.answer("Iltimos, murojaatni matn (yoki izohli rasm) ko'rinishida yuboring.")


# ───────────────────────────── Admin ─────────────────────────────
admin = Router()
admin.message.filter(F.from_user.id.func(is_admin))
admin.callback_query.filter(F.from_user.id.func(is_admin))

ADMIN_HELP = (
    "❔ <b>Admin buyruqlari</b>\n\n"
    "<code>/add_teacher Fakultet; F.I.Sh.; Fan</code> — o'qituvchi qo'shish\n"
    "<code>/del_teacher 12</code> — o'qituvchini ro'yxatdan olish (ID bo'yicha, baholari saqlanadi)\n"
    "<code>/teachers</code> — barcha o'qituvchilar va ID lari\n"
    "<code>/reload</code> — data/teachers.csv faylidan qayta yuklash\n\n"
    "📎 Shuningdek, <b>.csv fayl</b> yuborsangiz, undagi o'qituvchilar qo'shiladi.\n"
    "Format (har qatorda): <code>fakultet,oqituvchi,fan</code>"
)


@admin.message(F.text == BTN_ADMIN)
@admin.message(Command("admin"))
async def admin_panel(m: Message, state: FSMContext):
    await state.clear()
    await m.answer(f"⚙️ <b>Admin panel</b>\nJoriy davr: {current_semester()} semestr",
                   reply_markup=admin_markup())


@admin.callback_query(Adm.filter(F.a == "help"))
async def adm_help(c: CallbackQuery):
    await c.message.answer(ADMIN_HELP)
    await c.answer()


@admin.callback_query(Adm.filter(F.a == "stats"))
async def adm_stats(c: CallbackQuery):
    sem = current_semester()
    s = await db.stats(sem)
    avg = f"{s['avg_sem']:.2f}" if s["avg_sem"] else "—"
    await c.message.answer(
        f"📊 <b>Statistika</b> ({sem} semestr)\n\n"
        f"🏛 Fakultetlar: <b>{s['faculties']}</b>\n"
        f"👨‍🏫 O'qituvchilar: <b>{s['teachers']}</b>\n"
        f"📝 Baholar (semestr): <b>{s['ratings_sem']}</b>\n"
        f"🎓 Qatnashgan talabalar (semestr): <b>{s['users_sem']}</b>\n"
        f"⭐️ O'rtacha ball (semestr): <b>{avg}</b>\n"
        f"🗂 Baholar (jami): <b>{s['ratings_all']}</b>\n"
        f"📩 Murojaatlar (jami): <b>{s['appeals']}</b>")
    await c.answer()


@admin.callback_query(Adm.filter(F.a == "top"))
async def adm_top(c: CallbackQuery):
    rows = [r for r in await db.summary(current_semester()) if r["n"] >= MIN_VOTES]
    if not rows:
        await c.answer(f"Hali {MIN_VOTES} va undan ortiq ovoz olgan o'qituvchi yo'q", show_alert=True)
        return
    rows.sort(key=lambda r: -r["avg"])
    fmt = lambda i, r: f"{i}. {esc(r['teacher'])} ({esc(r['faculty'])}) — <b>{r['avg']:.2f}</b> [{r['n']}]"
    text = f"🏆 <b>Eng yuqori 10 ta</b> (kamida {MIN_VOTES} ovoz)\n" + \
        "\n".join(fmt(i, r) for i, r in enumerate(rows[:10], 1))
    if len(rows) > 10:
        low = rows[-5:][::-1]
        text += "\n\n⚠️ <b>Eng past 5 ta</b>\n" + "\n".join(fmt(i, r) for i, r in enumerate(low, 1))
    await c.message.answer(text)
    await c.answer()


@admin.callback_query(Adm.filter(F.a == "list"))
async def adm_list(c: CallbackQuery):
    await send_teacher_list(c.message)
    await c.answer()


@admin.message(Command("teachers"))
async def cmd_teachers(m: Message):
    await send_teacher_list(m)


async def send_teacher_list(m: Message):
    rows = await db.all_teachers()
    if not rows:
        return await m.answer("Ro'yxat bo'sh. /add_teacher yoki CSV fayl orqali qo'shing.")
    lines, cur = [], None
    for t in rows:
        if t["faculty"] != cur:
            cur = t["faculty"]
            lines.append(f"\n🏛 <b>{esc(cur)}</b>")
        lines.append(f"<code>{t['id']}</code> · {esc(t['name'])}" + (f" — {esc(t['subject'])}" if t["subject"] else ""))
    chunk = ""
    for line in lines:  # Telegram xabar limiti 4096 belgi
        if len(chunk) + len(line) > 3800:
            await m.answer(chunk)
            chunk = ""
        chunk += line + "\n"
    if chunk:
        await m.answer(chunk)


@admin.message(Command("add_teacher"))
async def cmd_add_teacher(m: Message, command: CommandObject):
    parts = [p.strip() for p in (command.args or "").split(";")]
    if len(parts) < 2 or not parts[0] or not parts[1]:
        return await m.answer("Format: <code>/add_teacher Fakultet; F.I.Sh.; Fan</code>")
    added = await db.add_teacher(parts[0], parts[1], parts[2] if len(parts) > 2 else "")
    await m.answer("✅ Qo'shildi." if added else "ℹ️ Bu o'qituvchi allaqachon bor (faollashtirildi).")


@admin.message(Command("del_teacher"))
async def cmd_del_teacher(m: Message, command: CommandObject):
    if not command.args or not command.args.strip().isdigit():
        return await m.answer("Format: <code>/del_teacher ID</code> (ID — /teachers ro'yxatidan)")
    ok = await db.deactivate_teacher(int(command.args.strip()))
    await m.answer("✅ Ro'yxatdan olindi (eski baholar hisobotda qoladi)." if ok else "Topilmadi.")


@admin.message(Command("reload"))
async def cmd_reload(m: Message):
    if not TEACHERS_CSV.exists():
        return await m.answer("data/teachers.csv topilmadi.")
    n = await db.import_csv_text(TEACHERS_CSV.read_text(encoding="utf-8-sig"))
    await m.answer(f"✅ CSV dan {n} ta yangi o'qituvchi qo'shildi.")


@admin.message(F.document.file_name.lower().endswith(".csv"))
async def csv_upload(m: Message, bot: Bot):
    buf = await bot.download(m.document)
    raw = buf.read()
    for enc in ("utf-8-sig", "cp1251"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        return await m.answer("Faylni o'qib bo'lmadi. UTF-8 formatida saqlang.")
    n = await db.import_csv_text(text)
    await m.answer(f"✅ {n} ta yangi o'qituvchi qo'shildi.")


def build_excel(summary, ratings, appeals, title: str) -> bytes:
    wb = Workbook()
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F4E78")

    def header(ws, cols, widths):
        ws.append(cols)
        for cell in ws[1]:
            cell.font, cell.fill = head_font, head_fill
            cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = w
        ws.freeze_panes = "A2"

    qnames = [q[0] for q in QUESTIONS]
    ws = wb.active
    ws.title = "Umumiy natija"
    header(ws, ["№", "Fakultet", "O'qituvchi", "Fan", "Ovozlar", *qnames, "O'rtacha ball", "Izohlar soni"],
           [5, 28, 30, 25, 9] + [12] * len(qnames) + [12, 10])
    for i, r in enumerate(summary, 1):
        ws.append([i, r["faculty"], r["teacher"], r["subject"], r["n"],
                   *[round(a, 2) for a in r["avgs"]], round(r["avg"], 2), r["comments"]])
    ws.append([])
    ws.append([f"Davr: {title}. Ballar 1–5 shkalada. {MIN_VOTES} tadan kam ovozli natijalar ishonchliligi past."])

    ws2 = wb.create_sheet("Barcha javoblar")
    header(ws2, ["ID", "Sana", "Semestr", "Fakultet", "O'qituvchi", "Fan", "Kurs", *qnames, "O'rtacha", "Izoh"],
           [6, 16, 18, 26, 28, 22, 12] + [10] * len(qnames) + [10, 50])
    for r in ratings:
        ws2.append([r["id"], r["created_at"], r["semester"], r["faculty"], r["teacher"], r["subject"],
                    COURSES.get(r["course"], r["course"]), *json.loads(r["answers"]),
                    round(r["avg"], 2), r["comment"] or ""])

    ws3 = wb.create_sheet("Murojaatlar")
    header(ws3, ["№", "Sana", "Mavzu", "Matn"], [6, 16, 30, 100])
    for a in appeals:
        ws3.append([a["id"], a["created_at"], a["category"], a["text"]])
        ws3.cell(ws3.max_row, 4).alignment = Alignment(wrap_text=True, vertical="top")

    out = BytesIO()
    wb.save(out)
    return out.getvalue()


@admin.callback_query(Adm.filter(F.a.in_({"xls_sem", "xls_all"})))
async def adm_excel(c: CallbackQuery, callback_data: Adm):
    sem = current_semester() if callback_data.a == "xls_sem" else None
    title = f"{sem} semestr" if sem else "barcha davr"
    await c.answer("Hisobot tayyorlanmoqda...")
    data = build_excel(await db.summary(sem), await db.ratings(sem), await db.appeals(), title)
    fname = f"talim_sifati_{'semestr' if sem else 'jami'}_{datetime.now():%Y%m%d}.xlsx"
    await c.message.answer_document(BufferedInputFile(data, filename=fname),
                                    caption=f"📥 Ta'lim sifati hisoboti — {title}")


# ───────────────────────────── Ishga tushirish ─────────────────────────────
async def main():
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    if not BOT_TOKEN:
        raise SystemExit("BOT_TOKEN topilmadi. .env faylini to'ldiring (.env.example ga qarang).")
    if not ADMIN_IDS:
        logging.warning("ADMIN_IDS bo'sh — admin panel hech kimga ko'rinmaydi.")
    await db.connect()
    if TEACHERS_CSV.exists():
        # /del_teacher bilan o'chirilganlar qayta ishga tushganda faollashib qolmasin
        n = await db.import_csv_text(TEACHERS_CSV.read_text(encoding="utf-8-sig"), reactivate=False)
        logging.info("teachers.csv: %s ta yangi o'qituvchi qo'shildi", n)

    bot = Bot(BOT_TOKEN, default=DefaultBotProperties(parse_mode=ParseMode.HTML))
    dp = Dispatcher(storage=MemoryStorage())
    dp.include_router(admin)   # admin buyruqlari birinchi tekshiriladi
    dp.include_router(router)
    await bot.set_my_commands([
        BotCommand(command="start", description="Botni ishga tushirish"),
        BotCommand(command="cancel", description="Amalni bekor qilish"),
    ])
    try:
        await dp.start_polling(bot)
    finally:
        await db.close()
        await bot.session.close()


if __name__ == "__main__":
    asyncio.run(main())
