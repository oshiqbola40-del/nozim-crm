import asyncio
from html import escape
import logging
import os
import re
import sqlite3
from datetime import date, datetime
from pathlib import Path
from zoneinfo import ZoneInfo
import math

from aiogram import Bot, Dispatcher, F
from aiogram.filters import CommandStart, Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import Message, ReplyKeyboardMarkup, KeyboardButton
from dotenv import load_dotenv
from openpyxl import load_workbook, Workbook

load_dotenv()
TOKEN = os.getenv("BOT_TOKEN", "").strip()
DB_FILE = os.getenv("DB_PATH", "nozim_crm.sqlite3")
if not TOKEN:
    raise RuntimeError("BOT_TOKEN .env faylida yo'q")

logging.basicConfig(level=logging.INFO)
log = logging.getLogger("nozim-crm")
bot = Bot(TOKEN)
dp = Dispatcher()

MENU = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🏢 Kompaniya ochish"), KeyboardButton(text="🏢 Kompaniyalarim")],
        [KeyboardButton(text="➕ Mijoz qo‘shish"), KeyboardButton(text="🔎 Mijoz qidirish")],
        [KeyboardButton(text="📋 Mijozlar"), KeyboardButton(text="📅 Bugungi to‘lovlar")],
        [KeyboardButton(text="⏰ Muddati o‘tganlar"), KeyboardButton(text="📊 Hisobot")],
        [KeyboardButton(text="📥 Excel import"), KeyboardButton(text="📤 Excel eksport")],
        [KeyboardButton(text="👥 Xodimlar"), KeyboardButton(text="❓ Yordam")],
        [KeyboardButton(text="❌ Bekor qilish")],
    ], resize_keyboard=True
)

class CompanyCreate(StatesGroup):
    name = State()

class CustomerCreate(StatesGroup):
    name = State()
    phone = State()
    debt = State()
    due = State()

class Search(StatesGroup):
    query = State()

class Invite(StatesGroup):
    telegram_id = State()

@dp.message(Command("cancel"))
@dp.message(F.text == "❌ Bekor qilish")
async def cancel_state(message: Message, state: FSMContext):
    await state.clear()
    await message.answer("Amal bekor qilindi. Bosh menyudan davom etishingiz mumkin.", reply_markup=MENU)

@dp.message(Command("myid"))
async def show_my_id(message: Message):
    register_user(message)
    await message.answer(f"Telegram ID raqamingiz: <code>{message.from_user.id}</code>\nUni kompaniya egasiga yuboring.", parse_mode="HTML")

def connect():
    c = sqlite3.connect(DB_FILE)
    c.row_factory = sqlite3.Row
    c.execute("PRAGMA foreign_keys=ON")
    return c

def init_db():
    with connect() as c:
        c.executescript("""
        CREATE TABLE IF NOT EXISTS users(
            telegram_id INTEGER PRIMARY KEY,
            full_name TEXT NOT NULL,
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS companies(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            owner_id INTEGER NOT NULL,
            created_at TEXT NOT NULL,
            FOREIGN KEY(owner_id) REFERENCES users(telegram_id)
        );
        CREATE TABLE IF NOT EXISTS memberships(
            company_id INTEGER NOT NULL,
            user_id INTEGER NOT NULL,
            role TEXT NOT NULL CHECK(role IN ('owner','staff')),
            active INTEGER NOT NULL DEFAULT 1,
            joined_at TEXT NOT NULL,
            PRIMARY KEY(company_id,user_id),
            FOREIGN KEY(company_id) REFERENCES companies(id) ON DELETE CASCADE,
            FOREIGN KEY(user_id) REFERENCES users(telegram_id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS customers(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            company_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            phone TEXT NOT NULL,
            debt REAL NOT NULL DEFAULT 0,
            due_date TEXT,
            created_by INTEGER NOT NULL,
            created_at TEXT NOT NULL,
            last_reminded TEXT DEFAULT '',
            FOREIGN KEY(company_id) REFERENCES companies(id) ON DELETE CASCADE
        );
        CREATE INDEX IF NOT EXISTS idx_customers_company ON customers(company_id);
        CREATE INDEX IF NOT EXISTS idx_customers_due ON customers(company_id,due_date);
        CREATE TABLE IF NOT EXISTS reminder_deliveries(
            customer_id INTEGER NOT NULL,
            user_id INTEGER NOT NULL,
            reminder_date TEXT NOT NULL,
            sent_at TEXT NOT NULL,
            PRIMARY KEY(customer_id,user_id,reminder_date),
            FOREIGN KEY(customer_id) REFERENCES customers(id) ON DELETE CASCADE,
            FOREIGN KEY(user_id) REFERENCES users(telegram_id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS audit(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            company_id INTEGER,
            user_id INTEGER,
            action TEXT NOT NULL,
            details TEXT,
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS user_active_company(
            user_id INTEGER PRIMARY KEY,
            company_id INTEGER NOT NULL,
            FOREIGN KEY(user_id) REFERENCES users(telegram_id) ON DELETE CASCADE,
            FOREIGN KEY(company_id) REFERENCES companies(id) ON DELETE CASCADE
        );
        """)

def register_user(message: Message):
    with connect() as c:
        c.execute("""INSERT INTO users(telegram_id,full_name,created_at)
        VALUES(?,?,?) ON CONFLICT(telegram_id) DO UPDATE SET full_name=excluded.full_name""",
        (message.from_user.id, message.from_user.full_name, datetime.now().isoformat(timespec="seconds")))

def memberships(uid):
    with connect() as c:
        return c.execute("""SELECT co.id,co.name,m.role,m.active
        FROM memberships m JOIN companies co ON co.id=m.company_id
        WHERE m.user_id=? AND m.active=1 ORDER BY co.id""", (uid,)).fetchall()

def active_company(uid):
    with connect() as c:
        return c.execute("""SELECT co.id,co.name,m.role,m.active
        FROM user_active_company a
        JOIN companies co ON co.id=a.company_id
        JOIN memberships m ON m.company_id=co.id AND m.user_id=a.user_id
        WHERE a.user_id=? AND m.active=1""", (uid,)).fetchone()

def set_active(uid, company_id):
    with connect() as c:
        ok = c.execute("SELECT 1 FROM memberships WHERE user_id=? AND company_id=? AND active=1",
                       (uid, company_id)).fetchone()
        if not ok:
            return False
        c.execute("""INSERT INTO user_active_company(user_id,company_id) VALUES(?,?)
        ON CONFLICT(user_id) DO UPDATE SET company_id=excluded.company_id""", (uid, company_id))
        return True

def log_action(cid, uid, action, details=""):
    with connect() as c:
        c.execute("INSERT INTO audit(company_id,user_id,action,details,created_at) VALUES(?,?,?,?,?)",
                  (cid, uid, action, details, datetime.now().isoformat(timespec="seconds")))

def role_in(cid, uid):
    with connect() as c:
        r = c.execute("SELECT role FROM memberships WHERE company_id=? AND user_id=? AND active=1",
                      (cid, uid)).fetchone()
        return r["role"] if r else None

async def require_company(message: Message):
    co = active_company(message.from_user.id)
    if not co:
        await message.answer("Avval kompaniya oching yoki sizni kompaniyaga xodim sifatida taklif qilishlarini kuting.\n🏢 Kompaniya ochish tugmasini bosing.")
        return None
    return co

def today_local():
    return datetime.now(ZoneInfo("Asia/Tashkent")).date()

def fmt_money(x):
    return f"{float(x):,.0f}".replace(",", " ")

def late_days(due):
    try:
        return max(0, (today_local() - date.fromisoformat(due)).days) if due else 0
    except ValueError:
        return 0

def customer_card(r):
    n = late_days(r["due_date"])
    if float(r["debt"]) <= 0:
        status = "✅ Qarzi yo‘q"
    else:
        status = f"🔴 {n} kun kechikkan" if n else ("🟡 Bugun to‘laydi" if r["due_date"] == today_local().isoformat() else "🟢 Rejada")
    return (f"👤 <b>{escape(str(r['name']))}</b>\n📞 {escape(str(r['phone']))}\n"
            f"💰 <b>{fmt_money(r['debt'])} so‘m</b>\n📅 {r['due_date'] or 'Belgilanmagan'}\n"
            f"{status}\n🆔 {r['id']}")

async def send_rows(message, rows, title):
    if not rows:
        await message.answer(title + "\n\nMa'lumot topilmadi.")
        return
    await message.answer(f"<b>{escape(str(title))}</b> — {len(rows)} ta", parse_mode="HTML")
    for r in rows:
        await message.answer(customer_card(r), parse_mode="HTML")

def get_rows(cid, condition="", params=(), limit=40):
    with connect() as c:
        return c.execute(f"SELECT * FROM customers WHERE company_id=? {condition} ORDER BY due_date IS NULL,due_date LIMIT ?",
                         (cid, *params, limit)).fetchall()

@dp.message(CommandStart())
async def start(message: Message):
    register_user(message)
    cos = memberships(message.from_user.id)
    if cos and not active_company(message.from_user.id):
        set_active(message.from_user.id, cos[0]["id"])
    await message.answer(
        "Assalomu alaykum! NOZIM CRM'ga xush kelibsiz.\n\n"
        "Bu ko‘p kompaniyali tizim: har bir kompaniyaning mijozlari alohida saqlanadi.\n"
        "Kompaniya oching yoki mavjud kompaniyangizni tanlang.",
        reply_markup=MENU
    )

@dp.message(F.text == "🏢 Kompaniya ochish")
async def company_begin(message: Message, state: FSMContext):
    register_user(message)
    await state.set_state(CompanyCreate.name)
    await message.answer("Kompaniyangiz nomini yuboring:")

@dp.message(CompanyCreate.name)
async def company_save(message: Message, state: FSMContext):
    if not message.text:
        return await message.answer("Kompaniya nomini matn ko‘rinishida yuboring:")
    name = message.text.strip()
    if len(name) < 2 or len(name) > 80:
        return await message.answer("Nom 2–80 belgi bo‘lsin. Qayta kiriting:")
    uid = message.from_user.id
    register_user(message)
    with connect() as c:
        cur = c.execute("INSERT INTO companies(name,owner_id,created_at) VALUES(?,?,?)",
                        (name, uid, datetime.now().isoformat(timespec="seconds")))
        cid = cur.lastrowid
        c.execute("INSERT INTO memberships(company_id,user_id,role,active,joined_at) VALUES(?,?,'owner',1,?)",
                  (cid, uid, datetime.now().isoformat(timespec="seconds")))
        c.execute("""INSERT INTO user_active_company(user_id,company_id) VALUES(?,?)
        ON CONFLICT(user_id) DO UPDATE SET company_id=excluded.company_id""", (uid, cid))
    await state.clear()
    log_action(cid, uid, "company_created", name)
    await message.answer(f"✅ <b>{escape(name)}</b> kompaniyasi yaratildi.\nSiz kompaniya egasisiz.", parse_mode="HTML", reply_markup=MENU)

@dp.message(F.text == "🏢 Kompaniyalarim")
async def company_list(message: Message):
    cos = memberships(message.from_user.id)
    if not cos:
        return await message.answer("Siz hali hech bir kompaniyaga biriktirilmagansiz.")
    active = active_company(message.from_user.id)
    lines = ["🏢 <b>Kompaniyalaringiz</b>"]
    for co in cos:
        mark = "👉 " if active and co["id"] == active["id"] else ""
        lines.append(f"{mark}<b>{escape(str(co['name']))}</b> — ID: <code>{co['id']}</code> ({'Egasi' if co['role']=='owner' else 'Xodim'})")
    lines.append("\nKompaniyani almashtirish: /switch ID")
    await message.answer("\n".join(lines), parse_mode="HTML")

@dp.message(Command("switch"))
async def company_switch(message: Message):
    parts = message.text.split()
    if len(parts) != 2 or not parts[1].isdigit():
        return await message.answer("Foydalanish: /switch KOMPANIYA_ID")
    if set_active(message.from_user.id, int(parts[1])):
        co = active_company(message.from_user.id)
        await message.answer(f"✅ Faol kompaniya: {co['name']}")
    else:
        await message.answer("Bu kompaniyaga kirish huquqingiz yo‘q.")

@dp.message(F.text == "➕ Mijoz qo‘shish")
async def customer_begin(message: Message, state: FSMContext):
    co = await require_company(message)
    if not co: return
    await state.set_state(CustomerCreate.name)
    await message.answer(f"🏢 {co['name']}\nMijoz ism-familiyasini kiriting:")

@dp.message(CustomerCreate.name)
async def customer_name(message: Message, state: FSMContext):
    if not message.text:
        return await message.answer("Mijoz ismini matn ko‘rinishida yuboring:")
    v = message.text.strip()
    if len(v) < 2 or len(v) > 100:
        return await message.answer("Ism 2–100 belgi bo‘lishi kerak.")
    await state.update_data(name=v)
    await state.set_state(CustomerCreate.phone)
    await message.answer("Telefon raqami (+998...):")

@dp.message(CustomerCreate.phone)
async def customer_phone(message: Message, state: FSMContext):
    if not message.text:
        return await message.answer("Telefon raqamini matn ko‘rinishida yuboring:")
    v = re.sub(r"[^\d+]", "", message.text.strip())
    if not 9 <= len(re.sub(r"\D", "", v)) <= 15:
        return await message.answer("Telefon raqami noto‘g‘ri. Qayta kiriting:")
    await state.update_data(phone=v)
    await state.set_state(CustomerCreate.debt)
    await message.answer("Qarzdorlik miqdori (so‘m):")

@dp.message(CustomerCreate.debt)
async def customer_debt(message: Message, state: FSMContext):
    try:
        if not message.text: raise ValueError()
        v = float(message.text.replace(" ", "").replace(",", "."))
        if v < 0 or v != v or v == float("inf"): raise ValueError()
    except ValueError:
        return await message.answer("Musbat son kiriting:")
    await state.update_data(debt=v)
    await state.set_state(CustomerCreate.due)
    await message.answer("To‘lov sanasi YYYY-MM-DD (masalan 2026-12-20):")

@dp.message(CustomerCreate.due)
async def customer_due(message: Message, state: FSMContext):
    try:
        if not message.text: raise ValueError()
        due = date.fromisoformat(message.text.strip()).isoformat()
    except ValueError:
        return await message.answer("Sana formati noto‘g‘ri. YYYY-MM-DD ko‘rinishida kiriting:")
    co = active_company(message.from_user.id)
    if not co:
        await state.clear()
        return await message.answer("Faol kompaniya tanlanmagan. /start bosing.")
    data = await state.get_data()
    with connect() as c:
        cur = c.execute("""INSERT INTO customers(company_id,name,phone,debt,due_date,created_by,created_at)
        VALUES(?,?,?,?,?,?,?)""",
        (co["id"], data["name"], data["phone"], data["debt"], due,
         message.from_user.id, datetime.now().isoformat(timespec="seconds")))
        cid = cur.lastrowid
        row = c.execute("SELECT * FROM customers WHERE id=? AND company_id=?", (cid, co["id"])).fetchone()
    await state.clear()
    log_action(co["id"], message.from_user.id, "customer_added", str(cid))
    await message.answer("✅ Mijoz saqlandi:\n\n" + customer_card(row), parse_mode="HTML")

@dp.message(F.text == "📋 Mijozlar")
async def customers(message: Message):
    co = await require_company(message)
    if not co: return
    await send_rows(message, get_rows(co["id"]), f"📋 {co['name']} — mijozlar")

@dp.message(F.text == "📅 Bugungi to‘lovlar")
async def today_customers(message: Message):
    co = await require_company(message)
    if not co: return
    await send_rows(message, get_rows(co["id"], "AND due_date=? AND debt>0", (today_local().isoformat(),), 100),
                    "📅 Bugun to‘lashi kerak bo‘lganlar")

@dp.message(F.text == "⏰ Muddati o‘tganlar")
async def overdue(message: Message):
    co = await require_company(message)
    if not co: return
    await send_rows(message, get_rows(co["id"], "AND due_date < ? AND debt>0", (today_local().isoformat(),), 100),
                    "⏰ Muddati o‘tgan mijozlar")

@dp.message(F.text == "🔎 Mijoz qidirish")
async def search_begin(message: Message, state: FSMContext):
    if not await require_company(message): return
    await state.set_state(Search.query)
    await message.answer("Mijoz ismi yoki telefonini kiriting:")

@dp.message(Search.query)
async def search_run(message: Message, state: FSMContext):
    co = active_company(message.from_user.id)
    if not co:
        await state.clear()
        return await message.answer("Faol kompaniya tanlanmagan.")
    if not message.text:
        await state.clear()
        return await message.answer("Qidiruv uchun ism yoki telefon raqamini yuboring.")
    q = message.text.strip()
    with connect() as c:
        rows = c.execute("""SELECT * FROM customers WHERE company_id=?
        AND (name LIKE ? OR phone LIKE ?) ORDER BY id DESC LIMIT 30""",
        (co["id"], f"%{q}%", f"%{q}%")).fetchall()
    await state.clear()
    await send_rows(message, rows, f"🔎 {co['name']} — qidiruv")

@dp.message(F.text == "📊 Hisobot")
async def report(message: Message):
    co = await require_company(message)
    if not co: return
    with connect() as c:
        total = c.execute("SELECT COUNT(*) n,COALESCE(SUM(debt),0) s FROM customers WHERE company_id=?", (co["id"],)).fetchone()
        late = c.execute("SELECT COUNT(*) n,COALESCE(SUM(debt),0) s FROM customers WHERE company_id=? AND due_date<? AND debt>0",
                         (co["id"], today_local().isoformat())).fetchone()
        td = c.execute("SELECT COUNT(*) n,COALESCE(SUM(debt),0) s FROM customers WHERE company_id=? AND due_date=? AND debt>0",
                       (co["id"], today_local().isoformat())).fetchone()
    await message.answer(
        f"📊 <b>{escape(str(co['name']))} hisoboti</b>\n\n👥 Mijozlar: {total['n']}\n"
        f"💰 Jami qarz: {fmt_money(total['s'])} so‘m\n"
        f"🔴 Muddati o‘tgan: {late['n']} ta / {fmt_money(late['s'])} so‘m\n"
        f"📅 Bugun to‘laydi: {td['n']} ta / {fmt_money(td['s'])} so‘m",
        parse_mode="HTML")

@dp.message(F.text == "👥 Xodimlar")
async def staff_menu(message: Message):
    co = await require_company(message)
    if not co: return
    if co["role"] != "owner":
        return await message.answer("Xodimlarni faqat kompaniya egasi boshqaradi.")
    with connect() as c:
        rows = c.execute("""SELECT u.telegram_id,u.full_name,m.role,m.active
        FROM memberships m JOIN users u ON u.telegram_id=m.user_id
        WHERE m.company_id=? ORDER BY m.role DESC""", (co["id"],)).fetchall()
    lines = [f"👥 <b>{escape(str(co['name']))} xodimlari</b>"]
    for r in rows:
        lines.append(f"• {escape(str(r['full_name']))} — ID <code>{r['telegram_id']}</code> — {r['role']} — {'faol' if r['active'] else 'bloklangan'}")
    lines.append("\nXodim qo‘shish: /invite TELEGRAM_ID\nXodimni chiqarish: /remove TELEGRAM_ID")
    await message.answer("\n".join(lines), parse_mode="HTML")

@dp.message(Command("invite"))
async def invite_staff(message: Message):
    co = await require_company(message)
    if not co: return
    if co["role"] != "owner":
        return await message.answer("Faqat kompaniya egasi xodim taklif qila oladi.")
    p = message.text.split()
    if len(p) != 2 or not p[1].isdigit():
        return await message.answer("Foydalanish: /invite TELEGRAM_ID\nXodim avval botga /start yuborishi kerak.")
    uid = int(p[1])
    if uid == message.from_user.id:
        return await message.answer("Siz allaqachon ushbu kompaniya egasisiz.")
    with connect() as c:
        user = c.execute("SELECT telegram_id FROM users WHERE telegram_id=?", (uid,)).fetchone()
        if not user:
            return await message.answer("Foydalanuvchi avval botga /start yuborsin.")
        c.execute("""INSERT INTO memberships(company_id,user_id,role,active,joined_at)
        VALUES(?,?,'staff',1,?) ON CONFLICT(company_id,user_id) DO UPDATE SET role='staff',active=1""",
        (co["id"], uid, datetime.now().isoformat(timespec="seconds")))
    log_action(co["id"], message.from_user.id, "staff_invited", str(uid))
    await message.answer("✅ Xodim kompaniyaga qo‘shildi.")
    try:
        await bot.send_message(uid, f"✅ Siz <b>{escape(str(co['name']))}</b> kompaniyasiga xodim sifatida qo‘shildingiz.\n/start bosing.", parse_mode="HTML")
    except Exception:
        pass

@dp.message(Command("remove"))
async def remove_staff(message: Message):
    co = await require_company(message)
    if not co: return
    if co["role"] != "owner":
        return await message.answer("Faqat kompaniya egasi xodimni chiqarishi mumkin.")
    p = message.text.split()
    if len(p) != 2 or not p[1].isdigit():
        return await message.answer("Foydalanish: /remove TELEGRAM_ID")
    uid = int(p[1])
    if uid == message.from_user.id:
        return await message.answer("Kompaniya egasi o‘zini o‘zi chiqara olmaydi.")
    with connect() as c:
        c.execute("UPDATE memberships SET active=0 WHERE company_id=? AND user_id=? AND role='staff'",
                  (co["id"], uid))
    log_action(co["id"], message.from_user.id, "staff_removed", str(uid))
    await message.answer("Xodim ruxsati ushbu kompaniya uchun bekor qilindi.")

@dp.message(F.text == "📥 Excel import")
async def import_help(message: Message):
    co = await require_company(message)
    if not co: return
    if co["role"] != "owner":
        return await message.answer("Excel import faqat kompaniya egasiga ruxsat etilgan.")
    await message.answer("Excel .xlsx faylni shu chatga yuboring.\nUstunlar: Ism | Telefon | Qarzi | To‘lov muddati\nSana: YYYY-MM-DD")

@dp.message(F.document)
async def import_excel(message: Message):
    co = await require_company(message)
    if not co: return
    if co["role"] != "owner":
        return await message.answer("Excel import faqat kompaniya egasiga ruxsat etilgan.")
    doc = message.document
    if not doc.file_name.lower().endswith(".xlsx"):
        return await message.answer("Faqat .xlsx fayl qabul qilinadi.")
    if doc.file_size and doc.file_size > 10 * 1024 * 1024:
        return await message.answer("Fayl 10 MB dan kichik bo‘lishi kerak.")
    path = Path(f"import_{message.from_user.id}_{doc.file_unique_id}.xlsx")
    try:
        await bot.download(doc, destination=path)
        wb = load_workbook(path, data_only=True, read_only=True)
        ws = wb.active
        it = ws.iter_rows(values_only=True)
        headers = [re.sub(r"[\s_\-’'‘ʻʼ]+", "", str(x or "").lower()) for x in next(it, [])]
        def idx(names):
            return next((i for i,h in enumerate(headers) if h in names), None)
        ni=idx({"ism","fio","mijoz","name","fullname"})
        pi=idx({"telefon","tel","phone","telefonraqam"})
        di=idx({"qarzi","qarzdorlik","summa","debt","balance"})
        ti=idx({"tolovmuddati","tolovsanasi","muddat","sana","duedate","tolovsana"})
        if None in (ni,pi,di,ti):
            return await message.answer("Ustunlar aniqlanmadi. Kerakli ustunlar: Ism, Telefon, Qarzi, To‘lov muddati.")
        added=skipped=0
        with connect() as c:
            for row in it:
                try:
                    if row[ni] is None or row[pi] is None or row[di] is None or row[ti] is None:
                        raise ValueError("empty required cell")
                    name=str(row[ni]).strip()
                    phone_raw=row[pi]
                    phone=str(int(phone_raw)) if isinstance(phone_raw, float) and phone_raw.is_integer() else str(phone_raw).strip()
                    debt=float(str(row[di]).replace(" ","").replace(",","."))
                    if not math.isfinite(debt):
                        raise ValueError("invalid debt")
                    raw=row[ti]
                    due=raw.date().isoformat() if isinstance(raw,datetime) else (raw.isoformat() if isinstance(raw,date) else str(raw).strip()[:10])
                    date.fromisoformat(due)
                    if not name or not phone or debt<0 or len(name)>100 or len(phone)>30: raise ValueError()
                    dup=c.execute("SELECT id FROM customers WHERE company_id=? AND name=? AND phone=?",
                                  (co["id"],name,phone)).fetchone()
                    if dup:
                        skipped+=1
                    else:
                        c.execute("""INSERT INTO customers(company_id,name,phone,debt,due_date,created_by,created_at)
                        VALUES(?,?,?,?,?,?,?)""",
                        (co["id"],name,phone,debt,due,message.from_user.id,datetime.now().isoformat(timespec="seconds")))
                        added+=1
                except Exception:
                    skipped+=1
        log_action(co["id"],message.from_user.id,"excel_import",f"added={added},skipped={skipped}")
        await message.answer(f"✅ Import tugadi.\nQo‘shildi: {added}\nO‘tkazildi: {skipped}")
    except Exception:
        log.exception("Excel import failed")
        await message.answer("Excel faylni o‘qib bo‘lmadi. Ustunlar va formatni tekshiring.")
    finally:
        path.unlink(missing_ok=True)

@dp.message(F.text == "📤 Excel eksport")
async def export_excel(message: Message):
    co = await require_company(message)
    if not co: return
    if co["role"] != "owner":
        return await message.answer("Excel eksport faqat kompaniya egasiga ruxsat etilgan.")
    with connect() as c:
        rows=c.execute("SELECT * FROM customers WHERE company_id=? ORDER BY id",(co["id"],)).fetchall()
    out=Path(f"export_{co['id']}_{message.from_user.id}.xlsx")
    wb=Workbook(); ws=wb.active; ws.title="Mijozlar"
    ws.append(["ID","Ism","Telefon","Qarzi","To‘lov muddati","Kechikkan kun"])
    for r in rows:
        ws.append([r["id"],r["name"],r["phone"],r["debt"],r["due_date"],late_days(r["due_date"])])
    wb.save(out)
    from aiogram.types import FSInputFile
    try:
        await message.answer_document(FSInputFile(out),caption=f"{co['name']} mijozlar bazasi")
    finally:
        out.unlink(missing_ok=True)

@dp.message(F.text == "❓ Yordam")
async def help_cmd(message: Message):
    await message.answer(
        "NOZIM CRM qo‘llanmasi:\n\n"
        "1) Kompaniya oching.\n2) Mijozlarni kiriting.\n3) Xodim botga /start yuborsin.\n"
        "4) Xodim /myid buyrug‘i bilan Telegram ID sini oladi.\n"
        "5) Kompaniya egasi /invite TELEGRAM_ID bilan xodim qo‘shadi.\n"
        "6) Bir nechta kompaniyangiz bo‘lsa /switch KOMPANIYA_ID bilan almashtirasiz.\n"
        "Bekor qilish: /cancel yoki ❌ Bekor qilish tugmasi\n\n"
        "Har bir kompaniyaning ma'lumotlari alohida saqlanadi."
    )

async def reminder_worker():
    while True:
        try:
            today = today_local().isoformat()
            with connect() as c:
                due_rows = c.execute(
                    "SELECT * FROM customers WHERE debt>0 AND due_date IS NOT NULL AND due_date<=?",
                    (today,)
                ).fetchall()
                pending = []
                for r in due_rows:
                    members = c.execute(
                        "SELECT user_id FROM memberships WHERE company_id=? AND active=1",
                        (r["company_id"],)
                    ).fetchall()
                    for m in members:
                        sent = c.execute(
                            "SELECT 1 FROM reminder_deliveries WHERE customer_id=? AND user_id=? AND reminder_date=?",
                            (r["id"], m["user_id"], today)
                        ).fetchone()
                        if not sent:
                            pending.append((dict(r), m["user_id"]))
            # Network calls happen outside database transactions; failed sends are retried.
            for r, uid in pending:
                late = late_days(r["due_date"])
                label = f"{late} kun kechikkan" if late else "bugun to‘lashi kerak"
                msg = (f"🔔 <b>To‘lov eslatmasi</b>\n"
                       f"👤 {escape(str(r['name']))}\n"
                       f"📞 {escape(str(r['phone']))}\n"
                       f"💰 {fmt_money(r['debt'])} so‘m\n"
                       f"📅 {escape(str(r['due_date']))}\n⚠️ {label}")
                try:
                    await bot.send_message(uid, msg, parse_mode="HTML")
                    with connect() as c:
                        c.execute(
                            "INSERT OR IGNORE INTO reminder_deliveries(customer_id,user_id,reminder_date,sent_at) VALUES(?,?,?,?)",
                            (r["id"], uid, today, datetime.now().isoformat(timespec="seconds"))
                        )
                except Exception:
                    log.warning("Reminder send failed customer=%s user=%s", r["id"], uid)
        except Exception:
            log.exception("Reminder worker error")
        await asyncio.sleep(300)

async def main():
    init_db()
    asyncio.create_task(reminder_worker())
    log.info("NOZIM CRM multi-company bot started")
    await dp.start_polling(bot)

if __name__=="__main__":
    asyncio.run(main())
