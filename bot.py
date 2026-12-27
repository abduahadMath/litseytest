"""Litsey uchun test bot: natijalar guruhga biriktirilgan o'qituvchiga boradi (aiogram 3)."""
import asyncio
import io
import os
import re
import secrets
import sqlite3
from datetime import datetime, timedelta, timezone
from pathlib import Path

from aiogram import Bot, Dispatcher, F, Router
from aiogram.filters import Command, CommandObject, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    BotCommand, BotCommandScopeChat, BufferedInputFile, KeyboardButton, Message,
    ReplyKeyboardMarkup, ReplyKeyboardRemove,
)
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

PAPKA = Path(__file__).resolve().parent
load_dotenv(PAPKA / "sozlamalar.env")

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
ADMINLAR = {int(x) for x in re.findall(r"\d+", os.getenv("ADMIN_ID", ""))}
TOSHKENT = timezone(timedelta(hours=5))

# ---------- Ma'lumotlar bazasi ----------
db = sqlite3.connect(os.getenv("BAZA", str(PAPKA / "litsey.db")))
db.row_factory = sqlite3.Row
db.executescript("""
CREATE TABLE IF NOT EXISTS testlar (
    kod TEXT PRIMARY KEY, nomi TEXT NOT NULL, javoblar TEXT NOT NULL,
    egasi INTEGER NOT NULL, ochiq INTEGER NOT NULL DEFAULT 1, vaqt TEXT NOT NULL,
    tugash TEXT
);
CREATE TABLE IF NOT EXISTS natijalar (
    kod TEXT NOT NULL, user_id INTEGER NOT NULL, ism TEXT NOT NULL,
    guruh TEXT NOT NULL, javoblar TEXT NOT NULL, ball INTEGER NOT NULL, vaqt TEXT NOT NULL,
    PRIMARY KEY (kod, user_id)
);
CREATE TABLE IF NOT EXISTS guruhlar (nomi TEXT PRIMARY KEY);
CREATE TABLE IF NOT EXISTS biriktirish (
    guruh TEXT NOT NULL, user_id INTEGER NOT NULL, PRIMARY KEY (guruh, user_id)
);
CREATE TABLE IF NOT EXISTS takliflar (token TEXT PRIMARY KEY, guruhlar TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS xabarsiz (user_id INTEGER PRIMARY KEY);
CREATE TABLE IF NOT EXISTS oquvchilar (user_id INTEGER PRIMARY KEY, ism TEXT NOT NULL);
""")


def hozir():
    return datetime.now(TOSHKENT).strftime("%Y-%m-%d %H:%M:%S")


def test_ol(kod):
    return db.execute("SELECT * FROM testlar WHERE kod = ?", (kod,)).fetchone()


LOTIN = str.maketrans("АВСЕНКМОРТХ", "ABCEHKMOPTX")


def guruh_nomi(matn):
    """'10 - а' (kirill bo'lsa ham) -> '10-A'"""
    return re.sub(r"\s+", "", matn).upper().translate(LOTIN)


def guruhlar_ol():
    return [g["nomi"] for g in db.execute("SELECT nomi FROM guruhlar ORDER BY nomi")]


def guruhlarim(user_id):
    return [g["guruh"] for g in db.execute(
        "SELECT guruh FROM biriktirish WHERE user_id = ? ORDER BY guruh", (user_id,))]


def ochiqmi(test):
    return bool(test["ochiq"]) and (not test["tugash"] or hozir() < test["tugash"])


def vaqt_korinishi(vaqt):
    return datetime.strptime(vaqt, "%Y-%m-%d %H:%M:%S").strftime("%d.%m.%Y %H:%M")


def natija_ol(kod, user_id):
    return db.execute(
        "SELECT * FROM natijalar WHERE kod = ? AND user_id = ?", (kod, user_id)
    ).fetchone()


def ism_ol(user_id):
    q = db.execute("SELECT ism FROM oquvchilar WHERE user_id = ?", (user_id,)).fetchone()
    return q["ism"] if q else None


def test_yarat(nomi, javoblar, egasi):
    while True:
        kod = str(secrets.randbelow(900000) + 100000)
        if not test_ol(kod):
            break
    with db:
        db.execute(
            "INSERT INTO testlar (kod, nomi, javoblar, egasi, vaqt) VALUES (?, ?, ?, ?, ?)",
            (kod, nomi, javoblar, egasi, hozir()),
        )
    return kod


# ---------- Javoblarni o'qish ----------
KIRILL = str.maketrans("абсдех", "abcdex")


def javob_oqi(matn, soni=None):
    """'abcd' yoki '1a2b3c' ko'rinishini 'abcd' ga keltiradi.

    x = javob berilmagan savol. soni berilsa (o'quvchi), uzunlik tekshiriladi.
    Xato bo'lsa, tushuntirish bilan ValueError beradi.
    """
    t = re.sub(r"[\s,.;:)(\-]+", "", matn.lower().translate(KIRILL))
    if re.fullmatch(r"(\d+[a-hx])+", t):
        juftlar = [(int(n), h) for n, h in re.findall(r"(\d+)([a-hx])", t)]
        lugat = dict(juftlar)
        if len(lugat) != len(juftlar):
            raise ValueError("Bitta savol raqami ikki marta yozilgan.")
        oxiri = soni or len(juftlar)
        if min(lugat) < 1 or max(lugat) > oxiri:
            raise ValueError(f"Savol raqamlari 1 dan {oxiri} gacha, ketma-ket bo'lishi kerak.")
        natija = "".join(lugat.get(i, "x") for i in range(1, oxiri + 1))
    elif re.fullmatch(r"[a-hx]+", t):
        natija = t
    else:
        raise ValueError("Javoblarni tushunmadim. Faqat lotincha A–H harflarini ishlating.")
    if soni and len(natija) != soni:
        raise ValueError(f"Testda {soni} ta savol bor, siz {len(natija)} ta javob yubordingiz.")
    if not soni and "x" in natija:
        raise ValueError("To'g'ri javoblar orasida bo'sh savol bo'lmasligi kerak.")
    return natija


def raqamli(javoblar):
    return "  ".join(f"{i}-{h.upper()}" for i, h in enumerate(javoblar, 1))


def natija_matni(test, natija):
    togri, berilgan = test["javoblar"], natija["javoblar"]
    soni, ball = len(togri), natija["ball"]
    xato = [str(i) for i, (a, b) in enumerate(zip(togri, berilgan), 1) if a != b and b != "x"]
    bosh = [str(i) for i, b in enumerate(berilgan, 1) if b == "x"]
    q = [
        f"📊 {test['nomi']}",
        f"👤 {natija['ism']} ({natija['guruh']}-guruh)",
        "",
        f"✅ To'g'ri: {ball} / {soni} ({ball * 100 / soni:.0f}%)",
    ]
    if xato:
        q.append(f"❌ Xato savollar: {', '.join(xato)}")
    if bosh:
        q.append(f"⬜ Javobsiz savollar: {', '.join(bosh)}")
    if ochiqmi(test):
        q += ["", "To'g'ri javoblar test yopilgach ko'rinadi: o'shanda kodni qayta yuboring."]
    else:
        q += ["", "To'g'ri javoblar:", raqamli(togri)]
    return "\n".join(q)


async def uzun_yubor(message, matn):
    """Telegram chegarasi (4096 belgi) sababli uzun matnni bo'lib yuboradi."""
    qism = ""
    for qator in matn.split("\n"):
        if len(qism) + len(qator) > 3800:
            await message.answer(qism)
            qism = ""
        qism += qator + "\n"
    if qism.strip():
        await message.answer(qism)


# ---------- Bot ----------
class Yangi(StatesGroup):
    nomi = State()
    javoblar = State()


class Topshirish(StatesGroup):
    ism = State()
    guruh = State()
    javoblar = State()


router = Router()
router.message.filter(F.chat.type == "private")  # guruhda bot jim turadi


def admin(message: Message):
    return message.from_user.id in ADMINLAR


def oqituvchi(message: Message):
    return admin(message) or bool(guruhlarim(message.from_user.id))


async def oqituvchi_filtr(message: Message):
    # async bo'lishi shart: aiogram oddiy filtrni boshqa oqimda ishlatadi, SQLite esa bunga ruxsat bermaydi
    return oqituvchi(message)


OQUVCHI_YORDAM = (
    "Assalomu alaykum! O'qituvchingiz bergan 6 xonali test kodini yuboring.\n\n"
    "/ism – ism-familiyani o'zgartirish\n"
    "/bekor – boshlangan amalni bekor qilish"
)
OQITUVCHI_YORDAM = (
    "👨‍🏫 O'qituvchi buyruqlari:\n\n"
    "/yangi – yangi test qo'shib, kod olish\n"
    "/testlar – testlar ro'yxati\n"
    "/natijalar 123456 – natijalar\n"
    "/natijalar 123456 101 – faqat 101-guruh natijalari\n"
    "/excel 123456 – natijalar Excel faylda\n"
    "/vaqt 123456 60 – test 60 daqiqadan keyin yopiladi\n"
    "/yopish 123456 – testni hozir yopish\n"
    "/ochish 123456 – testni qayta ochish\n"
    "/guruhlar – guruhlarim\n"
    "/xabar – har bir natija haqidagi xabarni o'chirish yoki yoqish\n"
    "/ism – ism-familiyani o'zgartirish\n"
    "/bekor – boshlangan amalni bekor qilish"
)
ADMIN_YORDAM = (
    "\n\n🔑 Admin buyruqlari:\n\n"
    "/guruh 101 102 – guruh qo'shish va o'qituvchi uchun havola olish\n"
    "/ajrat 101 123456789 – o'qituvchini guruhdan ajratish\n"
    "/guruh_ochir 101 – guruhni o'chirish"
)


def yordam(message):
    if admin(message):
        return OQITUVCHI_YORDAM + ADMIN_YORDAM
    return OQITUVCHI_YORDAM if oqituvchi(message) else OQUVCHI_YORDAM


OQUVCHI_MENYU = [
    BotCommand(command="start", description="Yordam"),
    BotCommand(command="ism", description="Ism-familiyani o'zgartirish"),
    BotCommand(command="bekor", description="Bekor qilish"),
]
OQITUVCHI_MENYU = [
    BotCommand(command="yangi", description="Yangi test qo'shish"),
    BotCommand(command="testlar", description="Testlar va kodlari"),
    BotCommand(command="guruhlar", description="Guruhlar"),
    BotCommand(command="xabar", description="Natija xabarlarini o'chirish/yoqish"),
] + OQUVCHI_MENYU


async def menyu_ber(bot, user_id):
    try:
        await bot.set_my_commands(OQITUVCHI_MENYU, scope=BotCommandScopeChat(chat_id=user_id))
    except Exception:  # menyu chiqmasa ham bot ishlayveradi
        pass


async def javob_sora(message, state, test, guruh):
    await state.set_state(Topshirish.javoblar)
    await state.update_data(kod=test["kod"], guruh=guruh)
    muddat = f"⏰ Tugash vaqti: {vaqt_korinishi(test['tugash'])}\n" if test["tugash"] else ""
    await message.answer(
        f"📝 {test['nomi']}\nSavollar soni: {len(test['javoblar'])}\n{muddat}\n"
        "Javoblaringizni bitta xabarda yuboring. Masalan:\n"
        "abcdab  yoki  1a 2b 3c\n\n"
        "Javobini bilmagan savolingizga x yozing.\n"
        "⚠️ Faqat bir marta topshirish mumkin.",
        reply_markup=ReplyKeyboardRemove(),
    )


async def kod_qabul(message, state, kod):
    await state.clear()
    test = test_ol(kod)
    if not test:
        return await message.answer("❗ Bunday kodli test topilmadi. Kodni tekshirib, qayta yuboring.")
    eski = natija_ol(kod, message.from_user.id)
    if eski:
        return await uzun_yubor(message, natija_matni(test, eski))
    if not ochiqmi(test):
        return await message.answer("🔒 Bu test yopilgan, javoblar qabul qilinmaydi.")
    if not ism_ol(message.from_user.id):
        await state.set_state(Topshirish.ism)
        await state.update_data(kod=kod)
        return await message.answer("Ism va familiyangizni yozing:")
    guruhlar = guruhlar_ol()
    if not guruhlar:
        return await message.answer("Hali guruhlar kiritilmagan. O'qituvchingizga ayting.")
    await state.set_state(Topshirish.guruh)
    await state.update_data(kod=kod)
    tugmalar = [KeyboardButton(text=g) for g in guruhlar[:200]]
    await message.answer(
        "Guruhingiz raqamini tanlang yoki yozing:",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[tugmalar[i:i + 3] for i in range(0, len(tugmalar), 3)], resize_keyboard=True
        ),
    )


async def taklif_qabul(message, state, token):
    """O'qituvchi admin bergan havolani ochdi. Havola bir marta ishlaydi."""
    await state.clear()
    uid = message.from_user.id
    t = db.execute("SELECT * FROM takliflar WHERE token = ?", (token,)).fetchone()
    if not t:
        return await message.answer("❗ Bu havola ishlatilgan yoki noto'g'ri. Admindan yangisini so'rang.")
    if not ism_ol(uid):
        await state.set_state(Topshirish.ism)
        await state.update_data(taklif=token)
        return await message.answer("Assalomu alaykum! Ism va familiyangizni yozing:")
    bor = set(guruhlar_ol())
    guruhlar = [g for g in t["guruhlar"].split() if g in bor]
    with db:
        db.executemany("INSERT OR IGNORE INTO biriktirish VALUES (?, ?)", [(g, uid) for g in guruhlar])
        db.execute("DELETE FROM takliflar WHERE token = ?", (token,))
    if not guruhlar:
        return await message.answer("❗ Bu guruhlar o'chirilgan. Admindan yangi havola so'rang.")
    await message.answer(
        f"✅ {ism_ol(uid)}, siz quyidagi guruhlarga biriktirildingiz: {', '.join(guruhlar)}\n\n"
        "Shu guruh o'quvchilari test topshirganda natijasi sizga keladi.\n\n" + yordam(message)
    )
    await menyu_ber(message.bot, uid)
    for a in ADMINLAR - {uid}:
        await yubor(message.bot, a, f"👨‍🏫 {ism_ol(uid)} biriktirildi: {', '.join(guruhlar)}")


async def yubor(bot, user_id, matn):
    try:
        await bot.send_message(user_id, matn)
    except Exception as xato:  # masalan, o'qituvchi botni bloklagan
        print(f"{user_id} ga xabar bormadi: {xato}")


@router.message(CommandStart())
async def start(message: Message, command: CommandObject, state: FSMContext):
    await state.clear()
    if command.args and re.fullmatch(r"\d{6}", command.args):
        return await kod_qabul(message, state, command.args)
    if command.args and command.args.startswith("t_"):
        return await taklif_qabul(message, state, command.args)
    await message.answer(yordam(message), reply_markup=ReplyKeyboardRemove())


@router.message(Command("id"))
async def id_ber(message: Message):
    await message.answer(f"Sizning ID raqamingiz: {message.from_user.id}")


@router.message(Command("bekor"))
async def bekor(message: Message, state: FSMContext):
    await state.clear()
    await message.answer("Bekor qilindi.", reply_markup=ReplyKeyboardRemove())


@router.message(Command("ism"))
async def ism_almashtir(message: Message, state: FSMContext):
    await state.clear()
    await state.set_state(Topshirish.ism)
    await message.answer("Ism va familiyangizni yozing:")


# ----- O'qituvchi -----
@router.message(Command("yangi"), oqituvchi_filtr)
async def yangi(message: Message, state: FSMContext):
    await state.clear()
    await state.set_state(Yangi.nomi)
    await message.answer("Test nomini yozing (masalan: Matematika, 5-mavzu):")


@router.message(Command("testlar"), oqituvchi_filtr)
async def testlar(message: Message):
    uid = message.from_user.id
    qatorlar = db.execute(
        "SELECT t.*, (SELECT COUNT(*) FROM natijalar n WHERE n.kod = t.kod) AS topshirgan "
        "FROM testlar t WHERE ? OR egasi = ? OR kod IN (SELECT n.kod FROM natijalar n "
        "JOIN biriktirish b ON b.guruh = n.guruh WHERE b.user_id = ?) ORDER BY vaqt DESC LIMIT 50",
        (admin(message), uid, uid),
    ).fetchall()
    if not qatorlar:
        return await message.answer("Hali test yo'q. /yangi buyrug'i bilan qo'shing.")
    await uzun_yubor(message, "\n".join(
        f"{'🟢' if ochiqmi(t) else '🔒'} {t['kod']} – {t['nomi']} "
        f"({len(t['javoblar'])} savol, {t['topshirgan']} kishi topshirgan)"
        for t in qatorlar
    ))


async def oz_testi(message, command):
    """Buyruqdagi kod bo'yicha shu o'qituvchining testini topadi."""
    kod = (command.args or "").strip()
    if not kod:
        await message.answer(f"Kodni ham yozing. Masalan: /{command.command} 123456")
        return None
    test = test_ol(kod)
    if not test or not (admin(message) or test["egasi"] == message.from_user.id):
        await message.answer("❗ Sizda bunday kodli test topilmadi.")
        return None
    return test


async def natija_qatorlari(message, command):
    """(test, qatorlar): admin va test egasi hammasini, boshqalar faqat o'z guruhlarini ko'radi."""
    kod, _, guruh = (command.args or "").strip().partition(" ")
    guruh, uid = guruh_nomi(guruh), message.from_user.id
    if not kod:
        await message.answer(f"Kodni ham yozing. Masalan: /{command.command} 123456")
        return None, None
    test = test_ol(kod)
    qatorlar = db.execute(
        "SELECT * FROM natijalar WHERE kod = ? ORDER BY guruh, ball DESC, vaqt", (kod,)
    ).fetchall() if test else []
    if not (admin(message) or test and test["egasi"] == uid):
        meniki = set(guruhlarim(uid))
        qatorlar = [n for n in qatorlar if n["guruh"] in meniki]
    if guruh:
        qatorlar = [n for n in qatorlar if n["guruh"] == guruh]
    if not test:
        await message.answer("❗ Bunday kodli test topilmadi.")
    elif not qatorlar:
        await message.answer("Bu test bo'yicha sizga tegishli natija hali yo'q.")
    return test, qatorlar


@router.message(Command("natijalar"), oqituvchi_filtr)
async def natijalar(message: Message, command: CommandObject):
    test, qatorlar = await natija_qatorlari(message, command)
    if not qatorlar:
        return
    soni = len(test["javoblar"])
    matn = [f"📊 {test['nomi']} ({test['kod']})", f"Topshirdi: {len(qatorlar)} kishi"]
    for g in sorted({n["guruh"] for n in qatorlar}):
        guruhdagi = [n for n in qatorlar if n["guruh"] == g]
        ortacha = sum(n["ball"] for n in guruhdagi) / len(guruhdagi)
        matn += ["", f"👥 {g}-guruh: {len(guruhdagi)} kishi, o'rtacha {ortacha:.1f} / {soni}"]
        matn += [f"{i}. {n['ism']} – {n['ball']}/{soni} ({n['ball'] * 100 / soni:.0f}%)"
                 for i, n in enumerate(guruhdagi, 1)]
    await uzun_yubor(message, "\n".join(matn))


def excel_yarat(test, qatorlar):
    kalit = test["javoblar"]
    wb = Workbook()
    ws = wb.active
    ws.title = "Natijalar"
    ws.append(["№", "Ism-familiya", "Guruh", "To'g'ri", "Jami", "Foiz", "Topshirgan vaqti", *range(1, len(kalit) + 1)])
    ws.append(["", "To'g'ri javoblar", "", "", len(kalit), "", "", *kalit.upper()])
    yashil, qizil = PatternFill("solid", fgColor="D9EAD3"), PatternFill("solid", fgColor="F4CCCC")
    for i, n in enumerate(qatorlar, 1):
        ws.append([i, None, n["guruh"], n["ball"], len(kalit), n["ball"] / len(kalit), vaqt_korinishi(n["vaqt"]),
                   *("–" if h == "x" else h.upper() for h in n["javoblar"])])
        q = ws.max_row
        ism = ws.cell(q, 2, n["ism"])
        ism.data_type = "s"  # "=" bilan boshlangan ism formula bo'lib qolmasin
        ws.cell(q, 6).number_format = "0%"
        for j, h in enumerate(n["javoblar"]):
            ws.cell(q, 8 + j).fill = yashil if h == kalit[j] else qizil
    ws.append(["", "Savolni to'g'ri topganlar"])
    for j in range(len(kalit)):
        c = ws.cell(ws.max_row, 8 + j, sum(n["javoblar"][j] == kalit[j] for n in qatorlar) / len(qatorlar))
        c.number_format = "0%"
    for q in (1, 2, ws.max_row):
        for c in ws[q]:
            c.font = Font(bold=True)
    for qator in ws.iter_rows(min_col=3):
        for c in qator:
            c.alignment = Alignment(horizontal="center")
    for u, en in zip("ABCDEFG", (5, 30, 10, 9, 7, 8, 18)):
        ws.column_dimensions[u].width = en
    for j in range(len(kalit)):
        ws.column_dimensions[get_column_letter(8 + j)].width = 6
    ws.freeze_panes = "C3"
    fayl = io.BytesIO()
    wb.save(fayl)
    return fayl.getvalue()


@router.message(Command("excel"), oqituvchi_filtr)
async def excel(message: Message, command: CommandObject):
    test, qatorlar = await natija_qatorlari(message, command)
    if not qatorlar:
        return
    await message.answer_document(
        BufferedInputFile(excel_yarat(test, qatorlar), f"natijalar_{test['kod']}.xlsx"),
        caption=f"📊 {test['nomi']} – {len(qatorlar)} kishi",
    )


def vaqt_oqi(matn):
    """'60' (daqiqa), '18:00' yoki '26.12 18:00' ni tugash vaqtiga aylantiradi."""
    endi = datetime.now(TOSHKENT).replace(tzinfo=None)
    if re.fullmatch(r"\d{1,5}", matn):
        return endi + timedelta(minutes=int(matn))
    m = re.fullmatch(r"(?:(\d{1,2})\.(\d{1,2})(?:\.(\d{4}))?\s+)?(\d{1,2}):(\d{2})", matn)
    if not m:
        raise ValueError
    kun, oy, yil, soat, daqiqa = (int(x) if x else None for x in m.groups())
    t = datetime(yil or endi.year, oy or endi.month, kun or endi.day, soat, daqiqa)
    if t <= endi and kun and not yil:  # dekabrda yanvar sanasi yozilsa
        t = t.replace(year=endi.year + 1)
    if t <= endi:
        raise ValueError
    return t


@router.message(Command("vaqt"), oqituvchi_filtr)
async def vaqt(message: Message, command: CommandObject):
    kod, _, qolgan = (command.args or "").strip().partition(" ")
    qolgan = qolgan.strip()
    if not kod or not qolgan:
        return await message.answer(
            "Kod va vaqtni yozing. Masalan:\n\n"
            "/vaqt 123456 60 – 60 daqiqadan keyin yopiladi\n"
            "/vaqt 123456 18:00 – bugun 18:00 da yopiladi\n"
            "/vaqt 123456 26.12 18:00 – shu kuni yopiladi\n"
            "/vaqt 123456 0 – vaqt chegarasini olib tashlash"
        )
    test = test_ol(kod)
    if not test or not (admin(message) or test["egasi"] == message.from_user.id):
        return await message.answer("❗ Sizda bunday kodli test topilmadi.")
    if qolgan == "0":
        tugash = None
    else:
        try:
            tugash = vaqt_oqi(qolgan).strftime("%Y-%m-%d %H:%M:%S")
        except ValueError:
            return await message.answer("❗ Vaqt noto'g'ri yoki o'tib ketgan. Namunalar: /vaqt")
    with db:
        db.execute("UPDATE testlar SET tugash = ?, ochiq = 1 WHERE kod = ?", (tugash, kod))
    await message.answer(
        f"⏰ Test {vaqt_korinishi(tugash)} da o'zi yopiladi (Toshkent vaqti)." if tugash
        else "Vaqt chegarasi olib tashlandi, test ochiq."
    )


@router.message(Command("yopish", "ochish"), oqituvchi_filtr)
async def holat(message: Message, command: CommandObject):
    test = await oz_testi(message, command)
    if not test:
        return
    ochiq = command.command == "ochish"
    with db:
        # qayta ochilganda eski muddat ham olib tashlanadi
        db.execute(
            "UPDATE testlar SET ochiq = ?, tugash = CASE WHEN ? THEN NULL ELSE tugash END WHERE kod = ?",
            (int(ochiq), int(ochiq), test["kod"]),
        )
    await message.answer(
        "🟢 Test ochildi." if ochiq else
        "🔒 Test yopildi. Topshirgan o'quvchilar kodni qayta yuborib, to'g'ri javoblarni ko'ra oladi."
    )


# ----- Guruhlar -----
@router.message(Command("guruh"), admin)
async def guruh_qosh(message: Message, command: CommandObject):
    nomlar = list(dict.fromkeys(guruh_nomi(g) for g in re.split(r"[\s,]+", command.args or "") if g))
    if not nomlar:
        return await message.answer("Guruh raqamini yozing. Masalan: /guruh 101  yoki  /guruh 101 102 103")
    if any(not re.fullmatch(r"[\w-]{1,15}", g) for g in nomlar):
        return await message.answer("❗ Guruh nomida faqat harf, raqam va chiziqcha bo'lsin. Masalan: 101 yoki 10-A")
    token = "t_" + secrets.token_hex(8)
    with db:
        db.executemany("INSERT OR IGNORE INTO guruhlar VALUES (?)", [(g,) for g in nomlar])
        db.execute("INSERT INTO takliflar VALUES (?, ?)", (token, " ".join(nomlar)))
    men = await message.bot.me()
    await message.answer(
        f"✅ Guruhlar: {', '.join(nomlar)}\n\n"
        "Quyidagi havolani shu guruhlar o'qituvchisiga shaxsan yuboring. U bir marta ishlaydi. "
        "O'zingiz dars bersangiz, o'zingiz bosing. Yana bir o'qituvchi uchun buyruqni qayta yuboring."
    )
    await message.answer(f"O'qituvchi havolasi ({', '.join(nomlar)}):\nhttps://t.me/{men.username}?start={token}")


@router.message(Command("guruhlar"), oqituvchi_filtr)
async def guruhlar_royxati(message: Message):
    if not admin(message):
        return await message.answer("Guruhlaringiz: " + ", ".join(guruhlarim(message.from_user.id)))
    matn = []
    for g in guruhlar_ol():
        matn.append(f"👥 {g}")
        ustozlar = db.execute(
            "SELECT b.user_id, o.ism FROM biriktirish b LEFT JOIN oquvchilar o USING (user_id) "
            "WHERE b.guruh = ?", (g,)).fetchall()
        matn += [f"   {u['ism']} (ID: {u['user_id']})" for u in ustozlar] or ["   ⚠️ o'qituvchi biriktirilmagan"]
    await uzun_yubor(message, "\n".join(matn) or "Hali guruh yo'q. Qo'shish: /guruh 101")


@router.message(Command("ajrat"), admin)
async def ajrat(message: Message, command: CommandObject):
    qism = (command.args or "").split()
    if len(qism) != 2 or not qism[1].isdigit():
        return await message.answer("Masalan: /ajrat 101 123456789\nID raqamlar: /guruhlar")
    with db:
        n = db.execute("DELETE FROM biriktirish WHERE guruh = ? AND user_id = ?",
                       (guruh_nomi(qism[0]), int(qism[1]))).rowcount
    await message.answer("✅ O'qituvchi guruhdan ajratildi." if n else "❗ Bunday biriktirish topilmadi.")


@router.message(Command("guruh_ochir"), admin)
async def guruh_ochir(message: Message, command: CommandObject):
    g = guruh_nomi(command.args or "")
    with db:
        n = db.execute("DELETE FROM guruhlar WHERE nomi = ?", (g,)).rowcount
        db.execute("DELETE FROM biriktirish WHERE guruh = ?", (g,))
    await message.answer(f"✅ {g}-guruh o'chirildi. Eski natijalari saqlanib qoldi." if n
                         else "❗ Bunday guruh topilmadi. Masalan: /guruh_ochir 101")


@router.message(Command("xabar"), oqituvchi_filtr)
async def xabar(message: Message):
    uid = message.from_user.id
    with db:
        if db.execute("DELETE FROM xabarsiz WHERE user_id = ?", (uid,)).rowcount:
            matn = "🔔 Endi har bir natija sizga xabar bo'lib keladi."
        else:
            db.execute("INSERT INTO xabarsiz VALUES (?)", (uid,))
            matn = "🔕 Natija xabarlari o'chirildi. Natijalarni /natijalar va /excel orqali ko'rasiz."
    await message.answer(matn)


@router.message(F.text.startswith("/"))
async def notanish(message: Message):
    await message.answer(yordam(message))


@router.message(Yangi.nomi, F.text)
async def yangi_nomi(message: Message, state: FSMContext):
    await state.update_data(nomi=message.text.strip()[:100])
    await state.set_state(Yangi.javoblar)
    await message.answer(
        "To'g'ri javoblarni bitta xabarda yuboring. Masalan:\nabcdab  yoki  1a 2b 3c"
    )


@router.message(Yangi.javoblar, F.text)
async def yangi_javoblar(message: Message, state: FSMContext, bot: Bot):
    try:
        javoblar = javob_oqi(message.text)
    except ValueError as xato:
        return await message.answer(f"❗ {xato}\nQaytadan yuboring yoki /bekor ni bosing.")
    nomi = (await state.get_data())["nomi"]
    kod = test_yarat(nomi, javoblar, message.from_user.id)
    await state.clear()
    await uzun_yubor(
        message,
        f"✅ Test saqlandi. Savollar soni: {len(javoblar)}\n\n"
        f"Kiritilgan javoblarni tekshiring:\n{raqamli(javoblar)}\n\n"
        f"Natijalar: /natijalar {kod}\nExcel: /excel {kod}\n"
        f"Vaqt belgilash (daqiqa): /vaqt {kod} 60\nXato bo'lsa, /yopish {kod} qilib, testni qayta kiriting.\n\n"
        "Quyidagi xabarni guruhga yuboring 👇",
    )
    men = await bot.me()
    await message.answer(
        f"📝 {nomi}\nTest kodi: {kod}\n\n"
        f"Javoblarni tekshirish: https://t.me/{men.username}?start={kod}"
    )


# ----- O'quvchi -----
@router.message(Topshirish.ism, F.text)
async def ism_qabul(message: Message, state: FSMContext):
    ism = " ".join(message.text.split())[:60]
    if len(ism) < 3 or not re.search(r"[^\W\d_]", ism):
        return await message.answer("Ism va familiyangizni to'liq yozing:")
    with db:
        db.execute("INSERT OR REPLACE INTO oquvchilar VALUES (?, ?)", (message.from_user.id, ism))
    data = await state.get_data()
    kod = data.get("kod")
    await state.clear()
    if data.get("taklif"):
        return await taklif_qabul(message, state, data["taklif"])
    if kod:
        return await kod_qabul(message, state, kod)
    await message.answer(f"Saqlandi: {ism}\nEndi test kodini yuborishingiz mumkin.")


@router.message(Topshirish.guruh, F.text)
async def guruh_qabul(message: Message, state: FSMContext):
    guruh = guruh_nomi(message.text)
    if guruh not in guruhlar_ol():
        return await message.answer("❗ Bunday guruh yo'q. Pastdagi tugmalardan tanlang yoki to'g'ri yozing:")
    await javob_sora(message, state, test_ol((await state.get_data())["kod"]), guruh)


@router.message(Topshirish.javoblar, F.text)
async def javob_qabul(message: Message, state: FSMContext):
    if re.fullmatch(r"\s*\d{6}\s*", message.text):  # boshqa test kodi yuborildi
        return await kod_qabul(message, state, message.text.strip())
    data = await state.get_data()
    test = test_ol(data["kod"])
    if not ochiqmi(test):
        await state.clear()
        return await message.answer("🔒 Test yopilgan, javoblar qabul qilinmaydi.")
    try:
        javoblar = javob_oqi(message.text, len(test["javoblar"]))
    except ValueError as xato:
        return await message.answer(f"❗ {xato}\nQaytadan yuboring yoki /bekor ni bosing.")
    ball = sum(a == b for a, b in zip(test["javoblar"], javoblar))
    uid = message.from_user.id
    with db:  # ikkinchi marta topshirish e'tiborga olinmaydi
        yangi_natija = db.execute(
            "INSERT OR IGNORE INTO natijalar VALUES (?, ?, ?, ?, ?, ?, ?)",
            (test["kod"], uid, ism_ol(uid), data["guruh"], javoblar, ball, hozir()),
        ).rowcount
    await state.clear()
    natija = natija_ol(test["kod"], uid)
    await uzun_yubor(message, natija_matni(test, natija))
    if yangi_natija:
        soni = len(javoblar)
        xato = [str(i) for i, (a, b) in enumerate(zip(test["javoblar"], javoblar), 1) if a != b]
        matn = (f"📥 {natija['guruh']}-guruh: {natija['ism']}\n{test['nomi']} ({test['kod']})\n"
                f"Natija: {ball} / {soni} ({ball * 100 / soni:.0f}%)")
        if xato:
            matn += f"\nXato yoki javobsiz: {', '.join(xato)}"
        for u in db.execute(
            "SELECT user_id FROM biriktirish WHERE guruh = ? AND user_id NOT IN (SELECT user_id FROM xabarsiz)",
            (natija["guruh"],),
        ).fetchall():
            await yubor(message.bot, u["user_id"], matn)


@router.message(F.text.regexp(r"^\s*\d{6}\s*$"))
async def kod_keldi(message: Message, state: FSMContext):
    await kod_qabul(message, state, message.text.strip())


@router.message()
async def boshqa(message: Message):
    await message.answer("Test kodini (6 ta raqam) matn ko'rinishida yuboring. Yordam: /start")


def dispatcher_yarat():
    dp = Dispatcher()
    dp.include_router(router)
    return dp


async def main():
    sozlama = PAPKA / "sozlamalar.env"
    if not BOT_TOKEN and not sozlama.exists():
        sozlama.write_text("BOT_TOKEN=\nADMIN_ID=\n", encoding="utf-8")
    if ":" not in BOT_TOKEN:
        raise SystemExit("sozlamalar.env fayliga BOT_TOKEN ni yozing.")
    if not ADMINLAR:
        print("ADMIN_ID yozilmagan. Botga /id yuboring va raqamni sozlamalar.env ga kiriting.")
    print("Bot ishga tushdi. To'xtatish: Ctrl+C")
    bot = Bot(BOT_TOKEN)
    try:
        await bot.set_my_commands(OQUVCHI_MENYU)
    except Exception as xato:  # menyu chiqmasa ham bot ishlayveradi
        print(f"Buyruqlar menyusi o'rnatilmadi: {xato}")
    for a in ADMINLAR:
        await menyu_ber(bot, a)
    await dispatcher_yarat().start_polling(bot)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        pass
