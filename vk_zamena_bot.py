# импорт зависимостей
import time
import json
import os
import re
import hashlib
import threading
import traceback
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo
from io import BytesIO
import requests
import vk_api
from vk_api.utils import get_random_id
from vk_api.bot_longpoll import VkBotLongPoll, VkBotEventType
from docx import Document
from dotenv import load_dotenv

load_dotenv()

STUDENT_ID = os.getenv("STUDENT_ID", "965149")
AUTH_TOKEN = os.getenv("AUTH_TOKEN")
VK_TOKEN = os.getenv("VK_TOKEN")
DEFAULT_PEER_ID = 2000000001

TG_TOKEN = os.getenv("TG_TOKEN")
TG_CHAT_ID = os.getenv("TG_CHAT_ID")
TG_ADMIN_IDS = [int(x) for x in os.getenv("TG_ADMIN_IDS", "").split(",") if x.strip().isdigit()]
TG_API = f"https://api.telegram.org/bot{TG_TOKEN}" if TG_TOKEN else None

VK_ADMIN_IDS = [int(x) for x in os.getenv("VK_ADMIN_IDS", "").split(",") if x.strip().isdigit()]

DATA_DIR = os.getenv("DATA_DIR", "/app/data" if os.path.exists("/app/data") else ".")
os.makedirs(DATA_DIR, exist_ok=True)

BASE_HOST = "https://giseo.rkomi.ru"
STATE_FILE = os.path.join(DATA_DIR, "seen_announcements.json")
SENT_REPL_FILE = os.path.join(DATA_DIR, "sent_replacements.json")
CHAT_FILE = os.path.join(DATA_DIR, "target_chat.txt")
TG_CHAT_FILE = os.path.join(DATA_DIR, "tg_chat.txt")
TG_OFFSET_FILE = os.path.join(DATA_DIR, "tg_offset.txt")
PIN_FILE = os.path.join(DATA_DIR, "pinned_announcement.json")
SCHED_STATE_FILE = os.path.join(DATA_DIR, "scheduler_state.json")

CHECK_INTERVAL = int(os.getenv("CHECK_INTERVAL", "60"))
START_TIME = time.time()
LAST_CHECK_STR = "ещё не было"

HOMEWORK_ALIASES = (
    "домашнее задание",
    "домашняя работа",
    "домашнюю работу",
    "домашней работы",
    "домашка",
    "домашку",
    "дз",
)
RELATIVE_DATES = {
    "сегодня": 0,
    "завтра": 1,
    "послезавтра": 2,
    "после завтра": 2,
    "вчера": -1,
    "позавчера": -2,
}
WEEKDAY_NAMES = [
    "понедельник", "вторник", "среда", "четверг", "пятница", "суббота", "воскресенье"
]
WEEKDAY_ALIASES = {
    "пн": 0, "пон": 0, "понедельник": 0,
    "вт": 1, "втор": 1, "вторник": 1,
    "ср": 2, "сред": 2, "среда": 2, "среду": 2,
    "чт": 3, "чет": 3, "четверг": 3,
    "пт": 4, "пят": 4, "пятница": 4, "пятницу": 4,
    "сб": 5, "суб": 5, "суббота": 5, "субботу": 5,
    "вс": 6, "воскр": 6, "воскресенье": 6,
}
WEEKDAY_STEMS = (
    ("понедельник", 0), ("вторник", 1), ("сред", 2),
    ("четверг", 3), ("пятниц", 4), ("суббот", 5), ("воскрес", 6),
)

MSK_TZ = ZoneInfo("Europe/Moscow")

MANUAL_REPLACEMENT_CUTOFF_HOUR = 15

REPLACEMENT_COMMANDS = (
    "замена", "замены", "расписание", "актуальная замена", "актуальные замены",
)
REPLACEMENT_TODAY_COMMANDS = (
    "замена сегодня", "замена на сегодня", "замены сегодня", "замены на сегодня",
    "расписание на сегодня", "актуальная замена сегодня",
)

BELLS_TEXT = (
    "⏰ Расписание звонков:\n"
    "1 урок: 08:00 – 08:40\n"
    "2 урок: 08:55 – 09:35\n"
    "3 урок: 09:55 – 10:35\n"
    "4 урок: 10:55 – 11:35\n"
    "5 урок: 11:55 – 12:35\n"
    "6 урок: 12:45 – 13:25\n"
    "7 урок: 13:35 – 14:15"
)

FILE_LOCK = threading.RLock()
CHECK_LOCK = threading.Lock()

if not VK_TOKEN or not AUTH_TOKEN:
    raise SystemExit("❌ Не заданы VK_TOKEN и/или AUTH_TOKEN")

vk_session = vk_api.VkApi(token=VK_TOKEN)
vk = vk_session.get_api()

NS_HEADERS = {
    "Authorization": AUTH_TOKEN,
    "User-Agent": "okhttp/4.12.0",
    "Accept": "application/json"
}

BOT_COMMANDS = {
    "сюда", "автозамена", "привязать",
    "в тг", "переслать",
    *REPLACEMENT_COMMANDS, *REPLACEMENT_TODAY_COMMANDS,
    "проверить", "обнови", "обновить",
    "звонки", "расписание звонков",
    "статус", "пинг", "ping",
    "помощь", "команды", "help",
    *HOMEWORK_ALIASES,
}

def now_msk():
    return datetime.now(MSK_TZ)

def log(message):
    stamp = now_msk().strftime("%d.%m.%Y %H:%M:%S")
    print(f"[{stamp} MSK] {message}", flush=True)

def ns_get(url, timeout=30):
    return requests.get(url, headers=NS_HEADERS, timeout=timeout)

def atomic_write(path, content):
    with FILE_LOCK:
        tmp = f"{path}.tmp.{threading.get_ident()}"
        with open(tmp, "w", encoding="utf-8") as f:
            f.write(content)
        os.replace(tmp, path)

def read_json(path):
    with FILE_LOCK:
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    if isinstance(data, dict):
                        return data
            except Exception as e:
                log(f"⚠️ Не удалось прочитать {path}: {e}")
    return {}

def split_text(text, limit):
    text = text or ""
    if len(text) <= limit:
        return [text]
    chunks = []
    while len(text) > limit:
        cut = text.rfind("\n", 0, limit)
        if cut < limit // 2:
            cut = limit
        chunks.append(text[:cut].rstrip())
        text = text[cut:].lstrip("\n")
    if text:
        chunks.append(text)
    return chunks or [""]

def safe_filename(name):
    name = re.sub(r'[\\/:*?"<>|]+', '_', name or "file")
    name = name.replace("..", "_").strip() or "file"
    return name[:180]

def normalize_for_sig(value):
    text = str(value or "").replace("\u00a0", " ")
    text = text.lower().replace("ё", "е")
    return re.sub(r"\s+", " ", text).strip()

def compute_content_sig(title, author, lessons_text):
    raw = "|".join([
        normalize_for_sig(title),
        normalize_for_sig(author),
        normalize_for_sig(lessons_text),
        f"has10:{1 if normalize_for_sig(lessons_text) else 0}"
    ])
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()

# ---------- Файлы состояния ----------
def _read_chat_id(path):
    with FILE_LOCK:
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    val = f.read().strip()
                    if val.lstrip("-").isdigit():
                        return int(val)
            except Exception:
                pass
    return None

def get_target_peer_id():
    return _read_chat_id(CHAT_FILE) or DEFAULT_PEER_ID

def set_target_peer_id(peer_id):
    atomic_write(CHAT_FILE, str(peer_id))

def get_tg_chat_id():
    saved = _read_chat_id(TG_CHAT_FILE)
    if saved:
        return saved
    if TG_CHAT_ID:
        try:
            return int(TG_CHAT_ID)
        except ValueError:
            return TG_CHAT_ID
    return None

def set_tg_chat_id(chat_id):
    atomic_write(TG_CHAT_FILE, str(chat_id))

def load_tg_offset():
    return _read_chat_id(TG_OFFSET_FILE)

def save_tg_offset(offset):
    atomic_write(TG_OFFSET_FILE, str(offset))

# ---------- Состояние рассылки замен ----------
MAX_STATE_DATES = 30
MAX_SEND_ATTEMPTS = max(1, int(os.getenv("MAX_SEND_ATTEMPTS", "5")))
RETRY_BASE_SECONDS = max(1, int(os.getenv("RETRY_BASE_SECONDS", "60")))
RETRY_MAX_SECONDS = max(RETRY_BASE_SECONDS, int(os.getenv("RETRY_MAX_SECONDS", "900")))

def load_old_replacements():
    """Старый формат состояния, нужен только для миграции."""
    replacements = read_json(STATE_FILE).get("replacements")
    return replacements if isinstance(replacements, dict) else {}

def load_sent_replacements():
    return read_json(SENT_REPL_FILE)

def save_sent_replacements(data):
    with FILE_LOCK:
        if len(data) > MAX_STATE_DATES:
            data = {k: data[k] for k in sorted(data)[-MAX_STATE_DATES:]}
        atomic_write(SENT_REPL_FILE, json.dumps(data, ensure_ascii=False, indent=2))

def load_pinned_info():
    return read_json(PIN_FILE)

def update_pin_state(pin_date=None, vk_peer=None, vk_msg=None, tg_chat=None, tg_msg=None):
    with FILE_LOCK:
        info = load_pinned_info()
        # дата, НА которую замена (а не дата отправки)
        info["date"] = pin_date or now_msk().date().isoformat()
        if vk_peer is not None:
            info["vk_peer_id"] = vk_peer
        if vk_msg is not None:
            info["vk_msg_id"] = vk_msg
        if tg_chat is not None:
            info["tg_chat_id"] = tg_chat
        if tg_msg is not None:
            info["tg_msg_id"] = tg_msg
        atomic_write(PIN_FILE, json.dumps(info, ensure_ascii=False))

def clear_pinned_info():
    with FILE_LOCK:
        if os.path.exists(PIN_FILE):
            try:
                os.remove(PIN_FILE)
            except Exception:
                pass

def load_sched_state():
    return read_json(SCHED_STATE_FILE)

def save_sched_state(state):
    atomic_write(SCHED_STATE_FILE, json.dumps(state, ensure_ascii=False))

# ---------- Результат отправки ----------
@dataclass
class DeliveryResult:
    status: str  # sent | failed | unknown
    message_id: int = None
    error: str = ""


def _classify_send_exception(exc):
    """Явный отказ API можно повторять; таймаут/обрыв — уже неизвестно."""
    if isinstance(exc, RuntimeError) or exc.__class__.__name__ in ("ApiError", "VkApiError"):
        return "failed"
    if isinstance(exc, (
        requests.exceptions.ConnectTimeout,
        requests.exceptions.SSLError,
        requests.exceptions.InvalidURL,
        requests.exceptions.MissingSchema,
    )):
        return "failed"
    # Обрыв/таймаут после отправки запроса: сообщение могло дойти.
    return "unknown"


def _format_send_error(exc):
    if isinstance(exc, requests.exceptions.RequestException):
        # В URL Telegram зашит токен, поэтому не выводим текст исключения.
        return type(exc).__name__
    return f"{type(exc).__name__}: {exc}"


# ---------- Telegram ----------
def tg_send_text_result(text, chat_id=None):
    cid = chat_id or get_tg_chat_id()
    if not TG_API or not cid:
        return DeliveryResult("failed", None, "Telegram не настроен")
    first_id = None
    sent_chunks = 0
    for chunk in split_text(text, 4096):
        try:
            resp = requests.post(
                f"{TG_API}/sendMessage",
                json={"chat_id": cid, "text": chunk, "disable_web_page_preview": True},
                timeout=25
            )
            if resp.status_code >= 400:
                desc = ""
                try:
                    desc = str((resp.json() or {}).get("description") or "")
                except Exception:
                    pass
                err = f"HTTP {resp.status_code}" + (f": {desc}" if desc else "")
                log(f"⚠️ Ошибка отправки в ТГ: {err}")
                if sent_chunks:
                    return DeliveryResult("unknown", first_id, f"часть отправлена, затем {err}")
                return DeliveryResult("failed", None, err)
            data = resp.json()
            if not isinstance(data, dict):
                err = "неожиданный ответ Telegram API"
                log(f"⚠️ Ошибка отправки в ТГ: {err}")
                if sent_chunks:
                    return DeliveryResult("unknown", first_id, f"часть отправлена, затем {err}")
                return DeliveryResult("unknown", None, err)
            if not data.get("ok"):
                desc = str(data.get("description") or "ok=false")
                log(f"⚠️ ТГ отклонил сообщение: {desc}")
                if sent_chunks:
                    return DeliveryResult("unknown", first_id, f"часть отправлена, затем отказ: {desc}")
                return DeliveryResult("failed", None, desc)
            if first_id is None:
                result = data.get("result")
                if isinstance(result, dict):
                    first_id = result.get("message_id")
            sent_chunks += 1
        except Exception as e:
            err = type(e).__name__
            log(f"⚠️ Ошибка отправки в ТГ: {err}")
            if sent_chunks:
                return DeliveryResult("unknown", first_id, f"часть отправлена, ошибка: {err}")
            return DeliveryResult(_classify_send_exception(e), None, err)
    if sent_chunks:
        return DeliveryResult("sent", first_id, "")
    return DeliveryResult("failed", None, "сообщение не отправлено")


def tg_send_text(text, chat_id=None):
    result = tg_send_text_result(text, chat_id=chat_id)
    if result.status in ("sent", "unknown"):
        return result.message_id
    return None

def tg_send_file(file_bytes, filename, caption=None, chat_id=None):
    cid = chat_id or get_tg_chat_id()
    if not TG_API or not cid:
        return None
    try:
        files = {"document": (safe_filename(filename), file_bytes)}
        data = {"chat_id": cid}
        if caption:
            data["caption"] = caption[:1024]
        resp = requests.post(f"{TG_API}/sendDocument", data=data, files=files, timeout=60)
        return resp.json()
    except Exception as e:
        log(f"⚠️ Ошибка отправки файла в ТГ: {type(e).__name__}")
        return None

def tg_pin_message(chat_id, message_id):
    if not TG_API or not chat_id or not message_id:
        return
    try:
        requests.post(
            f"{TG_API}/pinChatMessage",
            json={"chat_id": chat_id, "message_id": message_id, "disable_notification": True},
            timeout=25
        )
    except Exception as e:
        log(f"⚠️ Не удалось закрепить в ТГ: {type(e).__name__}")

def tg_unpin_message(chat_id, message_id=None):
    if not TG_API or not chat_id:
        return
    try:
        payload = {"chat_id": chat_id}
        if message_id:
            payload["message_id"] = message_id
        requests.post(f"{TG_API}/unpinChatMessage", json=payload, timeout=25)
    except Exception as e:
        log(f"⚠️ Не удалось открепить в ТГ: {type(e).__name__}")

# ---------- ВК ----------
def send_vk_message_result(peer_id, text, attachments=None):
    first_id = None
    sent_chunks = 0
    for idx, chunk in enumerate(split_text(text, 4000)):
        try:
            params = {
                "peer_ids": str(peer_id),
                "message": chunk,
                "random_id": get_random_id(),
            }
            if attachments and idx == 0:
                params["attachment"] = ",".join(attachments)
            response = vk.messages.send(**params)
            try:
                item = response[0]
            except Exception:
                item = response
            if isinstance(item, dict) and item.get("error"):
                raise RuntimeError(item["error"])
            if not isinstance(item, dict):
                err = "неожиданный ответ VK API"
                log(f"⚠️ Ошибка отправки в ВК: {err}")
                if sent_chunks:
                    return DeliveryResult("unknown", first_id, f"часть отправлена, затем {err}")
                return DeliveryResult("unknown", None, err)
            if idx == 0:
                first_id = item.get("conversation_message_id") or item.get("message_id")
            sent_chunks += 1
        except Exception as e:
            err = _format_send_error(e)
            log(f"⚠️ Ошибка отправки в ВК: {err}")
            if sent_chunks:
                return DeliveryResult("unknown", first_id, f"часть отправлена, ошибка: {err}")
            return DeliveryResult(_classify_send_exception(e), None, err)
    if sent_chunks:
        return DeliveryResult("sent", first_id, "")
    return DeliveryResult("failed", None, "сообщение не отправлено")


def send_vk_message(peer_id, text, attachments=None):
    """Возвращает conversation_message_id первой части или None при ошибке."""
    result = send_vk_message_result(peer_id, text, attachments=attachments)
    if result.status in ("sent", "unknown"):
        return result.message_id
    return None


def send_and_pin_vk_message_result(peer_id, text, attachments=None):
    result = send_vk_message_result(peer_id, text, attachments=attachments)
    if result.message_id:
        try:
            vk.messages.pin(peer_id=peer_id, conversation_message_id=result.message_id)
        except Exception as e:
            log(f"⚠️ Не удалось закрепить в ВК: {e}")
    return result


def send_and_pin_vk_message(peer_id, text, attachments=None):
    return send_and_pin_vk_message_result(peer_id, text, attachments=attachments).message_id

def notify_admins(text):
    for admin_id in VK_ADMIN_IDS:
        send_vk_message(admin_id, text)

def upload_bytes_to_vk(peer_id, file_bytes, filename):
    filename = safe_filename(filename)
    if filename.lower().endswith((".jpg", ".jpeg", ".png", ".webp", ".bmp")):
        upload_url = vk.photos.getMessagesUploadServer(peer_id=peer_id)["upload_url"]
        resp = requests.post(upload_url, files={"photo": (filename, file_bytes)}, timeout=60).json()
        saved = vk.photos.saveMessagesPhoto(
            photo=resp["photo"], server=resp["server"], hash=resp["hash"]
        )[0]
        return f"photo{saved['owner_id']}_{saved['id']}"
    upload_url = vk.docs.getMessagesUploadServer(type="doc", peer_id=peer_id)["upload_url"]
    resp = requests.post(upload_url, files={"file": (filename, file_bytes)}, timeout=60).json()
    saved = vk.docs.save(file=resp["file"], title=filename)["doc"]
    return f"doc{saved['owner_id']}_{saved['id']}"

# ---------- Парсинг замен ----------
TARGET_HEADERS = {"10", "10а", "10 а", "10a", "10 a"}
CLASS_HEADER_RE = re.compile(r"(?:1[01]|[1-9])\s?[а-гa-d]?")

def _cell_key(cell):
    return re.sub(r"\s+", " ", cell.text.strip().lower())

def extract_class_10_from_docx(file_bytes):
    doc = Document(BytesIO(file_bytes))
    results = []
    for table in doc.tables:
        rows = [row.cells for row in table.rows]
        for r_idx, cells in enumerate(rows):
            for c_idx, cell in enumerate(cells):
                if _cell_key(cell) not in TARGET_HEADERS:
                    continue
                lessons = []
                # все строки столбца до следующего заголовка класса
                for below in rows[r_idx + 1:]:
                    if c_idx >= len(below):
                        break
                    key = _cell_key(below[c_idx])
                    if CLASS_HEADER_RE.fullmatch(key):
                        break
                    value = below[c_idx].text.strip()
                    # объединённые ячейки python-docx повторяет
                    if value and (not lessons or lessons[-1] != value):
                        lessons.append(value)
                if lessons:
                    results.append(f"📚 Класс {cell.text.strip()}:\n" + "\n".join(lessons))
    return "\n\n".join(dict.fromkeys(results))

def extract_day_phrase(title):
    m = re.search(r'(на\s+[а-яё]+\s*[\d.]*)', title, flags=re.IGNORECASE)
    return m.group(1).strip() if m else title

def is_replacement_ann(ann):
    title = (ann.get("title") or "").lower()
    return "замен" in title or "расписан" in title

TITLE_PHRASE_RE = re.compile(r"замен\w*\s+уроков", re.IGNORECASE)
WEEKDAY_RE = re.compile(
    r"(понедельник\w*|вторник\w*|сред\w*|четверг\w*|пятниц\w*|суббот\w*|воскрес\w*)",
    re.IGNORECASE,
)
DATE_RE = re.compile(r"(?<!\d)(\d{1,2})\.(\d{1,2})(?:\.(\d{2,4}))?(?!\d)")

def _as_date(value):
    if isinstance(value, datetime):
        return value.astimezone(MSK_TZ).date() if value.tzinfo else value.date()
    if isinstance(value, date):
        return value
    raise TypeError(f"Ожидалась дата, получено: {type(value).__name__}")

def _find_weekday_index(text):
    match = WEEKDAY_RE.search(text)
    if not match:
        return None
    word = match.group(1)
    for stem, idx in WEEKDAY_STEMS:
        if word.startswith(stem):
            return idx
    return WEEKDAY_ALIASES.get(word)

def _safe_date(year, month, day):
    try:
        return date(year, month, day)
    except ValueError:
        return None

def _resolve_date(day, month, year_token, hint):
    if year_token is not None and (len(year_token) >= 4 or int(year_token) >= 100):
        return _safe_date(int(year_token), month, day)
    if year_token is not None:
        short = int(year_token)
        years = [y for y in (hint.year - 1, hint.year, hint.year + 1) if y % 100 == short]
        if not years:
            years = [2000 + short, 1900 + short]
    else:
        years = [hint.year - 1, hint.year, hint.year + 1]
    candidates = [d for d in (_safe_date(y, month, day) for y in years) if d is not None]
    if not candidates:
        return None
    return min(candidates, key=lambda d: (abs((d - hint).days), d))

def _parse_dated_label(text, hint, source_where):
    match = DATE_RE.search(text)
    if not match:
        log(f"Дата в {source_where} не найдена: «{text}»")
        return None
    resolved = _resolve_date(int(match.group(1)), int(match.group(2)), match.group(3), hint)
    if resolved is None:
        return None
    weekday_idx = _find_weekday_index(text)
    if weekday_idx is not None and resolved.weekday() != weekday_idx:
        log(f"❌ День недели не совпадает: «{text}» -> {resolved:%d.%m.%Y}")
        return None
    return resolved

def parse_replacement_title(title, target_date=None):
    hint = _as_date(target_date) if target_date is not None else now_msk().date()
    text = normalize_for_sig(title)
    if not text or not TITLE_PHRASE_RE.search(text):
        return None
    return _parse_dated_label(text, hint, "заголовке")

def parse_replacement_filename(filename, target_date=None):
    hint = _as_date(target_date) if target_date is not None else now_msk().date()
    name = os.path.basename(str(filename or "").strip())
    stem, ext = os.path.splitext(name)
    if ext.lower() != ".docx":
        return None
    text = normalize_for_sig(stem)
    if "замен" not in text:
        return None
    return _parse_dated_label(text, hint, "имени файла")

def get_replacement_target_date(now=None):
    current = now or now_msk()
    if current.hour >= MANUAL_REPLACEMENT_CUTOFF_HOUR:
        return current.date() + timedelta(days=1)
    return current.date()

def is_replacement_today_command(cmd):
    return (cmd or "").strip() in REPLACEMENT_TODAY_COMMANDS

def is_replacement_command(cmd):
    cmd = (cmd or "").strip()
    return cmd in REPLACEMENT_COMMANDS or cmd in REPLACEMENT_TODAY_COMMANDS

class ReplacementLookupError(Exception):
    pass

@dataclass
class FoundReplacement:
    replacement_date: date
    announcement_id: str
    title: str
    author_name: str
    attachment_id: str
    file_name: str
    sha256: str
    lessons_text: str = field(default="", repr=False)
    file_bytes: bytes = field(default=b"", repr=False)
    announcement: dict = field(default_factory=dict, repr=False)
    attachment: dict = field(default_factory=dict, repr=False)

    @property
    def date_iso(self):
        return self.replacement_date.isoformat()

    @property
    def date_label(self):
        return self.replacement_date.strftime("%d.%m.%Y")

def replacement_announcement(found):
    ann = dict(found.announcement or {})
    if found.attachment:
        ann["attachments"] = [found.attachment]
    ann["_replacement_date"] = found.date_iso
    return ann

def download_attachment(attachment_id, timeout=30):
    url = f"{BASE_HOST}/api/mobile/attachments/{attachment_id}"
    try:
        resp = ns_get(url, timeout=timeout)
    except Exception as e:
        raise ReplacementLookupError(f"ошибка скачивания вложения {attachment_id}: {e}")
    if resp.status_code != 200:
        raise ReplacementLookupError(f"NetSchool вернул HTTP {resp.status_code} для вложения {attachment_id}")
    return resp.content

def find_replacement_in_announcement(ann, target_date):
    target = _as_date(target_date)
    if not is_replacement_ann(ann):
        return None
    ann_id = str(ann.get("announcementId", ""))
    title = (ann.get("title") or "").strip()
    author_name = (ann.get("author") or {}).get("name", "Администрация")
    title_date = parse_replacement_title(title, target)
    if title_date is not None and title_date != target:
        return None
    docx_atts = [
        a for a in (ann.get("attachments") or [])
        if (a.get("fileName") or "").lower().endswith(".docx")
    ]
    if not docx_atts:
        return None
    dated = [(a, parse_replacement_filename(a.get("fileName"), target)) for a in docx_atts]
    matching = [a for a, d in dated if d == target]
    if matching:
        chosen = matching[0]
    elif any(d is not None for _, d in dated):
        return None
    elif title_date == target and len(docx_atts) == 1:
        chosen = docx_atts[0]
    else:
        return None
    att_id = str(chosen.get("attachmentId") or "")
    file_name = chosen.get("fileName") or "zamena.docx"
    if not att_id:
        return None
    content = download_attachment(att_id)
    try:
        lessons_text = extract_class_10_from_docx(content)
    except Exception as e:
        raise ReplacementLookupError(f"не удалось прочитать файл «{file_name}»: {e}")
    digest = hashlib.sha256(content).hexdigest()
    log(f"✅ Найдена замена {target:%d.%m.%Y}: объявление {ann_id}, файл «{file_name}», sha256={digest[:16]}…")
    return FoundReplacement(
        replacement_date=target, announcement_id=ann_id, title=title, author_name=author_name,
        attachment_id=att_id, file_name=file_name, sha256=digest,
        lessons_text=lessons_text, file_bytes=content, announcement=ann, attachment=chosen,
    )

def find_replacement_for_date(target_date, announcements=None):
    target = _as_date(target_date)
    anns = announcements if announcements is not None else fetch_sorted_announcements()
    log(f"🔎 Поиск замены на {target:%d.%m.%Y} среди {len(anns)} объявлений")
    for ann in anns:
        found = find_replacement_in_announcement(ann, target)
        if found is not None:
            return found
    log(f"📭 Замена на {target:%d.%m.%Y} не найдена")
    return None

def build_ann_text(ann, prefix="🔔", preloaded_bytes=None, attachment=None, preloaded_text=None):
    title = (ann.get("title") or "Замена уроков").strip()
    author_name = (ann.get("author") or {}).get("name", "Администрация")
    attachments = ann.get("attachments") or []
    parsed_lessons = preloaded_text or ""
    download_failed = False
    # preloaded_text == "" означает «файл уже разобран, для 10 класса пусто»
    if preloaded_text is None and (attachment or attachments):
        att = attachment or attachments[0]
        file_name = att.get("fileName") or "zamena.docx"
        try:
            content = preloaded_bytes
            if content is None:
                content = download_attachment(att.get("attachmentId"))
            if file_name.lower().endswith(".docx"):
                parsed_lessons = extract_class_10_from_docx(content)
        except Exception:
            download_failed = True
    if download_failed:
        return f"{prefix} {title}\n👤 {author_name}\n\n⚠️ Не удалось скачать файл с заменами. Попробуй через минуту."
    if parsed_lessons:
        return f"{prefix} {title}\n👤 {author_name}\n\n{parsed_lessons}"
    day_phrase = extract_day_phrase(title)
    return f"{prefix} {title}\n👤 {author_name}\n\n✅ Замены {day_phrase} для 10/10а класса нету."

def send_ann_to_vk(ann, peer_id, prefix="🔔", pin=False, preloaded_bytes=None, attachment=None, preloaded_text=None, with_result=False):
    msg_text = build_ann_text(ann, prefix=prefix, preloaded_bytes=preloaded_bytes, attachment=attachment, preloaded_text=preloaded_text)
    if pin:
        result = send_and_pin_vk_message_result(peer_id, msg_text)
        if result.message_id:
            update_pin_state(ann.get("_replacement_date"), vk_peer=peer_id, vk_msg=result.message_id)
    else:
        result = send_vk_message_result(peer_id, msg_text)
    if with_result:
        return result
    if result.status in ("sent", "unknown"):
        return result.message_id
    return None

def send_ann_to_tg(ann, chat_id=None, prefix="🔔", pin=False, preloaded_bytes=None, attachment=None, preloaded_text=None, with_result=False):
    cid = chat_id or get_tg_chat_id()
    if not (TG_API and cid):
        result = DeliveryResult("failed", None, "Telegram не настроен")
        return result if with_result else None
    msg_text = build_ann_text(ann, prefix=prefix, preloaded_bytes=preloaded_bytes, attachment=attachment, preloaded_text=preloaded_text)
    result = tg_send_text_result(msg_text, chat_id=cid)
    if pin and result.message_id:
        old = load_pinned_info()
        if old.get("tg_msg_id") and old.get("tg_msg_id") != result.message_id and old.get("tg_chat_id") == cid:
            tg_unpin_message(cid, old.get("tg_msg_id"))
        tg_pin_message(cid, result.message_id)
        update_pin_state(ann.get("_replacement_date"), tg_chat=cid, tg_msg=result.message_id)
    if with_result:
        return result
    if result.status in ("sent", "unknown"):
        return result.message_id
    return None

def fetch_sorted_announcements():
    url = f"{BASE_HOST}/api/mobile/announcements?studentId={STUDENT_ID}&lng=ru&appVersion=2.0.6"
    resp = ns_get(url, timeout=30)
    resp.raise_for_status()
    return sorted(resp.json(), key=lambda x: int(x.get("announcementId", 0)), reverse=True)

PLATFORMS = ("vk", "tg")
TERMINAL_SEND_STATUSES = ("sent", "unknown", "skipped")


def _legacy_platform_status(rec, platform):
    status = rec.get(f"{platform}_status")
    if status:
        return status
    if rec.get(f"{platform}_sent") or rec.get(f"{platform}_msg_id"):
        return "sent"
    return None


def _same_replacement_content(existing, content_sig, sha256):
    old_sig = existing.get("content_sig")
    old_sha = existing.get("sha256")
    if not old_sig and not old_sha:
        return False
    if old_sig and old_sig != content_sig:
        return False
    if old_sha and sha256 and old_sha != sha256:
        return False
    return True


def _retry_delay_seconds(attempts):
    return min(RETRY_MAX_SECONDS, RETRY_BASE_SECONDS * (2 ** max(0, attempts - 1)))


def deliver_replacement(found, current):
    """Отправляет замену один раз для каждой версии файла.

    Статус на платформу: None/pending -> отправляется, failed -> повтор с backoff
    до MAX_SEND_ATTEMPTS, sent/unknown/skipped -> автоповтор запрещён.
    """
    content_sig = compute_content_sig(found.title, found.author_name, found.lessons_text)
    sent_data = load_sent_replacements()
    date_key = found.date_iso
    existing = sent_data.get(date_key)
    if not isinstance(existing, dict):
        existing = None
    tg_configured = bool(TG_API and get_tg_chat_id())
    now_iso = current.isoformat()
    now_ts = current.timestamp()

    # Миграция из старого seen_announcements.json
    if existing is None:
        old_recs = load_old_replacements().get(date_key) or {}
        for old_rec in old_recs.values():
            if not isinstance(old_rec, dict):
                continue
            if old_rec.get("vk_status") == "sent" and (
                old_rec.get("title") == found.title or old_rec.get("file_name") == found.file_name
            ):
                sent_at = old_rec.get("first_seen") or now_iso
                sent_data[date_key] = {
                    "content_sig": content_sig,
                    "sha256": found.sha256,
                    "title": found.title,
                    "announcement_id": found.announcement_id,
                    "file_name": found.file_name,
                    "updated_at": now_iso,
                    "sent_at": sent_at,
                    "vk_status": "sent",
                    "vk_sent": True,
                    "vk_msg_id": old_rec.get("vk_msg_id"),
                    "vk_sent_at": sent_at,
                    "vk_attempts": 1,
                    "tg_status": "sent" if tg_configured else "skipped",
                    "tg_sent": bool(tg_configured),
                    "tg_msg_id": old_rec.get("tg_msg_id"),
                    "tg_sent_at": sent_at if tg_configured else None,
                    "tg_attempts": 1 if tg_configured else 0,
                }
                save_sent_replacements(sent_data)
                log(f"♻️ Миграция: замена на {found.date_label} уже была отправлена — не дублирую")
                return False

    unchanged = existing is not None and _same_replacement_content(existing, content_sig, found.sha256)
    changed = existing is not None and not unchanged
    state_dirty = False

    if existing is None or changed:
        prefix = "🔄 Замена замены!" if changed else "🚨 Вышла новая замена!"
        previous_sent_at = existing.get("sent_at") if existing else None
        rec = {
            "content_sig": content_sig,
            "sha256": found.sha256,
            "title": found.title,
            "announcement_id": found.announcement_id,
            "file_name": found.file_name,
            "updated_at": now_iso,
            "sent_at": previous_sent_at or now_iso,
        }
        for platform in PLATFORMS:
            rec[f"{platform}_status"] = "skipped" if platform == "tg" and not tg_configured else None
            rec[f"{platform}_attempts"] = 0
            rec[f"{platform}_next_retry_at"] = None
            rec[f"{platform}_next_retry_iso"] = None
            rec[f"{platform}_error"] = ""
            rec[f"{platform}_sent"] = False
            rec[f"{platform}_msg_id"] = None
        work = [("vk", True)] + ([("tg", True)] if tg_configured else [])
        state_dirty = True
    else:
        prefix = "🚨 Вышла новая замена!"
        rec = dict(existing)
        if not rec.get("sha256") and found.sha256:
            rec["sha256"] = found.sha256
            state_dirty = True
        work = []
        for platform in PLATFORMS:
            status = _legacy_platform_status(rec, platform)
            configured = platform == "vk" or tg_configured
            if not configured:
                if status == "pending":
                    rec[f"{platform}_status"] = "unknown"
                    rec[f"{platform}_error"] = "отправка была прервана (перезапуск)"
                    rec[f"{platform}_next_retry_at"] = None
                    rec[f"{platform}_next_retry_iso"] = None
                    state_dirty = True
                elif status is None or status == "failed":
                    rec[f"{platform}_status"] = "skipped"
                    rec[f"{platform}_next_retry_at"] = None
                    rec[f"{platform}_next_retry_iso"] = None
                    state_dirty = True
                continue
            if status == "pending":
                rec[f"{platform}_status"] = "unknown"
                rec[f"{platform}_error"] = "отправка была прервана до получения ответа (перезапуск)"
                rec[f"{platform}_next_retry_at"] = None
                rec[f"{platform}_next_retry_iso"] = None
                state_dirty = True
                log(f"⚠️ Замена на {found.date_label}: прошлая отправка ({platform}) не завершилась — считаю статус неизвестным, автоповтор отключён")
                continue
            if status in TERMINAL_SEND_STATUSES:
                if rec.get(f"{platform}_status") != status:
                    rec[f"{platform}_status"] = status
                    state_dirty = True
                continue
            if status == "failed" and rec.get(f"{platform}_status") != "failed":
                rec[f"{platform}_status"] = "failed"
                state_dirty = True
            attempts = int(rec.get(f"{platform}_attempts") or 0)
            if attempts >= MAX_SEND_ATTEMPTS:
                continue
            next_retry = rec.get(f"{platform}_next_retry_at")
            if status == "failed" and next_retry:
                try:
                    if now_ts < float(next_retry):
                        continue
                except (TypeError, ValueError):
                    pass
            work.append((platform, True))

    if not work:
        if state_dirty:
            sent_data[date_key] = rec
            save_sent_replacements(sent_data)
        return False

    sent_data[date_key] = rec
    save_sent_replacements(sent_data)

    # не перебиваем закреп более поздней даты
    pin = date_key >= (load_pinned_info().get("date") or "")
    ann = replacement_announcement(found)
    kwargs = dict(prefix=prefix, pin=pin, preloaded_bytes=found.file_bytes,
                  preloaded_text=found.lessons_text, attachment=found.attachment)

    for platform, _ in work:
        attempts = int(rec.get(f"{platform}_attempts") or 0) + 1
        rec[f"{platform}_attempts"] = attempts
        rec[f"{platform}_status"] = "pending"
        rec[f"{platform}_last_attempt_at"] = now_iso
        rec[f"{platform}_error"] = ""
        rec[f"{platform}_next_retry_at"] = None
        rec[f"{platform}_next_retry_iso"] = None
        rec[f"{platform}_sent"] = False
        sent_data[date_key] = rec
        # Фиксируем «отправка начата» до сетевого вызова: при падении процесса
        # запись останется pending и после перезапуска станет unknown без повтора.
        save_sent_replacements(sent_data)

        try:
            if platform == "vk":
                result = send_ann_to_vk(ann, get_target_peer_id(), with_result=True, **kwargs)
            else:
                result = send_ann_to_tg(ann, get_tg_chat_id(), with_result=True, **kwargs)
        except Exception as e:
            err = type(e).__name__ if platform == "tg" else _format_send_error(e)
            log(f"⚠️ Непредвиденная ошибка отправки ({platform}): {err}")
            result = DeliveryResult("unknown", None, f"непредвиденная ошибка: {err}")

        if not isinstance(result, DeliveryResult):
            # Совместимость с переопределёнными/замоканными функциями отправки.
            result = DeliveryResult("sent", result, "") if result else DeliveryResult("failed", None, "пустой ответ отправки")

        status = result.status
        rec[f"{platform}_msg_id"] = result.message_id
        rec[f"{platform}_status"] = status
        rec[f"{platform}_error"] = result.error or ""
        if status == "sent":
            rec[f"{platform}_sent"] = True
            rec[f"{platform}_sent_at"] = now_iso
            rec[f"{platform}_next_retry_at"] = None
            rec[f"{platform}_next_retry_iso"] = None
            msg_note = "" if result.message_id else " (API подтвердил отправку без message_id)"
            log(f"Замена на {found.date_label} ✅ отправлена ({platform}){msg_note}")
        elif status == "unknown":
            rec[f"{platform}_sent"] = False
            rec[f"{platform}_next_retry_at"] = None
            rec[f"{platform}_next_retry_iso"] = None
            log(f"Замена на {found.date_label} ⚠️ статус отправки неизвестен ({platform}), автоповтор отключён: {result.error}")
        else:
            rec[f"{platform}_sent"] = False
            if attempts >= MAX_SEND_ATTEMPTS:
                rec[f"{platform}_next_retry_at"] = None
                rec[f"{platform}_next_retry_iso"] = None
                rec[f"{platform}_error"] = (result.error + f" (лимит попыток {MAX_SEND_ATTEMPTS} исчерпан)").strip()
                log(f"Замена на {found.date_label} ❌ не отправлена ({platform}), попытка {attempts}/{MAX_SEND_ATTEMPTS} — лимит исчерпан: {result.error}")
            else:
                delay = _retry_delay_seconds(attempts)
                retry_at = now_ts + delay
                rec[f"{platform}_next_retry_at"] = retry_at
                rec[f"{platform}_next_retry_iso"] = datetime.fromtimestamp(retry_at, MSK_TZ).isoformat()
                log(f"Замена на {found.date_label} ❌ не отправлена ({platform}), попытка {attempts}/{MAX_SEND_ATTEMPTS}, повтор через {delay} сек: {result.error}")
        sent_data[date_key] = rec
        save_sent_replacements(sent_data)

    return True

def check_new_announcements(force_notify_peer=None):
    with CHECK_LOCK:
        global LAST_CHECK_STR
        current = now_msk()
        LAST_CHECK_STR = current.strftime("%d.%m %H:%M:%S")

        targets = [current.date() + timedelta(days=1)]
        # до 15:00 следим и за заменой на сегодня
        if current.hour < MANUAL_REPLACEMENT_CUTOFF_HOUR:
            targets.insert(0, current.date())

        announcements = fetch_sorted_announcements()
        sent_any = False
        for target in targets:
            try:
                found = find_replacement_for_date(target, announcements)
            except ReplacementLookupError as e:
                log(f"⚠️ {e}; повторю позже")
                continue
            if found is not None:
                sent_any = deliver_replacement(found, current) or sent_any

        if not sent_any and force_notify_peer:
            send_vk_message(force_notify_peer, "✅ Новых замен в NetSchool пока нет.")
        return sent_any

# ---------- Уроки и ДЗ ----------
def fetch_classmeetings(target_date):
    date_str = target_date.strftime("%Y-%m-%d")
    url = f"{BASE_HOST}/api/mobile/classmeetings?studentIds={STUDENT_ID}&startDate={date_str}&endDate={date_str}&lng=ru&appVersion=2.0.6"
    resp = ns_get(url, timeout=30)
    resp.raise_for_status()
    return resp.json()

def get_assignment_attachments(assignment_id):
    endpoints = [
        f"{BASE_HOST}/api/mobile/assignments/{assignment_id}/attachments?studentId={STUDENT_ID}&lng=ru&appVersion=2.0.6",
        f"{BASE_HOST}/api/mobile/assignments/{assignment_id}?studentId={STUDENT_ID}&lng=ru&appVersion=2.0.6"
    ]
    files_data = []
    for ep in endpoints:
        try:
            r = ns_get(ep, timeout=25)
            if r.status_code == 200:
                data = r.json()
                att_list = data if isinstance(data, list) else data.get("attachments", [])
                for att in att_list:
                    att_id = att.get("attachmentId") or att.get("id")
                    fname = att.get("fileName") or att.get("name") or f"dz_{att_id}.file"
                    if att_id:
                        dl = ns_get(f"{BASE_HOST}/api/mobile/attachments/{att_id}", timeout=30)
                        if dl.status_code == 200:
                            files_data.append((safe_filename(fname), dl.content))
                if files_data:
                    break
        except Exception as e:
            log(f"⚠️ Ошибка вложений ДЗ {assignment_id}: {e}")
    return files_data

def build_homework_data(target_date, vk_peer_id=None, upload_to_vk=False, note=None):
    display_date = target_date.strftime("%d.%m.%Y")
    weekday = WEEKDAY_NAMES[target_date.weekday()].capitalize()
    note_suffix = f" ({note})" if note else ""

    lessons = fetch_classmeetings(target_date)
    if not lessons:
        return f"📭 {weekday}, {display_date}{note_suffix}\n\nУроков в расписании нет (выходной или каникулы).", [], []

    assignment_ids = []
    for lesson in lessons:
        a_ids = lesson.get("assignmentId") or []
        if isinstance(a_ids, list):
            assignment_ids.extend(a_ids)
        else:
            assignment_ids.append(a_ids)

    assignments_by_cm = {}
    if assignment_ids:
        params_str = "&".join(f"assignmentId={aid}" for aid in assignment_ids)
        as_url = f"{BASE_HOST}/api/mobile/assignments?studentId={STUDENT_ID}&{params_str}&lng=ru&appVersion=2.0.6"
        as_resp = ns_get(as_url, timeout=30)
        as_resp.raise_for_status()
        for item in as_resp.json():
            assignments_by_cm.setdefault(item.get("classmeetingId"), []).append(item)

    with_hw, without_hw = [], []
    vk_attachments, tg_files = [], []

    for lesson in lessons:
        subj = (lesson.get("subjectName") or "Предмет").strip()
        lesson_tasks = assignments_by_cm.get(lesson.get("classmeetingId"), [])
        valid_tasks, lesson_atts = [], []

        for item in lesson_tasks:
            name = (item.get("assignmentName") or "").strip()
            desc = (item.get("description") or "").strip()
            aid = item.get("assignmentId")
            if not name or name.lower() in ["не задано", "не предусмотрено"]:
                continue
            task_lines = [name]
            if desc and desc != name:
                task_lines.append(desc)
            if item.get("attachmentsExists") and aid:
                files = get_assignment_attachments(aid)
                if files:
                    task_lines.append(f"📎 Файлов: {len(files)}")
                for fname, fbytes in files:
                    try:
                        if upload_to_vk and vk_peer_id is not None:
                            vk_attachments.append(upload_bytes_to_vk(vk_peer_id, fbytes, f"{subj}_{fname}"))
                        tg_files.append((f"{subj}_{fname}", fbytes))
                        lesson_atts.append(len(tg_files))
                    except Exception as e:
                        log(f"⚠️ Ошибка загрузки файла ДЗ в ВК: {e}")
            valid_tasks.append("\n   ".join(task_lines))

        if valid_tasks:
            block = f"📘 {subj}\n   " + "\n\n   ".join(valid_tasks)
            if lesson_atts:
                block += f"\n   📎 Вложения: {', '.join(f'[{i}]' for i in lesson_atts)}"
            with_hw.append(block)
        else:
            without_hw.append(subj)

    header = f"📚 Домашнее задание\n🗓 {weekday}, {display_date}{note_suffix}"
    if not with_hw:
        msg_text = f"{header}\n\n✅ Домашнего задания нет ни по одному предмету."
    else:
        parts = [header, "", "— Домашнее задание —", "", "\n\n".join(with_hw)]
        if without_hw:
            parts.extend(["", "— Без ДЗ —", ", ".join(without_hw)])
        msg_text = "\n".join(parts)
    return msg_text, vk_attachments, tg_files

def fetch_and_send_homework(peer_id, target_date, to_tg=False, note=None):
    msg_text, vk_attachments, tg_files = build_homework_data(target_date, vk_peer_id=peer_id, upload_to_vk=True, note=note)
    if not send_vk_message(peer_id, msg_text, attachments=vk_attachments[:10]):
        return False
    if to_tg and TG_API and get_tg_chat_id():
        tg_send_text(msg_text)
        for fname, fbytes in tg_files[:10]:
            tg_send_file(fbytes, fname)
    return True

def send_homework_to_tg(chat_id, target_date, note=None):
    msg_text, _, tg_files = build_homework_data(target_date, note=note)
    tg_send_text(msg_text, chat_id=chat_id)
    for fname, fbytes in tg_files[:10]:
        tg_send_file(fbytes, fname, chat_id=chat_id)

def normalize_date_expr(expr):
    expr = (expr or "").strip().lower().replace("ё", "е")
    expr = re.sub(r"\s+", " ", expr)
    expr = re.sub(r"[\s.,!?;:]+$", "", expr)
    expr = re.sub(r"^(?:на|в|во)\s+", "", expr)
    expr = re.sub(r"\s+(?:числа|число)$", "", expr)
    return expr

def make_date_label(target_date, note=None):
    label = target_date.strftime("%d.%m.%Y")
    if note:
        label += f" ({WEEKDAY_NAMES[target_date.weekday()]} {note})"
    return label

def resolve_date_expr(expr, today=None, default_offset=1, command_hint="дз"):
    today = today or now_msk().date()
    expr = normalize_date_expr(expr)
    if not expr:
        return today + timedelta(days=default_offset), None
    if expr in RELATIVE_DATES:
        return today + timedelta(days=RELATIVE_DATES[expr]), None
    weekday_idx = WEEKDAY_ALIASES.get(expr)
    if weekday_idx is None:
        for stem, idx in WEEKDAY_STEMS:
            if expr.startswith(stem):
                weekday_idx = idx
                break
    if weekday_idx is not None:
        monday = today - timedelta(days=today.weekday())
        return monday + timedelta(days=weekday_idx), "текущей недели"
    m = re.fullmatch(r"(\d{1,2})(?:[./-](\d{1,2})(?:[./-](\d{2,4}))?)?", expr)
    if not m:
        raise ValueError(
            f"Не понял дату. Примеры: {command_hint} 15.12, {command_hint} 15.12.2026, "
            f"{command_hint} на понедельник, {command_hint} послезавтра."
        )
    day = int(m.group(1))
    month = int(m.group(2)) if m.group(2) else today.month
    year = int(m.group(3)) if m.group(3) else today.year
    if year < 100:
        year += 2000
    try:
        return date(year, month, day), None
    except ValueError:
        raise ValueError(f"Такой даты нет: {day:02d}.{month:02d}.{year}.")

def extract_command_expr(text, aliases):
    for alias in sorted(aliases, key=len, reverse=True):
        if text == alias:
            return ""
        if text.startswith(alias + " "):
            return text[len(alias):].strip()
    return None

def extract_homework_expr(text):
    return extract_command_expr(text, HOMEWORK_ALIASES)

def handle_homework_request(peer_id, expr):
    try:
        target_date, note = resolve_date_expr(expr)
    except ValueError as e:
        send_vk_message(peer_id, f"❌ {e}")
        return
    send_vk_message(peer_id, f"⏳ Получаю домашнее задание на {make_date_label(target_date, note)}...")
    try:
        fetch_and_send_homework(peer_id, target_date, note=note)
    except Exception as e:
        log(f"⚠️ Ошибка ДЗ: {e}")
        send_vk_message(peer_id, "❌ Не удалось получить ДЗ. Попробуй позже.")

# ---------- Проверка 3 уроков ----------
def is_three_lessons_today(journal_count):
    try:
        found = find_replacement_for_date(now_msk().date())
        if found and found.lessons_text:
            numbers = {int(n) for n in re.findall(r"(?m)^\s*(\d)(?:\s*урок|[.)])", found.lessons_text)}
            if numbers == {1, 2, 3}:
                return True
            if numbers and max(numbers) > 3:
                return False
    except Exception as e:
        log(f"⚠️ Ошибка проверки замен на 3 урока: {e}")
    return journal_count == 3

# ---------- Пересылка ВК -> ТГ ----------
def forward_vk_to_tg(msg):
    tg_cid = get_tg_chat_id()
    if not (TG_API and tg_cid):
        return False
    from_id = msg.get("from_id")
    sender = "Пользователь ВК"
    if from_id and from_id > 0:
        try:
            u = vk.users.get(user_ids=from_id)[0]
            sender = f"{u.get('first_name','')} {u.get('last_name','')}".strip() or sender
        except Exception:
            pass
    elif from_id is not None and from_id < 0:
        sender = "Сообщество ВК"
    text = (msg.get("text") or "").strip()
    atts = msg.get("attachments") or []
    sent_something = False
    for att in atts:
        if att.get("type") == "photo":
            sizes = (att.get("photo") or {}).get("sizes") or []
            if sizes:
                best = max(sizes, key=lambda s: s.get("width", 0) * s.get("height", 0))
                url = best.get("url")
                if url:
                    try:
                        caption = f"💬 Из ВК | {sender}" + (f"\n{text}" if text else "")
                        resp = requests.post(
                            f"{TG_API}/sendPhoto",
                            json={"chat_id": tg_cid, "photo": url, "caption": caption[:1024]},
                            timeout=25
                        ).json()
                        if resp.get("ok"):
                            sent_something = True
                            if len(caption) <= 1024:
                                text = ""
                    except Exception:
                        pass
    extras = []
    for att in atts:
        t = att.get("type")
        if t == "doc":
            extras.append(f"📎 {(att.get('doc') or {}).get('title', 'Документ')}")
        elif t == "audio":
            extras.append("🎵 Аудио")
        elif t == "video":
            extras.append("🎬 Видео")
        elif t and t != "photo":
            extras.append(f"📎 {t}")
    if extras:
        text = (text + "\n" if text else "") + " ".join(extras)
    if text:
        if tg_send_text(f"💬 Из ВК | {sender}:\n{text}", chat_id=tg_cid) is not None:
            sent_something = True
    return sent_something

def parse_vk_forward_command(clean_cmd):
    return extract_command_expr(clean_cmd, ("в тг", "переслать"))

def handle_vk_forward_command(msg, payload_text):
    reply = msg.get("reply_message")
    if reply:
        target = dict(reply)
        if payload_text:
            reply_text = (reply.get("text") or "").strip()
            target["text"] = (reply_text + "\n" if reply_text else "") + payload_text
        return forward_vk_to_tg(target)
    if payload_text or msg.get("attachments"):
        return forward_vk_to_tg({
            "from_id": msg.get("from_id"),
            "text": payload_text or "",
            "attachments": msg.get("attachments") or [],
        })
    return False

# ---------- Мониторинг и планировщик ----------
def background_monitor():
    log(f"🚀 Фоновый мониторинг NetSchool запущен! Интервал: {CHECK_INTERVAL} сек")
    log(f"💾 Состояние рассылки замен: {SENT_REPL_FILE}")
    auth_alert_sent = False
    while True:
        try:
            check_new_announcements()
            auth_alert_sent = False
        except requests.HTTPError as e:
            status = e.response.status_code if e.response is not None else None
            log(f"❌ NetSchool вернул HTTP {status}")
            if status in (401, 403) and not auth_alert_sent:
                notify_admins("⚠️ NetSchool не пускает бота. Проверь AUTH_TOKEN.")
                auth_alert_sent = True
        except Exception as e:
            log(f"❌ Ошибка проверки: {e}")
        time.sleep(CHECK_INTERVAL)

def unpin_old():
    info = load_pinned_info()
    pinned_date = info.get("date") or ""
    if not pinned_date or pinned_date >= now_msk().date().isoformat():
        return
    if info.get("vk_peer_id") and info.get("vk_msg_id"):
        try:
            vk.messages.unpin(peer_id=info["vk_peer_id"])
        except Exception as e:
            log(f"⚠️ Не удалось открепить ВК: {e}")
    if info.get("tg_chat_id") and info.get("tg_msg_id"):
        tg_unpin_message(info["tg_chat_id"], info["tg_msg_id"])
    clear_pinned_info()

def send_reminder(text):
    send_vk_message(get_target_peer_id(), text)
    tg_send_text(text)

def scheduler_loop():
    log("⏰ Планировщик (09:00 открепление / 10:30 3 урока / 11:30 обед) запущен!")
    while True:
        try:
            now = now_msk()
            today = now.date().isoformat()
            state = load_sched_state()

            if now.hour == 9 and state.get("unpin_date") != today:
                unpin_old()
                state["unpin_date"] = today
                save_sched_state(state)

            if now.weekday() < 5 and now.hour == 10 and now.minute >= 30 and state.get("three_lessons_checked") != today:
                # при ошибке запроса повторим на следующем круге
                count = len(fetch_classmeetings(now.date()))
                if count and is_three_lessons_today(count):
                    send_reminder("⏰ Сегодня всего 3 урока! Скоро будем кушать — приятного аппетита! 🍽")
                state["three_lessons_checked"] = today
                save_sched_state(state)

            if now.weekday() < 5 and now.hour == 11 and now.minute >= 30 and state.get("lunch_date") != today:
                # в каникулы и праздники уроков нет — не напоминаем
                if fetch_classmeetings(now.date()):
                    send_reminder("🍽 Скоро будем кушать! Приятного аппетита!")
                state["lunch_date"] = today
                save_sched_state(state)

        except Exception as e:
            log(f"⚠️ Ошибка планировщика: {e}")
            time.sleep(40)
        time.sleep(20)

# ---------- Админ-проверки ----------
def can_bind_vk(user_id):
    return user_id in VK_ADMIN_IDS

def can_bind_tg(user_id):
    return user_id in TG_ADMIN_IDS

# ---------- Ручной поиск замены ----------
def handle_manual_replacement_request(send_text, clean_cmd, send_found):
    if is_replacement_today_command(clean_cmd):
        target = now_msk().date()
    else:
        target = get_replacement_target_date()
    log(f"📨 Ручной запрос «{clean_cmd}»: целевая дата {target:%d.%m.%Y}")
    send_text(f"⏳ Ищу замену на {target:%d.%m.%Y}...")
    try:
        found = find_replacement_for_date(target)
        if found:
            send_found(found)
        else:
            send_text(f"📭 Замена на {target:%d.%m.%Y} пока не опубликована.")
    except Exception as e:
        log(f"⚠️ Ошибка ручного поиска замены: {e}")
        send_text("❌ Не удалось получить замену. Попробуй позже.")

# ---------- Помощь ----------
HELP_COMMON = (
    "🤖 Команды бота 10а:\n"
    "• замена / расписание — актуальная замена (до 15:00 МСК — на сегодня, с 15:00 — на завтра)\n"
    "• замена сегодня / замена на сегодня — замена на сегодня\n"
    "• дз / домашка / домашнее задание — ДЗ на завтра\n"
    "• дз сегодня / завтра / послезавтра / вчера / позавчера\n"
    "• дз на понедельник — ДЗ на день текущей недели\n"
    "• дз 17 / дз 17.12 / дз 17.12.26 / дз 17.12.2026 — ДЗ на дату\n"
    "• звонки — расписание звонков\n"
)
HELP_VK = HELP_COMMON + (
    "• ответь «в тг» или «переслать» — переслать сообщение в Telegram\n"
    "• проверить — проверить новые замены\n"
    "• статус — проверить работу бота\n"
    "• сюда — привязать чат (админ)"
)
HELP_TG = HELP_COMMON + "• сюда — привязать этот чат (админ)"

# ---------- ВК-команды ----------
def handle_vk_message(msg, group_id):
    peer_id = msg.get("peer_id")
    from_id = msg.get("from_id")
    original = (msg.get("text") or "").strip()
    # убираем обращение вида [club123|@bot]
    original = re.sub(r"^\[(?:club|public)\d+\|[^\]]*\][\s,]*", "", original)
    raw_text = original.lower()
    clean_cmd = raw_text.lstrip("/!.")

    homework_expr = extract_homework_expr(clean_cmd)
    forward_expr = parse_vk_forward_command(clean_cmd)
    is_from_bot = from_id is None or from_id <= 0
    is_cmd = (
        clean_cmd in BOT_COMMANDS
        or homework_expr is not None
        or forward_expr is not None
    )

    if peer_id == get_target_peer_id() and not is_from_bot and not is_cmd and not raw_text.startswith("/"):
        try:
            forward_vk_to_tg(msg)
        except Exception as e:
            log(f"⚠️ Ошибка пересылки ВК->ТГ: {e}")

    if forward_expr is not None:
        if peer_id != get_target_peer_id():
            send_vk_message(peer_id, "⚠️ Пересылка в ТГ доступна только из привязанного чата.")
            return
        # берём текст с исходным регистром
        payload = original[-len(forward_expr):] if forward_expr else ""
        try:
            forwarded = handle_vk_forward_command(msg, payload)
        except Exception as e:
            log(f"⚠️ Ошибка пересылки: {e}")
            forwarded = False
        send_vk_message(peer_id, "✅ Переслано в ТГ." if forwarded else "⚠️ Нечего пересылать.")

    elif clean_cmd in ["сюда", "автозамена", "привязать"]:
        if can_bind_vk(from_id):
            set_target_peer_id(peer_id)
            send_vk_message(peer_id, f"✅ Чат сохранён (ID: {peer_id})! Все новые замены будут автоматически прилетать сюда.")
        else:
            send_vk_message(peer_id, f"⛔ Нет прав на привязку чата. Твой ID: {from_id}. Добавь его в VK_ADMIN_IDS.")

    elif is_replacement_command(clean_cmd):
        handle_manual_replacement_request(
            lambda text: send_vk_message(peer_id, text),
            clean_cmd,
            lambda found: send_ann_to_vk(
                replacement_announcement(found), peer_id, prefix="📋",
                preloaded_bytes=found.file_bytes, preloaded_text=found.lessons_text,
                attachment=found.attachment
            ),
        )

    elif homework_expr is not None:
        handle_homework_request(peer_id, homework_expr)

    elif clean_cmd in ["проверить", "обнови", "обновить"]:
        send_vk_message(peer_id, "⏳ Проверяю свежие объявления в NetSchool...")
        try:
            check_new_announcements(force_notify_peer=peer_id)
        except Exception as e:
            log(f"⚠️ Ошибка проверки: {e}")
            send_vk_message(peer_id, "❌ Не удалось проверить. Попробуй позже.")

    elif clean_cmd in ["звонки", "расписание звонков"]:
        send_vk_message(peer_id, BELLS_TEXT)

    elif clean_cmd in ["статус", "пинг", "ping"]:
        uptime_min = int((time.time() - START_TIME) // 60)
        send_vk_message(peer_id, (
            f"🟢 Бот в сети!\n"
            f"⏱ Аптайм: {uptime_min} мин.\n"
            f"🔄 Последняя проверка NetSchool: {LAST_CHECK_STR}\n"
            f"🗓 Ручной поиск: {get_replacement_target_date():%d.%m.%Y}\n"
            f"💬 Чат автозамен: {get_target_peer_id()}"
        ))

    elif clean_cmd in ["помощь", "команды", "help"]:
        send_vk_message(peer_id, HELP_VK)

def listen_vk_commands():
    group_id = vk.groups.getById()[0]["id"]
    longpoll = VkBotLongPoll(vk_session, group_id)
    log("💬 Слушатель команд ВК запущен!")
    for event in longpoll.listen():
        if event.type != VkBotEventType.MESSAGE_NEW:
            continue
        try:
            handle_vk_message(event.object.message, group_id)
        except Exception as e:
            log(f"⚠️ Ошибка обработки сообщения ВК: {e}")

# ---------- ТГ-команды ----------
def handle_tg_message(msg):
    chat_id = (msg.get("chat") or {}).get("id")
    user_id = (msg.get("from") or {}).get("id")
    text = (msg.get("text") or "").strip().lower()
    if not chat_id or not text:
        return
    clean_cmd = text.lstrip("/!.")
    if clean_cmd.startswith("@"):
        parts = clean_cmd.split(maxsplit=1)
        clean_cmd = parts[1] if len(parts) > 1 else ""
    # /дз@имя_бота завтра -> дз завтра
    clean_cmd = re.sub(r"^([^\s@]+)@\w+", r"\1", clean_cmd)
    homework_expr = extract_homework_expr(clean_cmd)

    if clean_cmd in ["сюда", "привязать"]:
        if can_bind_tg(user_id):
            set_tg_chat_id(chat_id)
            tg_send_text(f"✅ Этот Telegram-чат сохранён (ID: {chat_id}).", chat_id=chat_id)
        else:
            tg_send_text(f"⛔ Нет прав. Твой ID: {user_id}", chat_id=chat_id)

    elif is_replacement_command(clean_cmd):
        handle_manual_replacement_request(
            lambda t: tg_send_text(t, chat_id=chat_id),
            clean_cmd,
            lambda found: send_ann_to_tg(
                replacement_announcement(found), chat_id=chat_id, prefix="📋",
                preloaded_bytes=found.file_bytes, preloaded_text=found.lessons_text,
                attachment=found.attachment
            ),
        )

    elif homework_expr is not None:
        try:
            target_date, note = resolve_date_expr(homework_expr)
        except ValueError as e:
            tg_send_text(f"❌ {e}", chat_id=chat_id)
            return
        tg_send_text(f"⏳ Получаю ДЗ на {make_date_label(target_date, note)}...", chat_id=chat_id)
        try:
            send_homework_to_tg(chat_id, target_date, note=note)
        except Exception as e:
            log(f"⚠️ Ошибка ДЗ: {type(e).__name__}")
            tg_send_text("❌ Не удалось получить ДЗ. Попробуй позже.", chat_id=chat_id)

    elif clean_cmd in ["звонки", "расписание звонков"]:
        tg_send_text(BELLS_TEXT, chat_id=chat_id)

    elif clean_cmd in ["помощь", "команды", "help", "start"]:
        tg_send_text(HELP_TG, chat_id=chat_id)

def listen_tg_commands():
    if not TG_API:
        return
    log("💬 Слушатель команд Telegram запущен!")
    offset = load_tg_offset()
    while True:
        try:
            params = {"timeout": 25}
            if offset is not None:
                params["offset"] = offset
            resp = requests.get(f"{TG_API}/getUpdates", params=params, timeout=35).json()
            if not resp.get("ok"):
                time.sleep(5)
                continue
            for upd in resp.get("result", []):
                offset = upd["update_id"] + 1
                save_tg_offset(offset)
                msg = upd.get("message") or {}
                if msg.get("from", {}).get("is_bot"):
                    continue
                msg_ts = msg.get("date")
                if msg_ts and (time.time() - msg_ts) > 300:
                    continue
                handle_tg_message(msg)
        except Exception as e:
            # без текста исключения: в нём может быть URL с токеном
            log(f"⚠️ Ошибка ТГ-слушателя: {type(e).__name__}")
            time.sleep(10)

def _run_worker(name, target):
    try:
        target()
    except BaseException as e:
        log(f"❌ Критическая ошибка в потоке {name}: {type(e).__name__}: {e}")
        traceback.print_exc()


def _thread_excepthook(args):
    log(f"❌ Необработанная ошибка в потоке {args.thread.name if args.thread else '?'}: {args.exc_type.__name__}: {args.exc_value}")
    traceback.print_exception(args.exc_type, args.exc_value, args.exc_traceback)


if __name__ == "__main__":
    threading.excepthook = _thread_excepthook
    for name, target in (
        ("monitor", background_monitor),
        ("scheduler", scheduler_loop),
        ("tg_listener", listen_tg_commands),
    ):
        threading.Thread(target=_run_worker, args=(name, target), name=name, daemon=True).start()
    while True:
        try:
            listen_vk_commands()
        except Exception as e:
            log(f"⚠️ Обрыв связи с ВК ({e}), переподключаюсь через 5 сек...")
            time.sleep(5)
        except BaseException as e:
            log(f"❌ Критическая ошибка главного потока: {type(e).__name__}: {e}")
            traceback.print_exc()
            raise
