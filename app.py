import json
import logging
import os
import tempfile
import html
import re
import asyncio
import base64
import sqlite3
from datetime import datetime, timedelta

import aiohttp
import xlsxwriter
from aiogram import Bot, Dispatcher, executor, types
from aiogram.contrib.fsm_storage.memory import MemoryStorage
from aiogram.utils.exceptions import BadRequest, MessageNotModified


BASE_DIR = os.path.dirname(__file__)
CONFIG_FILE = os.path.join(BASE_DIR, "config.json")
DATA_FILE = os.path.join(BASE_DIR, "data.json")
DB_FILE = os.path.join(BASE_DIR, "bot.db")


DEFAULT_CONFIG = {
    "bot_token": "",
    "admin_id": 5927517909,
    "project_add_price": 1000,
    "bonus_amount": 15000,
    "vip_price": 1_000_000,
    "auto_refresh_interval_minutes": 30,
    "openbudget_proxy_url": "",
    "openbudget_proxy_username": "",
    "openbudget_proxy_password": "",
    "captcha_proxy_url": "",
    "captcha_proxy_username": "",
    "captcha_proxy_password": "",
    "proxy_url": "",
    "proxy_username": "",
    "proxy_password": "",
    "access_captcha": "czBlNzJrNzJyNzJlMzl0",
    "two_captcha_api_key": "",
    "anti_captcha_api_key": "",
}

DEFAULT_DATA = {"users": {}}


def ensure_startup_files():
    if not os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "w", encoding="utf-8") as file:
            json.dump(DEFAULT_CONFIG, file, ensure_ascii=False, indent=2)

    if not os.path.exists(DATA_FILE):
        with open(DATA_FILE, "w", encoding="utf-8") as file:
            json.dump(DEFAULT_DATA, file, ensure_ascii=False, indent=2)


def init_cache_db():
    with sqlite3.connect(DB_FILE) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS votes_cache_user (
                user_id INTEGER NOT NULL,
                initiative_id TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                vote_count INTEGER NOT NULL,
                rows_json TEXT NOT NULL,
                PRIMARY KEY(user_id, initiative_id)
            )
            """
        )
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA busy_timeout=5000")
        conn.commit()


def resolve_api_token() -> str:
    if not os.path.exists(CONFIG_FILE):
        return ""
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as file:
            config_data = json.load(file)
    except Exception:
        logging.exception("Config o'qishda xato: %s", CONFIG_FILE)
        return ""
    if not isinstance(config_data, dict):
        return ""
    return str(config_data.get("bot_token", "")).strip()


def load_local_config() -> dict:
    if not os.path.exists(CONFIG_FILE):
        return {}
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as file:
            config_data = json.load(file)
    except Exception:
        logging.exception("Config o'qishda xato: %s", CONFIG_FILE)
        return {}
    return config_data if isinstance(config_data, dict) else {}


def save_local_config():
    write_json(CONFIG_FILE, LOCAL_CONFIG)


ensure_startup_files()
init_cache_db()

API_TOKEN = resolve_api_token()
if not API_TOKEN:
    raise RuntimeError(
        "config.json yaratildi, lekin bot_token bo'sh. "
        "Fayl ichiga token yozib qayta ishga tushiring."
    )

LOCAL_CONFIG = load_local_config()


logging.basicConfig(level=logging.INFO)

PROJECT_ADD_PRICE = 1000
CHECK_PRICE = 1000
BULK_PRICE_PER_NUMBER = 200
EXCEL_PRICE = 2000
BONUS_AMOUNT = int(LOCAL_CONFIG.get("bonus_amount", 15000) or 15000)
VIP_PRICE = int(LOCAL_CONFIG.get("vip_price", 1_000_000) or 1_000_000)
BONUS_INTERVAL = timedelta(hours=24)
ADMIN_ID = int(LOCAL_CONFIG.get("admin_id", 5927517909) or 5927517909)
AUTO_REFRESH_INTERVAL_MINUTES = max(1, int(LOCAL_CONFIG.get("auto_refresh_interval_minutes", 30) or 30))
AUTO_REFRESH_INTERVAL_SECONDS = AUTO_REFRESH_INTERVAL_MINUTES * 60

OPENBUDGET_HEADERS = {
    "Accept": "application/json, text/plain, */*",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/145.0.0.0 Safari/537.36",
    "Origin": "https://openbudget.uz",
    "Referer": "https://openbudget.uz/",
}

ACCESS_CAPTCHA = str(LOCAL_CONFIG.get("access_captcha", "czBlNzJrNzJyNzJlMzl0")).strip()
OPENBUDGET_PROXY_URL = ""
CAPTCHA_PROXY_URL = ""


TWO_CAPTCHA_API_KEY = str(
    LOCAL_CONFIG.get("two_captcha_api_key")
    or LOCAL_CONFIG.get("anti_captcha_api_key")
    or ""
).strip()


def make_connector():
    return aiohttp.TCPConnector(limit=100, ttl_dns_cache=300)


def make_session():
    return aiohttp.ClientSession(connector=make_connector())


def _http_kwargs(timeout_seconds: int, service: str = "openbudget") -> dict:
    return {
        "timeout": aiohttp.ClientTimeout(
            total=timeout_seconds,
            connect=20,
            sock_connect=20,
            sock_read=timeout_seconds,
        ),
    }

bot = Bot(token=API_TOKEN, parse_mode="HTML")
dp = Dispatcher(bot, storage=MemoryStorage())

user_state = {}
active_project_actions = set()


def read_json(path: str, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as file:
            return json.load(file)
    except Exception:
        logging.exception("JSON o'qishda xato: %s", path)
        return default


def write_json(path: str, data):
    directory = os.path.dirname(path) or "."
    os.makedirs(directory, exist_ok=True)
    fd, temp_path = tempfile.mkstemp(prefix=".tmp_", suffix=".json", dir=directory)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as file:
            json.dump(data, file, ensure_ascii=False, indent=2)
            file.flush()
            os.fsync(file.fileno())
        os.replace(temp_path, path)
    except Exception:
        if os.path.exists(temp_path):
            os.remove(temp_path)
        raise


data = read_json(DATA_FILE, DEFAULT_DATA)
if not isinstance(data, dict):
    data = {"users": {}}
data.setdefault("users", {})

def save_data():
    write_json(DATA_FILE, data)


def get_cached_votes(user_id: int, initiative_id: str) -> list:
    key = str(initiative_id or "").strip()
    if not key or key == "Aniqlanmadi":
        return []
    with sqlite3.connect(DB_FILE) as conn:
        conn.execute("PRAGMA busy_timeout=5000")
        row = conn.execute(
            "SELECT rows_json FROM votes_cache_user WHERE user_id = ? AND initiative_id = ?",
            (int(user_id), key),
        ).fetchone()
    if not row:
        return []
    try:
        rows = json.loads(str(row[0] or "[]"))
    except Exception:
        return []
    return rows if isinstance(rows, list) else []


def set_cached_votes(user_id: int, initiative_id: str, rows: list):
    key = str(initiative_id or "").strip()
    if not key or key == "Aniqlanmadi":
        return
    payload = json.dumps(rows or [], ensure_ascii=False)
    with sqlite3.connect(DB_FILE) as conn:
        conn.execute("PRAGMA busy_timeout=5000")
        conn.execute(
            """
            INSERT INTO votes_cache_user (user_id, initiative_id, updated_at, vote_count, rows_json)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(user_id, initiative_id) DO UPDATE SET
                updated_at=excluded.updated_at,
                vote_count=excluded.vote_count,
                rows_json=excluded.rows_json
            """,
            (int(user_id), key, now().strftime("%Y-%m-%d %H:%M:%S"), len(rows or []), payload),
        )
        conn.commit()


def delete_cached_votes(user_id: int, initiative_id: str):
    key = str(initiative_id or "").strip()
    if not key or key == "Aniqlanmadi":
        return
    with sqlite3.connect(DB_FILE) as conn:
        conn.execute("PRAGMA busy_timeout=5000")
        conn.execute(
            "DELETE FROM votes_cache_user WHERE user_id = ? AND initiative_id = ?",
            (int(user_id), key),
        )
        conn.commit()


def search_votes_in_rows(rows: list, query_digits: str, max_matches: int = 50) -> list:
    query = re.sub(r"\D", "", query_digits or "")
    if not query:
        return []
    matches = []
    for row in rows or []:
        raw_phone = str(row.get("phone") or row.get("phoneNumber") or row.get("telefon") or "")
        if _phone_query_matches(raw_phone, query):
            matches.append(
                {
                    "phone": _mask_phone_for_report(raw_phone),
                    "time": _format_vote_time(str(row.get("date") or row.get("createdAt") or row.get("voteDate") or row.get("sana") or "")),
                }
            )
            if len(matches) >= max_matches:
                break
    return matches


def money(amount: int) -> str:
    return f"{int(amount):,}".replace(",", " ")


def is_admin_user(user_id: int) -> bool:
    try:
        return int(user_id) == int(ADMIN_ID)
    except Exception:
        return False


def set_vip_price(value: int):
    global VIP_PRICE
    VIP_PRICE = int(value)
    LOCAL_CONFIG["vip_price"] = int(value)
    save_local_config()


def set_bonus_amount(value: int):
    global BONUS_AMOUNT
    BONUS_AMOUNT = int(value)
    LOCAL_CONFIG["bonus_amount"] = int(value)
    save_local_config()


def set_auto_refresh_interval_minutes(value: int):
    global AUTO_REFRESH_INTERVAL_MINUTES, AUTO_REFRESH_INTERVAL_SECONDS
    AUTO_REFRESH_INTERVAL_MINUTES = max(1, int(value))
    AUTO_REFRESH_INTERVAL_SECONDS = AUTO_REFRESH_INTERVAL_MINUTES * 60
    LOCAL_CONFIG["auto_refresh_interval_minutes"] = AUTO_REFRESH_INTERVAL_MINUTES
    save_local_config()


def now() -> datetime:
    return datetime.now()


def get_user(from_user: types.User) -> dict:
    uid = str(from_user.id)
    users = data.setdefault("users", {})
    user = users.setdefault(
        uid,
        {
            "full_name": from_user.full_name,
            "balance": 0,
            "projects": [],
            "transactions": [],
            "bonus_last_claim": None,
            "vip": False,
        },
    )
    user["full_name"] = from_user.full_name
    user.setdefault("balance", 0)
    user.setdefault("projects", [])
    user.setdefault("transactions", [])
    user.setdefault("bonus_last_claim", None)
    user.setdefault("vip", False)
    user["projects"] = normalize_projects(user.get("projects", []))
    return user


def get_user_by_id(user_id: int, full_name: str = "") -> dict:
    uid = str(user_id)
    users = data.setdefault("users", {})
    user = users.setdefault(
        uid,
        {
            "full_name": full_name or f"User {uid}",
            "balance": 0,
            "projects": [],
            "transactions": [],
            "bonus_last_claim": None,
            "vip": False,
        },
    )
    if full_name:
        user["full_name"] = full_name
    user.setdefault("balance", 0)
    user.setdefault("projects", [])
    user.setdefault("transactions", [])
    user.setdefault("bonus_last_claim", None)
    user.setdefault("vip", False)
    user["projects"] = normalize_projects(user.get("projects", []))
    return user


def extract_initiative_id(link: str) -> str:
    found = re.findall(r"[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}", str(link or ""))
    return found[-1] if found else "Aniqlanmadi"


def build_project_entry(link: str) -> dict:
    initiative_id = extract_initiative_id(link)
    return {
        "link": link,
        "initiative_id": initiative_id,
        "api_votes": 0,
        "loaded_votes": 0,
        "pages": 0,
        "updated_at": now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def normalize_projects(projects: list) -> list:
    normalized = []
    for item in projects or []:
        if isinstance(item, dict):
            link = str(item.get("link", "")).strip()
            if not link:
                continue
            entry = build_project_entry(link)
            entry.update({k: v for k, v in item.items() if k in entry and v not in (None, "")})
            normalized.append(entry)
            continue
        link = str(item).strip()
        if link:
            normalized.append(build_project_entry(link))
    return normalized


def get_project(user: dict, index: int):
    projects = normalize_projects(user.get("projects", []))
    user["projects"] = projects
    if index < 0 or index >= len(projects):
        return None
    return projects[index]


def normalize_phone(value: str) -> str:
    digits = re.sub(r"\D", "", str(value or ""))
    if len(digits) == 9:
        return f"998{digits}"
    if len(digits) == 12 and digits.startswith("998"):
        return digits
    if len(digits) > 12:
        return digits[-12:]
    if len(digits) >= 4:
        return digits
    return ""


def _phone_query_matches(record_phone: str, query_digits: str) -> bool:
    r = re.sub(r"\D", "", record_phone or "")
    q = re.sub(r"\D", "", query_digits or "")
    if not r or not q or len(q) < 4:
        return False

    # Query uzunligiga teng oxirgi raqamlar bo'yicha aniq taqqoslash.
    # Misol: 73-01-40 -> 730140, 731140 -> 731140, 1140 -> oxirgi 4 ta.
    n = min(len(q), len(r))
    if n < 4:
        return False
    return r[-n:] == q[-n:]


def _format_vote_time(raw_time: str) -> str:
    if not raw_time:
        return "Noma'lum"
    text = str(raw_time)
    match = re.match(r"(\d{4}-\d{2}-\d{2})[T\s](\d{2}:\d{2})", text)
    if match:
        return f"{match.group(1)} {match.group(2)}"
    return text[:16]


def _mask_phone_for_report(value: str) -> str:
    digits = normalize_phone(value)
    if len(digits) >= 6:
        tail = digits[-6:]
        return f"**-*{tail[0:2]}-{tail[2:4]}-{tail[4:6]}"
    return "**-*--"


def save_captcha_image(image_b64: str, chat_id: int) -> str:
    ext = "jpg"
    payload = image_b64
    if "," in payload:
        header, payload = payload.split(",", 1)
        if "image/png" in header:
            ext = "png"
        elif "image/webp" in header:
            ext = "webp"
    image_bytes = base64.b64decode(payload)
    path = os.path.join(tempfile.gettempdir(), f"ob_captcha_{chat_id}.{ext}")
    with open(path, "wb") as file:
        file.write(image_bytes)
    return path


def extract_base64_payload(image_b64: str) -> str:
    payload = str(image_b64 or "").strip()
    if "," in payload:
        _, payload = payload.split(",", 1)
    return payload.strip()


async def get_captcha_data() -> dict:
    headers = OPENBUDGET_HEADERS.copy()
    headers["access-captcha"] = ACCESS_CAPTCHA
    async with make_session() as session:
        async with session.get(
            "https://openbudget.uz/api/v2/vote/captcha-2",
            headers=headers,
            **_http_kwargs(45, service="captcha"),
        ) as resp:
            if resp.status != 200:
                text = await resp.text()
                raise ValueError(f"Captcha olishda xato ({resp.status}): {text[:300]}")
            data = await resp.json()

    if not isinstance(data, dict) or not data.get("image") or not data.get("captchaKey"):
        raise ValueError("Captcha ma'lumoti to'liq kelmadi")

    return data


async def solve_image_with_2captcha(image_b64: str) -> str:
    if not TWO_CAPTCHA_API_KEY:
        return ""

    body = extract_base64_payload(image_b64)
    if not body:
        return ""

    async with make_session() as session:
        async with session.post(
            "https://2captcha.com/in.php",
            data={
                "key": TWO_CAPTCHA_API_KEY,
                "method": "base64",
                "body": body,
                "json": 1,
            },
            **_http_kwargs(45, service="captcha"),
        ) as resp:
            create_data = await resp.json(content_type=None)

        if int(create_data.get("status", 0) or 0) != 1:
            error_text = str(create_data.get("request") or "Noma'lum xato")
            raise ValueError(f"2captcha create xato: {error_text}")

        task_id = int(create_data.get("request") or 0)
        if not task_id:
            raise ValueError("2captcha task id kelmadi")

        for _ in range(25):
            await asyncio.sleep(3)
            async with session.get(
                "https://2captcha.com/res.php",
                params={
                    "key": TWO_CAPTCHA_API_KEY,
                    "action": "get",
                    "id": task_id,
                    "json": 1,
                },
                **_http_kwargs(45, service="captcha"),
            ) as resp:
                result_data = await resp.json(content_type=None)

            if int(result_data.get("status", 0) or 0) != 1:
                response_text = str(result_data.get("request") or "")
                if response_text == "CAPCHA_NOT_READY":
                    continue
                raise ValueError(f"2captcha result xato: {response_text}")

            text = str(result_data.get("request") or "").strip()
            if text:
                return text
            else:
                continue

    raise ValueError("2captcha timeout")


async def get_initiative_token_data(initiative_id: str, captcha_key: str, captcha_result: str) -> dict:
    payload = {
        "initiativeId": initiative_id,
        "captchaKey": captcha_key,
        "captchaResult": captcha_result,
    }
    async with make_session() as session:
        async with session.post(
            "https://openbudget.uz/api/v2/info/get-initiative-token",
            headers=OPENBUDGET_HEADERS,
            json=payload,
            **_http_kwargs(45),
        ) as resp:
            if resp.status != 200:
                text = await resp.text()
                if "PAYMENT_REQUIRED" in str(text or ""):
                    raise ValueError("OpenBudget PAYMENT_REQUIRED: hisobda to'lov talab qilinmoqda")
                raise ValueError(f"Token olinmadi ({resp.status}): {text[:180]}")
            data = await resp.json()
    if not isinstance(data, dict) or not data.get("token"):
        raise ValueError("Token javobda yo'q")
    return data


async def get_initiative_info(public_uuid: str) -> dict:
    request_url = f"https://openbudget.uz/api/v2/info/initiative/{public_uuid}"
    try:
        async with make_session() as session:
            async with session.get(
                request_url,
                headers=OPENBUDGET_HEADERS,
                **_http_kwargs(30, service="openbudget"),
            ) as resp:
                if resp.status != 200:
                    logging.warning("OpenBudget initiative info status=%s uuid=%s", resp.status, public_uuid)
                    return {}
                data = await resp.json(content_type=None)
        return data if isinstance(data, dict) else {}
    except asyncio.TimeoutError:
        logging.warning("OpenBudget initiative info timeout: %s", public_uuid)
        return {}
    except aiohttp.ClientError as error:
        logging.warning("OpenBudget initiative info client error: %s", error)
        return {}
    except Exception as error:
        logging.warning("OpenBudget initiative info unknown error: %s", error)
        return {}


def extract_total_votes_from_info(info) -> int:
    if isinstance(info, dict):
        for key, value in info.items():
            key_lower = str(key).lower()
            if key_lower in {"totalvotes", "votescount", "votecount", "total_votes", "totalVote".lower()}:
                try:
                    return int(value)
                except Exception:
                    pass
            nested = extract_total_votes_from_info(value)
            if nested is not None:
                return nested
    elif isinstance(info, list):
        for item in info:
            nested = extract_total_votes_from_info(item)
            if nested is not None:
                return nested
    return None


async def get_public_total_votes(project_link: str):
    try:
        async with make_session() as session:
            async with session.get(
                project_link,
                headers=OPENBUDGET_HEADERS,
                **_http_kwargs(60, service="openbudget"),
            ) as resp:
                if resp.status != 200:
                    logging.warning("OpenBudget public page status=%s url=%s", resp.status, project_link)
                    return None
                page_html = await resp.text()

        patterns = [
            r"Jami\s+ovozlar\s+soni\s*[-:]\s*([\d\s\u00A0]+)",
            r"Жами\s+овозлар\s+сони\s*[-:]\s*([\d\s\u00A0]+)",
        ]
        for pattern in patterns:
            match = re.search(pattern, page_html, flags=re.IGNORECASE)
            if not match:
                continue
            raw = match.group(1).replace("\u00A0", " ")
            digits = re.sub(r"\D", "", raw)
            if digits:
                return int(digits)

        json_like = re.findall(
            r'"(?:totalVotes|votesCount|voteCount)"\s*:\s*(\d+)',
            page_html,
            flags=re.IGNORECASE,
        )
        if json_like:
            return max(int(item) for item in json_like)

        return None

    except Exception as error:
        logging.exception("OpenBudget public total unknown error: %s", error)
        return None


def _extract_votes_content(payload: dict):
    if not isinstance(payload, dict):
        return []
    if isinstance(payload.get("content"), list):
        return payload.get("content", [])
    if isinstance(payload.get("votes"), list):
        return payload.get("votes", [])
    if isinstance(payload.get("data"), list):
        return payload.get("data", [])
    if isinstance(payload.get("data"), dict) and isinstance(payload["data"].get("content"), list):
        return payload["data"].get("content", [])
    return []


def _vote_fetch_strategies(token: str, public_uuid: str, size: int):
    auth_headers = {**OPENBUDGET_HEADERS, "Authorization": f"Bearer {token}"}
    token_headers = {**OPENBUDGET_HEADERS, "x-initiative-token": token}
    return [
        {"url": lambda page: f"https://openbudget.uz/api/v2/info/votes/{token}?page={page}&size={size}", "headers": OPENBUDGET_HEADERS},
        {"url": lambda page: f"https://openbudget.uz/api/v2/info/votes/{token}?page={page}&size={size}", "headers": auth_headers},
        {"url": lambda page: f"https://openbudget.uz/api/v2/info/votes/{public_uuid}?token={token}&page={page}&size={size}", "headers": OPENBUDGET_HEADERS},
        {"url": lambda page: f"https://openbudget.uz/api/v2/info/votes/{public_uuid}?initiativeToken={token}&page={page}&size={size}", "headers": OPENBUDGET_HEADERS},
        {"url": lambda page: f"https://openbudget.uz/api/v2/info/votes/{public_uuid}?page={page}&size={size}", "headers": auth_headers},
        {"url": lambda page: f"https://openbudget.uz/api/v2/info/votes/{public_uuid}?page={page}&size={size}", "headers": token_headers},
    ]


async def fetch_vote_stats_by_token(token: str, public_uuid: str) -> dict:
    best_stats = None
    async with make_session() as session:
        for strategy in _vote_fetch_strategies(token, public_uuid, 500):
            async with session.get(strategy["url"](0), headers=strategy["headers"], **_http_kwargs(40)) as resp:
                if resp.status != 200:
                    continue
                data = await resp.json()

            first_content = _extract_votes_content(data)
            per_page = len(first_content)
            if per_page == 0:
                continue

            total_elements = data.get("totalElements")
            if isinstance(total_elements, int) and total_elements >= 0:
                pages = (total_elements // per_page) + (1 if total_elements % per_page else 0)
                candidate = {"total_votes": total_elements, "pages": pages}
                if best_stats is None or int(candidate["total_votes"]) > int(best_stats["total_votes"]):
                    best_stats = candidate
                continue

            total_pages = data.get("totalPages")
            if isinstance(total_pages, int) and total_pages > 0:
                last_page_idx = total_pages - 1
                async with session.get(strategy["url"](last_page_idx), headers=strategy["headers"], **_http_kwargs(40)) as resp:
                    if resp.status != 200:
                        continue
                    last_data = await resp.json()
                last_count = len(_extract_votes_content(last_data))
                total_votes = max(0, last_page_idx * per_page + last_count)
                candidate = {"total_votes": total_votes, "pages": total_pages}
                if best_stats is None or int(candidate["total_votes"]) > int(best_stats["total_votes"]):
                    best_stats = candidate
                continue

    if best_stats:
        return best_stats
    raise ValueError("OpenBudget statistikani olib bo'lmadi")


async def search_votes_by_token(token: str, public_uuid: str, query_digits: str, max_matches: int = 50) -> list:
    query = re.sub(r"\D", "", query_digits or "")
    if not query:
        return []
    async with make_session() as session:
        for strategy in _vote_fetch_strategies(token, public_uuid, 200):
            matches = []
            for page in range(300):
                async with session.get(strategy["url"](page), headers=strategy["headers"], **_http_kwargs(40)) as resp:
                    if resp.status in (404, 410, 412) or resp.status != 200:
                        break
                    data = await resp.json()
                content = _extract_votes_content(data)
                if not content:
                    break
                for row in content:
                    raw_phone = str(row.get("phone") or row.get("phoneNumber") or row.get("telefon") or "")
                    if _phone_query_matches(raw_phone, query):
                        matches.append(
                            {
                                "phone": _mask_phone_for_report(raw_phone),
                                "time": _format_vote_time(str(row.get("date") or row.get("createdAt") or row.get("voteDate") or row.get("sana") or "")),
                            }
                        )
                        if len(matches) >= max_matches:
                            return matches
                if data.get("last"):
                    break
            if matches:
                return matches
    return []


async def fetch_votes_by_token(token: str, public_uuid: str, limit: int = 0) -> list:
    rows = []

    async def _fetch_page_content(session, strategy, page: int):
        async with session.get(strategy["url"](page), headers=strategy["headers"], **_http_kwargs(40)) as resp:
            if resp.status in (404, 410, 412) or resp.status != 200:
                return None
            data = await resp.json()
        return data, _extract_votes_content(data)

    async with make_session() as session:
        for strategy in _vote_fetch_strategies(token, public_uuid, 500):
            rows = []
            first = await _fetch_page_content(session, strategy, 0)
            if first is None:
                continue

            first_data, first_content = first
            if not first_content:
                continue

            rows.extend(first_content)
            if limit and len(rows) >= limit:
                return rows[:limit]
            if first_data.get("last"):
                return rows[:limit] if limit else rows

            total_pages = first_data.get("totalPages")
            if isinstance(total_pages, int) and total_pages > 1:
                pages = list(range(1, total_pages))
                batch_size = 8
                failed = False
                for i in range(0, len(pages), batch_size):
                    batch = pages[i:i + batch_size]
                    results = await asyncio.gather(
                        *[_fetch_page_content(session, strategy, p) for p in batch],
                        return_exceptions=True,
                    )
                    for result in results:
                        if isinstance(result, Exception) or result is None:
                            failed = True
                            break
                        _, content = result
                        if content:
                            rows.extend(content)
                            if limit and len(rows) >= limit:
                                return rows[:limit]
                    if failed:
                        break
                if not failed and rows:
                    return rows[:limit] if limit else rows
                rows = []
                continue

            for page in range(1, 5000):
                page_data = await _fetch_page_content(session, strategy, page)
                if page_data is None:
                    rows = []
                    break
                data, content = page_data
                if not content:
                    break
                rows.extend(content)
                if limit and len(rows) >= limit:
                    return rows[:limit]
                if data.get("last"):
                    return rows[:limit] if limit else rows
            if rows:
                return rows[:limit] if limit else rows
    if rows:
        return rows[:limit] if limit else rows
    raise ValueError("Ovozlar ro'yxatini olish imkoni bo'lmadi")


def build_votes_excel_file(votes: list, initiative_id: str, link: str, public_total: int = None) -> str:
    file_path = os.path.join(tempfile.gettempdir(), f"votes_{initiative_id[:8]}.xlsx")
    workbook = xlsxwriter.Workbook(file_path)
    worksheet = workbook.add_worksheet("Ovozlar")
    worksheet.set_column(0, 0, 6)
    worksheet.set_column(1, 1, 22)
    worksheet.set_column(2, 2, 20)
    total_line = int(public_total) if isinstance(public_total, int) and public_total >= 0 else len(votes)
    worksheet.write(0, 0, "OpenBudget")
    worksheet.write(1, 0, f"Jami ovozlar (sayt): {total_line}")
    worksheet.write(2, 0, f"Excelga yuklangan yozuvlar: {len(votes)}")
    worksheet.write(3, 0, f"Initiative ID: {initiative_id}")
    worksheet.write(4, 0, f"Link: {link}")
    worksheet.write(6, 0, "T/R")
    worksheet.write(6, 1, "Telefon raqam")
    worksheet.write(6, 2, "Sana")
    for idx, row in enumerate(votes, 1):
        raw_phone = str(row.get("phone") or row.get("phoneNumber") or row.get("telefon") or "")
        raw_time = str(row.get("date") or row.get("createdAt") or row.get("voteDate") or row.get("sana") or "")
        worksheet.write(6 + idx, 0, idx)
        worksheet.write(6 + idx, 1, _mask_phone_for_report(raw_phone))
        worksheet.write(6 + idx, 2, _format_vote_time(raw_time))
    workbook.close()
    return file_path


async def refresh_project_snapshot(project: dict):
    link = str(project.get("link") or "")
    initiative_id = extract_initiative_id(link)
    public_total = await get_public_total_votes(link)
    if public_total is None and initiative_id != "Aniqlanmadi":
        info = await get_initiative_info(initiative_id)
        public_total = extract_total_votes_from_info(info)
    project["initiative_id"] = initiative_id
    if public_total is None:
        total_votes = int(project.get("api_votes", 0) or 0)
    else:
        total_votes = int(public_total)
    project["api_votes"] = total_votes
    project["loaded_votes"] = total_votes
    project["pages"] = (total_votes // 12) + (1 if total_votes % 12 else 0) if total_votes else 0
    project["updated_at"] = now().strftime("%Y-%m-%d %H:%M:%S")
    return project


async def refresh_project_with_fallback(user_id: int, project: dict):
    old_total = int(project.get("api_votes", 0) or 0)
    link = str(project.get("link") or "")
    initiative_id = str(project.get("initiative_id") or "")
    if initiative_id == "Aniqlanmadi":
        initiative_id = extract_initiative_id(link)

    token_total = None
    token_pages = 0
    if initiative_id and initiative_id != "Aniqlanmadi" and TWO_CAPTCHA_API_KEY:
        for _ in range(2):
            try:
                captcha_data = await get_captcha_data()
                captcha_key = str(captcha_data.get("captchaKey") or "")
                captcha_image = str(captcha_data.get("image") or "")
                solved_text = await solve_image_with_2captcha(captcha_image)
                token_data = await get_initiative_token_data(initiative_id, captcha_key, solved_text)
                token = str(token_data.get("token") or "")
                if not token:
                    continue
                stats = await fetch_vote_stats_by_token(token, initiative_id)
                token_total = int(stats.get("total_votes", 0) or 0)
                token_pages = int(stats.get("pages", 0) or 0)
                break
            except Exception:
                await asyncio.sleep(1)

    public_total = None
    for _ in range(3):
        public_total = await get_public_total_votes(link)
        if public_total is None and initiative_id != "Aniqlanmadi":
            info = await get_initiative_info(initiative_id)
            public_total = extract_total_votes_from_info(info)
        if public_total is not None:
            break
        await asyncio.sleep(1)

    cached_rows = get_cached_votes(user_id, initiative_id)
    reliable = False

    if token_total is not None:
        # Token orqali kelgan son eng ishonchli manba.
        new_total = int(token_total)
        reliable = True
    elif public_total is not None:
        # Public parser xato 0 qaytarishi mumkin, shuning uchun kamaytirib yubormaymiz.
        candidate = int(public_total)
        if old_total > 0 and candidate == 0:
            new_total = old_total
        else:
            new_total = max(old_total, candidate)
        reliable = True
    elif cached_rows:
        new_total = max(old_total, len(cached_rows))
        reliable = True
    else:
        new_total = old_total

    project["initiative_id"] = initiative_id
    project["api_votes"] = new_total
    project["loaded_votes"] = len(cached_rows) if cached_rows else new_total
    project["pages"] = token_pages if token_pages > 0 else ((new_total // 12) + (1 if new_total % 12 else 0) if new_total else 0)
    project["updated_at"] = now().strftime("%Y-%m-%d %H:%M:%S")
    return old_total, new_total, reliable


async def auto_refresh_project_on_add(user_id: int, project: dict):
    await refresh_project_with_fallback(user_id, project)


def add_transaction(user: dict, tx_type: str, amount: int, note: str):
    user.setdefault("transactions", []).insert(
        0,
        {
            "type": tx_type,
            "amount": int(amount),
            "note": note,
            "time": now().strftime("%Y-%m-%d %H:%M:%S"),
        },
    )
    user["transactions"] = user["transactions"][:30]


def bonus_remaining(user: dict) -> timedelta:
    last_claim = user.get("bonus_last_claim")
    if not last_claim:
        return timedelta(0)
    try:
        claimed_at = datetime.fromisoformat(last_claim)
    except ValueError:
        return timedelta(0)
    remain = BONUS_INTERVAL - (now() - claimed_at)
    return remain if remain.total_seconds() > 0 else timedelta(0)


def is_bonus_ready(user: dict) -> bool:
    return bonus_remaining(user).total_seconds() <= 0


def format_remaining(delta: timedelta) -> str:
    total_seconds = max(int(delta.total_seconds()), 0)
    hours, remainder = divmod(total_seconds, 3600)
    minutes, _ = divmod(remainder, 60)
    return f"{hours} soat {minutes} daqiqadan keyin"


def _format_votes_count(value: int) -> str:
    return f"{int(value):,}"


async def auto_refresh_and_notify_once():
    users = data.get("users") or {}
    changed = False

    for uid_text, user in users.items():
        try:
            uid = int(uid_text)
        except Exception:
            continue

        projects = normalize_projects(user.get("projects", []))
        user["projects"] = projects

        for project in projects:
            link = str(project.get("link") or "")
            if not link:
                continue

            initiative_id = str(project.get("initiative_id") or "")
            if initiative_id == "Aniqlanmadi":
                initiative_id = extract_initiative_id(link)

            old_total = int(project.get("api_votes", 0) or 0)
            public_total = None
            last_error_text = ""
            for _ in range(3):
                try:
                    public_total = await get_public_total_votes(link)
                    if public_total is None and initiative_id != "Aniqlanmadi":
                        info = await get_initiative_info(initiative_id)
                        public_total = extract_total_votes_from_info(info)
                    if public_total is not None:
                        break
                    last_error_text = "Jami ovozlar aniqlanmadi"
                except Exception as inner_error:
                    last_error_text = str(inner_error)
                await asyncio.sleep(1)

            if public_total is None:
                cached_rows = get_cached_votes(uid, initiative_id)
                if cached_rows:
                    new_total = len(cached_rows)
                else:
                    new_total = old_total
                logging.debug("Auto refresh fallback ishladi (%s): %s", link, last_error_text or "public total yo'q")
            else:
                new_total = int(public_total)

            delta = new_total - old_total
            project["initiative_id"] = initiative_id
            project["api_votes"] = new_total
            project["loaded_votes"] = new_total
            project["pages"] = (new_total // 12) + (1 if new_total % 12 else 0) if new_total else 0
            project["updated_at"] = now().strftime("%Y-%m-%d %H:%M:%S")
            if new_total != old_total:
                changed = True

            # Auto-refresh foydalanuvchiga xabar yubormasdan, faqat ichki holatni yangilaydi.

    if changed:
        save_data()


async def auto_refresh_loop():
    await asyncio.sleep(15)
    while True:
        try:
            await auto_refresh_and_notify_once()
        except Exception:
            logging.exception("Auto refresh loop xato")
        await asyncio.sleep(AUTO_REFRESH_INTERVAL_SECONDS)


async def on_startup(_: Dispatcher):
    asyncio.create_task(auto_refresh_loop())


def main_menu_keyboard() -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=1)
    kb.add(types.InlineKeyboardButton("📁 Loyihalarim", callback_data="menu:projects"))
    kb.add(types.InlineKeyboardButton("💰 Hisobim", callback_data="menu:account"))
    kb.add(types.InlineKeyboardButton("📖 Foydalanish qo'llanmasi", callback_data="menu:guide"))
    kb.add(types.InlineKeyboardButton("🎁 Bonus olish", callback_data="menu:bonus"))
    kb.add(types.InlineKeyboardButton("👑 VIP obuna", callback_data="menu:vip"))
    return kb


def back_keyboard(target: str = "home") -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup()
    kb.add(types.InlineKeyboardButton("⬅️ Orqaga", callback_data=f"menu:{target}"))
    return kb


def projects_keyboard(user: dict) -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=1)
    projects = user.get("projects", [])
    for index, project in enumerate(projects, start=1):
        link = project.get("link", "")
        short_link = link if len(link) <= 60 else f"{link[:57]}..."
        kb.add(types.InlineKeyboardButton(f"📋 {short_link}", callback_data=f"project:view:{index - 1}"))
    kb.add(types.InlineKeyboardButton("➕ Loyiha qo'shish", callback_data="project:add"))
    if projects:
        kb.add(types.InlineKeyboardButton("🗑 Loyiha o'chirish", callback_data="project:delete_menu"))
    kb.add(types.InlineKeyboardButton("⬅️ Orqaga", callback_data="menu:home"))
    return kb


def project_delete_keyboard(user: dict) -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=1)
    for index, project in enumerate(user.get("projects", []), start=1):
        link = project.get("link", "")
        kb.add(types.InlineKeyboardButton(f"🗑 {index}-loyiha", callback_data=f"project:delete:{index - 1}"))
    kb.add(types.InlineKeyboardButton("⬅️ Orqaga", callback_data="menu:projects"))
    return kb


def project_actions_keyboard(index: int) -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=1)
    kb.add(types.InlineKeyboardButton("🔍 Ovoz tekshirish", callback_data=f"project_action:check:{index}"))
    kb.add(types.InlineKeyboardButton("📋 Ommaviy tekshirish", callback_data=f"project_action:bulk:{index}"))
    kb.add(types.InlineKeyboardButton("📩 Excel yuklash", callback_data=f"project_action:excel:{index}"))
    kb.add(types.InlineKeyboardButton("🔄 Yangilash", callback_data=f"project_action:refresh:{index}"))
    kb.add(types.InlineKeyboardButton("⬅️ Loyihalarimga", callback_data="menu:projects"))
    return kb


def project_back_keyboard(index: int) -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup()
    kb.add(types.InlineKeyboardButton("⬅️ Orqaga", callback_data=f"project:view:{index}"))
    return kb


def admin_panel_keyboard() -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=1)
    kb.add(types.InlineKeyboardButton("📣 Foydalanuvchilarga xabar yuborish", callback_data="admin:broadcast"))
    kb.add(types.InlineKeyboardButton("⏱ Auto-yangilash daqiqasi", callback_data="admin:set_auto_refresh_interval"))
    kb.add(types.InlineKeyboardButton("👑 VIP narxini o'zgartirish", callback_data="admin:set_vip_price"))
    kb.add(types.InlineKeyboardButton("🎁 Bonus miqdorini o'zgartirish", callback_data="admin:set_bonus_amount"))
    kb.add(types.InlineKeyboardButton("➕ Balans qo'shish", callback_data="admin:add_balance"))
    kb.add(types.InlineKeyboardButton("➖ Balans ayirish", callback_data="admin:sub_balance"))
    kb.add(types.InlineKeyboardButton("🏠 Asosiy menyu", callback_data="menu:home"))
    return kb


def admin_broadcast_keyboard() -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=1)
    kb.add(types.InlineKeyboardButton("⬅️ Orqaga", callback_data="admin:back_panel"))
    return kb


def admin_panel_text() -> str:
    return (
        "🛠 <b>Admin panel</b>\n\n"
        f"👑 VIP narxi: <b>{money(VIP_PRICE)} so'm</b>\n"
        f"🎁 Bonus miqdori: <b>{money(BONUS_AMOUNT)} so'm</b>\n"
        f"➕ Loyiha qo'shish narxi: <b>{money(PROJECT_ADD_PRICE)} so'm</b>\n"
        f"⏱ Auto-yangilash: <b>{AUTO_REFRESH_INTERVAL_MINUTES} daqiqa</b>\n"
        f"👤 Admin ID: <code>{ADMIN_ID}</code>\n\n"
        "Kerakli amalni tanlang."
    )


def account_keyboard() -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=1)
    kb.add(types.InlineKeyboardButton("💳 Balans to'ldirish", callback_data="account:topup"))
    kb.add(types.InlineKeyboardButton("⬅️ Orqaga", callback_data="menu:home"))
    return kb


def topup_keyboard() -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=1)
    kb.add(types.InlineKeyboardButton("💬 Hisobni to'ldirish", url="https://t.me/chocoe_pubg"))
    kb.add(types.InlineKeyboardButton("⬅️ Orqaga", callback_data="menu:account"))
    return kb


def bonus_keyboard(user: dict) -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=1)
    if is_bonus_ready(user):
        kb.add(types.InlineKeyboardButton(f"🎁 Bonus olish ({money(BONUS_AMOUNT)} so'm)", callback_data="bonus:claim"))
    kb.add(types.InlineKeyboardButton("⬅️ Orqaga", callback_data="menu:home"))
    return kb


def vip_keyboard(user: dict) -> types.InlineKeyboardMarkup:
    kb = types.InlineKeyboardMarkup(row_width=1)
    if not user.get("vip"):
        kb.add(types.InlineKeyboardButton(f"👑 VIP sotib olish ({money(VIP_PRICE)} so'm)", callback_data="vip:buy"))
    kb.add(types.InlineKeyboardButton("⬅️ Orqaga", callback_data="menu:home"))
    return kb


def home_text(user: dict) -> str:
    return (
        "🏛 <b>Open Budget Bot</b>\n\n"
        f"Assalomu alaykum, {html.escape(user.get('full_name', 'Foydalanuvchi'))}!\n\n"
        "Bu bot orqali Ochiq Budjet loyihalaridagi ovozlarni tekshirishingiz va boshqarishingiz mumkin.\n\n"
        f"💰 Balansingiz: <b>{money(user.get('balance', 0))} so'm</b>"
    )


def projects_text(user: dict) -> str:
    count = len(user.get("projects", []))
    return (
        f"📁 <b>Loyihalarim ({count} ta)</b>\n\n"
        "Loyihani tanlang:"
    )


def project_detail_text(project: dict) -> str:
    return (
        "📋 <b>Loyiha ma'lumotlari</b>\n\n"
        "🆔 Initiative ID:\n"
        f"<code>{html.escape(project.get('initiative_id', 'Aniqlanmadi'))}</code>\n\n"
        f"📊 Jami ovozlar (API): <b>{project.get('api_votes', 0)}</b>\n"
        f"🗂 Yuklangan ovozlar: <b>{project.get('loaded_votes', 0)}</b>\n"
        f"📄 Sahifalar: <b>{project.get('pages', 0)}</b>\n"
        f"🕒 Oxirgi yangilanish: <b>{html.escape(str(project.get('updated_at', '-')))}</b>"
    )


def project_refresh_result_text(project_index: int, link: str, old_total: int, new_total: int) -> str:
    delta = int(new_total) - int(old_total)
    sign = "+" if delta >= 0 else ""
    return (
        "🔄 <b>Ma'lumotlar yangilandi!</b>\n\n"
        f"🆔 Loyiha ID: <b>{project_index + 1}</b>\n"
        f"🔗 Link:\n{html.escape(link)}\n\n"
        f"📊 Oldingi jami: <b>{old_total}</b>\n"
        f"🌐 Hozirgi jami: <b>{new_total}</b>\n"
        f"📈 Yangi qo'shilgan ovozlar: <b>{sign}{delta}</b>"
    )


def account_text(from_user: types.User, user: dict) -> str:
    vip_text = "Faol" if user.get("vip") else "Faol emas"
    return (
        "💰 <b>Hisobim</b>\n\n"
        f"👤 Foydalanuvchi: {html.escape(from_user.full_name)}\n"
        f"🆔 ID: <code>{from_user.id}</code>\n"
        f"💰 Balans: <b>{money(user.get('balance', 0))} so'm</b>\n"
        f"👑 VIP: {vip_text}\n\n"
        "📋 Narxlar:\n"
        f"└ Loyiha qo'shish: {money(PROJECT_ADD_PRICE)} so'm\n"
        f"└ Ovoz tekshirish: {money(CHECK_PRICE)} so'm\n"
        f"└ Ommaviy tekshirish: {money(BULK_PRICE_PER_NUMBER)} so'm/raqam\n"
        f"└ Excel yuklash: {money(EXCEL_PRICE)} so'm"
    )


def transactions_text(user: dict) -> str:
    items = user.get("transactions", [])[:10]
    if not items:
        return "📜 <b>Tranzaksiyalar</b>\n\nHali tranzaksiya mavjud emas."
    lines = ["📜 <b>Tranzaksiyalar</b>", ""]
    for item in items:
        amount = money(item.get("amount", 0))
        lines.append(f"{item.get('time')} | {item.get('type')} | {amount} so'm")
        lines.append(item.get("note", ""))
        lines.append("")
    return "\n".join(lines).strip()


def guide_text() -> str:
    return (
        "📖 <b>Foydalanish qo'llanmasi</b>\n\n"
        "1. Loyihalarim bo'limidan openbudget havolasini qo'shing.\n"
        "2. Hisobim bo'limida balans va narxlarni ko'ring.\n"
        "3. Bonus olish bo'limidan har 24 soatda bonus oling.\n"
        "4. VIP obuna bilan barcha xizmatlardan bepul foydalaning."
    )


def bonus_text(user: dict) -> str:
    if is_bonus_ready(user):
        status = "🎁 Bonus tayyor!"
        next_line = "Bonusni hozir olishingiz mumkin."
    else:
        status = "⏳ Bonus hali tayyor emas!"
        next_line = f"Keyingi bonus: <b>{format_remaining(bonus_remaining(user))}</b>"
    return (
        f"{status}\n\n"
        f"{next_line}\n\n"
        f"🎁 Bonus miqdori: <b>{money(BONUS_AMOUNT)} so'm</b>\n"
        "📅 Har 24 soatda 1 marta olish mumkin."
    )


def vip_text(user: dict) -> str:
    status = "✅ Sizda VIP faol." if user.get("vip") else "VIP obuna bilan barcha xizmatlar BEPUL bo'ladi!"
    return (
        "👑 <b>VIP obuna</b>\n\n"
        f"{status}\n\n"
        "VIP imtiyozlari:\n"
        "└ Loyiha qo'shish — BEPUL\n"
        "└ Ovoz tekshirish — BEPUL\n"
        "└ Excel yuklash — BEPUL\n\n"
        f"💰 VIP narxi: <b>{money(VIP_PRICE)} so'm</b>\n"
        f"💳 Balansingiz: <b>{money(user.get('balance', 0))} so'm</b>"
    )


async def send_home(message: types.Message):
    user = get_user(message.from_user)
    save_data()
    await message.answer(home_text(user), reply_markup=main_menu_keyboard())


async def edit_screen(call: types.CallbackQuery, text: str, reply_markup: types.InlineKeyboardMarkup):
    try:
        await call.message.edit_text(text, reply_markup=reply_markup)
    except MessageNotModified:
        pass
    except BadRequest as error:
        error_text = str(error)
        if "Message is not modified" in error_text:
            pass
        elif "There is no text in the message to edit" in error_text:
            await bot.send_message(call.message.chat.id, text, reply_markup=reply_markup)
        else:
            raise
    await call.answer()


async def request_project_captcha(message: types.Message, user_id: int, project_index: int, action: str, payload: dict = None):
    try:
        captcha_data = await get_captcha_data()
    except Exception as error:
        logging.warning("Captcha olishda xato: %s", error)
        reason = str(error).strip() or "Noma'lum xato"
        await message.answer(
            f"❌ Captcha olib bo'lmadi.\nSabab: {html.escape(reason)}",
            reply_markup=project_back_keyboard(project_index),
        )
        return

    captcha_key = str(captcha_data["captchaKey"])
    captcha_image = str(captcha_data["image"])

    if TWO_CAPTCHA_API_KEY:
        progress_title = "Yangilanish bajarilmoqda... Kutib turing." if action == "refresh" else "Amal bajarilmoqda... Kutib turing."
        progress_message = None
        status_message_id = int((payload or {}).get("status_message_id") or 0)
        if status_message_id and action == "refresh":
            try:
                await bot.edit_message_text(
                    f"⏳ {progress_title}\n\n10%",
                    chat_id=message.chat.id,
                    message_id=status_message_id,
                    reply_markup=project_back_keyboard(project_index),
                )
                progress_message = type("Obj", (), {"message_id": status_message_id})()
            except Exception:
                progress_message = None

        if progress_message is None:
            progress_message = await message.answer(
                f"⏳ {progress_title}\n\n10%",
                reply_markup=project_back_keyboard(project_index),
            )

        async def update_progress(percent: int):
            try:
                await bot.edit_message_text(
                    f"⏳ {progress_title}\n\n{int(percent)}%",
                    chat_id=message.chat.id,
                    message_id=progress_message.message_id,
                    reply_markup=project_back_keyboard(project_index),
                )
            except Exception:
                pass

        last_error = None
        payment_required = False
        for attempt in range(3):
            try:
                if attempt > 0:
                    captcha_data = await get_captcha_data()
                    captcha_key = str(captcha_data["captchaKey"])
                    captcha_image = str(captcha_data["image"])
                    await update_progress(20 + attempt * 10)

                await update_progress(35 + attempt * 10)
                solved_text = await solve_image_with_2captcha(captcha_image)
                await update_progress(65 + attempt * 5)

                actor_name = ""
                try:
                    actor_name = str(getattr(message.from_user, "full_name", "") or "")
                except Exception:
                    actor_name = ""
                user = get_user_by_id(user_id, actor_name)

                await update_progress(90)
                await complete_project_action(
                    message,
                    user,
                    project_index,
                    action,
                    payload or {},
                    solved_text,
                    captcha_key=captcha_key,
                    actor_user_id=int(user_id),
                )
                await update_progress(100)
                return
            except Exception as error:
                last_error = error
                if "PAYMENT_REQUIRED" in str(error):
                    payment_required = True
                    break
                logging.warning("2captcha auto solve attempt %s ishlamadi: %s", attempt + 1, error)

        if action == "refresh":
            try:
                if payment_required:
                    await progress_message.edit_text(
                        "❌ OpenBudget PAYMENT_REQUIRED. Hozir token olish imkoni yo'q.",
                        reply_markup=project_back_keyboard(project_index),
                    )
                    return
                await progress_message.edit_text(
                    "❌ Yangilanish bajarilmadi. Qayta urinib ko'ring.",
                    reply_markup=project_back_keyboard(project_index),
                )
            except Exception:
                pass
            return

        if payment_required:
            await message.answer(
                "❌ OpenBudget PAYMENT_REQUIRED. Hozir captcha/token orqali tekshirish ishlamaydi.",
                reply_markup=project_back_keyboard(project_index),
            )
            return

        logging.warning("2captcha auto solve ishlamadi (fallback): %s", last_error)

    captcha_path = save_captcha_image(captcha_image, user_id)
    user_state[str(user_id)] = {
        "step": "waiting_project_captcha",
        "project_index": int(project_index),
        "action": str(action),
        "payload": payload or {},
        "captcha_key": captcha_key,
        "captcha_path": captcha_path,
    }
    await message.answer("🔐 OpenBudget captchani kiriting:", reply_markup=project_back_keyboard(project_index))
    try:
        await message.answer_photo(types.InputFile(captcha_path))
    except Exception:
        await message.answer_document(types.InputFile(captcha_path))


async def complete_project_action(
    message: types.Message,
    user: dict,
    project_index: int,
    action: str,
    payload: dict,
    captcha_answer: str,
    captcha_key: str = "",
    actor_user_id: int = 0,
):
    project = get_project(user, project_index)
    if not project:
        await message.answer("❌ Loyiha topilmadi.")
        return

    initiative_id = str(project.get("initiative_id") or "")
    if initiative_id == "Aniqlanmadi":
        initiative_id = extract_initiative_id(project.get("link", ""))

    state_data = user_state.get(str(message.from_user.id), {})
    effective_captcha_key = str(captcha_key or state_data.get("captcha_key") or "")
    token_data = await get_initiative_token_data(initiative_id, effective_captcha_key, captcha_answer)
    token = str(token_data.get("token") or "")
    if not token:
        raise ValueError("OpenBudget token olinmadi")

    effective_user_id = int(actor_user_id or getattr(message.from_user, "id", 0) or 0)

    if action == "check":
        if not user.get("vip"):
            if int(user.get("balance", 0)) < CHECK_PRICE:
                await message.answer("❌ Balans yetarli emas.", reply_markup=project_back_keyboard(project_index))
                return
            user["balance"] = int(user.get("balance", 0)) - CHECK_PRICE
            add_transaction(user, "➖ Ovoz tekshirish", -CHECK_PRICE, "Bir martalik tekshirish")
            save_data()
        query = str((payload or {}).get("query") or "")
        rows = get_cached_votes(effective_user_id, initiative_id)
        if not rows:
            rows = await fetch_votes_by_token(token, initiative_id)
            set_cached_votes(effective_user_id, initiative_id, rows)
        matches = search_votes_in_rows(rows, query, max_matches=50)
        if not matches:
            await message.answer("❌ Topilmadi.", reply_markup=project_back_keyboard(project_index))
            return
        lines = ["Telefon raqam        | Sana", "-----------------------------------------"]
        for row in matches[:50]:
            lines.append(f"{row['phone']:<20} | {row['time']}")
        await message.answer(
            f"✅ Topildi! ({len(matches)} ta natija)\n\n<pre>{html.escape(chr(10).join(lines))}</pre>",
            reply_markup=project_back_keyboard(project_index),
        )
        return

    if action == "refresh":
        old_total_votes = int(project.get("api_votes", 0) or 0)
        stats_task = asyncio.create_task(fetch_vote_stats_by_token(token, initiative_id))
        rows_task = asyncio.create_task(fetch_votes_by_token(token, initiative_id))
        stats_result, rows_result = await asyncio.gather(stats_task, rows_task, return_exceptions=True)

        rows = rows_result if isinstance(rows_result, list) else []
        stats = stats_result if isinstance(stats_result, dict) else {}
        total_votes = int(stats.get("total_votes", 0) or len(rows) or 0)
        pages = int(stats.get("pages", 0) or ((total_votes // 500) + (1 if total_votes % 500 else 0)))

        if rows:
            set_cached_votes(effective_user_id, initiative_id, rows)
        project["initiative_id"] = initiative_id
        project["api_votes"] = total_votes
        project["loaded_votes"] = len(rows) if rows else total_votes
        project["pages"] = pages
        project["updated_at"] = now().strftime("%Y-%m-%d %H:%M:%S")
        save_data()

        source_message_id = int((payload or {}).get("source_message_id") or 0)
        if source_message_id:
            try:
                await bot.edit_message_text(
                    project_detail_text(project),
                    chat_id=message.chat.id,
                    message_id=source_message_id,
                    reply_markup=project_actions_keyboard(project_index),
                )
                await message.answer(
                    project_refresh_result_text(
                        project_index,
                        project.get("link", ""),
                        old_total_votes,
                        total_votes,
                    ),
                    reply_markup=project_back_keyboard(project_index),
                )
                return
            except Exception:
                pass

        await message.answer(
            project_refresh_result_text(
                project_index,
                project.get("link", ""),
                old_total_votes,
                total_votes,
            ),
            reply_markup=project_back_keyboard(project_index),
        )
        return

    if action == "bulk":
        numbers = [normalize_phone(item) for item in ((payload or {}).get("numbers") or [])]
        numbers = [item for item in dict.fromkeys(numbers) if item]
        if not user.get("vip"):
            total_price = len(numbers) * BULK_PRICE_PER_NUMBER
            if int(user.get("balance", 0)) < total_price:
                await message.answer(
                    f"❌ Balans yetarli emas. Kerakli summa: {money(total_price)} so'm",
                    reply_markup=project_back_keyboard(project_index),
                )
                return
            user["balance"] = int(user.get("balance", 0)) - total_price
            add_transaction(user, "➖ Ommaviy tekshirish", -total_price, f"{len(numbers)} ta raqam")
            save_data()
        rows = get_cached_votes(effective_user_id, initiative_id)
        if not rows:
            await message.answer("⏳ Saytdan tekshirilmoqda...", reply_markup=project_back_keyboard(project_index))
            rows = await fetch_votes_by_token(token, initiative_id)
            set_cached_votes(effective_user_id, initiative_id, rows)
        found = []
        not_found = []
        detail_lines = []
        for number in numbers:
            match_row = None
            for row in rows:
                raw_phone = str(row.get("phone") or row.get("phoneNumber") or row.get("telefon") or "")
                if _phone_query_matches(raw_phone, number):
                    match_row = row
                    break
            if match_row:
                found.append(number)
                shown_time = _format_vote_time(str(match_row.get("date") or match_row.get("createdAt") or match_row.get("voteDate") or match_row.get("sana") or ""))
                detail_lines.append(f"✅ *{number[-6:]} - ovoz bergan ({shown_time})")
            else:
                not_found.append(number)
                detail_lines.append(f"❌ *{number[-6:]} - topilmadi")
        result = (
            "📋 Ommaviy tekshirish natijasi\n\n"
            f"📊 Jami: {len(numbers)} ta raqam\n"
            f"✅ Topilgan: {len(found)}\n"
            f"❌ Topilmagan: {len(not_found)}"
        )
        if detail_lines:
            result += "\n\n<pre>" + html.escape("\n".join(detail_lines)) + "</pre>"
        await message.answer(result, reply_markup=project_back_keyboard(project_index))
        return

    if action == "excel":
        if not user.get("vip"):
            if int(user.get("balance", 0)) < EXCEL_PRICE:
                await message.answer("❌ Balans yetarli emas.", reply_markup=project_back_keyboard(project_index))
                return
            user["balance"] = int(user.get("balance", 0)) - EXCEL_PRICE
            add_transaction(user, "➖ Excel yuklash", -EXCEL_PRICE, "Excel eksport")
            save_data()
        rows = get_cached_votes(effective_user_id, initiative_id)
        if not rows:
            rows = await fetch_votes_by_token(token, initiative_id)
            set_cached_votes(effective_user_id, initiative_id, rows)
        public_total = int(project.get("api_votes", 0) or 0)
        if public_total <= 0:
            public_total = await get_public_total_votes(project.get("link", ""))
        file_path = build_votes_excel_file(rows, initiative_id, project.get("link", ""), public_total=public_total)
        await message.answer("✅ Excel tayyorlandi", reply_markup=project_back_keyboard(project_index))
        await bot.send_document(
            message.chat.id,
            types.InputFile(file_path),
            caption=(
                "📄 Ovozlar ro'yxati\n"
                f"🆔 Initiative ID: {initiative_id}\n"
                f"🌐 Saytdagi jami: {int(public_total or len(rows))} ta ovoz\n"
                f"📥 Exceldagi qatorlar: {len(rows)} ta"
            ),
            reply_markup=project_back_keyboard(project_index),
        )
        try:
            os.remove(file_path)
        except Exception:
            pass
        return


@dp.message_handler(commands=["start"])
async def start_handler(message: types.Message):
    user_state.pop(str(message.from_user.id), None)
    await send_home(message)


@dp.message_handler(commands=["admin"])
async def admin_handler(message: types.Message):
    if not is_admin_user(message.from_user.id):
        await message.answer("❌ Siz admin emassiz.")
        return
    user_state.pop(str(message.from_user.id), None)
    await message.answer(admin_panel_text(), reply_markup=admin_panel_keyboard())


@dp.callback_query_handler(lambda c: c.data == "menu:home")
async def menu_home(call: types.CallbackQuery):
    user_state.pop(str(call.from_user.id), None)
    user = get_user(call.from_user)
    save_data()
    await edit_screen(call, home_text(user), main_menu_keyboard())


@dp.callback_query_handler(lambda c: c.data.startswith("admin:"))
async def admin_panel_actions(call: types.CallbackQuery):
    if not is_admin_user(call.from_user.id):
        await call.answer("❌ Siz admin emassiz.", show_alert=True)
        return

    action = call.data.split(":", 1)[1]
    uid = str(call.from_user.id)

    if action == "back_panel":
        user_state.pop(uid, None)
        await edit_screen(call, admin_panel_text(), admin_panel_keyboard())
        return

    if action == "broadcast":
        user_state[uid] = {"step": "waiting_admin_broadcast"}
        await call.message.answer(
            "📣 Yuboriladigan xabarni yuboring.\n\n"
            "Qo'llab-quvvatlanadi:\n"
            "- Matn\n"
            "- Rasm + tagidagi yozuv\n"
            "- Golos + tagidagi yozuv\n\n"
            "Xabar barcha foydalanuvchilarga yuboriladi.",
            reply_markup=admin_broadcast_keyboard(),
        )
        await call.answer()
        return

    if action == "set_vip_price":
        user_state[uid] = {"step": "waiting_admin_vip_price"}
        await call.message.answer(
            "👑 Yangi VIP narxini yuboring. Masalan: 1000000",
            reply_markup=admin_broadcast_keyboard(),
        )
        await call.answer()
        return

    if action == "set_bonus_amount":
        user_state[uid] = {"step": "waiting_admin_bonus_amount"}
        await call.message.answer(
            "🎁 Yangi bonus miqdorini yuboring. Masalan: 15000",
            reply_markup=admin_broadcast_keyboard(),
        )
        await call.answer()
        return

    if action == "set_auto_refresh_interval":
        user_state[uid] = {"step": "waiting_admin_auto_refresh_interval"}
        await call.message.answer(
            "⏱ Auto-yangilash oralig'ini daqiqada yuboring. Masalan: 30\n"
            "(Minimal: 1 daqiqa)",
            reply_markup=admin_broadcast_keyboard(),
        )
        await call.answer()
        return

    if action == "add_balance":
        user_state[uid] = {"step": "waiting_admin_add_balance"}
        await call.message.answer(
            "➕ Foydalanuvchi ID va summani yuboring. Masalan: 123456789 50000",
            reply_markup=admin_broadcast_keyboard(),
        )
        await call.answer()
        return

    if action == "sub_balance":
        user_state[uid] = {"step": "waiting_admin_sub_balance"}
        await call.message.answer(
            "➖ Foydalanuvchi ID va summani yuboring. Masalan: 123456789 50000",
            reply_markup=admin_broadcast_keyboard(),
        )
        await call.answer()
        return

    await call.answer("Noma'lum admin amali", show_alert=True)


@dp.callback_query_handler(lambda c: c.data == "menu:projects")
async def menu_projects(call: types.CallbackQuery):
    user = get_user(call.from_user)
    save_data()
    await edit_screen(call, projects_text(user), projects_keyboard(user))


@dp.callback_query_handler(lambda c: c.data == "project:add")
async def project_add_start(call: types.CallbackQuery):
    user = get_user(call.from_user)
    if not user.get("vip") and int(user.get("balance", 0)) < PROJECT_ADD_PRICE:
        await call.answer("Balans yetarli emas", show_alert=True)
        return

    user_state[str(call.from_user.id)] = "waiting_project_link"
    price_line = "Bu amal VIP uchun bepul." if user.get("vip") else f"Narx: {money(PROJECT_ADD_PRICE)} so'm"
    await call.message.answer(
        "🔗 Loyiha havolasini yuboring.\n\n"
        "Misol:\n"
        "https://openbudget.uz/boards/initiatives/initiative/...\n\n"
        f"{price_line}"
    )
    await call.answer()


@dp.callback_query_handler(lambda c: c.data == "project:delete_menu")
async def project_delete_menu(call: types.CallbackQuery):
    user = get_user(call.from_user)
    if not user.get("projects"):
        await call.answer("Loyiha yo'q", show_alert=True)
        return
    await edit_screen(call, "🗑 O'chirmoqchi bo'lgan loyihani tanlang:", project_delete_keyboard(user))


@dp.callback_query_handler(lambda c: c.data.startswith("project:view:"))
async def project_view(call: types.CallbackQuery):
    user = get_user(call.from_user)
    index = int(call.data.split(":")[-1])
    project = get_project(user, index)
    if not project:
        await call.answer("Loyiha topilmadi", show_alert=True)
        return
    save_data()
    await edit_screen(call, project_detail_text(project), project_actions_keyboard(index))


@dp.callback_query_handler(lambda c: c.data.startswith("project_action:"))
async def project_action_handler(call: types.CallbackQuery):
    user = get_user(call.from_user)
    user_key = str(call.from_user.id)
    _, action, index_text = call.data.split(":")
    index = int(index_text)
    project = get_project(user, index)
    if not project:
        await call.answer("Loyiha topilmadi", show_alert=True)
        return

    if user_key in active_project_actions:
        await call.answer("⏳ Oldingi amal yakunlanishini kuting", show_alert=True)
        return

    if action == "refresh":
        try:
            active_project_actions.add(user_key)
            await call.answer()
            status_message = await call.message.answer(
                "⏳ Ovozlar yangilanmoqda... Kutib turing.",
                reply_markup=project_back_keyboard(index),
            )
            old_total, new_total, reliable = await refresh_project_with_fallback(call.from_user.id, project)
            if not reliable and new_total == 0:
                await request_project_captcha(
                    call.message,
                    call.from_user.id,
                    index,
                    "refresh",
                    {
                        "source_message_id": call.message.message_id,
                        "status_message_id": status_message.message_id,
                    },
                )
                return
            save_data()
            try:
                await bot.edit_message_text(
                    project_detail_text(project),
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    reply_markup=project_actions_keyboard(index),
                )
            except Exception:
                pass
            await call.message.answer(
                project_refresh_result_text(index, project.get("link", ""), old_total, new_total),
                reply_markup=project_back_keyboard(index),
            )
            return
        finally:
            active_project_actions.discard(user_key)

    if action == "check":
        if not user.get("vip") and int(user.get("balance", 0)) < CHECK_PRICE:
            await call.answer("Balans yetarli emas", show_alert=True)
            return
        user_state[str(call.from_user.id)] = {"step": "waiting_project_check_query", "project_index": index}
        await call.message.answer(
            "🔍 Ovoz tekshirish\n\n"
            "Telefon raqam yoki oxirgi raqamlarni kiriting.\n\n"
            "Misollar:\n"
            "998901234567\n"
            "90-123-45-67\n"
            "46-68\n\n"
            + ("💰 Narx: BEPUL (VIP)" if user.get("vip") else f"💰 Narx: {money(CHECK_PRICE)} so'm"),
            reply_markup=project_back_keyboard(index),
        )
        await call.answer()
        return

    if action == "bulk":
        if not user.get("vip") and int(user.get("balance", 0)) < BULK_PRICE_PER_NUMBER:
            await call.answer("Balans yetarli emas", show_alert=True)
            return
        user_state[str(call.from_user.id)] = {"step": "waiting_project_bulk_numbers", "project_index": index}
        await call.message.answer(
            "📋 Ommaviy ovoz tekshirish\n\n"
            "Telefon raqamlarni har birini alohida qatorga yozib yuboring.\n\n"
            "Qo'llab-quvvatlanadigan formatlar:\n"
            "911234567\n"
            "+998901234567\n"
            "998701234567\n"
            "91-123-45-67\n"
            "77-95-77\n\n"
            "📌 Maksimum: 50 ta raqam\n"
            + ("💰 Narxi: BEPUL (VIP)" if user.get("vip") else f"💰 Narxi: {money(BULK_PRICE_PER_NUMBER)} so'm / raqam"),
            reply_markup=project_back_keyboard(index),
        )
        await call.answer()
        return

    if action == "excel":
        if not user.get("vip") and int(user.get("balance", 0)) < EXCEL_PRICE:
            await call.answer("Balans yetarli emas", show_alert=True)
            return

        initiative_id = str(project.get("initiative_id") or "")
        if initiative_id == "Aniqlanmadi":
            initiative_id = extract_initiative_id(project.get("link", ""))
        cached_rows = get_cached_votes(call.from_user.id, initiative_id)

        await call.answer()
        if cached_rows:
            if not user.get("vip"):
                user["balance"] = int(user.get("balance", 0)) - EXCEL_PRICE
                add_transaction(user, "➖ Excel yuklash", -EXCEL_PRICE, "Excel eksport")
                save_data()

            public_total = int(project.get("api_votes", 0) or len(cached_rows) or 0)
            file_path = build_votes_excel_file(cached_rows, initiative_id, project.get("link", ""), public_total=public_total)
            await call.message.answer("✅ Excel tayyorlandi", reply_markup=project_back_keyboard(index))
            await bot.send_document(
                call.message.chat.id,
                types.InputFile(file_path),
                caption=(
                    "📄 Ovozlar ro'yxati\n"
                    f"🆔 Initiative ID: {initiative_id}\n"
                    f"🌐 Saytdagi jami: {int(public_total or len(cached_rows))} ta ovoz\n"
                    f"📥 Exceldagi qatorlar: {len(cached_rows)} ta"
                ),
                reply_markup=project_back_keyboard(index),
            )
            try:
                os.remove(file_path)
            except Exception:
                pass
            return

        await request_project_captcha(call.message, call.from_user.id, index, "excel")
        return

    await call.answer("Noma'lum amal", show_alert=True)


@dp.callback_query_handler(lambda c: c.data.startswith("project:delete:"))
async def project_delete_done(call: types.CallbackQuery):
    user = get_user(call.from_user)
    index = int(call.data.split(":")[-1])
    projects = user.get("projects", [])
    if index < 0 or index >= len(projects):
        await call.answer("Loyiha topilmadi", show_alert=True)
        return
    removed = projects.pop(index)
    removed_initiative_id = str(removed.get("initiative_id") or "")
    if removed_initiative_id == "Aniqlanmadi":
        removed_initiative_id = extract_initiative_id(removed.get("link", ""))
    delete_cached_votes(call.from_user.id, removed_initiative_id)
    add_transaction(user, "🗑 O'chirildi", 0, removed.get("link", ""))
    save_data()
    await edit_screen(call, f"✅ Loyiha o'chirildi.\n\n{html.escape(removed.get('link', ''))}", projects_keyboard(user))


@dp.callback_query_handler(lambda c: c.data == "menu:account")
async def menu_account(call: types.CallbackQuery):
    user = get_user(call.from_user)
    save_data()
    await edit_screen(call, account_text(call.from_user, user), account_keyboard())


@dp.callback_query_handler(lambda c: c.data == "account:topup")
async def account_topup(call: types.CallbackQuery):
    text = (
        "💳 <b>Hisobni to'ldirish</b>\n\n"
        "👇 Quyidagi tugmani bosib bizga yozing.\n"
        "💰 To'lovni amalga oshirgandan so'ng chek (skrinshot) ni yuboring.\n\n"
        "✅ Shundan keyin balansingiz qo'lda to'ldirib beriladi."
    )
    await edit_screen(call, text, topup_keyboard())


@dp.callback_query_handler(lambda c: c.data == "account:transactions")
async def account_transactions(call: types.CallbackQuery):
    user = get_user(call.from_user)
    save_data()
    await edit_screen(call, transactions_text(user), back_keyboard("account"))


@dp.callback_query_handler(lambda c: c.data == "menu:guide")
async def menu_guide(call: types.CallbackQuery):
    await edit_screen(call, guide_text(), back_keyboard("home"))


@dp.callback_query_handler(lambda c: c.data == "menu:bonus")
async def menu_bonus(call: types.CallbackQuery):
    user = get_user(call.from_user)
    save_data()
    await edit_screen(call, bonus_text(user), bonus_keyboard(user))


@dp.callback_query_handler(lambda c: c.data == "bonus:claim")
async def bonus_claim(call: types.CallbackQuery):
    user = get_user(call.from_user)
    if not is_bonus_ready(user):
        await call.answer("Bonus hali tayyor emas", show_alert=True)
        return
    user["bonus_last_claim"] = now().isoformat()
    user["balance"] = int(user.get("balance", 0)) + BONUS_AMOUNT
    add_transaction(user, "🎁 Bonus", BONUS_AMOUNT, "Kunlik bonus olindi")
    save_data()
    await edit_screen(call, bonus_text(user), bonus_keyboard(user))


@dp.callback_query_handler(lambda c: c.data == "menu:vip")
async def menu_vip(call: types.CallbackQuery):
    user = get_user(call.from_user)
    save_data()
    await edit_screen(call, vip_text(user), vip_keyboard(user))


@dp.callback_query_handler(lambda c: c.data == "vip:buy")
async def vip_buy(call: types.CallbackQuery):
    user = get_user(call.from_user)
    if user.get("vip"):
        await call.answer("VIP allaqachon faol", show_alert=True)
        return
    if int(user.get("balance", 0)) < VIP_PRICE:
        await call.answer("VIP uchun balans yetarli emas", show_alert=True)
        return
    user["balance"] = int(user.get("balance", 0)) - VIP_PRICE
    user["vip"] = True
    add_transaction(user, "👑 VIP", -VIP_PRICE, "VIP obuna sotib olindi")
    save_data()
    await edit_screen(call, vip_text(user), vip_keyboard(user))


@dp.message_handler(lambda m: user_state.get(str(m.from_user.id)) == "waiting_project_link", content_types=types.ContentTypes.TEXT)
async def project_add_finish(message: types.Message):
    link = (message.text or "").strip()
    if not (link.startswith("http://") or link.startswith("https://")):
        await message.answer("❌ Noto'g'ri link. To'liq havolani yuboring.")
        return

    user = get_user(message.from_user)
    if not user.get("vip"):
        if int(user.get("balance", 0)) < PROJECT_ADD_PRICE:
            user_state.pop(str(message.from_user.id), None)
            await message.answer("❌ Balans yetarli emas.")
            return
        user["balance"] = int(user.get("balance", 0)) - PROJECT_ADD_PRICE
        add_transaction(user, "➖ Loyiha qo'shish", -PROJECT_ADD_PRICE, link)
    else:
        add_transaction(user, "➕ VIP loyiha", 0, link)

    entry = build_project_entry(link)
    user.setdefault("projects", []).append(entry)
    user_state.pop(str(message.from_user.id), None)
    save_data()

    await message.answer(
        "✅ Loyiha saqlandi.\n\n"
        "ℹ️ Ma'lumotlar keyin yangilanadi.",
        reply_markup=projects_keyboard(user),
    )

    async def background_refresh():
        try:
            await asyncio.wait_for(auto_refresh_project_on_add(message.from_user.id, entry), timeout=60)
            save_data()
        except Exception as error:
            logging.warning("Background refresh xato: %s", error)

    asyncio.create_task(background_refresh())


@dp.message_handler(lambda m: isinstance(user_state.get(str(m.from_user.id)), dict) and user_state.get(str(m.from_user.id), {}).get("step") == "waiting_project_check_query", content_types=types.ContentTypes.TEXT)
async def project_check_query_input(message: types.Message):
    query = re.sub(r"\D", "", message.text or "")
    if not query:
        await message.answer("❌ Raqam kiriting. Masalan: 46-68")
        return
    state_data = user_state.get(str(message.from_user.id), {})
    project_index = int(state_data.get("project_index", -1))
    user = get_user(message.from_user)
    project = get_project(user, project_index)
    if not project:
        user_state.pop(str(message.from_user.id), None)
        await message.answer("❌ Loyiha topilmadi.")
        return

    initiative_id = str(project.get("initiative_id") or "")
    if initiative_id == "Aniqlanmadi":
        initiative_id = extract_initiative_id(project.get("link", ""))
    cached_rows = get_cached_votes(message.from_user.id, initiative_id)
    if cached_rows:
        if not user.get("vip"):
            if int(user.get("balance", 0)) < CHECK_PRICE:
                user_state.pop(str(message.from_user.id), None)
                await message.answer("❌ Balans yetarli emas.", reply_markup=project_back_keyboard(project_index))
                return
            user["balance"] = int(user.get("balance", 0)) - CHECK_PRICE
            add_transaction(user, "➖ Ovoz tekshirish", -CHECK_PRICE, "Bir martalik tekshirish")
            save_data()

        matches = search_votes_in_rows(cached_rows, query, max_matches=50)
        user_state.pop(str(message.from_user.id), None)
        if not matches:
            await message.answer("❌ Topilmadi.", reply_markup=project_back_keyboard(project_index))
            return
        lines = ["Telefon raqam        | Sana", "-----------------------------------------"]
        for row in matches[:50]:
            lines.append(f"{row['phone']:<20} | {row['time']}")
        await message.answer(
            f"✅ Topildi! ({len(matches)} ta natija)\n\n<pre>{html.escape(chr(10).join(lines))}</pre>",
            reply_markup=project_back_keyboard(project_index),
        )
        return

    await request_project_captcha(message, message.from_user.id, project_index, "check", {"query": query})


@dp.message_handler(lambda m: isinstance(user_state.get(str(m.from_user.id)), dict) and user_state.get(str(m.from_user.id), {}).get("step") == "waiting_project_bulk_numbers", content_types=types.ContentTypes.TEXT)
async def project_bulk_numbers_input(message: types.Message):
    numbers = []
    for line in (message.text or "").splitlines():
        normalized = normalize_phone(line)
        if normalized:
            numbers.append(normalized)
    numbers = list(dict.fromkeys(numbers))
    if not numbers:
        await message.answer("❌ Raqam topilmadi. Har bir raqamni alohida qatorda yuboring.")
        return
    if len(numbers) > 50:
        await message.answer("❌ Maksimum 50 ta raqam yuborish mumkin.")
        return
    state_data = user_state.get(str(message.from_user.id), {})
    project_index = int(state_data.get("project_index", -1))
    user = get_user(message.from_user)
    project = get_project(user, project_index)
    if not project:
        user_state.pop(str(message.from_user.id), None)
        await message.answer("❌ Loyiha topilmadi.")
        return

    initiative_id = str(project.get("initiative_id") or "")
    if initiative_id == "Aniqlanmadi":
        initiative_id = extract_initiative_id(project.get("link", ""))
    cached_rows = get_cached_votes(message.from_user.id, initiative_id)
    if cached_rows:
        if not user.get("vip"):
            total_price = len(numbers) * BULK_PRICE_PER_NUMBER
            if int(user.get("balance", 0)) < total_price:
                user_state.pop(str(message.from_user.id), None)
                await message.answer(
                    f"❌ Balans yetarli emas. Kerakli summa: {money(total_price)} so'm",
                    reply_markup=project_back_keyboard(project_index),
                )
                return
            user["balance"] = int(user.get("balance", 0)) - total_price
            add_transaction(user, "➖ Ommaviy tekshirish", -total_price, f"{len(numbers)} ta raqam")
            save_data()

        found = []
        not_found = []
        detail_lines = []
        for number in numbers:
            match_row = None
            for row in cached_rows:
                raw_phone = str(row.get("phone") or row.get("phoneNumber") or row.get("telefon") or "")
                if _phone_query_matches(raw_phone, number):
                    match_row = row
                    break
            if match_row:
                found.append(number)
                shown_time = _format_vote_time(str(match_row.get("date") or match_row.get("createdAt") or match_row.get("voteDate") or match_row.get("sana") or ""))
                detail_lines.append(f"✅ *{number[-6:]} - ovoz bergan ({shown_time})")
            else:
                not_found.append(number)
                detail_lines.append(f"❌ *{number[-6:]} - topilmadi")

        user_state.pop(str(message.from_user.id), None)
        result = (
            "📋 Ommaviy tekshirish natijasi\n\n"
            f"📊 Jami: {len(numbers)} ta raqam\n"
            f"✅ Topilgan: {len(found)}\n"
            f"❌ Topilmagan: {len(not_found)}"
        )
        if detail_lines:
            result += "\n\n<pre>" + html.escape("\n".join(detail_lines)) + "</pre>"
        await message.answer(result, reply_markup=project_back_keyboard(project_index))
        return

    await request_project_captcha(message, message.from_user.id, project_index, "bulk", {"numbers": numbers})


@dp.message_handler(lambda m: isinstance(user_state.get(str(m.from_user.id)), dict) and user_state.get(str(m.from_user.id), {}).get("step") == "waiting_project_captcha", content_types=types.ContentTypes.TEXT)
async def project_captcha_input(message: types.Message):
    uid = str(message.from_user.id)
    state_data = user_state.get(uid, {})
    captcha_answer = (message.text or "").strip()
    if not captcha_answer:
        await message.answer("❌ Captcha javobini kiriting.")
        return

    user = get_user(message.from_user)
    project_index = int(state_data.get("project_index", -1))
    action = str(state_data.get("action") or "")
    payload = state_data.get("payload") or {}

    try:
        await message.answer("⏳ OpenBudget bilan ishlanmoqda...")
        await complete_project_action(
            message,
            user,
            project_index,
            action,
            payload,
            captcha_answer,
            actor_user_id=message.from_user.id,
        )
    except Exception as error:
        logging.exception("Project action error")
        await message.answer(f"❌ Xatolik: {str(error)[:180]}")
    finally:
        captcha_path = str(state_data.get("captcha_path") or "")
        if captcha_path and os.path.exists(captcha_path):
            try:
                os.remove(captcha_path)
            except Exception:
                pass
        user_state.pop(uid, None)


@dp.message_handler(lambda m: isinstance(user_state.get(str(m.from_user.id)), dict) and user_state.get(str(m.from_user.id), {}).get("step") == "waiting_admin_vip_price", content_types=types.ContentTypes.TEXT)
async def admin_vip_price_input(message: types.Message):
    if not is_admin_user(message.from_user.id):
        await message.answer("❌ Siz admin emassiz.")
        return
    digits = re.sub(r"\D", "", message.text or "")
    if not digits:
        await message.answer("❌ Summani raqam bilan yuboring.")
        return
    set_vip_price(int(digits))
    user_state.pop(str(message.from_user.id), None)
    await message.answer(f"✅ VIP narxi yangilandi: {money(VIP_PRICE)} so'm", reply_markup=admin_panel_keyboard())


@dp.message_handler(lambda m: isinstance(user_state.get(str(m.from_user.id)), dict) and user_state.get(str(m.from_user.id), {}).get("step") == "waiting_admin_bonus_amount", content_types=types.ContentTypes.TEXT)
async def admin_bonus_amount_input(message: types.Message):
    if not is_admin_user(message.from_user.id):
        await message.answer("❌ Siz admin emassiz.")
        return
    digits = re.sub(r"\D", "", message.text or "")
    if not digits:
        await message.answer("❌ Summani raqam bilan yuboring.")
        return
    set_bonus_amount(int(digits))
    user_state.pop(str(message.from_user.id), None)
    await message.answer(f"✅ Bonus miqdori yangilandi: {money(BONUS_AMOUNT)} so'm", reply_markup=admin_panel_keyboard())


@dp.message_handler(lambda m: isinstance(user_state.get(str(m.from_user.id)), dict) and user_state.get(str(m.from_user.id), {}).get("step") == "waiting_admin_auto_refresh_interval", content_types=types.ContentTypes.TEXT)
async def admin_auto_refresh_interval_input(message: types.Message):
    if not is_admin_user(message.from_user.id):
        await message.answer("❌ Siz admin emassiz.")
        return

    digits = re.sub(r"\D", "", message.text or "")
    if not digits:
        await message.answer("❌ Daqiqani raqam bilan yuboring. Masalan: 30")
        return

    set_auto_refresh_interval_minutes(int(digits))
    user_state.pop(str(message.from_user.id), None)
    await message.answer(
        f"✅ Auto-yangilash oralig'i yangilandi: {AUTO_REFRESH_INTERVAL_MINUTES} daqiqa",
        reply_markup=admin_panel_keyboard(),
    )


def parse_admin_balance_command(text: str):
    parts = re.split(r"\s+", (text or "").strip())
    if len(parts) < 2:
        return None, None
    user_id = parts[0].strip()
    amount_digits = re.sub(r"\D", "", parts[1])
    if not user_id.isdigit() or not amount_digits:
        return None, None
    return user_id, int(amount_digits)


@dp.message_handler(lambda m: isinstance(user_state.get(str(m.from_user.id)), dict) and user_state.get(str(m.from_user.id), {}).get("step") in {"waiting_admin_add_balance", "waiting_admin_sub_balance"}, content_types=types.ContentTypes.TEXT)
async def admin_balance_change_input(message: types.Message):
    if not is_admin_user(message.from_user.id):
        await message.answer("❌ Siz admin emassiz.")
        return

    uid = str(message.from_user.id)
    state_data = user_state.get(uid, {})
    target_user_id, amount = parse_admin_balance_command(message.text or "")
    if not target_user_id or amount is None:
        await message.answer("❌ Format noto'g'ri. Masalan: 123456789 50000")
        return

    target_user = data.setdefault("users", {}).setdefault(
        str(target_user_id),
        {
            "full_name": f"User {target_user_id}",
            "balance": 0,
            "projects": [],
            "transactions": [],
            "bonus_last_claim": None,
            "vip": False,
        },
    )
    target_user.setdefault("transactions", [])
    target_user.setdefault("projects", [])
    target_user.setdefault("vip", False)
    current_balance = int(target_user.get("balance", 0) or 0)

    if state_data.get("step") == "waiting_admin_add_balance":
        target_user["balance"] = current_balance + amount
        add_transaction(target_user, "➕ Admin balans", amount, f"Admin {message.from_user.id} qo'shdi")
        action_text = f"qo'shildi: {money(amount)} so'm"
    else:
        target_user["balance"] = max(0, current_balance - amount)
        add_transaction(target_user, "➖ Admin balans", -amount, f"Admin {message.from_user.id} ayirdi")
        action_text = f"ayirildi: {money(amount)} so'm"

    save_data()
    user_state.pop(uid, None)
    await message.answer(
        f"✅ {target_user_id} balansiga amal bajarildi.\n"
        f"Amal: {action_text}\n"
        f"Yangi balans: {money(int(target_user.get('balance', 0)))} so'm",
        reply_markup=admin_panel_keyboard(),
    )


@dp.message_handler(
    lambda m: isinstance(user_state.get(str(m.from_user.id)), dict)
    and user_state.get(str(m.from_user.id), {}).get("step") == "waiting_admin_broadcast",
    content_types=[types.ContentTypes.TEXT, types.ContentTypes.PHOTO, types.ContentTypes.VOICE],
)
async def admin_broadcast_input(message: types.Message):
    if not is_admin_user(message.from_user.id):
        await message.answer("❌ Siz admin emassiz.")
        return

    payload_type = "text"
    payload_text = ""
    payload_file_id = ""

    if message.photo:
        payload_type = "photo"
        payload_file_id = str(message.photo[-1].file_id)
        payload_text = (message.caption or "").strip()
    elif message.voice:
        payload_type = "voice"
        payload_file_id = str(message.voice.file_id)
        payload_text = (message.caption or "").strip()
    else:
        payload_text = (message.text or "").strip()

    if payload_type == "text" and not payload_text:
        await message.answer("❌ Xabar matnini yuboring.", reply_markup=admin_broadcast_keyboard())
        return

    user_ids = list((data.get("users") or {}).keys())
    if not user_ids:
        user_state.pop(str(message.from_user.id), None)
        await message.answer("ℹ️ Yuborish uchun foydalanuvchilar topilmadi.", reply_markup=admin_panel_keyboard())
        return

    sent_count = 0
    failed_count = 0
    for uid_text in user_ids:
        try:
            chat_id = int(uid_text)
            if payload_type == "photo":
                await bot.send_photo(chat_id, payload_file_id, caption=payload_text or None)
            elif payload_type == "voice":
                await bot.send_voice(chat_id, payload_file_id, caption=payload_text or None)
            else:
                await bot.send_message(chat_id, payload_text)
            sent_count += 1
        except Exception:
            failed_count += 1

    user_state.pop(str(message.from_user.id), None)
    await message.answer(
        "✅ Xabar yuborish yakunlandi.\n"
        f"Yuborildi: {sent_count} ta\n"
        f"Yuborilmadi: {failed_count} ta",
        reply_markup=admin_panel_keyboard(),
    )


@dp.message_handler(content_types=types.ContentTypes.TEXT)
async def fallback_text(message: types.Message):
    if message.text and message.text.startswith("/start"):
        await start_handler(message)
        return
    await message.answer("Asosiy menyuni ochish uchun /start bosing.")


if __name__ == "__main__":
    executor.start_polling(dp, skip_updates=True, on_startup=on_startup)