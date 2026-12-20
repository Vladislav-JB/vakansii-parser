"""Монитор вакансий Хабр Карьеры по RSS (GitHub Actions, каждые 30 минут).

Отличия от cloud_monitor.py:
  - источник не Telegram, а официальный RSS https://career.habr.com/vacancies/rss
    с фильтрами (запрос + только удалёнка);
  - вакансии пишутся в ту же таблицу vp_posts с channel='habr' (post_url — ссылка
    на вакансию, она же защита от дублей; notified=false ждёт отправки);
  - своя оценка 0–100 под профиль (Python/AI/QA/веб, удалёнка, джуниор/мидл),
    в бот уходят строки с оценкой NOTIFY_MIN_SCORE и выше;
  - первый прогон молча копит текущую выдачу (без уведомлений), как в cloud_monitor;
  - throttle по vp_state['__habr__']: минимальная пауза между стартами THROTTLE_S,
    чтобы запуск из любого расписания не задублировал работу.

Запуск (GitHub Actions, секреты репозитория):
  SUPABASE_URL, SUPABASE_SERVICE_KEY, TG_BOT_TOKEN, TG_CHAT_ID
"""
import hashlib
import os
import re
import sys
import time
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
from xml.etree import ElementTree as ET

import requests

from export_table import norm_words
from label_posts import clean_text
from fetch_posts import UA

SB_URL = os.environ.get("SUPABASE_URL", "").rstrip("/")
SB_KEY = os.environ.get("SUPABASE_SERVICE_KEY", "")
TG_TOKEN = os.environ.get("TG_BOT_TOKEN", "")
TG_CHAT = os.environ.get("TG_CHAT_ID", "")
if not SB_URL or not SB_KEY:
    print("Нет SUPABASE_URL или SUPABASE_SERVICE_KEY — запуск бессмысленен.")
    sys.exit(1)

QUERIES = ["Python", "LLM"]     # запросы к RSS (удалёнка включена параметром remote=1)
RSS_BASE = "https://career.habr.com/vacancies/rss"

NOTIFY_MIN_SCORE = 55   # в бот уходят новые вакансии с такой оценкой и выше
NOTIFY_MAX_ITEMS = 10   # максимум строк в одном уведомлении
MAX_AGE_DAYS = 7        # старше — в уведомления не идёт (в базу кладётся)
THROTTLE_S = 1500       # минимум 25 минут между стартами (для расписания чаще 30 мин)
CHANNEL = "habr"        # значение vp_posts.channel для наших строк
STATE_KEY = "__habr__"  # зарезервированный ключ в vp_state для throttle
BATCH = 200

# Маркеры профиля: вакансия без них отбрасывается сразу (юристы, продажи, Java
# и прочее, что Хабр отдаёт вокруг запроса). Ищем в заголовке и в #тегах.
PROFILE_SUBSTR = (
    "python", "fastapi", "django", "flask", "backend", "fullstack", "llm", "rag",
    "qa", "pytest", "тестиров", "data", "аналитик", "scientist", "machine learning",
    "нейросет", "nlp", "gpt", "telegram", "битрикс", "bitrix", "laravel", "php",
)
PROFILE_TAGS = {"ai", "ml", "llm", "qa", "python", "data"}
# Явно мимо профиля — отбрасываем до оценки (Хабр ловит их по «нейросетям» и т.п.)
STOP_SUBSTR = ("юрист", "бухгалтер", "рекрут", "по продажам", "маркетолог",
               "копирайт", "дизайнер", "врач", "учитель", "секретар")
LEVEL_TAGS = {"intern": "intern", "junior": "junior", "middle": "middle",
              "senior": "senior", "lead": "lead"}


# ---------- Supabase (REST/PostgREST) ----------

def sb_request(method, path, params=None, body=None, prefer=None, attempts=3):
    """Запрос к REST API Supabase. 5xx и сеть повторяем, 4xx — сразу ошибка."""
    headers = {"apikey": SB_KEY, "Authorization": f"Bearer {SB_KEY}",
               "Content-Type": "application/json"}
    if prefer:
        headers["Prefer"] = prefer
    last = None
    for a in range(attempts):
        try:
            r = requests.request(method, f"{SB_URL}/rest/v1/{path}", headers=headers,
                                 params=params, json=body, timeout=60)
        except (requests.exceptions.ConnectionError, requests.exceptions.Timeout) as e:
            last = RuntimeError(f"Supabase {method} {path}: {type(e).__name__}: {e}")
        else:
            if r.status_code < 300:
                return r
            last = RuntimeError(f"Supabase {method} {path}: HTTP {r.status_code}: {r.text[:300]}")
            if r.status_code < 500:
                raise last
        if a + 1 < attempts:
            wait = 5 * (a + 1)
            print(f"    {last} — повтор {a + 2} из {attempts} через {wait} с", flush=True)
            time.sleep(wait)
    raise last


def window_ok():
    """Дневное окно 07:00–23:59 МСК: ночью уведомления не шлём (как у
    dispatch_watchers для TG-парсера). Вне окна выходим — вакансии подхватит
    ближайший дневной прогон (RSS хранит выдачу несколько дней)."""
    msk = datetime.now(timezone(timedelta(hours=3)))
    if not (7 <= msk.hour < 24):
        print(f"Вне окна уведомлений (МСК {msk:%H:%M}) — выхожу.", flush=True)
        return False
    return True


def throttle_ok():
    """Проверяет/ставит метку последнего старта в vp_state. False — стартовали
    слишком рано, выходим без работы."""
    rows = sb_request("GET", "vp_state", params={
        "select": "last_seen", "channel": f"eq.{STATE_KEY}"}).json()
    last = rows[0]["last_seen"] if rows else 0
    now = int(time.time())
    if last and now - last < THROTTLE_S:
        print(f"Throttle: последний старт {now - last} с назад "
              f"(порог {THROTTLE_S} с) — выхожу без работы.", flush=True)
        return False
    sb_request("POST", "vp_state", prefer="resolution=merge-duplicates",
               body={"channel": STATE_KEY, "last_seen": now,
                     "updated_at": datetime.now(timezone.utc).isoformat()})
    return True


def load_seen():
    """Все уже известные URL вакансий Хабра (channel='habr')."""
    seen, offset = set(), 0
    while True:
        rows = sb_request("GET", "vp_posts", params={
            "select": "post_url", "channel": f"eq.{CHANNEL}",
            "limit": BATCH, "offset": offset}).json()
        seen.update(r["post_url"] for r in rows)
        if len(rows) < BATCH:
            return seen
        offset += BATCH


def load_pending():
    """Наши строки, которые ещё не отправлены (сеть упала на прошлом прогоне)."""
    return sb_request("GET", "vp_posts", params={
        "select": "post_url,date,text", "channel": f"eq.{CHANNEL}",
        "notified": "eq.false", "order": "post_id.desc", "limit": 100}).json()


def insert_vacancies(rows):
    for i in range(0, len(rows), BATCH):
        sb_request("POST", "vp_posts",
                   prefer="resolution=ignore-duplicates,return=minimal",
                   body=rows[i:i + BATCH])


def mark_notified(urls):
    urls = list(urls)
    for i in range(0, len(urls), BATCH):
        sb_request("PATCH", "vp_posts",
                   params={"post_url": f"in.({','.join(urls[i:i + BATCH])})"},
                   body={"notified": True})


# ---------- RSS ----------

def fetch_rss(query, session):
    """Один RSS-фильтр Хабра. Возвращает список dict-вакансий."""
    url = f"{RSS_BASE}?q={requests.utils.quote(query)}&remote=1"
    last = None
    for a in range(3):
        try:
            r = session.get(url, timeout=30)
        except requests.exceptions.RequestException as e:
            last = RuntimeError(f"RSS {query}: {type(e).__name__}: {e}")
        else:
            if r.status_code == 200:
                break
            last = RuntimeError(f"RSS {query}: HTTP {r.status_code}")
        if a < 2:
            time.sleep(5 * (a + 1))
    else:
        raise last

    try:
        root = ET.fromstring(r.text)
    except ET.ParseError as e:
        raise RuntimeError(f"RSS {query}: не разобрался XML ({e})")

    items = []
    for node in root.iter("item"):
        def txt(tag):
            el = node.find(tag)
            return (el.text or "").strip() if el is not None and el.text else ""
        guid, link, title = txt("guid"), txt("link"), txt("title")
        if not guid or not link:
            continue
        try:
            post_id = int(guid)
        except ValueError:
            continue
        try:
            date = parsedate_to_datetime(txt("pubDate")).astimezone(timezone.utc)
        except (ValueError, TypeError):
            date = None
        items.append({"post_id": post_id, "url": link, "title": title,
                      "company": txt("author"), "desc": txt("description"),
                      "date": date})
    return items


# ---------- Оценка ----------

def extract_tags(desc):
    return [t.lower() for t in re.findall(r"#([\w+\-.]+)", desc)]


def level_of(tags):
    for t in tags:
        if t in LEVEL_TAGS:
            return LEVEL_TAGS[t]
    return ""


def score_vacancy(v):
    """Оценка 0–100 под профиль. None — вакансия мимо профиля."""
    title = v["title"]
    tags = extract_tags(v["desc"])
    hay = (title + " " + v["desc"]).lower()
    if any(s in hay for s in STOP_SUBSTR):
        return None
    if not (any(s in hay for s in PROFILE_SUBSTR)
            or any(t in PROFILE_TAGS for t in tags)):
        return None
    score, notes = 0, []
    if "можно удалённо" in v["desc"].lower():
        score += 40
        notes.append("удалённо")
    else:
        score -= 10
    level = level_of(tags)
    if level in ("intern", "junior"):
        score += 30
        notes.append(level)
    elif level == "middle":
        score += 15
        notes.append("middle")
    elif level in ("senior", "lead"):
        score -= 30
        notes.append(level)
    if "python" in hay or "python" in tags:
        score += 15
        notes.append("Python")
    if any(s in hay for s in ("qa", "pytest", "тестиров")) or "qa" in tags:
        score += 15
        notes.append("QA")
    if any(s in hay for s in ("llm", "rag", "нейросет", "machine learning", "nlp")) \
            or any(t in tags for t in ("ai", "ml", "llm")):
        score += 10
        notes.append("AI/LLM")
    if any(s in hay for s in ("data", "аналитик", "scientist")) or "data" in tags:
        score += 10
        notes.append("data")
    if any(s in hay for s in ("fullstack", "frontend", "react", "vue", "веб",
                              "bitrix", "битрикс", "laravel", "php")):
        score += 10
        notes.append("веб")
    # Штрафы за стек вне профиля (как в приоритет_вакансий.md)
    if "golang" in hay or "golang" in tags:
        score -= 10
        notes.append("−Go")
    if "c++" in hay or "c++" in tags:
        score -= 10
        notes.append("−C++")
    if "1с" in hay or "1c" in hay or "1с" in tags:
        score -= 10
        notes.append("−1С")
    if any(s in hay for s in ("сисадмин", "системный администратор", "sap")):
        score -= 10
        notes.append("−админ/SAP")
    v["score"] = max(0, min(100, score))
    v["notes"] = ", ".join(notes)
    v["level"] = level
    return v["score"]


def salary_of(title):
    m = re.search(r"\(([^)]*[₽$€][^)]*)\)", title)
    return m.group(1).strip() if m else ""


def short_title(title):
    """«Требуется «X» (зарплата)» -> «X»."""
    m = re.search(r"«([^»]+)»", title)
    return m.group(1) if m else title


# ---------- Уведомления ----------

def tg_send(text):
    if not TG_TOKEN or not TG_CHAT:
        print("Нет TG_BOT_TOKEN/TG_CHAT_ID — сообщение не отправлено:\n" + text[:400])
        return True  # тестовый режим: не держим строки в pending
    r = requests.post(f"https://api.telegram.org/bot{TG_TOKEN}/sendMessage",
                      json={"chat_id": TG_CHAT, "text": text,
                            "disable_web_page_preview": True}, timeout=30)
    if r.status_code != 200:
        print("Telegram ответил", r.status_code, ":", r.text[:200], flush=True)
    return r.status_code == 200


def notify_new(records):
    """Шлёт лучшие строки в бот (порциями до ~3500 символов).
    Возвращает (отправлено, попало в попытку): в попытку — только те, что реально
    шли в Telegram; остальные (за лимитом) останутся pending и уйдут в следующем
    прогоне."""
    records = sorted(records, key=lambda r: r["score"], reverse=True)[:NOTIFY_MAX_ITEMS]
    attempted = [r["url"] for r in records]
    sent, header, chunk, chunk_urls = [], "", "", []
    for i, r in enumerate(records, 1):
        sal = salary_of(r["title"])
        it = (f"{i}. {short_title(r['title'])} — {r['company']}\n"
              f"Оценка {r['score']} · {r['notes']}"
              + (f" · {sal}" if sal else "")
              + f"\n{r['url']}")
        if len(chunk) + len(it) > 3500 and chunk:
            if tg_send(header + chunk):
                sent += chunk_urls
            header, chunk, chunk_urls = "(продолжение)\n\n", "", []
        if not header:
            header = f"🧭 Хабр Карьера — новые вакансии (оценка {NOTIFY_MIN_SCORE}+):\n\n"
        chunk += it + "\n\n"
        chunk_urls.append(r["url"])
    if chunk:
        if tg_send(header + chunk):
            sent += chunk_urls
    return sent, attempted


# ---------- Основной обход ----------

def vacancy_row(v, notified):
    """Строка для vp_posts. Текст — заголовок + описание (источник оценки при
    повторе из pending)."""
    text = v["title"]
    if v.get("company"):
        text += f"\nКомпания «{v['company']}»"
    if v["desc"]:
        text += "\n" + v["desc"]
    fp = hashlib.sha1(
        " ".join(sorted(set(norm_words(clean_text(v["desc"])[0])))).encode("utf-8")
    ).hexdigest()
    return {"post_url": v["url"], "channel": CHANNEL, "post_id": v["post_id"],
            "date": v["date"].isoformat() if v["date"] else None,
            "text": text, "links": [v["url"]], "buttons": [],
            "fingerprint": fp, "notified": notified}


def restore_from_pending(p):
    """Восстанавливает поля вакансии из текста строки прошлого прогона."""
    title, _, rest = (p["text"] or "").partition("\n")
    company = ""
    m = re.search(r"Компания «([^»]+)»", rest)
    if m:
        company = m.group(1)
    return {"url": p["post_url"], "title": title, "company": company,
            "desc": rest, "post_id": 0,
            "date": datetime.fromisoformat(p["date"]) if p["date"] else None}


def main():
    t0 = time.time()
    if not window_ok():
        return
    if not throttle_ok():
        return
    seen = load_seen()
    first_run = not seen
    print(f"=== {datetime.now(timezone.utc):%Y-%m-%d %H:%M} UTC Хабр: "
          f"известно вакансий {len(seen)}{' (первый прогон)' if first_run else ''} ===",
          flush=True)

    session = requests.Session()
    session.headers["User-Agent"] = UA
    fresh, urls = [], set()
    for q in QUERIES:
        items = fetch_rss(q, session)
        print(f"  RSS q={q}: {len(items)} вакансий", flush=True)
        for v in items:
            if v["url"] in seen or v["url"] in urls:
                continue
            urls.add(v["url"])
            fresh.append(v)
        time.sleep(2)
    print(f"Новых (ещё не в базе): {len(fresh)}", flush=True)

    if first_run:
        # Первый прогон: копим текущую выдачу молча, чтобы не заваливать бот старьём
        if fresh:
            insert_vacancies([vacancy_row(v, True) for v in fresh])
        print(f"Первый прогон: залито {len(fresh)} вакансий без уведомлений.", flush=True)
        return

    if fresh:
        insert_vacancies([vacancy_row(v, False) for v in fresh])

    # Кандидаты: свежие этого прогона + неотправленные прошлых прогонов
    pending = load_pending()
    print(f"Ждут отправки: {len(pending)}", flush=True)
    by_url = {v["url"]: v for v in fresh}
    now = datetime.now(timezone.utc)
    records = []
    for p in pending:
        v = by_url.get(p["post_url"]) or restore_from_pending(p)
        if v["date"] and (now - v["date"]) > timedelta(days=MAX_AGE_DAYS):
            continue
        if score_vacancy(v) is None or v["score"] < NOTIFY_MIN_SCORE:
            continue
        if v["url"] not in {r["url"] for r in records}:
            records.append(v)
    print(f"Кандидатов на уведомление (оценка {NOTIFY_MIN_SCORE}+, "
          f"не старше {MAX_AGE_DAYS} дн.): {len(records)}", flush=True)

    if records:
        sent, attempted = notify_new(records)
    else:
        sent, attempted = [], []
    # Помечаем обработанным всё, кроме реально не отправленного: ушло в
    # Telegram или отсеяно по оценке/возрасту. Не отправленное из-за сбоя
    # Telegram (и не попавшее в попытку из-за лимита) остаётся pending.
    failed = set(attempted) - set(sent)
    deferred = {r["url"] for r in records} - set(attempted)
    all_urls = {v["url"] for v in fresh} | {p["post_url"] for p in pending}
    done = all_urls - failed - deferred
    if done:
        mark_notified(done)
    print(f"Отправлено: {len(sent)}, не удалось: {len(failed)}, "
          f"отложено (за лимитом): {len(deferred)}, помечено: {len(done)}", flush=True)
    print(f"Готово за {time.time() - t0:.0f} с", flush=True)


if __name__ == "__main__":
    main()
