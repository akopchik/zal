#!/usr/bin/env python3
"""Почтовый помощник LiveDent.

Подключается к рабочему ящику по IMAP (Timeweb), разбирает новые письма
во «Входящих» и раскладывает их по папкам. Важные письма оставляет во
«Входящих» и помечает флажком. Раз в день кладёт во «Входящие» сводку.

Запуск:
    python livedent_mail.py sort            # разобрать новые письма
    python livedent_mail.py sort --dry-run  # ничего не двигать, прислать отчёт «как бы разложил»
    python livedent_mail.py digest          # сводка за последние 24 часа

Переменные окружения:
    MAIL_USER          адрес ящика, например info@livedent.ru
    MAIL_PASSWORD      пароль от ящика

Работает бесплатно: письма раскладываются по правилам и ключевым словам из
config.json, никакие платные сервисы не используются.
Ничего не удаляется: спам уходит в папку «Спам», остальное — в папки по темам.
В журнал (логи GitHub Actions) пишутся только счётчики, без темы и адресов писем.
"""

from __future__ import annotations

import argparse
import base64
import datetime as dt
import email
import email.policy
import email.utils
import html
import imaplib
import json
import os
import re
import ssl
import sys
import time
from dataclasses import dataclass, field
from email.message import EmailMessage
from html.parser import HTMLParser
from pathlib import Path

HERE = Path(__file__).resolve().parent

# IMAP-ключевые слова (keywords), которыми помощник помечает письма.
KW_CHECKED = "LiveDentChecked"      # письмо уже разобрано и оставлено во «Входящих»
KW_IMPORTANT = "LiveDentImportant"  # помощник счёл письмо важным
KW_DIGEST = "LiveDentDigest"        # это сама сводка — её не разбираем


def log(msg: str) -> None:
    print(msg, flush=True)


# ---------------------------------------------------------------------------
# Конфигурация
# ---------------------------------------------------------------------------

def load_config(path: Path | None = None) -> dict:
    path = path or HERE / "config.json"
    cfg = json.loads(path.read_text(encoding="utf-8"))
    cats = cfg["categories"]
    for key in ("spam_category", "newsletter_category", "notifications_category", "other_category"):
        if cfg[key] not in cats:
            raise SystemExit(f"{key} должна быть одной из categories")
    for key in ("important_categories", "stay_in_inbox"):
        for c in cfg.get(key, []):
            if c not in cats:
                raise SystemExit(f"В {key} неизвестная категория: {c}")
    for rule in cfg.get("rules", []):
        if rule["category"] not in cfg["categories"]:
            raise SystemExit(f"Правило ссылается на неизвестную категорию: {rule['category']}")
    return cfg


# ---------------------------------------------------------------------------
# Имена папок IMAP (modified UTF-7, RFC 3501 §5.1.3) — нужны для кириллицы
# ---------------------------------------------------------------------------

def imap_utf7_encode(name: str) -> str:
    out: list[str] = []
    buf: list[str] = []

    def flush() -> None:
        if buf:
            raw = "".join(buf).encode("utf-16-be")
            out.append("&" + base64.b64encode(raw).decode("ascii").rstrip("=").replace("/", ",") + "-")
            buf.clear()

    for ch in name:
        if 0x20 <= ord(ch) <= 0x7E:
            flush()
            out.append("&-" if ch == "&" else ch)
        else:
            buf.append(ch)
    flush()
    return "".join(out)


def imap_utf7_decode(name: str) -> str:
    def repl(m: re.Match) -> str:
        chunk = m.group(1)
        if chunk == "":
            return "&"
        chunk = chunk.replace(",", "/")
        chunk += "=" * (-len(chunk) % 4)
        return base64.b64decode(chunk).decode("utf-16-be")

    return re.sub(r"&([^-]*)-", repl, name)


def quote_mailbox(encoded: str) -> str:
    return '"' + encoded.replace("\\", "\\\\").replace('"', '\\"') + '"'


_LIST_RE = re.compile(r'^\((?P<flags>[^)]*)\)\s+(?P<delim>"(?:[^"\\]|\\.)*"|NIL)\s+(?P<name>.+)$')


def parse_list_line(line: bytes | tuple) -> tuple[set[str], str | None, str] | None:
    """Разбирает строку ответа LIST: (флаги, разделитель, имя в modified UTF-7)."""
    if isinstance(line, tuple):  # имя пришло литералом {N}
        head, literal = line
        head = head.decode("utf-8", "replace")
        m = re.match(r'^\((?P<flags>[^)]*)\)\s+(?P<delim>"(?:[^"\\]|\\.)*"|NIL)', head)
        if not m:
            return None
        name = literal.decode("utf-8", "replace")
    else:
        text = line.decode("utf-8", "replace")
        m = _LIST_RE.match(text)
        if not m:
            return None
        name = m.group("name").strip()
        if name.startswith('"') and name.endswith('"'):
            name = name[1:-1].replace('\\"', '"').replace("\\\\", "\\")
    flags = {f.lower() for f in m.group("flags").split()}
    delim = m.group("delim")
    delim = None if delim == "NIL" else delim[1:-1].replace("\\\\", "\\")
    return flags, delim, name


# ---------------------------------------------------------------------------
# Разбор писем
# ---------------------------------------------------------------------------

class _HTMLText(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.parts: list[str] = []
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style", "head"):
            self._skip += 1
        elif tag in ("br", "p", "div", "tr", "li", "h1", "h2", "h3"):
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in ("script", "style", "head") and self._skip:
            self._skip -= 1

    def handle_data(self, data):
        if not self._skip:
            self.parts.append(data)


def html_to_text(src: str) -> str:
    p = _HTMLText()
    try:
        p.feed(src)
        p.close()
    except Exception:
        return re.sub(r"<[^>]+>", " ", src)
    return html.unescape("".join(p.parts))


def _part_text(part) -> str:
    try:
        return part.get_content()
    except Exception:
        payload = part.get_payload(decode=True) or b""
        return payload.decode(part.get_content_charset() or "utf-8", "replace")


@dataclass
class Mail:
    uid: str
    sender: str
    sender_addr: str
    to: str
    subject: str
    date: str
    body: str
    attachments: list[str] = field(default_factory=list)
    is_bulk: bool = False    # массовая рассылка (List-Unsubscribe, Precedence: bulk)
    is_auto: bool = False    # автоматическое письмо (Auto-Submitted)
    spam_flag: bool = False  # сервер пометил как спам


def parse_mail(uid: str, raw: bytes, max_body: int) -> Mail:
    msg = email.message_from_bytes(raw, policy=email.policy.default)

    def h(name: str) -> str:
        try:
            return str(msg.get(name, "") or "").strip()
        except Exception:
            return ""

    sender = h("From")
    sender_addr = email.utils.parseaddr(sender)[1].lower()

    plain, htmls, attachments = [], [], []
    for part in msg.walk():
        if part.is_multipart():
            continue
        fname = part.get_filename()
        disp = (part.get_content_disposition() or "").lower()
        if fname or disp == "attachment":
            attachments.append(fname or part.get_content_type())
            continue
        ctype = part.get_content_type()
        if ctype == "text/plain":
            plain.append(_part_text(part))
        elif ctype == "text/html":
            htmls.append(_part_text(part))
    body = "\n".join(plain) if plain else html_to_text("\n".join(htmls))
    body = re.sub(r"[ \t\r\f\v]+", " ", body)
    body = re.sub(r"\n\s*\n+", "\n\n", body).strip()
    if len(body) > max_body:
        body = body[:max_body] + " …[обрезано]"

    is_bulk = bool(h("List-Unsubscribe") or h("List-Id")) or \
        h("Precedence").lower() in ("bulk", "list", "junk")
    auto = h("Auto-Submitted").lower()
    is_auto = bool(auto and auto != "no")
    spam_flag = h("X-Spam-Flag").upper() == "YES" or h("X-Spam").lower() in ("yes", "true")

    return Mail(uid=uid, sender=sender, sender_addr=sender_addr, to=h("To"),
                subject=h("Subject"), date=h("Date"), body=body,
                attachments=attachments, is_bulk=is_bulk, is_auto=is_auto,
                spam_flag=spam_flag)


# ---------------------------------------------------------------------------
# Решения о письмах — по правилам и ключевым словам, без платных сервисов
# ---------------------------------------------------------------------------

def norm(text: str) -> str:
    return text.lower().replace("ё", "е")


def compile_words(words: list[str]) -> list[tuple[str, re.Pattern]]:
    """Слово — это начало слова («запис» найдёт «записаться»).
    Знак $ в конце означает «только целое слово» («акт$» не найдёт «контакт» и «актуально»)."""
    out = []
    for w in words:
        w = norm(w.strip())
        whole = w.endswith("$")
        w = w.rstrip("$").strip()
        if w:
            out.append((w, re.compile(r"(?<!\w)" + re.escape(w) + (r"(?!\w)" if whole else ""))))
    return out


@dataclass
class Decision:
    category: str
    important: bool = False
    reason: str = ""


class RuleClassifier:
    def __init__(self, cfg: dict, own_domain: str = ""):
        self.cfg = cfg
        self.spam = cfg["spam_category"]
        self.news = cfg["newsletter_category"]
        self.notif = cfg["notifications_category"]
        self.important_cats = set(cfg.get("important_categories", []))
        self.min_score = int(cfg.get("min_score", 3))
        self.urgent = compile_words(cfg.get("urgent_words", []))
        self.cats: dict[str, dict] = {}
        for name, spec in cfg["categories"].items():
            self.cats[name] = {
                "from": [norm(x) for x in spec.get("from", [])],
                "words": compile_words(spec.get("words", [])),
            }
        self.own_domain = norm(own_domain)
        self.staff_cat = cfg.get("own_domain_category")

    @staticmethod
    def _hits(words, text: str) -> set[str]:
        return {w for w, rx in words if rx.search(text)}

    def _from_match(self, sender: str) -> str | None:
        s = norm(sender)
        for name, spec in self.cats.items():
            if name == self.notif:
                continue  # «Уведомления» по адресу — только как признак автоматического письма
            if any(x and x in s for x in spec["from"]):
                return name
        robot = any(x and x in s for x in self.cats.get(self.notif, {}).get("from", []))
        addr = email.utils.parseaddr(sender)[1].lower()
        if self.staff_cat and self.own_domain and not robot and addr.endswith("@" + self.own_domain):
            return self.staff_cat
        return None

    def _is_robot(self, m: Mail) -> bool:
        s = norm(m.sender)
        return m.is_auto or any(x and x in s for x in self.cats.get(self.notif, {}).get("from", []))

    def _scores(self, m: Mail) -> tuple[str | None, int]:
        subj, body = norm(m.subject), norm(m.body)
        best, best_score = None, 0
        for name, spec in self.cats.items():
            if not spec["words"]:
                continue
            score = 3 * len(self._hits(spec["words"], subj)) + len(self._hits(spec["words"], body))
            if score > best_score:
                best, best_score = name, score
        return best, best_score

    def classify(self, m: Mail) -> Decision | None:
        """None — письмо непонятное, оно остаётся во «Входящих»."""
        # 1. Явные правила из config.json
        for rule in self.cfg.get("rules", []):
            ok = "from_contains" in rule or "subject_contains" in rule
            if "from_contains" in rule:
                ok &= norm(rule["from_contains"]) in norm(m.sender)
            if "subject_contains" in rule:
                ok &= norm(rule["subject_contains"]) in norm(m.subject)
            if ok:
                return Decision(rule["category"], bool(rule.get("important", False)), "правило")

        # 2. Сервер почты сам пометил спам
        if m.spam_flag:
            return Decision(self.spam, reason="пометка сервера")

        urgent_subj = bool(self._hits(self.urgent, norm(m.subject)))
        urgent_any = urgent_subj or bool(self._hits(self.urgent, norm(m.body)))

        # 3. Известный отправитель (сервис записи, поставщик, банк…)
        cat = self._from_match(m.sender)
        if cat:
            imp = cat in self.important_cats or urgent_any
            return Decision(cat, imp and cat not in (self.spam, self.news), "отправитель")

        best, score = self._scores(m)
        confident = best is not None and score >= self.min_score

        # 4. Массовая рассылка (есть кнопка «отписаться»)
        if m.is_bulk:
            if confident and best == self.spam:
                return Decision(self.spam, reason="рассылка, слова спама")
            return Decision(self.news, reason="рассылка")

        # 5. Письмо от робота (noreply, автоответ и т.п.)
        if self._is_robot(m):
            if confident and best not in (self.spam, self.news, self.notif):
                return Decision(best, urgent_subj, "робот, ключевые слова")
            return Decision(self.notif, urgent_subj, "робот")

        # 6. Обычное письмо от человека — по ключевым словам
        if confident:
            if best == self.spam:
                return Decision(self.spam, reason="слова спама")
            return Decision(best, best in self.important_cats or urgent_any, "ключевые слова")

        # 7. Непонятно — оставляем во «Входящих»; срочное помечаем флажком
        return Decision(self.cfg["other_category"], urgent_any, "не распознано")


# ---------------------------------------------------------------------------
# Работа с ящиком
# ---------------------------------------------------------------------------

class Mailbox:
    def __init__(self, host: str, port: int, user: str, password: str):
        # проверяем сертификат сервера (по умолчанию imaplib его не проверяет)
        self.imap = imaplib.IMAP4_SSL(host, port, ssl_context=ssl.create_default_context(), timeout=60)
        self.imap.login(user, password)
        self.user = user
        caps = self.imap.capabilities
        self.has_move = "MOVE" in caps
        self.has_uidplus = "UIDPLUS" in caps
        self.delim = "/"
        self.prefix = ""
        self._detect_namespace()
        self.folders: dict[str, set[str]] = {}  # имя (как на сервере) -> флаги
        self.refresh_folders()
        self.keywords_ok = True
        self.select("INBOX")  # узнаём, хранит ли сервер пользовательские метки

    def _detect_namespace(self) -> None:
        try:
            typ, data = self.imap.namespace()
            if typ == "OK" and data and data[0]:
                m = re.match(rb'\(\("([^"]*)"\s+(?:"([^"]*)"|NIL)', data[0])
                if m:
                    self.prefix = m.group(1).decode()
                    if m.group(2):
                        self.delim = m.group(2).decode()
                    return
        except imaplib.IMAP4.error:
            pass
        typ, data = self.imap.list('""', '""')
        if typ == "OK" and data and data[0]:
            parsed = parse_list_line(data[0])
            if parsed and parsed[1]:
                self.delim = parsed[1]

    def refresh_folders(self) -> None:
        typ, data = self.imap.list()
        self.folders = {}
        for line in data or []:
            if line is None:
                continue
            parsed = parse_list_line(line)
            if parsed:
                flags, _d, name = parsed
                self.folders[name] = flags

    def special_folder(self, flag: str) -> str | None:
        for name, flags in self.folders.items():
            if flag in flags:
                return name
        return None

    def ensure_folder(self, title: str) -> str:
        """Возвращает имя папки на сервере (modified UTF-7), создаёт её при необходимости."""
        for name in self.folders:
            plain = imap_utf7_decode(name)
            if plain == title or plain == self.prefix + title:
                return name
        encoded = imap_utf7_encode(self.prefix + title)
        typ, data = self.imap.create(quote_mailbox(encoded))
        if typ != "OK":
            raise RuntimeError(f"Не удалось создать папку: {data}")
        self.imap.subscribe(quote_mailbox(encoded))
        self.refresh_folders()
        log(f"Создана папка «{title}»")
        return encoded

    def select(self, name: str, readonly: bool = False) -> None:
        typ, data = self.imap.select(quote_mailbox(name), readonly=readonly)
        if typ != "OK":
            raise RuntimeError(f"Не удалось открыть папку {imap_utf7_decode(name)}")
        if not readonly:  # при EXAMINE сервер не сообщает разрешённые флаги
            for resp in self.imap.untagged_responses.get("OK", []):
                if b"PERMANENTFLAGS" in resp:
                    self.keywords_ok = b"\\*" in resp

    def search(self, *criteria: str) -> list[str]:
        typ, data = self.imap.uid("SEARCH", *criteria)
        if typ != "OK" or not data or not data[0]:
            return []
        return data[0].decode().split()

    def fetch(self, uids: list[str], what: str) -> dict[str, bytes]:
        out: dict[str, bytes] = {}
        if not uids:
            return out
        typ, data = self.imap.uid("FETCH", ",".join(uids), what)
        data = data or []
        for i, item in enumerate(data):
            if not isinstance(item, tuple):
                continue
            m = re.search(rb"UID (\d+)", item[0])
            if not m and i + 1 < len(data) and isinstance(data[i + 1], bytes):
                m = re.search(rb"UID (\d+)", data[i + 1])  # UID может прийти после литерала
            if m:
                out[m.group(1).decode()] = item[1]
        return out

    def add_flags(self, uid: str, flags: str) -> None:
        self.imap.uid("STORE", uid, "+FLAGS.SILENT", f"({flags})")

    def move(self, uid: str, folder: str) -> None:
        target = quote_mailbox(folder)
        if self.has_move:
            typ, data = self.imap.uid("MOVE", uid, target)
            if typ != "OK":
                raise RuntimeError(f"MOVE не удался: {data}")
            return
        typ, data = self.imap.uid("COPY", uid, target)
        if typ != "OK":
            raise RuntimeError(f"COPY не удался: {data}")
        self.add_flags(uid, "\\Deleted")
        if self.has_uidplus:
            self.imap.uid("EXPUNGE", uid)
        else:
            self.imap.expunge()

    def append_to_inbox(self, subject: str, text: str) -> None:
        msg = EmailMessage()
        msg["From"] = email.utils.formataddr(("Почтовый помощник", self.user))
        msg["To"] = self.user
        msg["Subject"] = subject
        msg["Date"] = email.utils.formatdate(localtime=True)
        msg["Message-ID"] = email.utils.make_msgid(domain=self.user.split("@")[-1] or None)
        msg.set_content(text)
        flags = f"({KW_DIGEST})" if getattr(self, "keywords_ok", True) else None
        typ, data = self.imap.append("INBOX", flags, imaplib.Time2Internaldate(time.time()),
                                     msg.as_bytes())
        if typ != "OK":
            raise RuntimeError(f"Не удалось положить письмо во «Входящие»: {data}")

    def close(self) -> None:
        try:
            self.imap.logout()
        except Exception:
            pass


_MONTHS = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")


def imap_date(days_ago: int) -> str:
    """Дата для IMAP SEARCH SINCE (не зависит от локали системы)."""
    d = dt.date.today() - dt.timedelta(days=days_ago)
    return f"{d.day:02d}-{_MONTHS[d.month - 1]}-{d.year}"


# ---------------------------------------------------------------------------
# Команды
# ---------------------------------------------------------------------------

def connect(cfg: dict) -> Mailbox:
    user = os.environ.get("MAIL_USER")
    password = os.environ.get("MAIL_PASSWORD")
    if not user or not password:
        raise SystemExit("Не заданы MAIL_USER и MAIL_PASSWORD")
    host = os.environ.get("MAIL_IMAP_HOST") or cfg["imap_host"]
    try:
        return Mailbox(host, int(cfg.get("imap_port", 993)), user, password)
    except imaplib.IMAP4.error as e:
        raise SystemExit(f"Не удалось войти в почту: {e}")


def cmd_sort(cfg: dict, dry_run: bool) -> int:
    box = connect(cfg)
    try:
        box.select("INBOX")
        if not box.keywords_ok:
            log("Внимание: сервер не хранит пользовательские метки; разбираю только непрочитанные")
            uids = box.search("UNSEEN", "SINCE", imap_date(cfg["lookback_days"]))
        else:
            uids = box.search("UNKEYWORD", KW_CHECKED, "UNKEYWORD", KW_DIGEST,
                              "SINCE", imap_date(cfg["lookback_days"]))
        log(f"Новых писем для разбора: {len(uids)}")
        if not uids:
            return 0

        clf = RuleClassifier(cfg, own_domain=box.user.split("@")[-1])
        stay_cats = set(cfg.get("stay_in_inbox", []))
        counts: dict[str, int] = {}
        report: list[str] = []
        kept = moved = 0

        for i in range(0, len(uids), 20):
            chunk = uids[i:i + 20]
            raws = box.fetch(chunk, "(UID BODY.PEEK[]<0.400000>)")
            for uid in chunk:
                if uid not in raws:
                    continue
                m = parse_mail(uid, raws[uid], cfg["max_body_chars"])
                d = clf.classify(m)
                counts[d.category] = counts.get(d.category, 0) + 1
                stay = d.category in stay_cats or (
                    d.important and cfg.get("keep_important_in_inbox", True))
                where = ("во «Входящих»" + (" ⚑" if d.important else "")) if stay \
                    else f"→ {d.category}"
                report.append(f"{where} | {m.sender} | {m.subject}   [{d.reason}]")
                if dry_run:
                    continue

                if stay:
                    flags = "\\Flagged" if d.important else ""
                    if box.keywords_ok:
                        flags += f" {KW_CHECKED}" + (f" {KW_IMPORTANT}" if d.important else "")
                    if flags.strip():
                        box.add_flags(uid, flags.strip())
                    kept += 1
                else:
                    if d.category == cfg["spam_category"]:
                        folder = box.special_folder("\\junk") or box.ensure_folder(d.category)
                    else:
                        folder = box.ensure_folder(d.category)
                    if d.important and box.keywords_ok:
                        box.add_flags(uid, KW_IMPORTANT)
                    box.move(uid, folder)
                    moved += 1

        summary = ", ".join(f"{k}: {v}" for k, v in sorted(counts.items(), key=lambda x: -x[1]))
        log(f"Итог: оставлено во «Входящих» {kept}, перемещено {moved}. {summary}")

        if dry_run and report:
            text = ("Пробный прогон: я ничего не перемещал. Вот как я разложил бы письма "
                    "(в скобках — почему):\n\n" + "\n".join(report)
                    + "\n\nЕсли что-то легло не туда — допишите слова или адреса в "
                      "pochta/config.json и запустите пробный прогон ещё раз.")
            box.append_to_inbox("Почтовый помощник: пробный прогон", text)
            log("Отчёт пробного прогона положен во «Входящие»")
        return 0
    finally:
        box.close()


def cmd_digest(cfg: dict) -> int:
    box = connect(cfg)
    try:
        since = imap_date(1)
        cutoff = dt.datetime.now(dt.timezone.utc) - dt.timedelta(hours=24)

        def recent(raw: bytes) -> bool:
            msg = email.message_from_bytes(raw, policy=email.policy.default)
            try:
                when = email.utils.parsedate_to_datetime(str(msg.get("Date")))
                if when.tzinfo is None:
                    when = when.replace(tzinfo=dt.timezone.utc)
                return when >= cutoff
            except Exception:
                return True

        # Важные письма за сутки — во «Входящих» и в папках
        important: list[str] = []
        counts: dict[str, int] = {}
        places = [("INBOX", None)]
        for title in cfg["categories"]:
            name = next((n for n in box.folders
                         if imap_utf7_decode(n) in (title, box.prefix + title)), None)
            if title == cfg["spam_category"]:
                name = box.special_folder("\\junk") or name
            if name and name != "INBOX":
                places.append((name, title))

        for name, title in places:
            try:
                box.select(name, readonly=True)
            except RuntimeError:
                continue
            if title:
                n = len(box.search("SINCE", since))
                if n:
                    counts[title] = n
            crit = ("KEYWORD", KW_IMPORTANT) if box.keywords_ok else ("FLAGGED",)
            uids = box.search(*crit, "SINCE", since)
            raws = box.fetch(uids, "(UID BODY.PEEK[]<0.200000>)")
            for uid in uids:
                if uid not in raws or not recent(raws[uid]):
                    continue
                m = parse_mail(uid, raws[uid], 200)
                snippet = re.sub(r"\s+", " ", m.body)[:160]
                where = "" if title is None else f" (папка «{title}»)"
                important.append(f"• {m.sender} — {m.subject}{where}\n  {snippet}")

        lines = ["Сводка по почте за последние сутки", ""]
        if important:
            lines.append(f"Важные письма ({len(important)}), во «Входящих» они с флажком ⚑:")
            lines += important
        else:
            lines.append("Важных писем нет.")
        if counts:
            lines += ["", "Разложено по папкам: "
                      + ", ".join(f"{k} — {v}" for k, v in counts.items())]
        today = dt.date.today().strftime("%d.%m.%Y")
        box.select("INBOX")
        box.append_to_inbox(f"Сводка по почте за {today}", "\n".join(lines))
        log(f"Сводка положена во «Входящие»: важных писем {len(important)}")
        return 0
    finally:
        box.close()


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Почтовый помощник LiveDent")
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("sort", help="разобрать новые письма")
    s.add_argument("--dry-run", action="store_true", help="ничего не двигать, прислать отчёт")
    sub.add_parser("digest", help="положить во «Входящие» сводку за сутки")
    ap.add_argument("--config", type=Path, default=None)
    args = ap.parse_args(argv)

    cfg = load_config(args.config)
    if args.cmd == "sort":
        return cmd_sort(cfg, args.dry_run)
    return cmd_digest(cfg)


if __name__ == "__main__":
    sys.exit(main())
