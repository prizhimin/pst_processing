#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Графический инструмент для многопоточного поиска в PST-файлах.
Поддерживает поиск по полям/датам, по списку доменов, по списку email-адресов и по списку фраз,
извлечение оригинальных имён вложений и получателей через MAPI-теги pypff,
дедупликацию писем (по Message-ID и содержимому, включая уже выгруженные в папку)
и генерацию сводного отчёта в Excel (.xlsx) / CSV (.csv) с относительными ссылками.

Автор: Прижимин Н.В.
26.11.2026
"""

import concurrent.futures
import csv
import hashlib
import html
import io
import json
import os
import queue
import re
import sys
import threading
import zipfile
from datetime import datetime, timezone, timedelta
from email.header import decode_header
from email.utils import getaddresses
from tkinter import *
from tkinter import ttk, filedialog, messagebox

import pypff
import unicodedata
from bs4 import BeautifulSoup, Comment
from colorama import init
from striprtf.striprtf import rtf_to_text

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

init(autoreset=True)

# ----------------------------------------------------------------------
# Константы и вспомогательные функции
# ----------------------------------------------------------------------
GMT3 = timezone(timedelta(hours=3))
EMAIL_REGEX = re.compile(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}')
CHARSET_REGEX = re.compile(r'charset=["\']?([a-zA-Z0-9._-]+)["\']?', re.IGNORECASE)
CYRILLIC_REGEX = re.compile(r'[а-яА-ЯёЁґҐєЄіІїЇўЎ]')

# Блокировка для безопасной работы с C-дескрипторами libpff в многопоточной среде
PYPFF_LOCK = threading.Lock()

# MAPI теги имён вложений (в порядке приоритета)
MAPI_ATTACH_NAME_TAGS = (
    0x3707,  # PR_ATTACH_LONG_FILENAME (полное оригинальное имя файла)
    0x3704,  # PR_ATTACH_FILENAME (короткое имя 8.3)
    0x3001,  # PR_DISPLAY_NAME (отображаемое имя вложения)
)

# MAPI теги свойств самого сообщения (хранятся в message.record_sets, критичны для Отправленных!)
MAPI_MSG_DISPLAY_TO = 0x0E04  # PR_DISPLAY_TO
MAPI_MSG_DISPLAY_CC = 0x0E03  # PR_DISPLAY_CC
MAPI_MSG_DISPLAY_BCC = 0x0E02  # PR_DISPLAY_BCC
MAPI_MSG_RECIPIENT_TAGS = (
    MAPI_MSG_DISPLAY_TO,
    MAPI_MSG_DISPLAY_CC,
    MAPI_MSG_DISPLAY_BCC,
)

# MAPI теги отправителя в message.record_sets (резерв, если нет transport_headers)
MAPI_MSG_SENDER_NAME = 0x0C1A  # PR_SENDER_NAME
MAPI_MSG_SENDER_EMAIL = 0x0C1F  # PR_SENDER_EMAIL_ADDRESS
MAPI_MSG_SENT_REP_NAME = 0x0042  # PR_SENT_REPRESENTING_NAME
MAPI_MSG_SENT_REP_EMAIL = 0x0065  # PR_SENT_REPRESENTING_EMAIL_ADDRESS

# MAPI теги в таблице получателей
MAPI_RECIPIENT_NAME_TAG = 0x3001  # PR_DISPLAY_NAME
MAPI_RECIPIENT_SMTP_TAG = 0x39FE  # PR_SMTP_ADDRESS
MAPI_RECIPIENT_EMAIL_TAG = 0x3003  # PR_EMAIL_ADDRESS


def normalize_path(path):
    """Приводит путь к единому виду с системными разделителями."""
    if not path:
        return path
    return os.path.normpath(path)


def unescape_html_entities(text):
    """
    Преобразует HTML-сущности (&laquo;, &raquo;, &lt;, &gt;, &quot;, &nbsp;, &#171; и др.)
    в нормальные символы. Выполняет до 3 проходов на случай двойного экранирования (&amp;laquo;).
    """
    if not text:
        return text
    result = str(text)
    for _ in range(3):
        unescaped = html.unescape(result)
        if unescaped == result:
            break
        result = unescaped
    return result.replace('\xa0', ' ')


def safe_to_str(val):
    """Безопасно приводит значение из pypff (str, bytes или None) к очищенной строке."""
    if val is None:
        return ""
    if isinstance(val, (bytes, bytearray)):
        return decode_mapi_bytes(val).strip()
    return str(val).strip()


def _score_decoded_text(text):
    """
    Оценивает качество декодированной строки для выбора оптимальной кодировки.
    Штрафует символы замены (\\ufffd), управляющие символы (Cc), форматные (Cf: BOM, ZWSP),
    символы приватных областей (Co) и unassigned (Cn). Поощряет кириллицу и печатные символы.
    """
    if not text:
        return (-10 ** 9, 0, 0)
    replacements = text.count('\ufffd')
    ctrl_chars = sum(
        1 for ch in text
        if ch not in ('\r', '\n', '\t')
        and unicodedata.category(ch) in ('Cc', 'Cf', 'Co', 'Cn')
    )
    cyr_count = len(CYRILLIC_REGEX.findall(text))
    printable_count = sum(1 for ch in text if ch.isprintable() or ch in ('\r', '\n', '\t'))
    return (-replacements * 100 - ctrl_chars * 50, cyr_count, printable_count)


def decode_mime_string(mime_string):
    """Декодирует MIME-строку."""
    if not mime_string or mime_string == "No value":
        return mime_string
    try:
        decoded_parts = []
        for part, charset in decode_header(str(mime_string)):
            if isinstance(part, bytes):
                decoded_parts.append(decode_body_bytes(part, hinted_charset=charset))
            else:
                decoded_parts.append(str(part))
        return ' '.join(decoded_parts)
    except Exception:
        return str(mime_string)


def decode_mapi_bytes(raw_data):
    """
    Декодирует байты MAPI-строки (UTF-16LE или однобайтовые кодировки).
    Корректно распознаёт как кириллицу в UTF-16LE (старший байт 0x04),
    так и короткие ANSI/ASCII строки чётной длины (PT_STRING8) без превращения в CJK.
    """
    if raw_data is None:
        return ""
    if isinstance(raw_data, str):
        return raw_data.rstrip('\x00').strip()
    if not isinstance(raw_data, (bytes, bytearray)):
        return str(raw_data).rstrip('\x00').strip()

    data = bytes(raw_data)
    if not data:
        return ""

    if data.startswith((b'\xff\xfe', b'\xfe\xff')):
        try:
            return data.decode('utf-16').rstrip('\x00').strip()
        except UnicodeDecodeError:
            pass

    if len(data) >= 2 and len(data) % 2 == 0:
        odd_bytes = data[1::2]
        utf16_markers = odd_bytes.count(0x00) + odd_bytes.count(0x04)
        if utf16_markers >= max(1, len(odd_bytes) // 2):
            try:
                text = data.decode('utf-16le').rstrip('\x00').strip()
                if text:
                    ctrl_chars = sum(
                        1 for ch in text
                        if ch not in ('\r', '\n', '\t')
                        and unicodedata.category(ch) in ('Cc', 'Cf', 'Co', 'Cn')
                    )
                    if ctrl_chars == 0:
                        return text
            except UnicodeDecodeError:
                pass

    best_text = None
    best_score = None
    for enc in ('utf-8', 'cp1251', 'koi8-r', 'latin1'):
        try:
            decoded = data.decode(enc).rstrip('\x00').strip()
            score = _score_decoded_text(decoded)
            if best_score is None or score > best_score:
                best_score = score
                best_text = decoded
        except UnicodeDecodeError:
            continue

    if best_text is not None:
        return best_text
    return data.decode('utf-8', errors='replace').rstrip('\x00').strip()


def read_mapi_record_sets_tags(obj, target_tags, log_callback=None):
    """
    Универсальное чтение указанных MAPI-тегов из record_sets любого объекта pypff
    (message, attachment, recipient). Возвращает словарь {tag: decoded_str}.
    """
    found = {}
    try:
        record_sets = getattr(obj, 'record_sets', None)
        if record_sets is None and hasattr(obj, 'get_record_sets'):
            record_sets = obj.get_record_sets()
        if not record_sets:
            return found

        target_set = set(target_tags)
        for rs in record_sets:
            entries = getattr(rs, 'entries', None)
            if entries is None and hasattr(rs, 'get_entries'):
                entries = rs.get_entries()
            if not entries:
                continue

            for entry in entries:
                etype = getattr(entry, 'entry_type', None)
                if etype is None and hasattr(entry, 'get_entry_type'):
                    etype = entry.get_entry_type()

                if etype not in target_set:
                    continue

                raw_val = None
                if hasattr(entry, 'get_data_as_string'):
                    try:
                        raw_val = entry.get_data_as_string()
                    except Exception:
                        pass
                if not raw_val:
                    raw_val = getattr(entry, 'data', None)
                    if raw_val is None and hasattr(entry, 'get_data'):
                        try:
                            raw_val = entry.get_data()
                        except Exception:
                            pass

                val_str = decode_mapi_bytes(raw_val)
                if val_str:
                    found[etype] = val_str
    except Exception as e:
        if log_callback:
            log_callback(f"    [DEBUG] Ошибка чтения MAPI record_sets: {e}")
    return found


def extract_charset_from_headers(headers_lines):
    """Ищет указание charset в заголовке Content-Type."""
    if not headers_lines:
        return None
    ct_vals = get_header_value(headers_lines, 'Content-Type')
    for val in ct_vals:
        match = CHARSET_REGEX.search(val)
        if match:
            return match.group(1).strip().lower()
    return None


def decode_body_bytes(raw_bytes, hinted_charset=None):
    """
    Интеллектуально декодирует байты тела письма с автоопределением кодировки
    (UTF-8, Windows-1251, KOI8-R, CP866, UTF-16), исключая появление символов замены.
    """
    if raw_bytes is None:
        return ""
    if isinstance(raw_bytes, str):
        return raw_bytes
    if not isinstance(raw_bytes, (bytes, bytearray)):
        return str(raw_bytes)

    data = bytes(raw_bytes)
    if not data:
        return ""

    if data.startswith(b'\xef\xbb\xbf'):
        return data[3:].decode('utf-8', errors='replace')
    if data.startswith((b'\xff\xfe', b'\xfe\xff')):
        try:
            return data.decode('utf-16')
        except UnicodeDecodeError:
            pass

    meta_charset = None
    head_ascii = data[:2048].decode('ascii', errors='ignore')
    m = CHARSET_REGEX.search(head_ascii)
    if m:
        meta_charset = m.group(1).strip().lower()

    candidates = []
    for cs in (hinted_charset, meta_charset, 'utf-8', 'cp1251', 'koi8-r', 'cp866'):
        if not cs:
            continue
        norm_cs = cs.lower().replace('windows-', 'cp')
        if norm_cs in ('unicode-1-1-utf-7', 'utf-7'):
            norm_cs = 'utf-7'
        if norm_cs not in candidates:
            candidates.append(norm_cs)

    valid_decodings = []
    for enc in candidates:
        try:
            decoded = data.decode(enc)
            score = _score_decoded_text(decoded)
            valid_decodings.append((score, enc, decoded))
        except (UnicodeDecodeError, LookupError):
            continue

    if valid_decodings:
        for score, enc, decoded in valid_decodings:
            if enc == 'utf-8' and score[0] == 0:
                return decoded
        explicit_hints = {
            c.lower().replace('windows-', 'cp')
            for c in (hinted_charset, meta_charset) if c
        }
        for score, enc, decoded in valid_decodings:
            if enc in explicit_hints and score[0] == 0:
                return decoded
        valid_decodings.sort(key=lambda item: item[0], reverse=True)
        return valid_decodings[0][2]

    best_text = None
    best_score = None
    for enc in candidates:
        try:
            decoded = data.decode(enc, errors='replace')
            score = _score_decoded_text(decoded)
            if best_score is None or score > best_score:
                best_score = score
                best_text = decoded
        except LookupError:
            continue

    return best_text if best_text is not None else data.decode('cp1251', errors='replace')


def get_header_value(headers, header_name):
    """Извлекает значение заголовка (многострочного, со списком). Возвращает список строк."""
    if not headers:
        return [""]
    header_name = header_name.rstrip(':')
    header_lower = header_name.lower()
    values = []
    current = None
    for line in headers:
        if not line:
            if current is not None:
                values.append(current)
                current = None
            continue
        if line[0] in (' ', '\t'):
            if current is not None:
                current += ' ' + line.strip()
            continue

        line_lower = line.lstrip().lower()
        if line_lower.startswith(header_lower + ':'):
            if current is not None:
                values.append(current)
            current = line.split(':', 1)[1].strip() if ':' in line else ""
        elif current is not None:
            values.append(current)
            current = None
    if current is not None:
        values.append(current)
    if not values:
        return [""]

    result = []
    for val in values:
        cleaned = ' '.join(val.replace('\r', '').replace('\n', '').split())
        decoded = decode_mime_string(cleaned)
        parts = re.split(r',\s*(?=(?:[^"]*"[^"]*")*[^"]*$)', decoded)
        result.extend([p.strip() for p in parts if p.strip()])
    return result if result else [""]


def safe_get_transport_headers(message, log_callback=None):
    """Безопасно извлекает транспортные заголовки (у pypff.item для встреч/задач этого метода нет)."""
    if hasattr(message, 'get_transport_headers'):
        try:
            raw_headers = message.get_transport_headers()
            if isinstance(raw_headers, bytes):
                return decode_body_bytes(raw_headers)
            return raw_headers or ""
        except Exception as e:
            if log_callback:
                log_callback(f"    [DEBUG] Ошибка чтения транспортных заголовков: {e}")
            return ""
    return ""


def _replace_semicolons_outside_quotes(text):
    """Заменяет ';' на ',' только за пределами двойных кавычек."""
    out = []
    in_quotes = False
    for ch in text:
        if ch == '"':
            in_quotes = not in_quotes
            out.append(ch)
        elif ch == ';' and not in_quotes:
            out.append(',')
        else:
            out.append(ch)
    return ''.join(out)


def _format_name_and_email(name, addr):
    """Форматирует пару (имя, адрес) в 'Имя <email>', если присутствуют оба, либо возвращает доступное."""
    clean_name = unescape_html_entities(str(name or '')).strip(' "\'')
    clean_addr = unescape_html_entities(str(addr or '')).strip(' <>"\'')
    if clean_name and clean_addr and clean_addr.lower() in clean_name.lower():
        clean_name = EMAIL_REGEX.sub('', clean_name).strip(' <>()"\'')
    if clean_name and clean_addr:
        return f"{clean_name} <{clean_addr}>"
    return clean_addr or clean_name


def _split_address_list(raw_str):
    """Разбивает строку адресов (разделённых запятой или точкой с запятой вне кавычек) на отдельные записи."""
    if not raw_str:
        return []
    cleaned = ' '.join(str(raw_str).replace('\r', ' ').replace('\n', ' ').split())
    decoded = unescape_html_entities(decode_mime_string(cleaned))

    if '@' in decoded:
        normalized_sep = _replace_semicolons_outside_quotes(decoded)
        parsed = getaddresses([normalized_sep])
        formatted = []
        for name, addr in parsed:
            item = _format_name_and_email(name, addr)
            if item:
                formatted.append(item)
        if formatted:
            return formatted

    parts = re.split(r'[,;]\s*(?=(?:[^"]*"[^"]*")*[^"]*$)', decoded)
    return [p.strip() for p in parts if p.strip()]


def _extract_mapi_recipients_table(message, log_callback=None):
    """
    Читает MAPI-таблицу получателей (поддерживает и итерируемые коллекции,
    и неитерируемый C-контейнер pypff.recipients с методами number_of_recipients / get_recipient).
    Возвращает список строк вида 'Имя <email@domain.ru>' или 'email@domain.ru'.
    """
    results = []
    try:
        recs_container = getattr(message, 'recipients', None)
        if recs_container is None and hasattr(message, 'get_recipients'):
            try:
                recs_container = message.get_recipients()
            except Exception:
                recs_container = None

        rec_items = []
        if recs_container is not None:
            try:
                rec_items = list(recs_container)
            except Exception:
                try:
                    if hasattr(recs_container, 'number_of_recipients') and hasattr(recs_container, 'get_recipient'):
                        cnt = recs_container.number_of_recipients
                        rec_items = [recs_container.get_recipient(i) for i in range(cnt)]
                    else:
                        cnt = len(recs_container)
                        rec_items = [recs_container[i] for i in range(cnt)]
                except Exception:
                    rec_items = []

        if not rec_items and hasattr(message, 'number_of_recipients') and hasattr(message, 'get_recipient'):
            try:
                cnt = message.number_of_recipients
                rec_items = [message.get_recipient(i) for i in range(cnt)]
            except Exception:
                rec_items = []

        if not rec_items:
            return results

        for rec in rec_items:
            disp_name = ""
            smtp_addr = ""
            raw_email = ""

            # В некоторых версиях libpff recipient представлен record_set,
            # а не объектом с email_address/name. Читаем его записи напрямую.
            record_values = {}
            try:
                entries = getattr(rec, 'entries', None)
                if entries is None and hasattr(rec, 'get_entries'):
                    entries = rec.get_entries()
                if entries:
                    for entry in entries:
                        etype = getattr(entry, 'entry_type', None)
                        if etype is None and hasattr(entry, 'get_entry_type'):
                            etype = entry.get_entry_type()
                        if etype not in (0x3001, 0x3002, 0x3003, 0x300B, 0x39FE):
                            continue
                        raw_value = None
                        try:
                            string_reader = getattr(entry, 'get_data_as_string', None)
                            if callable(string_reader):
                                raw_value = string_reader()
                        except Exception:
                            raw_value = None

                        if not raw_value:
                            try:
                                raw_value = getattr(entry, 'data_as_string', None)
                            except Exception:
                                raw_value = None

                        if not raw_value:
                            try:
                                raw_value = getattr(entry, 'data', None)
                            except Exception:
                                raw_value = None

                        if raw_value is None:
                            try:
                                data_reader = getattr(entry, 'get_data', None)
                                if callable(data_reader):
                                    raw_value = data_reader()
                            except Exception:
                                raw_value = None

                        try:
                            value = decode_mapi_bytes(raw_value).strip()
                        except Exception:
                            value = ''
                        if value:
                            record_values[etype] = value
            except Exception:
                pass

            for attr in ('name', 'display_name'):
                val = safe_to_str(getattr(rec, attr, None))
                if val:
                    disp_name = unescape_html_entities(decode_mime_string(val)).strip()
                    break
            for attr in ('email_address', 'smtp_address'):
                val = safe_to_str(getattr(rec, attr, None))
                if val:
                    if '@' in val or not smtp_addr:
                        smtp_addr = val
                    break

            tags = read_mapi_record_sets_tags(
                rec, (MAPI_RECIPIENT_NAME_TAG, MAPI_RECIPIENT_SMTP_TAG, MAPI_RECIPIENT_EMAIL_TAG), log_callback
            )
            if MAPI_RECIPIENT_NAME_TAG in tags and not disp_name:
                disp_name = unescape_html_entities(decode_mime_string(tags[MAPI_RECIPIENT_NAME_TAG])).strip()
            if MAPI_RECIPIENT_SMTP_TAG in tags:
                cand_smtp = tags[MAPI_RECIPIENT_SMTP_TAG].strip()
                if '@' in cand_smtp or not smtp_addr:
                    smtp_addr = cand_smtp
            if MAPI_RECIPIENT_EMAIL_TAG in tags and not raw_email:
                raw_email = tags[MAPI_RECIPIENT_EMAIL_TAG].strip()

            if not smtp_addr and '@' in record_values.get(0x39FE, ''):
                smtp_addr = record_values[0x39FE]
            if not raw_email and '@' in record_values.get(0x3003, ''):
                raw_email = record_values[0x3003]
            if not disp_name:
                disp_name = record_values.get(0x3001, '')
            search_key = record_values.get(0x300B, '')
            if not smtp_addr and not raw_email and search_key.upper().startswith('SMTP:'):
                search_key_email = search_key[5:].strip()
                if '@' in search_key_email:
                    raw_email = search_key_email

            best_email = smtp_addr if '@' in smtp_addr else (raw_email if '@' in raw_email else '')
            formatted = _format_name_and_email(disp_name, best_email or disp_name)
            if formatted:
                results.append(formatted)
    except Exception as e:
        if log_callback:
            log_callback(f"    [DEBUG] Ошибка чтения MAPI-таблицы получателей: {e}")
    return results


def extract_all_recipients(message, headers_lines=None, log_callback=None):
    """
    Собирает полный дедуплицированный список получателей письма из всех доступных источников:
    1) MAPI-таблица получателей (message.recipients / get_recipient)
    2) MAPI-свойства в message.record_sets: 0x0E04 (PR_DISPLAY_TO), 0x0E03 (PR_DISPLAY_CC), 0x0E02 (PR_DISPLAY_BCC)
       — основной источник для папки «Отправленные» и внутренней переписки Exchange!
    3) Транспортные заголовки (To, Cc, Bcc, Delivered-To, X-Original-To, Envelope-To, X-Envelope-To, Apparently-To)
    4) Прямые атрибуты display_to / display_cc / display_bcc (если есть в сборке)
    """
    if headers_lines is None:
        raw_headers = safe_get_transport_headers(message, log_callback)
        headers_lines = raw_headers.splitlines() if raw_headers else []

    raw_candidates = []

    raw_candidates.extend(_extract_mapi_recipients_table(message, log_callback))

    msg_mapi_tags = read_mapi_record_sets_tags(message, MAPI_MSG_RECIPIENT_TAGS, log_callback)
    for tag in MAPI_MSG_RECIPIENT_TAGS:
        if tag in msg_mapi_tags:
            raw_candidates.extend(_split_address_list(msg_mapi_tags[tag]))

    if headers_lines:
        for h_name in ('To', 'Cc', 'Bcc', 'Delivered-To', 'X-Original-To', 'Envelope-To', 'X-Envelope-To',
                       'Apparently-To'):
            vals = get_header_value(headers_lines, h_name)
            for v in vals:
                if v and v != "No value":
                    raw_candidates.extend(_split_address_list(v))

    for attr in ('display_to', 'display_cc', 'display_bcc'):
        val = safe_to_str(getattr(message, attr, None))
        if val:
            raw_candidates.extend(_split_address_list(val))

    deduped = []
    email_to_index = {}
    seen_strings = set()

    with_email = []
    without_email = []
    for item in raw_candidates:
        clean_item = ' '.join(item.split()).strip(' ,;')
        if not clean_item:
            continue
        if EMAIL_REGEX.search(clean_item):
            with_email.append(clean_item)
        else:
            without_email.append(clean_item)

    for item in with_email:
        emails = [e.lower() for e in EMAIL_REGEX.findall(item)]
        key_str = item.lower()
        if key_str in seen_strings:
            continue

        existing_idx = None
        for e in emails:
            if e in email_to_index:
                existing_idx = email_to_index[e]
                break

        if existing_idx is not None:
            if len(item) > len(deduped[existing_idx]):
                deduped[existing_idx] = item
                seen_strings.add(key_str)
                for e in emails:
                    email_to_index[e] = existing_idx
            continue

        new_idx = len(deduped)
        deduped.append(item)
        seen_strings.add(key_str)
        for e in emails:
            email_to_index[e] = new_idx

    existing_blob = ' '.join(deduped).lower()
    for item in without_email:
        key_str = item.lower()
        if key_str in seen_strings or key_str in existing_blob:
            continue
        seen_strings.add(key_str)
        deduped.append(item)

    return deduped


def extract_domains_from_text(text):
    """Извлекает все домены из любых email-адресов в строке."""
    if not text:
        return set()
    domains = set()
    for email in EMAIL_REGEX.findall(str(text)):
        if '@' in email:
            domains.add(email.split('@')[-1].lower())
    return domains


def extract_emails_from_text(text):
    """Извлекает все email-адреса из строки в нижнем регистре."""
    if not text:
        return set()
    return {email.lower() for email in EMAIL_REGEX.findall(str(text))}


def normalize_domain(domain):
    """Нормализует домен: убирает @ в начале, приводит к нижнему регистру."""
    domain = domain.strip().lower()
    if domain.startswith('@'):
        domain = domain[1:]
    return domain


def normalize_email(email_str):
    """Нормализует email-адрес из строки конфигурации (убирает угловые скобки, пробелы, приводит к нижнему регистру)."""
    if not email_str:
        return ""
    cleaned = str(email_str).strip().strip('<>').strip().lower()
    m = EMAIL_REGEX.search(cleaned)
    return m.group(0).lower() if m else cleaned


def sanitize_filename(filename):
    """Очищает строку для использования в имени файла (использует NFC нормализацию)."""
    if not filename:
        return "unnamed"
    filename = unescape_html_entities(str(filename))
    filename = unicodedata.normalize('NFC', filename)
    filename = re.sub(r'[\\/*?:"<>|]', "", filename)
    filename = filename.replace('\n', ' ').replace('\r', ' ')
    filename = filename.strip('. ')
    return filename[:200] or "unnamed"


def convert_to_gmt3(dt):
    """Конвертирует datetime в GMT+3."""
    if dt is None:
        return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(GMT3)


def format_datetime_gmt3(dt):
    """Форматирует datetime в строку с GMT+3."""
    if dt is None:
        return "Неизвестно"
    dt_gmt3 = convert_to_gmt3(dt)
    return dt_gmt3.strftime('%Y-%m-%d %H:%M:%S (GMT+3)')


def parse_datetime(dt_str, end_of_day=False):
    """
    Преобразует строку в datetime с учетом GMT+3.
    Поддерживает YYYY-MM-DD HH:MM:SS, YYYY-MM-DD, DD.MM.YYYY, DD.MM.YYYY HH:MM:SS, DD-MM-YYYY.
    Если время не указано и end_of_day=True, устанавливает 23:59:59.
    """
    if not dt_str or not str(dt_str).strip():
        return None
    s = str(dt_str).strip()
    for fmt, has_time in (
        ('%Y-%m-%d %H:%M:%S', True),
        ('%Y-%m-%d', False),
        ('%d.%m.%Y %H:%M:%S', True),
        ('%d.%m.%Y', False),
        ('%d-%m-%Y %H:%M:%S', True),
        ('%d-%m-%Y', False),
    ):
        try:
            dt = datetime.strptime(s, fmt)
            if not has_time and end_of_day:
                dt = dt.replace(hour=23, minute=59, second=59)
            return dt.replace(tzinfo=GMT3)
        except ValueError:
            continue
    return None


def parse_time_range(time_str):
    """Парсит строку с диапазоном времени (часы)."""
    try:
        start, end = map(int, time_str.split('-'))
        if not (0 <= start <= 24 and 0 <= end <= 24):
            return None
        return (start, end)
    except Exception:
        return None


def build_date_bounds(after_str, before_str):
    """
    Формирует кортеж границ дат (start_dt, end_dt) из двух строковых полей (после / до).
    Если оба поля пусты, возвращает None.
    """
    after_s = (after_str or '').strip()
    before_s = (before_str or '').strip()
    if not after_s and not before_s:
        return None

    start_dt = None
    end_dt = None
    if after_s:
        start_dt = parse_datetime(after_s, end_of_day=False)
        if not start_dt:
            raise ValueError(f"Неверный формат начальной даты: '{after_s}'")
    if before_s:
        end_dt = parse_datetime(before_s, end_of_day=True)
        if not end_dt:
            raise ValueError(f"Неверный формат конечной даты: '{before_s}'")
    if start_dt and end_dt and start_dt > end_dt:
        raise ValueError("Дата начала ('после') больше даты окончания ('до')")
    return (start_dt, end_dt)


def get_relative_path(full_path, base_folder):
    """Возвращает относительный путь файла относительно базовой папки (только директория)."""
    full_path = normalize_path(full_path)
    base_folder = normalize_path(base_folder)
    rel_path = os.path.relpath(full_path, base_folder)
    return os.path.dirname(rel_path)


def get_message_body(message, headers_lines=None, log_callback=None):
    """Извлекает текст письма из различных форматов с корректным декодированием кириллицы и HTML-сущностей."""

    def normalize_newlines(text):
        if not text:
            return text
        text = unescape_html_entities(text)
        text = re.sub(r'(?:\r?\n)+\s*', '\n', text)
        text = '\n'.join(line.strip() for line in text.split('\n'))
        return text.strip()

    if headers_lines is None:
        raw_headers = safe_get_transport_headers(message, log_callback)
        headers_lines = raw_headers.splitlines() if raw_headers else []

    hinted_charset = extract_charset_from_headers(headers_lines)

    try:
        body = getattr(message, 'plain_text_body', None)
        if body:
            try:
                if isinstance(body, (bytes, bytearray)):
                    body = decode_body_bytes(body, hinted_charset=hinted_charset)
                if str(body).strip():
                    return normalize_newlines(str(body))
            except Exception as e:
                if log_callback:
                    log_callback(f"    [DEBUG] Ошибка декодирования plain_text_body: {e}")

        rtf_body = getattr(message, 'rtf_body', None)
        if rtf_body:
            try:
                if isinstance(rtf_body, (bytes, bytearray)):
                    rtf_str = rtf_body.decode('latin1', errors='replace')
                else:
                    rtf_str = str(rtf_body)
                if rtf_str.strip():
                    plain = rtf_to_text(rtf_str.strip())
                    if plain.strip():
                        return normalize_newlines(plain)
            except Exception as e:
                if log_callback:
                    log_callback(f"    [DEBUG] Ошибка парсинга rtf_body: {e}")

        html_body = getattr(message, 'html_body', None)
        if html_body:
            try:
                if isinstance(html_body, (bytes, bytearray)):
                    html_str = decode_body_bytes(html_body, hinted_charset=hinted_charset)
                else:
                    html_str = str(html_body)

                soup = BeautifulSoup(html_str, 'html.parser')
                for tag in soup(['script', 'style', 'head']):
                    tag.decompose()
                for element in soup.find_all(string=lambda text: isinstance(text, Comment)):
                    element.extract()
                plain = soup.get_text(separator='\n')
                if plain.strip():
                    return normalize_newlines(plain)
            except Exception as e:
                if log_callback:
                    log_callback(f"    [DEBUG] Ошибка парсинга html_body: {e}")

        if headers_lines:
            in_body = False
            body_lines = []
            for line in headers_lines:
                if in_body:
                    body_lines.append(line)
                elif line.strip() == '':
                    in_body = True
            if body_lines:
                return normalize_newlines('\n'.join(body_lines))
    except Exception as e:
        if log_callback:
            log_callback(f"    [DEBUG] Ошибка извлечения тела письма: {e}")

    return "Тело письма отсутствует или не может быть извлечено"


def _normalize_body_for_fingerprint(body):
    """
    Нормализует тело письма для отпечатка дедупликации.
    Должно совпадать при записи (compute_message_fingerprint) и при перечитывании
    сохранённых файлов (load_existing_fingerprints).
    """
    if not body:
        return ""
    return ' '.join(body.lower().split())[:2000]


def compute_message_fingerprint(headers_lines, sender_display, subject, sent, received, body):
    """
    Формирует уникальный идентификатор (отпечаток) письма для дедупликации.
    1) Если в транспортных заголовках есть Message-ID -> 'mid:<нормализованный_id>'
    2) Иначе -> 'hash:<sha256>' по отправителю, теме, дате и фрагменту тела.
    """
    if headers_lines:
        mid_vals = get_header_value(headers_lines, 'Message-ID')
        if mid_vals and mid_vals[0]:
            raw_mid = mid_vals[0].strip().strip('<>').strip().lower()
            if raw_mid and raw_mid != "no value":
                return f"mid:{raw_mid}"

    dt_str = format_datetime_gmt3(sent or received)
    norm_sender = ' '.join((sender_display or '').lower().split())
    norm_subject = ' '.join((subject or '').lower().split())
    norm_body = _normalize_body_for_fingerprint(body)
    payload = f"{norm_sender}|{norm_subject}|{dt_str}|{norm_body}"
    digest = hashlib.sha256(payload.encode('utf-8', errors='replace')).hexdigest()
    return f"hash:{digest}"


def load_existing_fingerprints(output_base, log_callback):
    """
    Сканирует папку вывода и собирает отпечатки уже выгруженных писем (.txt),
    чтобы при повторном запуске не создавать дубликаты.
    """
    existing = set()
    if not output_base or not os.path.isdir(output_base):
        return existing

    scanned_files = 0
    for root, dirs, files in os.walk(output_base):
        for fname in files:
            if not fname.lower().endswith('.txt'):
                continue
            fpath = os.path.join(root, fname)
            scanned_files += 1
            try:
                with open(fpath, 'r', encoding='utf-8-sig', errors='replace') as f:
                    meta = {}
                    body_lines = []
                    in_body = False
                    sep_count = 0
                    found_fp = False
                    for line in f:
                        stripped = line.rstrip('\r\n')
                        if stripped == "=" * 80:
                            sep_count += 1
                            in_body = (sep_count == 1)
                            continue
                        if in_body:
                            body_lines.append(stripped)
                        elif sep_count == 0 and ':' in stripped:
                            k, v = stripped.split(':', 1)
                            k = k.strip()
                            v = v.strip()
                            meta[k] = v
                            if k == 'ОТПЕЧАТОК' and v:
                                existing.add(v)
                                found_fp = True
                                break

                    if found_fp:
                        continue

                    if 'ОТПРАВИТЕЛЬ' in meta and 'ТЕМА' in meta:
                        dt_str = meta.get('ОТПРАВЛЕНО') if meta.get('ОТПРАВЛЕНО') != 'Неизвестно' else meta.get(
                            'ПОЛУЧЕНО', 'Неизвестно')
                        norm_sender = ' '.join(meta.get('ОТПРАВИТЕЛЬ', '').lower().split())
                        norm_subject = ' '.join(meta.get('ТЕМА', '').lower().split())
                        norm_body = _normalize_body_for_fingerprint('\n'.join(body_lines))
                        payload = f"{norm_sender}|{norm_subject}|{dt_str}|{norm_body}"
                        digest = hashlib.sha256(payload.encode('utf-8', errors='replace')).hexdigest()
                        existing.add(f"hash:{digest}")
            except Exception:
                continue

    if existing:
        log_callback(
            f"[+] Дедупликация: загружено {len(existing)} отпечатков из {scanned_files} существующих писем в папке вывода.")
    return existing


def get_folder_path(message):
    """Возвращает путь к папке с сообщением."""
    try:
        folder = message.parent_folder
        path = []
        while folder:
            fname = safe_to_str(getattr(folder, 'name', None)) or 'Root'
            path.append(fname)
            folder = getattr(folder, 'parent_folder', None)
        return " > ".join(reversed(path))
    except Exception:
        return "Неизвестная папка"


def detect_attachment_type(data):
    """Определяет расширение вложения по сигнатуре (резервный метод, если нет имени файла)."""
    if not data:
        return 'bin'
    if data.startswith(b'%PDF'):
        return 'pdf'
    if data.startswith(b'Rar!\x1A\x07\x00') or data.startswith(b'Rar!\x1A\x07\x01\x00'):
        return 'rar'
    if data.startswith(b'7z\xBC\xAF\x27\x1C'):
        return '7z'
    if data.startswith(b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1'):
        return 'ole'
    if data.startswith(b'\xFF\xD8\xFF'):
        return 'jpg'
    if data.startswith(b'\x89PNG\r\n\x1a\n'):
        return 'png'
    if data.startswith(b'GIF87a') or data.startswith(b'GIF89a'):
        return 'gif'
    if data.startswith(b'PK\x03\x04'):
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                names = z.namelist()
                if any(n.startswith('word/') for n in names):
                    return 'docx'
                if any(n.startswith('xl/') for n in names):
                    return 'xlsx'
                if any(n.startswith('ppt/') for n in names):
                    return 'pptx'
                return 'zip'
        except Exception:
            return 'zip'
    return 'bin'


def get_attachment_original_name(attachment, log_callback=None):
    """
    Извлекает оригинальное имя вложения строго по приоритету:
    1) MAPI-теги из attachment.record_sets: 0x3707 (PR_ATTACH_LONG_FILENAME), 0x3704 (PR_ATTACH_FILENAME), 0x3001.
    2) Резервные атрибуты/методы pypff (.name / .get_name()).
    """
    found_tags = read_mapi_record_sets_tags(attachment, MAPI_ATTACH_NAME_TAGS, log_callback)
    for tag in MAPI_ATTACH_NAME_TAGS:
        if tag in found_tags:
            cleaned = decode_mime_string(found_tags[tag]).strip()
            if cleaned:
                return sanitize_filename(cleaned)

    name = getattr(attachment, 'name', None)
    if not name and hasattr(attachment, 'get_name'):
        try:
            name = attachment.get_name()
        except Exception:
            name = None

    name_str = safe_to_str(name)
    if name_str:
        decoded = decode_mime_string(name_str).strip()
        if decoded:
            return sanitize_filename(decoded)

    return None


def save_attachments(message, attachments_dir, log_callback):
    """
    Сохраняет все непустые вложения из письма с их оригинальными именами.
    Возвращает список имён сохранённых файлов.
    """
    saved_names = []
    try:
        if not hasattr(message, 'attachments'):
            return saved_names
        try:
            num_attachments = message.number_of_attachments
        except Exception as e:
            log_callback(f"    [!] Не удалось получить количество вложений: {e}")
            return saved_names
        if num_attachments == 0:
            return saved_names

        aid = 1
        try:
            attachments_list = list(message.attachments)
        except Exception as e:
            log_callback(f"    [!] Не удалось получить список вложений: {e}")
            return saved_names

        for att in attachments_list:
            try:
                att_size = getattr(att, 'size', 0)
                if not att_size and hasattr(att, 'get_size'):
                    try:
                        att_size = att.get_size()
                    except Exception:
                        att_size = 0
                if att_size <= 0:
                    continue

                data = att.read_buffer(att_size)
                if not data:
                    continue

                orig_name = get_attachment_original_name(att, log_callback)
                if orig_name:
                    base_part, ext_part = os.path.splitext(orig_name)
                    if not ext_part:
                        detected_ext = detect_attachment_type(data)
                        fname = f"{aid}_{base_part}.{detected_ext}"
                    else:
                        fname = f"{aid}_{orig_name}"
                else:
                    ext = detect_attachment_type(data)
                    fname = f"attachment_{aid}.{ext}"

                path = os.path.join(attachments_dir, fname)
                counter = 1
                while os.path.exists(path):
                    name, base_ext = os.path.splitext(fname)
                    path = os.path.join(attachments_dir, f"{name}_{counter}{base_ext}")
                    counter += 1

                with open(path, 'wb') as f:
                    f.write(data)
                saved_names.append(os.path.basename(path))
                aid += 1
            except Exception as e:
                log_callback(f"    [!] Ошибка сохранения вложения #{aid}: {e}")
                continue
        return saved_names
    except Exception as e:
        log_callback(f"    [!] Ошибка при обработке вложений: {e}")
        return saved_names


def extract_message_metadata(message, log_callback=None):
    """Извлекает основные заголовки, получателей (MAPI record_sets + SMTP), даты и формирует поля письма."""
    headers = safe_get_transport_headers(message, log_callback)
    headers_lines = headers.splitlines() if headers else []

    from_vals = get_header_value(headers_lines, 'From')
    sender_header = from_vals[0] if any(from_vals) else ""
    sender_name = safe_to_str(getattr(message, 'sender_name', None))
    sender_email = safe_to_str(getattr(message, 'sender_email_address', None))

    s_tags = read_mapi_record_sets_tags(
        message, (MAPI_MSG_SENDER_NAME, MAPI_MSG_SENDER_EMAIL, MAPI_MSG_SENT_REP_NAME, MAPI_MSG_SENT_REP_EMAIL),
        log_callback
    )
    if not sender_name:
        sender_name = s_tags.get(MAPI_MSG_SENDER_NAME) or s_tags.get(MAPI_MSG_SENT_REP_NAME) or ""
    if not sender_email:
        raw_se = s_tags.get(MAPI_MSG_SENDER_EMAIL) or s_tags.get(MAPI_MSG_SENT_REP_EMAIL) or ""
        if '@' in raw_se:
            sender_email = raw_se

    if not sender_email or '@' not in sender_email:
        extra_headers = []
        if headers_lines:
            extra_headers = get_header_value(headers_lines, 'Sender') + get_header_value(headers_lines, 'Reply-To')
        for h_cand in ([sender_header] if sender_header else []) + extra_headers:
            m_email = EMAIL_REGEX.search(h_cand or '')
            if m_email:
                sender_email = m_email.group(0)
                break

    if sender_name and sender_email and '@' in sender_email:
        sender_display = _format_name_and_email(sender_name, sender_email)
    elif sender_header and sender_name and sender_name.lower() not in sender_header.lower():
        sender_display = f"{sender_name} ({sender_header})"
    elif sender_header:
        sender_display = sender_header
    elif sender_name and sender_email and sender_email.lower() not in sender_name.lower():
        sender_display = _format_name_and_email(sender_name, sender_email)
    else:
        sender_display = sender_name or sender_email or "Неизвестный_отправитель"

    sender_display = unescape_html_entities(sender_display)

    subject = safe_to_str(getattr(message, 'subject', None))
    if not subject:
        subj_vals = get_header_value(headers_lines, 'Subject')
        subject = subj_vals[0] if any(subj_vals) else "Без_темы"
    subject = unescape_html_entities(subject)

    all_recipients = extract_all_recipients(message, headers_lines, log_callback)
    recipients_str = ', '.join(all_recipients) if all_recipients else 'Не указаны'

    received = convert_to_gmt3(getattr(message, 'delivery_time', None))
    sent = convert_to_gmt3(getattr(message, 'client_submit_time', None))

    return {
        'headers_lines': headers_lines,
        'sender_display': sender_display,
        'sender_for_file': unescape_html_entities(sender_name) or sender_display,
        'sender_tags_values': list(s_tags.values()),
        'subject': subject,
        'recipients_list': all_recipients,
        'recipients_str': recipients_str,
        'received': received,
        'sent': sent,
    }


def save_message_as_txt(message, output_dir, msg_num, pst_name, pst_rel_path,
                        matched_label, matched_items, meta, body, fingerprint, log_callback):
    """
    Сохраняет письмо в текстовый файл (UTF-8 с BOM для корректного открытия в Windows) с метаданными и вложениями.
    Возвращает словарь с метаданными письма для включения в сводный отчёт.
    """
    try:
        folder_path = get_folder_path(message)
        received = meta['received']
        sent = meta['sent']
        sender_display = meta['sender_display']
        subject = meta['subject']
        recipients_str = meta['recipients_str']

        date_part = (received or sent or datetime.now(GMT3)).strftime('%Y%m%d_%H%M')
        base = f"{date_part}_{sanitize_filename(meta['sender_for_file'])}_{sanitize_filename(subject)}_{msg_num}"
        base = base[:180]

        matched_str = ', '.join(matched_items) if matched_items else ""

        content_lines = [
            f"ПАПКА В PST: {folder_path}",
            f"НОМЕР В PST: {msg_num}",
            f"ИМЯ PST: {pst_name}",
            f"ПУТЬ К PST: {normalize_path(pst_rel_path) if pst_rel_path else ''}",
            f"ОТПЕЧАТОК: {fingerprint}",
        ]
        if matched_label and matched_str:
            content_lines.append(f"{matched_label}: {matched_str}")
        content_lines.extend([
            f"ОТПРАВИТЕЛЬ: {sender_display}",
            f"ПОЛУЧАТЕЛИ: {recipients_str}",
            f"ТЕМА: {subject}",
            f"ОТПРАВЛЕНО: {format_datetime_gmt3(sent)}",
            f"ПОЛУЧЕНО: {format_datetime_gmt3(received)}",
            "\nТЕКСТ ПИСЬМА:",
            "=" * 80,
            body,
            "=" * 80
        ])

        saved_att_names = []
        att_suffix = ""
        final_att_dir = ""
        has_attachments = False
        try:
            has_attachments = hasattr(message, 'attachments') and message.number_of_attachments > 0
        except Exception as e:
            log_callback(f"    [!] Ошибка при проверке вложений для письма #{msg_num}: {e}")
            has_attachments = False

        if has_attachments:
            try:
                att_dir = os.path.join(output_dir, base)
                os.makedirs(att_dir, exist_ok=True)
                saved_att_names = save_attachments(message, att_dir, log_callback)
                if saved_att_names:
                    att_suffix = f" ({len(saved_att_names)} влож.)"
                    final_att_dir = att_dir
                else:
                    try:
                        os.rmdir(att_dir)
                    except OSError:
                        pass
            except Exception as e:
                log_callback(f"    [!] Ошибка при сохранении вложений для письма #{msg_num}: {e}")

        final_base = f"{base}{att_suffix}"
        txt_filename = f"{final_base}.txt"
        txt_path = os.path.join(output_dir, txt_filename)

        counter = 1
        while os.path.exists(txt_path):
            txt_filename = f"{base}_{counter}{att_suffix}.txt"
            txt_path = os.path.join(output_dir, txt_filename)
            counter += 1

        with open(txt_path, 'w', encoding='utf-8-sig', errors='replace') as f:
            f.write('\n'.join(content_lines))

        log_callback(f"    [+] Сохранено письмо #{msg_num}: {txt_filename}")

        sent_naive = sent.replace(tzinfo=None) if sent else None
        received_naive = received.replace(tzinfo=None) if received else None

        return {
            'pst_name': pst_name,
            'pst_rel_path': normalize_path(pst_rel_path) if pst_rel_path else '',
            'folder_path': folder_path,
            'msg_num': msg_num,
            'sent_dt': sent_naive,
            'received_dt': received_naive,
            'sent_str': format_datetime_gmt3(sent),
            'received_str': format_datetime_gmt3(received),
            'sender': sender_display,
            'recipients': recipients_str,
            'subject': subject,
            'matched_criteria': matched_str,
            'attachments_count': len(saved_att_names),
            'attachments_names': '; '.join(saved_att_names),
            'txt_path': os.path.abspath(txt_path),
            'att_dir': os.path.abspath(final_att_dir) if final_att_dir else '',
            'body_preview': ' '.join(body.split())[:250]
        }
    except Exception as e:
        log_callback(f"    [!] Ошибка сохранения письма #{msg_num}: {e}")
        return None


def check_date_in_range(sent, received, date_range):
    """
    Проверяет попадание письма в диапазон дат (start, end), где любая из границ может быть None.
    Если присутствуют обе даты (sent и received) — проверяет обе. Если только одна — проверяет доступную.
    """
    if not date_range:
        return True
    start, end = date_range
    if start is None and end is None:
        return True
    if sent is None and received is None:
        return False
    if sent is not None:
        if start is not None and sent < start:
            return False
        if end is not None and sent > end:
            return False
    if received is not None:
        if start is not None and received < start:
            return False
        if end is not None and received > end:
            return False
    return True


def _get_relative_target(target_abs_path, base_dir):
    """Возвращает относительный путь от base_dir до target_abs_path (или исходный путь, если диски разные)."""
    if not target_abs_path:
        return ""
    try:
        return os.path.relpath(target_abs_path, base_dir)
    except ValueError:
        return target_abs_path


def _make_relative_hyperlink_formula(target_abs_path, base_dir, link_label):
    """
    Формирует Excel-формулу =HYPERLINK("относительный\путь", "Подпись"),
    которая остаётся рабочей после переноса выходной папки в любое другое место.
    """
    rel_target = _get_relative_target(target_abs_path, base_dir)
    if not rel_target:
        return ""
    escaped_rel = rel_target.replace('"', '""')
    escaped_label = link_label.replace('"', '""')
    return f'=HYPERLINK("{escaped_rel}", "{escaped_label}")'


def generate_summary_report(output_base, records, pst_stats, mode, log_callback):
    """
    Генерирует сводный отчёт в формате Excel (.xlsx) (если установлен openpyxl)
    или CSV (.csv) в корне выходной папки с относительными путями к письмам и вложениям.
    """
    os.makedirs(output_base, exist_ok=True)
    timestamp = datetime.now(GMT3).strftime('%Y%m%d_%H%M%S')

    sorted_records = sorted(records, key=lambda r: (r['pst_name'], r['msg_num']))
    sorted_stats = sorted(pst_stats, key=lambda s: s['pst_name'])

    if HAS_OPENPYXL:
        report_path = os.path.join(output_base, f"Search_Report_{timestamp}.xlsx")
        try:
            wb = openpyxl.Workbook()

            header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
            zebra_fill = PatternFill(start_color="F2F5F9", end_color="F2F5F9", fill_type="solid")
            link_font = Font(name="Calibri", size=10, color="0563C1", underline="single")
            regular_font = Font(name="Calibri", size=10)
            bold_font = Font(name="Calibri", size=10, bold=True)
            thin_side = Side(border_style="thin", color="D9D9D9")
            cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

            # --- Лист 1: Найденные письма ---
            ws_msgs = wb.active
            ws_msgs.title = "Найденные письма"
            ws_msgs.freeze_panes = "A2"

            headers_msgs = [
                "№",
                "PST-архив",
                "Отправлено (GMT+3)",
                "Получено (GMT+3)",
                "Отправитель",
                "Получатели",
                "Тема",
                "Сработавший критерий",
                "Кол-во влож.",
                "Имена вложений",
                "Файл письма (.txt)",
                "Папка вложений",
                "Фрагмент текста"
            ]

            ws_msgs.append(headers_msgs)
            for col_idx in range(1, len(headers_msgs) + 1):
                cell = ws_msgs.cell(row=1, column=col_idx)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = cell_border
            ws_msgs.row_dimensions[1].height = 28

            for idx, rec in enumerate(sorted_records, 1):
                row_num = idx + 1
                txt_formula = _make_relative_hyperlink_formula(rec['txt_path'], output_base, "Открыть письмо")
                att_formula = _make_relative_hyperlink_formula(rec['att_dir'], output_base, "Открыть папку")

                row_values = [
                    idx,
                    rec['pst_name'],
                    rec['sent_dt'],
                    rec['received_dt'],
                    rec['sender'],
                    rec['recipients'],
                    rec['subject'],
                    rec['matched_criteria'],
                    rec['attachments_count'],
                    rec['attachments_names'],
                    txt_formula,
                    att_formula,
                    rec['body_preview']
                ]
                ws_msgs.append(row_values)

                row_fill = zebra_fill if idx % 2 == 0 else None
                for col_idx in range(1, len(headers_msgs) + 1):
                    cell = ws_msgs.cell(row=row_num, column=col_idx)
                    cell.font = regular_font
                    cell.border = cell_border
                    if row_fill:
                        cell.fill = row_fill

                    if col_idx in (1, 9):
                        cell.alignment = Alignment(horizontal="center", vertical="top")
                    elif col_idx in (3, 4):
                        cell.number_format = "dd.mm.yyyy hh:mm:ss"
                        cell.alignment = Alignment(horizontal="center", vertical="top")
                    elif col_idx == 11 and txt_formula:
                        cell.font = link_font
                        cell.alignment = Alignment(horizontal="center", vertical="top")
                    elif col_idx == 12 and att_formula:
                        cell.font = link_font
                        cell.alignment = Alignment(horizontal="center", vertical="top")
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

            if sorted_records:
                ws_msgs.auto_filter.ref = f"A1:M{len(sorted_records) + 1}"

            col_widths_msgs = {
                1: 6, 2: 28, 3: 20, 4: 20, 5: 30, 6: 32,
                7: 38, 8: 25, 9: 12, 10: 35, 11: 18,
                12: 18, 13: 45
            }
            for col_idx, width in col_widths_msgs.items():
                ws_msgs.column_dimensions[get_column_letter(col_idx)].width = width

            # --- Лист 2: Сводка по PST ---
            ws_stats = wb.create_sheet(title="Сводка по PST")
            ws_stats.freeze_panes = "A2"

            headers_stats = [
                "№",
                "Имя PST-файла",
                "Относительный путь",
                "Режим поиска",
                "Всего писем в PST",
                "Сохранено новых",
                "Пропущено дублей",
                "Сохранено вложений",
                "Статус"
            ]
            ws_stats.append(headers_stats)
            for col_idx in range(1, len(headers_stats) + 1):
                cell = ws_stats.cell(row=1, column=col_idx)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = cell_border
            ws_stats.row_dimensions[1].height = 26

            for idx, st in enumerate(sorted_stats, 1):
                row_num = idx + 1
                ws_stats.append([
                    idx,
                    st['pst_name'],
                    st['rel_path'] or "(корень)",
                    mode,
                    st['total_msgs'],
                    st['found_msgs'],
                    st['skipped_duplicates'],
                    st['saved_attachments'],
                    st['status']
                ])
                row_fill = zebra_fill if idx % 2 == 0 else None
                for col_idx in range(1, len(headers_stats) + 1):
                    cell = ws_stats.cell(row=row_num, column=col_idx)
                    cell.font = regular_font
                    cell.border = cell_border
                    if row_fill:
                        cell.fill = row_fill
                    if col_idx in (1, 5, 6, 7, 8):
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        cell.alignment = Alignment(horizontal="left", vertical="center")

            if sorted_stats:
                total_row = len(sorted_stats) + 2
                ws_stats.cell(row=total_row, column=2, value="ИТОГО:").font = bold_font
                ws_stats.cell(row=total_row, column=5, value=f"=SUM(E2:E{total_row - 1})").font = bold_font
                ws_stats.cell(row=total_row, column=6, value=f"=SUM(F2:F{total_row - 1})").font = bold_font
                ws_stats.cell(row=total_row, column=7, value=f"=SUM(G2:G{total_row - 1})").font = bold_font
                ws_stats.cell(row=total_row, column=8, value=f"=SUM(H2:H{total_row - 1})").font = bold_font
                for col_idx in range(1, len(headers_stats) + 1):
                    cell = ws_stats.cell(row=total_row, column=col_idx)
                    cell.border = cell_border
                    if col_idx in (5, 6, 7, 8):
                        cell.alignment = Alignment(horizontal="center", vertical="center")

            col_widths_stats = {1: 6, 2: 38, 3: 25, 4: 15, 5: 18, 6: 18, 7: 18, 8: 20, 9: 25}
            for col_idx, width in col_widths_stats.items():
                ws_stats.column_dimensions[get_column_letter(col_idx)].width = width

            wb.save(report_path)
            log_callback(f"[+] Сводный отчёт Excel сохранён: {report_path}")
            return report_path
        except Exception as e:
            log_callback(f"[!] Ошибка создания Excel-отчёта ({e}), сохраняю в CSV...")

    csv_path = os.path.join(output_base, f"Search_Report_{timestamp}.csv")
    try:
        with open(csv_path, 'w', encoding='utf-8-sig', newline='') as f:
            writer = csv.writer(f, delimiter=';')
            writer.writerow([
                "№", "PST-архив",
                "Отправлено (GMT+3)", "Получено (GMT+3)",
                "Отправитель", "Получатели", "Тема",
                "Сработавший критерий", "Кол-во вложений", "Имена вложений",
                "Относительный путь к письму", "Относительный путь к вложениям", "Фрагмент текста"
            ])
            for idx, rec in enumerate(sorted_records, 1):
                rel_txt = _get_relative_target(rec['txt_path'], output_base)
                rel_att = _get_relative_target(rec['att_dir'], output_base)
                writer.writerow([
                    idx, rec['pst_name'],
                    rec['sent_str'], rec['received_str'],
                    rec['sender'], rec['recipients'], rec['subject'],
                    rec['matched_criteria'], rec['attachments_count'], rec['attachments_names'],
                    rel_txt, rel_att, rec['body_preview']
                ])
        log_callback(f"[+] Сводный отчёт CSV сохранён: {csv_path}")
        return csv_path
    except Exception as e:
        log_callback(f"[!] Не удалось сохранить сводный отчёт: {e}")
        return None


# ----------------------------------------------------------------------
# Класс для окна лога
# ----------------------------------------------------------------------
class LogWindow(Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("Журнал выполнения")
        self.geometry("760x450")
        self.protocol("WM_DELETE_WINDOW", self.hide)

        self.text = Text(self, wrap=WORD, state=NORMAL, font=("Consolas", 10))
        self.text.pack(fill=BOTH, expand=True, padx=5, pady=5)

        scrollbar = Scrollbar(self.text)
        scrollbar.pack(side=RIGHT, fill=Y)
        self.text.config(yscrollcommand=scrollbar.set)
        scrollbar.config(command=self.text.yview)

        self.visible = True

    def log(self, message):
        self.text.insert(END, message + "\n")
        self.text.see(END)

    def hide(self):
        self.withdraw()
        self.visible = False

    def show(self):
        self.deiconify()
        self.visible = True


# ----------------------------------------------------------------------
# Класс для окна инструкции пользователя (F1)
# ----------------------------------------------------------------------
class HelpWindow(Toplevel):
    HELP_TEXT = """ИНСТРУКЦИЯ ПОЛЬЗОВАТЕЛЯ — «ПОИСК В ФАЙЛАХ PST» (F1)

1. ОБЩИЕ НАСТРОЙКИ (ВЕРХНИЕ ПОЛЯ ВСЕХ ВКЛАДОК)
- «PST источник»: выберите один .pst-файл («Файл») или папку («Папка») для рекурсивного обхода всех подпапок и архивов. Пустые файлы (0 байт) пропускаются автоматически.
- «Выходная папка»: каталог, куда будут сохраняться выгруженные письма (.txt), папки с вложениями и итоговый сводный отчёт.
- «Пропускать дубликаты»: сверяет письма по Message-ID (или по хешу отправителя, темы, даты и текста), включая уже лежащие в «Выходная папка».
- «Подробный лог»: выводит в журнал прогресс каждые 500 сообщений, пропущенные дубли и отладочные сообщения.
- «Загрузить настройки» / «Сохранить настройки»: сохраняют параметры в pst_search_config.json рядом с программой.

2. ВКЛАДКА «СТАНДАРТНЫЙ»
- «Отправитель» и «Получатель»: поиск подстроки без учёта регистра.
- «Условие (если заполнены оба)»:
  * «Отправитель ИЛИ получатель» — подходит письмо, где совпал отправитель или получатель.
  * «И отправитель, И получатель» — должны совпасть оба поля.
- «Тема» и «Тело письма»: поиск подстроки без учёта регистра.
- «Отправлено (после / до)» и «Получено (после / до)»: форматы YYYY-MM-DD HH:MM:SS, YYYY-MM-DD, DD.MM.YYYY, DD-MM-YYYY. Для верхней границы «до» при указании только даты берётся конец дня (23:59:59) по GMT+3.
- «Часы (отправка / получение)»: диапазон часов в формате HH-HH (например, 8-17) по GMT+3.

3. ВКЛАДКИ «ПО ДОМЕНАМ», «ПО EMAIL-АДРЕСАМ» И «ПО ФРАЗАМ»
- Выберите .txt-файл со списком критериев (по одному значению на строку, кодировка UTF-8). В блоке «Сводка по файлу критериев» отобразится число уникальных записей и примеры.
- «Дата (после / до)» (опционально): ограничивает выборку по датам отправки/получения в GMT+3.

4. УПРАВЛЕНИЕ И РЕЗУЛЬТАТЫ
- «Запуск» — старт многопоточного поиска; «Стоп» — безопасная остановка; «Журнал» — окно хода выполнения.
- По завершении в выходной папке создаётся сводный отчёт Search_Report_<дата_время>.xlsx (или .csv, если не установлен openpyxl) с относительными ссылками на письма и вложения.
"""

    def __init__(self, parent):
        super().__init__(parent)
        self.title("Инструкция пользователя (F1)")
        self.geometry("760x560")
        self.minsize(640, 400)
        self.transient(parent)

        text_frame = ttk.Frame(self)
        text_frame.pack(fill=BOTH, expand=True, padx=8, pady=(8, 4))

        self.text = Text(text_frame, wrap=WORD, font=("Segoe UI", 10), padx=8, pady=8)
        self.text.insert("1.0", self.HELP_TEXT.strip())
        self.text.config(state=DISABLED)
        self.text.pack(side=LEFT, fill=BOTH, expand=True)

        scrollbar = ttk.Scrollbar(text_frame, command=self.text.yview)
        scrollbar.pack(side=RIGHT, fill=Y)
        self.text.config(yscrollcommand=scrollbar.set)

        btn_frame = ttk.Frame(self)
        btn_frame.pack(fill=X, padx=8, pady=(0, 8))
        ttk.Button(btn_frame, text="Закрыть", command=self.destroy).pack(side=RIGHT)


# ----------------------------------------------------------------------
# Поток для поиска с пулом потоков
# ----------------------------------------------------------------------
class SearchThread(threading.Thread):
    def __init__(self, params, log_queue, stop_event):
        super().__init__(daemon=True)
        self.params = params
        self.log_queue = log_queue
        self.stop_event = stop_event
        self.verbose = params.get('verbose', False)
        self.deduplicate = params.get('deduplicate', True)

        self.total_found_messages = 0
        self.total_skipped_duplicates = 0
        self.report_records = []
        self.pst_stats = []
        self.stats_lock = threading.Lock()

        self.seen_fingerprints = set()
        self.dedup_lock = threading.Lock()

    def log(self, msg):
        self.log_queue.put(msg)

    def update_status(self, status_text):
        self.log_queue.put(("STATUS", status_text))

    def try_claim_fingerprint(self, fingerprint):
        """
        Атомарно проверяет, встречалось ли письмо ранее.
        Возвращает True, если письмо уникально (и регистрирует его).
        Возвращает False, если это дубликат.
        """
        if not self.deduplicate:
            return True
        with self.dedup_lock:
            if fingerprint in self.seen_fingerprints:
                return False
            self.seen_fingerprints.add(fingerprint)
            return True

    def run(self):
        try:
            mode = self.params['mode']
            source = self.params['source']
            output_base = self.params['output_dir']

            if os.path.isfile(source) and source.lower().endswith('.pst'):
                pst_list = [source]
                base_folder = os.path.dirname(source)
            elif os.path.isdir(source):
                pst_list = []
                for root, dirs, files in os.walk(source):
                    for file in files:
                        if file.lower().endswith('.pst'):
                            full_p = os.path.join(root, file)
                            try:
                                if os.path.getsize(full_p) == 0:
                                    self.log(f"[!] Пропущен пустой файл (0 байт): {full_p}")
                                    continue
                            except OSError:
                                continue
                            pst_list.append(full_p)
                base_folder = source
            else:
                self.log("[!] Указанный путь не является PST-файлом или папкой.")
                self.update_status("Ошибка: некорректный путь к PST")
                return

            if not pst_list:
                self.log("[!] Не найдено непустых PST-файлов для обработки.")
                self.update_status("PST-файлы не найдены")
                return

            pst_list = [normalize_path(p) for p in pst_list]
            base_folder = normalize_path(base_folder)

            if self.deduplicate:
                self.update_status("Индексация уже сохранённых писем в папке вывода...")
                self.seen_fingerprints = load_existing_fingerprints(output_base, self.log)

            total_files = len(pst_list)
            self.log(f"[+] Найдено PST-файлов к обработке: {total_files}")
            if not HAS_OPENPYXL:
                self.log("[i] Библиотека openpyxl не найдена — сводный отчёт будет сохранён в формате CSV.")
            self.update_status(f"Обработка: 0 / {total_files} файлов (сохранено: 0, дублей: 0)")

            completed_counter = 0
            counter_lock = threading.Lock()

            def process_one_pst(pst_path):
                nonlocal completed_counter
                if self.stop_event.is_set():
                    return
                cur_found = 0
                cur_dups = 0
                try:
                    found_in_pst, dups_in_pst = self._process_single_pst(pst_path, output_base, base_folder, mode)
                    with self.stats_lock:
                        self.total_found_messages += found_in_pst
                        self.total_skipped_duplicates += dups_in_pst
                        cur_found = self.total_found_messages
                        cur_dups = self.total_skipped_duplicates
                except Exception as e:
                    self.log(f"[!] Ошибка при обработке {pst_path}: {e}")
                    with self.stats_lock:
                        cur_found = self.total_found_messages
                        cur_dups = self.total_skipped_duplicates
                finally:
                    with counter_lock:
                        completed_counter += 1
                        self.log(f"[+] Обработано файлов: {completed_counter}/{total_files}")
                        self.update_status(
                            f"Обработка: {completed_counter} / {total_files} файлов "
                            f"(сохранено: {cur_found}, дублей: {cur_dups})"
                        )

            max_workers = min(total_files, 4)
            self.log(f"[+] Запуск обработки в {max_workers} потоков")

            with concurrent.futures.ThreadPoolExecutor(max_workers=max_workers) as executor:
                futures = [executor.submit(process_one_pst, pst) for pst in pst_list]

                for future in concurrent.futures.as_completed(futures):
                    if self.stop_event.is_set():
                        for f in futures:
                            f.cancel()
                        try:
                            executor.shutdown(wait=False, cancel_futures=True)
                        except TypeError:
                            executor.shutdown(wait=False)
                        self.log("[СТОП] Обработка прервана пользователем")
                        break
                    try:
                        future.result()
                    except Exception:
                        pass

            report_path = None
            if self.report_records or self.pst_stats:
                report_path = generate_summary_report(
                    output_base, self.report_records, self.pst_stats, mode, self.log
                )

            with self.stats_lock:
                final_found = self.total_found_messages
                final_dups = self.total_skipped_duplicates

            self.log(
                f"[ПОИСК ЗАВЕРШЁН] Сохранено уникальных писем: {final_found}, "
                f"пропущено дубликатов: {final_dups}"
            )
            if self.stop_event.is_set():
                self.update_status(
                    f"Остановлено. Сохранено: {final_found}, дублей: {final_dups}"
                )
            else:
                self.update_status(
                    f"Готово! Файлов: {total_files}, сохранено: {final_found}, "
                    f"дублей: {final_dups}"
                )
                self.log_queue.put(("FINISHED", (final_found, final_dups, report_path)))

        except Exception as e:
            self.log(f"[КРИТИЧЕСКАЯ ОШИБКА] {e}")
            self.update_status("Критическая ошибка выполнения")

    def _open_pst_safely(self, pst_path):
        """Потокобезопасное открытие PST-файла."""
        with PYPFF_LOCK:
            pst = pypff.file()
            pst.open(pst_path)
            return pst

    def _close_pst_safely(self, pst):
        """Потокобезопасное закрытие PST-файла."""
        with PYPFF_LOCK:
            pst.close()

    def _record_result(self, record):
        if record:
            with self.stats_lock:
                self.report_records.append(record)

    def _record_pst_stat(self, pst_name, rel_path, total_msgs, found_msgs, skipped_dups, saved_attachments, status):
        with self.stats_lock:
            self.pst_stats.append({
                'pst_name': pst_name,
                'rel_path': rel_path,
                'total_msgs': total_msgs,
                'found_msgs': found_msgs,
                'skipped_duplicates': skipped_dups,
                'saved_attachments': saved_attachments,
                'status': status
            })

    def _collect_all_addresses_from_meta(self, meta):
        """Собирает все строки адресов (отправитель + заголовки + получатели) из метаданных письма."""
        chunks = [meta['sender_display']]
        chunks.extend(meta.get('sender_tags_values', ()))

        if meta['headers_lines']:
            for header_name in (
                    'From', 'Sender', 'Reply-To', 'Return-Path',
                    'To', 'Cc', 'Bcc', 'Delivered-To', 'X-Original-To', 'Envelope-To', 'X-Envelope-To', 'Apparently-To'
            ):
                chunks.extend(get_header_value(meta['headers_lines'], header_name))

        chunks.extend(meta['recipients_list'])
        return chunks

    def _extract_domains_from_meta(self, meta, target_domains_set):
        """Извлекает все совпавшие домены из уже собранных метаданных письма."""
        message_domains = set()
        for chunk in self._collect_all_addresses_from_meta(meta):
            message_domains.update(extract_domains_from_text(chunk))
        return sorted(message_domains.intersection(target_domains_set))

    def _extract_emails_from_meta(self, meta, target_emails_set):
        """Извлекает все совпавшие email-адреса из уже собранных метаданных письма."""
        message_emails = set()
        for chunk in self._collect_all_addresses_from_meta(meta):
            message_emails.update(extract_emails_from_text(chunk))
        return sorted(message_emails.intersection(target_emails_set))

    def _matches_standard_criteria(self, sender, recipients_str, subject, body, received, sent, filters):
        """Проверка стандартных фильтров. Возвращает список сработавших условий или None."""
        matched = []

        sender_q = (filters.get('sender') or '').strip().lower()
        recipient_q = (filters.get('recipient') or '').strip().lower()
        sr_mode = filters.get('sender_recipient_mode', 'or')

        sender_val = (sender or '').lower()
        recipients_val = (recipients_str or '').lower()

        if sender_q and recipient_q:
            sender_ok = sender_q in sender_val
            recipient_ok = recipient_q in recipients_val
            if sr_mode == 'and':
                if not (sender_ok and recipient_ok):
                    return None
                matched.append(f"Отправитель И получатель: {filters['sender']} / {filters['recipient']}")
            else:
                if not (sender_ok or recipient_ok):
                    return None
                matched.append(f"Отправитель ИЛИ получатель: {filters['sender']} / {filters['recipient']}")
        elif sender_q:
            if sender_q not in sender_val:
                return None
            matched.append(f"Отправитель: {filters['sender']}")
        elif recipient_q:
            if recipient_q not in recipients_val:
                return None
            matched.append(f"Получатель: {filters['recipient']}")

        if filters.get('subject'):
            if filters['subject'].lower() not in subject.lower():
                return None
            matched.append(f"Тема: {filters['subject']}")

        if filters.get('body'):
            if filters['body'].lower() not in body.lower():
                return None
            matched.append(f"Текст: {filters['body']}")

        if filters.get('received_after'):
            if not received or received < convert_to_gmt3(filters['received_after']):
                return None
            matched.append(f"Получено после: {filters['received_after'].strftime('%Y-%m-%d %H:%M')}")
        if filters.get('received_before'):
            if not received or received > convert_to_gmt3(filters['received_before']):
                return None
            matched.append(f"Получено до: {filters['received_before'].strftime('%Y-%m-%d %H:%M')}")
        if filters.get('sent_after'):
            if not sent or sent < convert_to_gmt3(filters['sent_after']):
                return None
            matched.append(f"Отправлено после: {filters['sent_after'].strftime('%Y-%m-%d %H:%M')}")
        if filters.get('sent_before'):
            if not sent or sent > convert_to_gmt3(filters['sent_before']):
                return None
            matched.append(f"Отправлено до: {filters['sent_before'].strftime('%Y-%m-%d %H:%M')}")

        def check_time_in_range(dt, time_range):
            if not dt:
                return False
            dt_gmt3 = convert_to_gmt3(dt)
            t = dt_gmt3.time()
            start, end = time_range
            if start <= end:
                return start <= t.hour < end
            else:
                return t.hour >= start or t.hour < end

        if filters.get('received_time_range'):
            if not check_time_in_range(received, filters['received_time_range']):
                return None
            matched.append(f"Часы получения: {filters['received_time_range'][0]}-{filters['received_time_range'][1]}")
        if filters.get('sent_time_range'):
            if not check_time_in_range(sent, filters['sent_time_range']):
                return None
            matched.append(f"Часы отправки: {filters['sent_time_range'][0]}-{filters['sent_time_range'][1]}")

        return matched if matched else ["Без фильтров (все письма)"]

    def _process_single_pst(self, pst_path, output_base, base_folder, mode):
        """Универсальный обработчик одного PST-архива для всех режимов поиска."""
        pst_path = normalize_path(pst_path)
        pst_name = os.path.basename(pst_path)
        rel_path = get_relative_path(pst_path, base_folder)

        try:
            if not os.path.exists(pst_path) or os.path.getsize(pst_path) == 0:
                self.log(f"[!] Файл не существует или пуст: {pst_path}")
                self._record_pst_stat(pst_name, rel_path, 0, 0, 0, 0, "Пропущен (пустой/нет доступа)")
                return 0, 0
        except OSError as e:
            self.log(f"[!] Ошибка доступа к файлу {pst_path}: {e}")
            self._record_pst_stat(pst_name, rel_path, 0, 0, 0, 0, f"Ошибка доступа: {e}")
            return 0, 0

        out_dir = normalize_path(os.path.join(output_base, rel_path, os.path.splitext(pst_name)[0]))
        self.log(f"\n=== Обработка PST: {pst_path} ===")

        filters = self.params.get('filters', {})
        target_domains_set = set(self.params.get('domains', []))
        target_emails_set = set(self.params.get('emails', []))
        phrases = self.params.get('phrases', [])
        date_range = self.params.get('date_range')

        mode_labels = {
            'standard': 'ФИЛЬТРЫ',
            'domains': 'НАЙДЕННЫЕ ДОМЕНЫ',
            'emails': 'НАЙДЕННЫЕ EMAIL',
            'phrases': 'НАЙДЕННЫЕ ФРАЗЫ',
        }
        matched_label = mode_labels.get(mode, 'КРИТЕРИЙ')
        debug_logger = self.log if self.verbose else None

        try:
            pst = self._open_pst_safely(pst_path)
        except Exception as e:
            self.log(f"[!] Не удалось открыть PST: {e}")
            self._record_pst_stat(pst_name, rel_path, 0, 0, 0, 0, f"Ошибка открытия: {e}")
            return 0, 0

        total = 0
        found = 0
        skipped_dups = 0
        saved_atts_total = 0
        status = "Завершено"
        try:
            root = pst.get_root_folder()
            folder_created = False

            def walk_folder(folder, counter):
                nonlocal total, found, skipped_dups, saved_atts_total, folder_created
                if self.stop_event.is_set():
                    return counter
                for msg in folder.sub_messages:
                    if self.stop_event.is_set():
                        return counter
                    total += 1
                    counter += 1
                    if self.verbose and total % 500 == 0:
                        self.log(f"    [{pst_name}] {total} сообщений обработано...")

                    meta = extract_message_metadata(msg, debug_logger)
                    body = None
                    matched_items = None

                    if mode == 'standard':
                        body = get_message_body(msg, meta['headers_lines'], debug_logger)
                        matched_items = self._matches_standard_criteria(
                            meta['sender_display'], meta['recipients_str'], meta['subject'], body,
                            meta['received'], meta['sent'], filters
                        )
                        if matched_items is None:
                            continue

                    elif mode == 'domains':
                        found_domains = self._extract_domains_from_meta(meta, target_domains_set)
                        if not found_domains:
                            continue
                        if date_range and not check_date_in_range(meta['sent'], meta['received'], date_range):
                            continue
                        matched_items = found_domains
                        body = get_message_body(msg, meta['headers_lines'], debug_logger)

                    elif mode == 'emails':
                        found_emails = self._extract_emails_from_meta(meta, target_emails_set)
                        if not found_emails:
                            continue
                        if date_range and not check_date_in_range(meta['sent'], meta['received'], date_range):
                            continue
                        matched_items = found_emails
                        body = get_message_body(msg, meta['headers_lines'], debug_logger)

                    elif mode == 'phrases':
                        if date_range and not check_date_in_range(meta['sent'], meta['received'], date_range):
                            continue
                        body = get_message_body(msg, meta['headers_lines'], debug_logger)
                        combined = f"{meta['sender_display']} {meta['subject']} {meta['recipients_str']} {body}".lower()
                        matched_phrases = [phrase for phrase in phrases if phrase in combined]
                        if not matched_phrases:
                            continue
                        matched_items = matched_phrases

                    fingerprint = compute_message_fingerprint(
                        meta['headers_lines'], meta['sender_display'], meta['subject'],
                        meta['sent'], meta['received'], body
                    )
                    if not self.try_claim_fingerprint(fingerprint):
                        skipped_dups += 1
                        if self.verbose:
                            self.log(f"    [=] Пропущен дубликат #{counter} в {pst_name}: {meta['subject']}")
                        continue

                    if not folder_created:
                        os.makedirs(out_dir, exist_ok=True)
                        folder_created = True
                        self.log(f"    Создана выходная папка: {out_dir}")

                    found += 1
                    rec = save_message_as_txt(
                        msg, out_dir, counter, pst_name, rel_path,
                        matched_label, matched_items, meta, body, fingerprint, self.log
                    )
                    if rec:
                        saved_atts_total += rec['attachments_count']
                        self._record_result(rec)

                for sub in folder.sub_folders:
                    if self.stop_event.is_set():
                        return counter
                    counter = walk_folder(sub, counter)
                return counter

            walk_folder(root, 0)
            if self.stop_event.is_set():
                status = "Прервано пользователем"
            self.log(f"[+] {pst_name}: всего: {total}, сохранено: {found}, дублей: {skipped_dups}")
        except Exception as e:
            status = f"Ошибка: {e}"
            self.log(f"[!] Ошибка при обработке PST {pst_name}: {e}")
        finally:
            self._close_pst_safely(pst)
            self._record_pst_stat(pst_name, rel_path, total, found, skipped_dups, saved_atts_total, status)
        return found, skipped_dups


# ----------------------------------------------------------------------
# Главное окно приложения
# ----------------------------------------------------------------------
class PSTSearchApp(Tk):
    def __init__(self):
        super().__init__()
        self.title("Поиск в файлах PST")
        self.geometry("820x610")
        self.minsize(780, 540)
        self.center_window()
        self.protocol("WM_DELETE_WINDOW", self.on_closing)

        self.log_queue = queue.Queue()
        self.stop_event = threading.Event()
        self.search_thread = None
        self.log_window = None
        self.help_window = None

        self.mode_var = StringVar(value="standard")
        self.source_var = StringVar()
        self.output_dir_var = StringVar()
        self.sender_var = StringVar()
        self.recipient_var = StringVar()
        self.sender_recipient_mode_var = StringVar(value="or")
        self.subject_var = StringVar()
        self.body_var = StringVar()
        self.sent_after_var = StringVar()
        self.sent_before_var = StringVar()
        self.received_after_var = StringVar()
        self.received_before_var = StringVar()
        self.sent_time_var = StringVar()
        self.received_time_var = StringVar()
        self.domains_file_var = StringVar()
        self.emails_file_var = StringVar()
        self.phrases_file_var = StringVar()
        self.domains_date_after_var = StringVar()
        self.domains_date_before_var = StringVar()
        self.emails_date_after_var = StringVar()
        self.emails_date_before_var = StringVar()
        self.phrases_date_after_var = StringVar()
        self.phrases_date_before_var = StringVar()
        self.domains_info_var = StringVar(value="Файл не выбран")
        self.emails_info_var = StringVar(value="Файл не выбран")
        self.phrases_info_var = StringVar(value="Файл не выбран")
        self.verbose_var = BooleanVar(value=False)
        self.deduplicate_var = BooleanVar(value=True)
        self.status_var = StringVar(value="Готов к работе")

        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self.create_widgets()
        self.bind_all("<F1>", lambda event: self.show_help())
        self.load_config()
        self.after(100, self.process_log_queue)

    def center_window(self):
        """Размещает окно по центру экрана."""
        self.update_idletasks()
        width = self.winfo_width()
        height = self.winfo_height()
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        self.geometry(f"{width}x{height}+{x}+{y}")

    def get_config_path(self):
        if getattr(sys, 'frozen', False):
            config_dir = os.path.dirname(sys.executable)
        else:
            config_dir = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(config_dir, "pst_search_config.json")

    def create_widgets(self):
        self.notebook = ttk.Notebook(self)
        self.notebook.grid(row=0, column=0, padx=6, pady=(6, 4), sticky='nsew')

        self.frame_std = ttk.Frame(self.notebook)
        self.notebook.add(self.frame_std, text="Стандартный")
        self.create_standard_widgets()

        self.frame_dom = ttk.Frame(self.notebook)
        self.notebook.add(self.frame_dom, text="По доменам")
        self.create_domains_widgets()

        self.frame_eml = ttk.Frame(self.notebook)
        self.notebook.add(self.frame_eml, text="По email-адресам")
        self.create_emails_widgets()

        self.frame_phr = ttk.Frame(self.notebook)
        self.notebook.add(self.frame_phr, text="По фразам")
        self.create_phrases_widgets()

        control_frame = ttk.Frame(self)
        control_frame.grid(row=1, column=0, padx=6, pady=4, sticky='ew')
        control_frame.columnconfigure(4, weight=1)

        left_btns = ttk.Frame(control_frame)
        left_btns.grid(row=0, column=0, sticky=W)
        ttk.Button(left_btns, text="Загрузить настройки", command=self.load_config).pack(side=LEFT, padx=(0, 4))
        ttk.Button(left_btns, text="Сохранить настройки", command=self.save_config).pack(side=LEFT, padx=(0, 8))

        ttk.Checkbutton(control_frame, text="Пропускать дубликаты", variable=self.deduplicate_var).grid(
            row=0, column=1, padx=4, sticky=W
        )
        ttk.Checkbutton(control_frame, text="Подробный лог", variable=self.verbose_var).grid(
            row=0, column=2, padx=4, sticky=W
        )

        right_btns = ttk.Frame(control_frame)
        right_btns.grid(row=0, column=5, sticky=E)
        ttk.Button(right_btns, text="Запуск", width=9, command=self.start_search).pack(side=LEFT, padx=(4, 4))
        ttk.Button(right_btns, text="Стоп", width=8, command=self.stop_search).pack(side=LEFT, padx=(0, 4))
        ttk.Button(right_btns, text="Журнал", width=9, command=self.show_log).pack(side=LEFT)

        status_bar = ttk.Label(self, textvariable=self.status_var, relief=SUNKEN, anchor=W, padding=(6, 3))
        status_bar.grid(row=2, column=0, sticky='ew', padx=6, pady=(0, 6))

        self.notebook.bind("<<NotebookTabChanged>>", self.on_tab_change)

    def _create_common_source_rows(self, frame):
        """Создаёт верхние строки выбора PST-источника и выходной папки с единой шириной полей."""
        frame.columnconfigure(0, weight=0, minsize=225)
        frame.columnconfigure(1, weight=1)
        frame.columnconfigure(2, weight=0, minsize=142)

        ttk.Label(frame, text="PST источник (файл или папка):").grid(row=0, column=0, sticky=W, padx=8, pady=(8, 3))
        source_entry = ttk.Entry(frame, textvariable=self.source_var)
        source_entry.grid(row=0, column=1, padx=4, pady=(8, 3), sticky='ew')
        source_entry.bind("<FocusOut>", lambda e: self.normalize_entry_var(self.source_var))

        src_btns = ttk.Frame(frame)
        src_btns.grid(row=0, column=2, padx=(2, 8), pady=(8, 3), sticky='ew')
        src_btns.columnconfigure(0, weight=1)
        src_btns.columnconfigure(1, weight=1)
        ttk.Button(
            src_btns, text="Файл", command=lambda: self.browse_file(self.source_var, [("PST files", "*.pst")])
        ).grid(row=0, column=0, padx=(0, 2), sticky='ew')
        ttk.Button(src_btns, text="Папка", command=lambda: self.browse_folder(self.source_var)).grid(
            row=0, column=1, padx=(2, 0), sticky='ew'
        )

        ttk.Label(frame, text="Выходная папка:").grid(row=1, column=0, sticky=W, padx=8, pady=3)
        out_entry = ttk.Entry(frame, textvariable=self.output_dir_var)
        out_entry.grid(row=1, column=1, padx=4, pady=3, sticky='ew')
        out_entry.bind("<FocusOut>", lambda e: self.normalize_entry_var(self.output_dir_var))
        ttk.Button(frame, text="Обзор", command=lambda: self.browse_folder(self.output_dir_var)).grid(
            row=1, column=2, padx=(2, 8), pady=3, sticky='ew'
        )
        return 2

    def create_standard_widgets(self):
        frame = self.frame_std
        row = self._create_common_source_rows(frame)

        ttk.Separator(frame, orient=HORIZONTAL).grid(row=row, column=0, columnspan=3, sticky='ew', padx=8, pady=6)
        row += 1

        ttk.Label(frame, text="Фильтры (поиск подстроки, регистронезависимо):", font=('', 9, 'bold')).grid(
            row=row, column=0, columnspan=3, sticky=W, padx=8, pady=(0, 4)
        )
        row += 1

        ttk.Label(frame, text="Отправитель:").grid(row=row, column=0, sticky=W, padx=8, pady=3)
        ttk.Entry(frame, textvariable=self.sender_var).grid(
            row=row, column=1, columnspan=2, sticky='ew', padx=(4, 8), pady=3
        )
        row += 1

        ttk.Label(frame, text="Получатель:").grid(row=row, column=0, sticky=W, padx=8, pady=3)
        ttk.Entry(frame, textvariable=self.recipient_var).grid(
            row=row, column=1, columnspan=2, sticky='ew', padx=(4, 8), pady=3
        )
        row += 1

        ttk.Label(frame, text="Условие (если заполнены оба):").grid(row=row, column=0, sticky=W, padx=8, pady=3)
        sr_mode_frame = ttk.Frame(frame)
        sr_mode_frame.grid(row=row, column=1, columnspan=2, sticky=W, padx=(4, 8), pady=3)
        ttk.Radiobutton(
            sr_mode_frame, text="Отправитель ИЛИ получатель",
            variable=self.sender_recipient_mode_var, value="or"
        ).pack(side=LEFT, padx=(0, 16))
        ttk.Radiobutton(
            sr_mode_frame, text="И отправитель, И получатель",
            variable=self.sender_recipient_mode_var, value="and"
        ).pack(side=LEFT)
        row += 1

        ttk.Label(frame, text="Тема:").grid(row=row, column=0, sticky=W, padx=8, pady=3)
        ttk.Entry(frame, textvariable=self.subject_var).grid(
            row=row, column=1, columnspan=2, sticky='ew', padx=(4, 8), pady=3
        )
        row += 1

        ttk.Label(frame, text="Тело письма:").grid(row=row, column=0, sticky=W, padx=8, pady=3)
        ttk.Entry(frame, textvariable=self.body_var).grid(
            row=row, column=1, columnspan=2, sticky='ew', padx=(4, 8), pady=3
        )
        row += 1

        ttk.Separator(frame, orient=HORIZONTAL).grid(row=row, column=0, columnspan=3, sticky='ew', padx=8, pady=6)
        row += 1

        ttk.Label(frame, text="Диапазоны дат (YYYY-MM-DD HH:MM:SS или YYYY-MM-DD):", font=('', 9, 'bold')).grid(
            row=row, column=0, columnspan=3, sticky=W, padx=8, pady=(0, 4)
        )
        row += 1

        ttk.Label(frame, text="Отправлено (после / до):").grid(row=row, column=0, sticky=W, padx=8, pady=3)
        sent_dt_box = ttk.Frame(frame)
        sent_dt_box.grid(row=row, column=1, columnspan=2, sticky='ew', padx=(4, 8), pady=3)
        sent_dt_box.columnconfigure(0, weight=1)
        sent_dt_box.columnconfigure(2, weight=1)
        ttk.Entry(sent_dt_box, textvariable=self.sent_after_var).grid(row=0, column=0, sticky='ew')
        ttk.Label(sent_dt_box, text="—").grid(row=0, column=1, padx=6)
        ttk.Entry(sent_dt_box, textvariable=self.sent_before_var).grid(row=0, column=2, sticky='ew')
        row += 1

        ttk.Label(frame, text="Получено (после / до):").grid(row=row, column=0, sticky=W, padx=8, pady=3)
        recv_dt_box = ttk.Frame(frame)
        recv_dt_box.grid(row=row, column=1, columnspan=2, sticky='ew', padx=(4, 8), pady=3)
        recv_dt_box.columnconfigure(0, weight=1)
        recv_dt_box.columnconfigure(2, weight=1)
        ttk.Entry(recv_dt_box, textvariable=self.received_after_var).grid(row=0, column=0, sticky='ew')
        ttk.Label(recv_dt_box, text="—").grid(row=0, column=1, padx=6)
        ttk.Entry(recv_dt_box, textvariable=self.received_before_var).grid(row=0, column=2, sticky='ew')
        row += 1

        ttk.Label(frame, text="Диапазоны часов (HH-HH, например 8-17):", font=('', 9, 'bold')).grid(
            row=row, column=0, columnspan=3, sticky=W, padx=8, pady=(6, 4)
        )
        row += 1

        ttk.Label(frame, text="Часы (отправка / получение):").grid(row=row, column=0, sticky=W, padx=8, pady=3)
        time_box = ttk.Frame(frame)
        time_box.grid(row=row, column=1, columnspan=2, sticky='ew', padx=(4, 8), pady=3)
        time_box.columnconfigure(0, weight=1)
        time_box.columnconfigure(2, weight=1)
        ttk.Entry(time_box, textvariable=self.sent_time_var).grid(row=0, column=0, sticky='ew')
        ttk.Label(time_box, text="/").grid(row=0, column=1, padx=6)
        ttk.Entry(time_box, textvariable=self.received_time_var).grid(row=0, column=2, sticky='ew')
        row += 1

        frame.grid_rowconfigure(row, weight=1)

    def _create_list_tab_widgets(
        self, frame, file_label, file_var, date_after_var, date_before_var, info_var, list_kind, format_hint
    ):
        """Создаёт унифицированную вкладку поиска по файлу списка с двумя полями дат и предпросмотром."""
        row = self._create_common_source_rows(frame)

        ttk.Label(frame, text=file_label).grid(row=row, column=0, sticky=W, padx=8, pady=3)
        list_entry = ttk.Entry(frame, textvariable=file_var)
        list_entry.grid(row=row, column=1, padx=4, pady=3, sticky='ew')
        list_entry.bind(
            "<FocusOut>", lambda e, v=file_var, iv=info_var, k=list_kind: self._on_list_entry_focus_out(v, iv, k)
        )
        ttk.Button(
            frame, text="Обзор",
            command=lambda v=file_var, iv=info_var, k=list_kind: self.browse_list_file(v, iv, k)
        ).grid(row=row, column=2, padx=(2, 8), pady=3, sticky='ew')
        row += 1

        ttk.Separator(frame, orient=HORIZONTAL).grid(row=row, column=0, columnspan=3, sticky='ew', padx=8, pady=6)
        row += 1

        ttk.Label(
            frame,
            text="Диапазон дат, опционально (YYYY-MM-DD HH:MM:SS или YYYY-MM-DD):",
            font=('', 9, 'bold')
        ).grid(row=row, column=0, columnspan=3, sticky=W, padx=8, pady=(0, 4))
        row += 1

        ttk.Label(frame, text="Дата (после / до):").grid(row=row, column=0, sticky=W, padx=8, pady=3)
        dt_box = ttk.Frame(frame)
        dt_box.grid(row=row, column=1, columnspan=2, sticky='ew', padx=(4, 8), pady=3)
        dt_box.columnconfigure(0, weight=1)
        dt_box.columnconfigure(2, weight=1)
        ttk.Entry(dt_box, textvariable=date_after_var).grid(row=0, column=0, sticky='ew')
        ttk.Label(dt_box, text="—").grid(row=0, column=1, padx=6)
        ttk.Entry(dt_box, textvariable=date_before_var).grid(row=0, column=2, sticky='ew')
        row += 1

        ttk.Separator(frame, orient=HORIZONTAL).grid(row=row, column=0, columnspan=3, sticky='ew', padx=8, pady=8)
        row += 1

        info_group = ttk.LabelFrame(frame, text="Сводка по файлу критериев", padding=(10, 8))
        info_group.grid(row=row, column=0, columnspan=3, sticky='nsew', padx=8, pady=(0, 8))
        info_group.columnconfigure(0, weight=1)

        ttk.Label(info_group, textvariable=info_var, justify=LEFT, wraplength=740).grid(
            row=0, column=0, sticky='nw', pady=(0, 6)
        )
        ttk.Label(info_group, text=format_hint, foreground="#555555", justify=LEFT, wraplength=740).grid(
            row=1, column=0, sticky='nw'
        )
        frame.grid_rowconfigure(row, weight=1)

    def create_domains_widgets(self):
        self._create_list_tab_widgets(
            self.frame_dom,
            file_label="Файл с доменами (.txt):",
            file_var=self.domains_file_var,
            date_after_var=self.domains_date_after_var,
            date_before_var=self.domains_date_before_var,
            info_var=self.domains_info_var,
            list_kind="domains",
            format_hint="Формат файла: по одному домену на строку (например: tplusgroup.ru или @tplusgroup.ru), кодировка UTF-8."
        )

    def create_emails_widgets(self):
        self._create_list_tab_widgets(
            self.frame_eml,
            file_label="Файл с email-адресами (.txt):",
            file_var=self.emails_file_var,
            date_after_var=self.emails_date_after_var,
            date_before_var=self.emails_date_before_var,
            info_var=self.emails_info_var,
            list_kind="emails",
            format_hint="Формат файла: по одному email-адресу на строку (например: ivanov@company.ru), кодировка UTF-8."
        )

    def create_phrases_widgets(self):
        self._create_list_tab_widgets(
            self.frame_phr,
            file_label="Файл с фразами (.txt):",
            file_var=self.phrases_file_var,
            date_after_var=self.phrases_date_after_var,
            date_before_var=self.phrases_date_before_var,
            info_var=self.phrases_info_var,
            list_kind="phrases",
            format_hint="Формат файла: по одной фразе или ключевому слову на строку (поиск подстроки без учёта регистра), кодировка UTF-8."
        )

    def _update_list_file_preview(self, file_var, info_var, list_kind):
        """Обновляет сводку и предпросмотр загруженного файла доменов / email-адресов / фраз."""
        raw_path = file_var.get().strip()
        if not raw_path:
            info_var.set("Файл не выбран.")
            return
        path = normalize_path(raw_path)
        if not os.path.isfile(path):
            info_var.set(f"Файл не найден: {path}")
            return
        try:
            with open(path, 'r', encoding='utf-8-sig') as f:
                lines = [line.strip() for line in f if line.strip()]
            if list_kind == "domains":
                items = list(dict.fromkeys(normalize_domain(x) for x in lines if normalize_domain(x)))
                noun = "уникальных доменов"
            elif list_kind == "emails":
                items = list(dict.fromkeys(normalize_email(x) for x in lines if normalize_email(x)))
                noun = "уникальных email-адресов"
            else:
                items = list(dict.fromkeys(x.lower() for x in lines if x))
                noun = "уникальных фраз"

            if not items:
                info_var.set("Файл пуст (не найдено ни одной непустой строки).")
                return
            sample = ", ".join(items[:8])
            if len(items) > 8:
                sample += f" … (и ещё {len(items) - 8})"
            info_var.set(f"Загружено {noun}: {len(items)}\nПримеры: {sample}")
        except Exception as e:
            info_var.set(f"Ошибка чтения файла: {e}")

    def _on_list_entry_focus_out(self, file_var, info_var, list_kind):
        self.normalize_entry_var(file_var)
        self._update_list_file_preview(file_var, info_var, list_kind)

    def browse_list_file(self, file_var, info_var, list_kind):
        filename = filedialog.askopenfilename(filetypes=[("Text files", "*.txt"), ("All files", "*.*")])
        if filename:
            file_var.set(normalize_path(filename))
            self._update_list_file_preview(file_var, info_var, list_kind)

    def normalize_entry_var(self, var):
        current = var.get().strip()
        if current:
            var.set(normalize_path(current))

    def browse_file(self, var, filetypes):
        filename = filedialog.askopenfilename(filetypes=filetypes)
        if filename:
            var.set(normalize_path(filename))

    def browse_folder(self, var):
        foldername = filedialog.askdirectory()
        if foldername:
            var.set(normalize_path(foldername))

    def on_tab_change(self, event):
        tab = self.notebook.index(self.notebook.select())
        if tab == 0:
            self.mode_var.set("standard")
        elif tab == 1:
            self.mode_var.set("domains")
        elif tab == 2:
            self.mode_var.set("emails")
        else:
            self.mode_var.set("phrases")

    def show_log(self):
        if self.log_window is None or not self.log_window.winfo_exists():
            self.log_window = LogWindow(self)
        else:
            self.log_window.show()

    def show_help(self):
        if self.help_window is None or not self.help_window.winfo_exists():
            self.help_window = HelpWindow(self)
        else:
            self.help_window.deiconify()
            self.help_window.lift()
            self.help_window.focus_force()

    def log(self, msg):
        if self.log_window and self.log_window.winfo_exists():
            self.log_window.log(msg)
        print(msg)

    def process_log_queue(self):
        try:
            while True:
                item = self.log_queue.get_nowait()
                if isinstance(item, tuple):
                    tag, payload = item
                    if tag == "STATUS":
                        self.status_var.set(payload)
                    elif tag == "FINISHED":
                        total_found, total_dups, report_path = payload
                        msg_text = (
                            f"Обработка файлов завершена.\n"
                            f"Сохранено уникальных писем: {total_found}\n"
                            f"Пропущено дубликатов: {total_dups}"
                        )
                        if report_path:
                            msg_text += f"\n\nСводный отчёт сохранён:\n{report_path}"
                        self.after(10, lambda txt=msg_text: messagebox.showinfo("Готово", txt))
                else:
                    self.log(item)
        except queue.Empty:
            pass
        finally:
            self.after(100, self.process_log_queue)

    def start_search(self):
        if self.search_thread and self.search_thread.is_alive():
            messagebox.showwarning("Поиск уже выполняется", "Дождитесь завершения текущего поиска или нажмите 'Стоп'.")
            return

        mode = self.mode_var.get()
        source = self.source_var.get().strip()
        if not source:
            messagebox.showerror("Ошибка", "Укажите путь к PST (файл или папку).")
            return
        if not self.output_dir_var.get().strip():
            messagebox.showerror("Ошибка", "Укажите выходную папку.")
            return

        params = {
            'mode': mode,
            'source': source,
            'output_dir': self.output_dir_var.get().strip(),
            'verbose': self.verbose_var.get(),
            'deduplicate': self.deduplicate_var.get(),
        }

        try:
            if mode == 'standard':
                filters = {}
                if self.sender_var.get().strip():
                    filters['sender'] = self.sender_var.get().strip()
                if self.recipient_var.get().strip():
                    filters['recipient'] = self.recipient_var.get().strip()
                filters['sender_recipient_mode'] = self.sender_recipient_mode_var.get()
                if self.subject_var.get().strip():
                    filters['subject'] = self.subject_var.get().strip()
                if self.body_var.get().strip():
                    filters['body'] = self.body_var.get().strip()

                if self.sent_after_var.get().strip():
                    dt = parse_datetime(self.sent_after_var.get(), end_of_day=False)
                    if not dt:
                        raise ValueError("Неверный формат даты 'отправлено после'")
                    filters['sent_after'] = dt
                if self.sent_before_var.get().strip():
                    dt = parse_datetime(self.sent_before_var.get(), end_of_day=True)
                    if not dt:
                        raise ValueError("Неверный формат даты 'отправлено до'")
                    filters['sent_before'] = dt
                if self.received_after_var.get().strip():
                    dt = parse_datetime(self.received_after_var.get(), end_of_day=False)
                    if not dt:
                        raise ValueError("Неверный формат даты 'получено после'")
                    filters['received_after'] = dt
                if self.received_before_var.get().strip():
                    dt = parse_datetime(self.received_before_var.get(), end_of_day=True)
                    if not dt:
                        raise ValueError("Неверный формат даты 'получено до'")
                    filters['received_before'] = dt

                if self.sent_time_var.get().strip():
                    tr = parse_time_range(self.sent_time_var.get())
                    if not tr:
                        raise ValueError("Неверный формат временного диапазона отправки")
                    filters['sent_time_range'] = tr
                if self.received_time_var.get().strip():
                    tr = parse_time_range(self.received_time_var.get())
                    if not tr:
                        raise ValueError("Неверный формат временного диапазона получения")
                    filters['received_time_range'] = tr

                params['filters'] = filters

            elif mode == 'domains':
                if not self.domains_file_var.get().strip():
                    raise ValueError("Не указан файл с доменами.")
                with open(self.domains_file_var.get(), 'r', encoding='utf-8-sig') as f:
                    domains = [normalize_domain(line) for line in f if line.strip()]
                if not domains:
                    raise ValueError("Файл доменов пуст.")
                params['domains'] = domains
                dr = build_date_bounds(self.domains_date_after_var.get(), self.domains_date_before_var.get())
                if dr:
                    params['date_range'] = dr

            elif mode == 'emails':
                if not self.emails_file_var.get().strip():
                    raise ValueError("Не указан файл с email-адресами.")
                with open(self.emails_file_var.get(), 'r', encoding='utf-8-sig') as f:
                    emails = [normalize_email(line) for line in f if line.strip()]
                    emails = [e for e in emails if e]
                if not emails:
                    raise ValueError("Файл с email-адресами пуст.")
                params['emails'] = emails
                dr = build_date_bounds(self.emails_date_after_var.get(), self.emails_date_before_var.get())
                if dr:
                    params['date_range'] = dr

            else:  # phrases
                if not self.phrases_file_var.get().strip():
                    raise ValueError("Не указан файл с фразами.")
                with open(self.phrases_file_var.get(), 'r', encoding='utf-8-sig') as f:
                    phrases = [line.strip().lower() for line in f if line.strip()]
                if not phrases:
                    raise ValueError("Файл фраз пуст.")
                params['phrases'] = phrases
                dr = build_date_bounds(self.phrases_date_after_var.get(), self.phrases_date_before_var.get())
                if dr:
                    params['date_range'] = dr

        except Exception as e:
            messagebox.showerror("Ошибка в параметрах", str(e))
            return

        self.stop_event.clear()
        self.status_var.set("Инициализация поиска...")
        self.search_thread = SearchThread(params, self.log_queue, self.stop_event)
        self.search_thread.start()
        self.save_config(show_warning=False)

    def stop_search(self):
        if self.search_thread and self.search_thread.is_alive():
            self.stop_event.set()
            self.log("[СТОП] Получен сигнал остановки...")
            self.status_var.set("Остановка поиска...")
        else:
            messagebox.showinfo("Нет активного поиска", "В данный момент поиск не выполняется.")

    def on_closing(self):
        if self.search_thread and self.search_thread.is_alive():
            if messagebox.askyesno("Подтверждение", "Поиск ещё выполняется. Остановить и выйти?"):
                self.stop_event.set()
                self.search_thread.join(timeout=2)
                if self.search_thread.is_alive():
                    if not messagebox.askyesno(
                            "Поток не завершился",
                            "Поток поиска не остановился за 2 секунды.\n"
                            "Принудительно закрыть окно? (Текущее письмо может быть потеряно.)"
                    ):
                        return
            else:
                return
        self.save_config(show_warning=False)
        self.destroy()

    def save_config(self, show_warning=True):
        config = {
            'mode': self.mode_var.get(),
            'source': normalize_path(self.source_var.get()),
            'output_dir': normalize_path(self.output_dir_var.get()),
            'sender': self.sender_var.get(),
            'recipient': self.recipient_var.get(),
            'sender_recipient_mode': self.sender_recipient_mode_var.get(),
            'subject': self.subject_var.get(),
            'body': self.body_var.get(),
            'sent_after': self.sent_after_var.get(),
            'sent_before': self.sent_before_var.get(),
            'received_after': self.received_after_var.get(),
            'received_before': self.received_before_var.get(),
            'sent_time': self.sent_time_var.get(),
            'received_time': self.received_time_var.get(),
            'domains_file': normalize_path(self.domains_file_var.get()),
            'emails_file': normalize_path(self.emails_file_var.get()),
            'phrases_file': normalize_path(self.phrases_file_var.get()),
            'domains_date_after': self.domains_date_after_var.get(),
            'domains_date_before': self.domains_date_before_var.get(),
            'emails_date_after': self.emails_date_after_var.get(),
            'emails_date_before': self.emails_date_before_var.get(),
            'phrases_date_after': self.phrases_date_after_var.get(),
            'phrases_date_before': self.phrases_date_before_var.get(),
            'verbose': self.verbose_var.get(),
            'deduplicate': self.deduplicate_var.get(),
        }
        config_path = self.get_config_path()
        try:
            with open(config_path, 'w', encoding='utf-8') as f:
                json.dump(config, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"Не удалось сохранить конфигурацию: {e}")
            if show_warning:
                try:
                    if self.winfo_exists():
                        messagebox.showwarning(
                            "Настройки",
                            f"Не удалось сохранить настройки в файл:\n{config_path}\n\n{e}"
                        )
                except Exception:
                    pass

    @staticmethod
    def _unpack_legacy_date_range(config, after_key, before_key, legacy_key, fallback_legacy=''):
        """Загружает пару дат (после, до) с поддержкой старого формата 'ДД-ММ-ГГГГ:ДД-ММ-ГГГГ'."""
        if after_key in config or before_key in config:
            return config.get(after_key, ''), config.get(before_key, '')
        legacy_val = (config.get(legacy_key) or fallback_legacy or '').strip()
        if ':' in legacy_val:
            parts = legacy_val.split(':', 1)
            return parts[0].strip(), parts[1].strip()
        return '', ''

    def load_config(self):
        config_path = self.get_config_path()
        if not os.path.exists(config_path):
            return
        try:
            with open(config_path, 'r', encoding='utf-8') as f:
                config = json.load(f)
            saved_mode = config.get('mode', 'standard')
            self.source_var.set(normalize_path(config.get('source', '')))
            self.output_dir_var.set(normalize_path(config.get('output_dir', '')))
            self.sender_var.set(config.get('sender', ''))
            self.recipient_var.set(config.get('recipient', ''))
            sr_mode = config.get('sender_recipient_mode', 'or')
            self.sender_recipient_mode_var.set(sr_mode if sr_mode in ('or', 'and') else 'or')
            self.subject_var.set(config.get('subject', ''))
            self.body_var.set(config.get('body', ''))
            self.sent_after_var.set(config.get('sent_after', ''))
            self.sent_before_var.set(config.get('sent_before', ''))
            self.received_after_var.set(config.get('received_after', ''))
            self.received_before_var.set(config.get('received_before', ''))
            self.sent_time_var.set(config.get('sent_time', ''))
            self.received_time_var.set(config.get('received_time', ''))
            self.domains_file_var.set(normalize_path(config.get('domains_file', '')))
            self.emails_file_var.set(normalize_path(config.get('emails_file', '')))
            self.phrases_file_var.set(normalize_path(config.get('phrases_file', '')))

            legacy_dr = config.get('date_range', '')
            d_after, d_before = self._unpack_legacy_date_range(
                config, 'domains_date_after', 'domains_date_before', 'domains_date_range', legacy_dr
            )
            e_after, e_before = self._unpack_legacy_date_range(
                config, 'emails_date_after', 'emails_date_before', 'emails_date_range', legacy_dr
            )
            p_after, p_before = self._unpack_legacy_date_range(
                config, 'phrases_date_after', 'phrases_date_before', 'phrases_date_range', legacy_dr
            )
            self.domains_date_after_var.set(d_after)
            self.domains_date_before_var.set(d_before)
            self.emails_date_after_var.set(e_after)
            self.emails_date_before_var.set(e_before)
            self.phrases_date_after_var.set(p_after)
            self.phrases_date_before_var.set(p_before)

            self.verbose_var.set(config.get('verbose', False))
            self.deduplicate_var.set(config.get('deduplicate', True))

            self._update_list_file_preview(self.domains_file_var, self.domains_info_var, "domains")
            self._update_list_file_preview(self.emails_file_var, self.emails_info_var, "emails")
            self._update_list_file_preview(self.phrases_file_var, self.phrases_info_var, "phrases")

            if saved_mode == 'standard':
                self.notebook.select(0)
            elif saved_mode == 'domains':
                self.notebook.select(1)
            elif saved_mode == 'emails':
                self.notebook.select(2)
            else:
                self.notebook.select(3)
            self.mode_var.set(saved_mode)
        except Exception as e:
            print(f"Не удалось загрузить конфигурацию: {e}")


if __name__ == "__main__":
    app = PSTSearchApp()
    app.mainloop()