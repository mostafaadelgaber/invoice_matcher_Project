#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Smart Invoice Auditor: accounting invoice matcher & multi-month review system.

Compares Excel / CSV files (SAP, e-invoice portal, custom Excel exports) with:
  * fixed schema detection (SAP 24 columns, e-invoice 22+ columns)
  * mandatory Sales / Purchases transaction type selection per file
  * filtering non-Valid e-invoice records into LOG without treating them as errors
  * independent extraction and comparison of additional financial columns
  * fuzzy Arabic party-name matching with a 65% similarity threshold
  * merging of exempt + taxable lines of one invoice
  * user-selectable comparison columns (unselected columns are ignored)
  * persistent review storage, Master Sheet across reviewed files, and Multi-Month Consolidated Reports
  * macOS-inspired UI: custom title bar, three fixed source tiles (SAP / e-invoice / dump),
    collapsible option sections, floating Log panel, green success toast
  * History drawer: reopen the Excel report and the original source files of every past comparison
  * Excel reports with LOG, Master Sheet, and Multi-Month sheets

Requirements:
    pip install customtkinter pandas openpyxl
    pip install xlrd          # only for legacy .xls files

Run:
    python invoice_matcher.py
"""

from __future__ import annotations

import difflib
import hashlib
import json
import os
import queue
import re
import subprocess
import sys
import tempfile
import threading
import traceback
import warnings
import zipfile
from collections import Counter, defaultdict, deque
from dataclasses import asdict, dataclass, field
from datetime import date, datetime, timedelta
from decimal import Context, Decimal, InvalidOperation, ROUND_HALF_UP
from functools import lru_cache
from pathlib import Path
from typing import Callable, Optional

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import tkinter as tk
from tkinter import filedialog, messagebox

try:
    import customtkinter as ctk
except ImportError:
    ctk = None


# =============================================================================
# 1) Constants, settings and fixed accounting schemas
# =============================================================================

APP_TITLE = "invoice matcher"
APP_SUBTITLE = "أداة مطابقة الفواتير"
FOOTER_TEXT = "Version 0.9_11122026  |  mostafaadel"

SOURCE_TYPES = ["SAP", "الفاتورة الإلكترونية", "إكسل التفريغ"]
SOURCE_SAP, SOURCE_EINV, SOURCE_DUMP = SOURCE_TYPES
TRANSACTION_TYPES = ["بيع (Sales)", "شراء (Purchases)"]
PARTY_SIMILARITY_THRESHOLD = 0.65

# Unified standard column names used inside the report
COL_DATE = "التاريخ"
COL_INVOICE = "رقم الفاتورة"
COL_PARTY = "اسم العميل / المورد"
COL_TAX_ID = "رقم التسجيل"
COL_EXEMPT_NET = "إجمالي المعفي"
COL_TAXABLE_NET = "إجمالي الخاضع"
COL_NET = "المبلغ الصافي"
COL_WHT_DISCOUNT = "الخصم تحت حساب الضريبة"
COL_INVOICE_DISCOUNT = "خصم الفاتورة"
COL_EXTRA_DISCOUNT = "خصم إضافي"
COL_TABLE_TAX = "ضريبة الجدول النسبية"
COL_OTHER_FEES = "الرسوم الأخرى"
COL_VAT = "الضريبة"
COL_TOTAL = "الإجمالي"
COL_DOC_TYPE = "نوع المستند"
COL_STATUS = "الحالة"
COL_CURRENCY = "العملة"
COL_ITEMS = "الأصناف"
COL_MONTH = "الشهر"

EXTRA_FINANCIAL_COLUMNS = [
    COL_WHT_DISCOUNT,
    COL_INVOICE_DISCOUNT,
    COL_EXTRA_DISCOUNT,
    COL_TABLE_TAX,
    COL_OTHER_FEES,
]

# Columns the user can choose to compare (also the report column order)
COMPARABLE_COLUMNS = [
    COL_DATE,
    COL_INVOICE,
    COL_PARTY,
    COL_TAX_ID,
    COL_NET,
    COL_WHT_DISCOUNT,
    COL_INVOICE_DISCOUNT,
    COL_EXTRA_DISCOUNT,
    COL_TABLE_TAX,
    COL_OTHER_FEES,
    COL_VAT,
    COL_TOTAL,
]

REPORT_SOURCE_COL = "المصدر"
REPORT_NOTE_COL = "شرح الحالة والاختلاف"

SHEET_DETAILS = "تفاصيل الاختلافات والتكرار"
SHEET_SUMMARY = "ملخص الإحصائيات"
SHEET_MATCHED = "الفواتير المطابقة (100%)"
SHEET_MASTER = "الشيت المجمع"
SHEET_MULTIMONTH = "التقرير المجمع للشهور"
SHEET_LOG = "LOG"

SCHEMA_SAP = "قالب SAP الثابت"
SCHEMA_EINV = "قالب الفاتورة الإلكترونية الثابت"

STRICT_COLUMNS = frozenset({COL_DATE, COL_INVOICE, COL_TAX_ID})
AMOUNT_COLUMNS = frozenset({
    COL_EXEMPT_NET,
    COL_TAXABLE_NET,
    COL_NET,
    COL_WHT_DISCOUNT,
    COL_INVOICE_DISCOUNT,
    COL_EXTRA_DISCOUNT,
    COL_TABLE_TAX,
    COL_OTHER_FEES,
    COL_VAT,
    COL_TOTAL,
})
BLOCK_COLUMN_PRIORITY = (COL_INVOICE, COL_TAX_ID, COL_DATE)
VALID_STATUSES = ("valid", "صحيح", "معتمد")

RAW_PREFIX = "_raw_"
RAW_TAX_TYPE = RAW_PREFIX + "نوع الضريبة"
RAW_TAX_RATE = RAW_PREFIX + "فئة الضريبة"

MIN_PAIR_SCORE = 1.5
TEXT_SIMILARITY_THRESHOLD = 0.90
HEADER_SCAN_ROWS = 20

# Fixed SAP template (24 columns)
SAP_FIXED_HEADERS = [
    "نوع المستند", "نوع الضريبة", "نوع سلع الجدول", "رقم الفاتورة", "اسم العميل",
    "رقم التسجيل الضريبي للعميل", "رقم الملف الضريبي للعميل", "العنوان", "الرقم القومي",
    "رقم الموبيل", "تاريخ الفاتورة", "إسم المنتج", "كود المنتج", "نوع البيان",
    "نوع السلعة", "وحدة قياس المنتج", "سعر الوحدة", "فئة الضريبة", "كمية المنتج",
    "المبلغ الإجمالي", "قيمة الخصم", "المبلغ الصافي", "قيمة الضريبة", "إجمالي",
]

# Fixed e-invoice template (22+ columns including additional financial columns)
EINV_FIXED_HEADERS = [
    "مسلسل", "تفاصيل", "نوع المستند", "نسخة المستند", "الحالة",
    "تاريخ الإصدار", "تاريخ التقديم", "عملة الفاتورة", "قيمة الفاتورة",
    "ضريبة القيمة المضافة", "إجمالى الفاتورة", "الرقم الداخلى", "الرقم الإلكترونى",
    "الرقم الضريبى للبائع", "إسم البائع", "عنوان البائع",
    "الرقم الضريبى للمشترى", "إسم المشترى", "عنوان المشترى",
    "مرجع طلب الشراء", "مرجع طلب المبيعات", "الرابط الخارجى",
    "الخصم تحت حساب الضريبة", "خصم الفاتورة", "خصم إضافي",
    "ضريبة الجدول النسبية", "الرسوم الأخرى",
]

SAP_COLUMN_MAP = {
    "رقم الفاتورة": COL_INVOICE,
    "تاريخ الفاتورة": COL_DATE,
    "اسم العميل": COL_PARTY,
    "رقم التسجيل الضريبي للعميل": COL_TAX_ID,
    "المبلغ الصافي": COL_NET,
    "قيمة الضريبة": COL_VAT,
    "إجمالي": COL_TOTAL,
    "نوع المستند": COL_DOC_TYPE,
    "إسم المنتج": COL_ITEMS,
    "الخصم تحت حساب الضريبة": COL_WHT_DISCOUNT,
    "خصم الفاتورة": COL_INVOICE_DISCOUNT,
    "خصم إضافي": COL_EXTRA_DISCOUNT,
    "ضريبة الجدول النسبية": COL_TABLE_TAX,
    "الرسوم الأخرى": COL_OTHER_FEES,
}

SAP_META_COLUMNS = {
    "نوع الضريبة", "نوع سلع الجدول", "رقم الملف الضريبي للعميل", "العنوان",
    "الرقم القومي", "رقم الموبيل", "كود المنتج", "نوع البيان", "نوع السلعة",
    "وحدة قياس المنتج", "سعر الوحدة", "فئة الضريبة", "كمية المنتج",
    "المبلغ الإجمالي", "قيمة الخصم",
}

SAP_RAW_EXTRAS = ("نوع الضريبة", "فئة الضريبة", "المبلغ الإجمالي", "قيمة الخصم")

EINV_META_COLUMNS = {
    "مسلسل", "نسخة المستند", "تاريخ التقديم", "الرقم الإلكترونى",
    "الرقم الضريبى للبائع", "إسم البائع", "عنوان البائع",
    "الرقم الضريبى للمشترى", "إسم المشترى", "عنوان المشترى",
    "مرجع طلب الشراء", "مرجع طلب المبيعات", "الرابط الخارجى",
}

ACCOUNTING_SYNONYMS: dict[str, list[str]] = {
    COL_DATE: [
        "تاريخ", "التاريخ", "تاريخ الفاتورة", "تاريخ المستند", "تاريخ الإصدار", "تاريخ التقديم",
        "date", "inv date", "posting date", "doc date", "issue date", "submission date",
    ],
    COL_INVOICE: [
        "فاتوره", "الفاتوره", "فاتورة", "الفاتورة", "رقم الفاتورة", "رقم الفاتوره",
        "رقم المستند", "رقم فاتورة المورد", "رقم المستند (رقم فاتورة المورد)", "الرقم الداخلي",
        "الرقم الداخلى", "رقم الإيصال", "invoice", "invoice no", "inv no",
        "doc no", "document", "internal id", "internalid",
    ],
    COL_TAX_ID: [
        "تسجيل", "رقم التسجيل", "التسجيل الضريبي", "رقم التسجيل الضريبي", "رقم التسجيل الضريبي للعميل",
        "البطاقة الضريبية", "رقم تسجيل البائع", "رقم تسجيل المشتري", "الرقم الضريبى للمشترى",
        "الرقم الضريبى للبائع", "الرقم الضريبي", "الرقم الضريبى",
        "tax id", "vat reg", "vat no", "reg no", "tin", "registration",
    ],
    COL_NET: [
        "المبلغ الصافي", "قيمة الفاتورة", "صافي القيمة", "صافي", "القيمة بعد الخصم", "القيمه بعد الخصم",
        "صافي المبلغ", "net", "net amount", "subtotal",
    ],
    COL_WHT_DISCOUNT: [
        "الخصم تحت حساب الضريبة", "خصم تحت حساب الضريبة", "تحت حساب الضريبة",
        "ضريبة الخصم", "خصم المنبع", "خصم ارباح تجارية وصناعية", "خصم أرباح تجارية وصناعية",
        "sum of ا ت ص", "ا ت ص", "ا.ت.ص", "أ.ت.ص", "أ ت ص", "withholding tax", "wht",
    ],
    COL_INVOICE_DISCOUNT: [
        "خصم الفاتورة", "الخصم التجاري", "خصم تجاري", "invoice discount", "trade discount",
    ],
    COL_EXTRA_DISCOUNT: [
        "خصم إضافي", "خصم اضافي", "الخصم الإضافي", "الخصم الاضافي", "extra discount", "additional discount",
    ],
    COL_TABLE_TAX: [
        "ضريبة الجدول النسبية", "ضريبة الجدول", "ضريبة جدول", "سلع الجدول", "table tax", "schedule tax",
    ],
    COL_OTHER_FEES: [
        "الرسوم الأخرى", "الرسوم الاخرى", "رسوم أخرى", "رسوم اخرى", "مصاريف أخرى", "مصاريف اخرى",
        "other charges", "other fees",
    ],
    COL_VAT: [
        "ضريبة", "الضريبة", "ضريبه", "الضريبه", "ضريبة القيمة المضافة", "قيمة الضريبة",
        "إجمالي الضريبة", "ض.ق.م", "ض ق م", "ض.ق.م.", "ضريبة ق.م", "vat", "tax", "vat amount",
        "tax amount", "total tax",
    ],
    COL_TOTAL: [
        "اجمالي", "الإجمالي", "لاجمالي", "الاجمالي", "إجمالي الفاتورة", "إجمالى الفاتورة",
        "الإجمالي الكلي", "إجمالي", "إجمالى", "الإجمالى", "اجمالي القيمة", "إجمالي المبيعات",
        "المبلغ", "total", "amount", "gross", "total amount", "grand total",
    ],
    COL_PARTY: [
        "العميل", "اسم العميل", "المورد", "اسم المورد", "الشركة", "اسم البائع", "إسم البائع",
        "اسم المشترى", "إسم المشترى", "اسم المشتري", "الاسم", "العميل / المورد", "العميل/المورد",
        "customer", "vendor", "client", "name", "vendor/customer", "issuer name", "receiver name",
    ],
    COL_MONTH: ["الشهر", "month"],
    COL_DOC_TYPE: ["نوع المستند", "document type", "doc type"],
    COL_STATUS: ["الحالة", "status"],
    COL_CURRENCY: ["عملة الفاتورة", "العملة", "currency"],
    COL_ITEMS: ["إسم المنتج", "اسم المنتج", "اسم الصنف", "الصنف", "المنتج", "البيان", "item name", "description"],
}

HEADER_KEYWORDS = (
    "فاتور", "تاريخ", "التاريخ", "تسجيل", "ضريب", "اجمال", "داخلي", "اصدار",
    "مستند", "منتج", "صافي", "خصم", "رسوم", "invoice", "date", "vat", "total", "internal",
)


# =============================================================================
# 2) Text, number and date helpers
# =============================================================================

_DIGIT_TRANSLATION = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "0123456789" * 2)
_LETTER_TRANSLATION = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ة": "ه", "ى": "ي"})
_DIACRITICS_RE = re.compile("[\u064B-\u065F\u0670\u0640]")
_PUNCTUATION_RE = re.compile(r"[^\w\s]", flags=re.UNICODE)
_ILLEGAL_XML_RE = re.compile(r"[\000-\010\013\014\016-\037]")
_NUMBER_RE = re.compile(r"^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$")
_THOUSANDS_RE = re.compile(r"^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$")
_ISO_DATE_RE = re.compile(r"^\s*(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})")
_PERIOD_RE = re.compile(r"^(20\d{2})[-/](0[1-9]|1[0-2])$")

_DECIMAL_CONTEXT = Context(prec=60)
_TWO_PLACES = Decimal("0.01")
_ZERO = Decimal("0")
_EXCEL_EPOCH = datetime(1899, 12, 30)


def _is_blank(value: object) -> bool:
    if value is None:
        return True
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


@lru_cache(maxsize=100_000)
def _normalize_text_cached(text: str) -> str:
    result = text.translate(_DIGIT_TRANSLATION).strip().lower()
    result = _DIACRITICS_RE.sub("", result)
    result = result.translate(_LETTER_TRANSLATION)
    return " ".join(result.split())


def normalize_arabic_text(text: object) -> str:
    if _is_blank(text):
        return ""
    return _normalize_text_cached(str(text))


@lru_cache(maxsize=100_000)
def _normalize_party_cached(text: str) -> str:
    cleaned = _normalize_text_cached(text)
    cleaned = _PUNCTUATION_RE.sub(" ", cleaned)
    return " ".join(cleaned.split())


def normalize_party_name(text: object) -> str:
    if _is_blank(text):
        return ""
    return _normalize_party_cached(str(text))


def party_similarity_ratio(name_a: str, name_b: str) -> float:
    na, nb = normalize_party_name(name_a), normalize_party_name(name_b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    return difflib.SequenceMatcher(None, na, nb, autojunk=False).ratio()


def party_similarity_percent(name_a: str, name_b: str) -> float:
    return round(party_similarity_ratio(name_a, name_b) * 100.0, 1)


@lru_cache(maxsize=200_000)
def parse_decimal(text: str) -> Optional[Decimal]:
    cleaned = text.translate(_DIGIT_TRANSLATION).replace("٫", ".").replace("٬", ",").strip()
    if cleaned.startswith("(") and cleaned.endswith(")") and len(cleaned) > 2:
        cleaned = "-" + cleaned[1:-1].strip()
    if not cleaned:
        return None
    if _THOUSANDS_RE.match(cleaned):
        cleaned = cleaned.replace(",", "")
    if not _NUMBER_RE.match(cleaned):
        return None
    try:
        number = Decimal(cleaned)
    except InvalidOperation:
        return None
    return number if number.is_finite() else None


def to_decimal(value: object) -> Decimal:
    if _is_blank(value):
        return _ZERO
    if isinstance(value, Decimal):
        return value if value.is_finite() else _ZERO
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            number = Decimal(str(value))
            return number if number.is_finite() else _ZERO
        except InvalidOperation:
            return _ZERO
    parsed = parse_decimal(str(value))
    return parsed if parsed is not None else _ZERO


def format_decimal(number: Decimal) -> str:
    try:
        rounded = number.quantize(_TWO_PLACES, rounding=ROUND_HALF_UP, context=_DECIMAL_CONTEXT)
    except InvalidOperation:
        return "0"
    text = f"{rounded:f}"
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return "0" if text in ("", "-0") else text


def normalize_cell(value: object, *, strip_id_separators: bool = False) -> str:
    if _is_blank(value):
        return ""
    text = _ILLEGAL_XML_RE.sub("", " ".join(str(value).split()))
    if strip_id_separators:
        text = text.replace("-", "").replace(" ", "")
    number = parse_decimal(text)
    if number is not None:
        return format_decimal(number)
    return text


def normalize_invoice_id(value: object) -> str:
    """Normalize an invoice number (whitespace, digits, trailing '.0')."""
    if _is_blank(value):
        return ""
    text = _ILLEGAL_XML_RE.sub("", " ".join(str(value).split())).translate(_DIGIT_TRANSLATION)
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text.strip()


def normalize_period(period_text: str, fallback_dates: Optional[list[str]] = None) -> str:
    cleaned = (period_text or "").translate(_DIGIT_TRANSLATION).strip().replace("/", "-")
    match = _PERIOD_RE.match(cleaned)
    if match:
        return f"{match.group(1)}-{match.group(2)}"
    if fallback_dates:
        periods = [d[:7] for d in fallback_dates if isinstance(d, str) and len(d) >= 7 and _PERIOD_RE.match(d[:7])]
        if periods:
            return Counter(periods).most_common(1)[0][0]
    return datetime.now().strftime("%Y-%m")


def _date_from_number(number: float) -> Optional[str]:
    if number.is_integer() and 19000101 <= number <= 21001231:
        try:
            return datetime.strptime(str(int(number)), "%Y%m%d").strftime("%Y-%m-%d")
        except ValueError:
            return None
    if 20000 <= number <= 80000:
        try:
            return (_EXCEL_EPOCH + timedelta(days=number)).strftime("%Y-%m-%d")
        except (OverflowError, ValueError):
            return None
    return None


@lru_cache(maxsize=50_000)
def _normalize_date_text(text: str) -> str:
    if not text:
        return ""
    text = text.translate(_DIGIT_TRANSLATION)
    number = parse_decimal(text)
    if number is not None:
        return _date_from_number(float(number)) or text
    match = _ISO_DATE_RE.match(text)
    if match:
        try:
            return date(int(match[1]), int(match[2]), int(match[3])).isoformat()
        except ValueError:
            pass
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        parsed = pd.to_datetime(text, dayfirst=True, errors="coerce")
    if pd.isna(parsed):
        return text
    return parsed.strftime("%Y-%m-%d")


def normalize_date(value: object) -> str:
    if _is_blank(value):
        return ""
    try:
        if isinstance(value, datetime):
            return value.strftime("%Y-%m-%d")
        if isinstance(value, date):
            return value.isoformat()
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return _date_from_number(float(value)) or normalize_cell(value)
    except (ValueError, OverflowError):
        pass
    return _normalize_date_text(" ".join(str(value).split()))


def _build_synonym_index() -> list[tuple[str, str, Optional[re.Pattern]]]:
    index = []
    for standard_name, synonyms in ACCOUNTING_SYNONYMS.items():
        for synonym in synonyms:
            normalized = normalize_arabic_text(synonym)
            pattern = (
                re.compile(rf"(?<![a-z0-9]){re.escape(normalized)}(?![a-z0-9])")
                if synonym.isascii() else None
            )
            index.append((standard_name, normalized, pattern))
    return index


_SYNONYM_INDEX = sorted(_build_synonym_index(), key=lambda item: -len(item[1]))
_EXACT_SYNONYMS: dict[str, str] = {}
for _std, _syn, _pattern in _SYNONYM_INDEX:
    _EXACT_SYNONYMS.setdefault(_syn, _std)


@lru_cache(maxsize=4096)
def map_to_standard_column(column_name: str) -> tuple[str, bool]:
    """Return (standard name, recognized?) for a raw column header."""
    cleaned = " ".join(str(column_name).split())
    normalized = normalize_arabic_text(cleaned)

    exact = _EXACT_SYNONYMS.get(normalized)
    if exact:
        return exact, True

    for standard_name, synonym, pattern in _SYNONYM_INDEX:
        if pattern is not None:
            if pattern.search(normalized):
                return standard_name, True
        elif synonym in normalized:
            return standard_name, True

    best_name, best_ratio = cleaned, 0.0
    for standard_name, synonym, _pattern in _SYNONYM_INDEX:
        matcher = difflib.SequenceMatcher(None, normalized, synonym)
        if matcher.real_quick_ratio() > 0.82 and matcher.quick_ratio() > 0.82:
            ratio = matcher.ratio()
            if ratio > 0.82 and ratio > best_ratio:
                best_ratio, best_name = ratio, standard_name
    return best_name, best_ratio > 0.82


# =============================================================================
# 3) File loading (Excel & CSV) and schema detection
# =============================================================================

class ComparisonError(Exception):
    """Expected error with a user-friendly message."""


@dataclass
class LoadedSource:
    path: Path
    source_type: str
    transaction_type: str
    schema_detected: str
    sheets_read: list[str]
    raw_row_count: int
    raw_columns: list[str]
    mapped_columns: dict[str, str]
    unknown_columns: list[str]
    frame: pd.DataFrame


def _detect_header_row(raw: pd.DataFrame) -> tuple[int, bool]:
    for position in range(min(HEADER_SCAN_ROWS, len(raw))):
        values = [str(v) for v in raw.iloc[position].tolist() if not _is_blank(v)]
        row_text = normalize_arabic_text(" ".join(values))
        if sum(1 for keyword in HEADER_KEYWORDS if keyword in row_text) >= 2:
            return position, True
    return 0, False


def _read_csv_with_fallback(path: Path) -> pd.DataFrame:
    for encoding in ("utf-8-sig", "utf-8", "cp1256", "windows-1256", "latin1"):
        try:
            return pd.read_csv(path, header=None, dtype=object, encoding=encoding)
        except UnicodeDecodeError:
            continue
    raise ComparisonError(f"تعذرت قراءة ترميز ملف CSV «{path.name}».")


def _read_xlsx_streaming(path: Path) -> tuple[Optional[pd.DataFrame], int, list[str]]:
    """Stream .xlsx rows with openpyxl read_only mode to reduce memory usage."""
    sheets_read: list[str] = []
    fallback: Optional[tuple[pd.DataFrame, int]] = None
    wb = None
    try:
        wb = load_workbook(filename=path, read_only=True, data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows_buf: list[list[object]] = []
            max_cols = 0
            for r_idx, row_vals in enumerate(ws.iter_rows(values_only=True)):
                if r_idx > 250_000:
                    break
                row_list = list(row_vals)
                if any(v is not None and str(v).strip() != "" for v in row_list):
                    rows_buf.append(row_list)
                    if len(row_list) > max_cols:
                        max_cols = len(row_list)
            if not rows_buf or max_cols == 0:
                continue
            padded = [r + [None] * (max_cols - len(r)) for r in rows_buf]
            raw_sheet = pd.DataFrame(padded).dropna(how="all").dropna(axis=1, how="all")
            if raw_sheet.empty:
                continue
            sheets_read.append(sheet_name)
            raw_sheet = raw_sheet.reset_index(drop=True)
            raw_sheet.columns = range(raw_sheet.shape[1])
            sheet_header_row, found = _detect_header_row(raw_sheet)
            if found:
                return raw_sheet, sheet_header_row, sheets_read
            if fallback is None:
                fallback = (raw_sheet, sheet_header_row)
    except Exception:
        return None, 0, sheets_read
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass

    if fallback is not None:
        return fallback[0], fallback[1], sheets_read
    return None, 0, sheets_read


def _identify_schema(headers: list[str], user_hint: str) -> str:
    norm_headers = {normalize_arabic_text(h) for h in headers if h}
    sap_hits = sum(1 for h in SAP_FIXED_HEADERS if normalize_arabic_text(h) in norm_headers)
    einv_hits = sum(1 for h in EINV_FIXED_HEADERS if normalize_arabic_text(h) in norm_headers)
    internal_id = normalize_arabic_text("الرقم الداخلى")
    electronic_id = normalize_arabic_text("الرقم الإلكترونى")
    if einv_hits >= 8 and (internal_id in norm_headers or electronic_id in norm_headers):
        return SCHEMA_EINV
    if (
        sap_hits >= 10
        and normalize_arabic_text("رقم الفاتورة") in norm_headers
        and normalize_arabic_text("المبلغ الصافي") in norm_headers
    ):
        return SCHEMA_SAP
    return f"هيكل عام ({user_hint})"


def _find_column(df: pd.DataFrame, header: str) -> Optional[str]:
    target = normalize_arabic_text(header)
    return next((c for c in df.columns if normalize_arabic_text(c) == target), None)


def _detect_einv_direction(df: pd.DataFrame, transaction_type: str = "") -> str:
    """Detect whether an e-invoice file is 'sales' or 'purchases'."""
    tx_norm = normalize_arabic_text(transaction_type)
    if "شراء" in tx_norm or "purchase" in tx_norm:
        return "purchases"
    if "بيع" in tx_norm or "sale" in tx_norm:
        return "sales"

    seller_col = _find_column(df, "الرقم الضريبى للبائع")
    buyer_col = _find_column(df, "الرقم الضريبى للمشترى")
    if not seller_col or not buyer_col:
        return "sales"
    sellers = [normalize_cell(v, strip_id_separators=True) for v in df[seller_col] if not _is_blank(v)]
    buyers = [normalize_cell(v, strip_id_separators=True) for v in df[buyer_col] if not _is_blank(v)]
    top_seller = Counter(sellers).most_common(1)[0][1] if sellers else 0
    top_buyer = Counter(buyers).most_common(1)[0][1] if buyers else 0
    return "sales" if top_seller >= top_buyer else "purchases"


def _map_fixed_schema(
    raw_df: pd.DataFrame,
    column_map: dict[str, str],
    meta_columns: set[str],
    meta_label: str,
) -> tuple[dict[str, pd.Series], dict[str, str], list[str]]:
    standardized: dict[str, pd.Series] = {}
    mapped: dict[str, str] = {}
    unknown: list[str] = []
    norm_map = {normalize_arabic_text(k): v for k, v in column_map.items()}
    norm_meta = {normalize_arabic_text(m) for m in meta_columns}
    for orig_col in raw_df.columns:
        norm = normalize_arabic_text(orig_col)
        std = norm_map.get(norm)
        if not std:
            syn_std, recognized = map_to_standard_column(orig_col)
            if recognized and syn_std in EXTRA_FINANCIAL_COLUMNS:
                std = syn_std
        if std:
            mapped[orig_col] = std
            standardized.setdefault(std, raw_df[orig_col])
        elif norm in norm_meta:
            mapped[orig_col] = f"{meta_label} ({orig_col})"
        else:
            unknown.append(orig_col)
    return standardized, mapped, unknown


def load_invoice_file(
    path: Path,
    user_source_type: str,
    transaction_type: str = "",
) -> LoadedSource:
    if not path.exists() or not path.is_file():
        raise ComparisonError(f"الملف «{path.name}» غير موجود أو لا يمكن الوصول إليه.")
    if path.stat().st_size == 0:
        raise ComparisonError(f"الملف «{path.name}» فارغ (حجمه 0 بايت).")

    sheets_read: list[str] = []
    raw: Optional[pd.DataFrame] = None
    header_row = 0

    if path.suffix.lower() == ".csv":
        raw = _read_csv_with_fallback(path)
        raw = raw.dropna(how="all").dropna(axis=1, how="all")
        if raw.empty:
            raise ComparisonError(f"ملف CSV «{path.name}» فارغ.")
        raw = raw.reset_index(drop=True)
        raw.columns = range(raw.shape[1])
        header_row, _ = _detect_header_row(raw)
        sheets_read.append("CSV_Data")
    elif path.suffix.lower() == ".xlsx":
        raw, header_row, sheets_read = _read_xlsx_streaming(path)

    if raw is None:
        fallback: Optional[tuple[pd.DataFrame, int]] = None
        sheets_read = []
        try:
            with pd.ExcelFile(path) as workbook:
                for sheet_name in workbook.sheet_names:
                    raw_sheet = workbook.parse(sheet_name, header=None, dtype=object)
                    raw_sheet = raw_sheet.dropna(how="all").dropna(axis=1, how="all")
                    if raw_sheet.empty:
                        continue
                    sheets_read.append(sheet_name)
                    raw_sheet = raw_sheet.reset_index(drop=True)
                    raw_sheet.columns = range(raw_sheet.shape[1])
                    sheet_header_row, found = _detect_header_row(raw_sheet)
                    if found:
                        raw, header_row = raw_sheet, sheet_header_row
                        break
                    if fallback is None:
                        fallback = (raw_sheet, sheet_header_row)
        except Exception as exc:
            raise ComparisonError(f"تعذرت قراءة ملف Excel «{path.name}»؛ قد يكون تالفاً أو محمياً.") from exc
        if raw is None:
            if fallback is None:
                raise ComparisonError(f"الملف «{path.name}» فارغ ولا يحتوي على بيانات.")
            raw, header_row = fallback

    if header_row >= len(raw):
        raise ComparisonError(f"صف العناوين خارج نطاق البيانات في الملف «{path.name}».")

    headers_raw = raw.iloc[header_row].tolist()
    body = raw.iloc[header_row + 1:].reset_index(drop=True)

    col_series: dict[str, pd.Series] = {}
    clean_headers: list[str] = []
    for pos, header in enumerate(headers_raw):
        if pos >= body.shape[1]:
            continue
        name = "" if _is_blank(header) else " ".join(str(header).split())
        if not name:
            continue
        clean_headers.append(name)
        if name not in col_series:
            col_series[name] = body.iloc[:, pos]

    if not col_series:
        raise ComparisonError(f"لم يتم العثور على عناوين أعمدة واضحة في «{path.name}».")

    raw_df = pd.DataFrame(col_series).dropna(how="all").reset_index(drop=True)
    if raw_df.empty:
        raise ComparisonError(f"الملف «{path.name}» لا يحتوي على صفوف بيانات تحت العناوين.")

    schema_detected = _identify_schema(clean_headers, user_source_type)
    mapped_columns: dict[str, str] = {}
    unknown_columns: list[str] = []
    standardized_data: dict[str, pd.Series] = {}

    if schema_detected == SCHEMA_SAP:
        standardized_data, mapped_columns, unknown_columns = _map_fixed_schema(
            raw_df, SAP_COLUMN_MAP, SAP_META_COLUMNS, "بيان تفصيلي",
        )
        for extra in SAP_RAW_EXTRAS:
            col_match = _find_column(raw_df, extra)
            if col_match:
                standardized_data[f"{RAW_PREFIX}{extra}"] = raw_df[col_match]

    elif schema_detected == SCHEMA_EINV:
        direction = _detect_einv_direction(raw_df, transaction_type)
        is_sales = direction == "sales"
        party_source = "إسم المشترى" if is_sales else "إسم البائع"
        tax_source = "الرقم الضريبى للمشترى" if is_sales else "الرقم الضريبى للبائع"
        schema_detected += " (مبيعات)" if is_sales else " (مشتريات)"
        einv_map = {
            "الرقم الداخلى": COL_INVOICE,
            "تاريخ الإصدار": COL_DATE,
            party_source: COL_PARTY,
            tax_source: COL_TAX_ID,
            "قيمة الفاتورة": COL_NET,
            "ضريبة القيمة المضافة": COL_VAT,
            "إجمالى الفاتورة": COL_TOTAL,
            "نوع المستند": COL_DOC_TYPE,
            "الحالة": COL_STATUS,
            "عملة الفاتورة": COL_CURRENCY,
            "تفاصيل": COL_ITEMS,
            "الخصم تحت حساب الضريبة": COL_WHT_DISCOUNT,
            "خصم الفاتورة": COL_INVOICE_DISCOUNT,
            "خصم إضافي": COL_EXTRA_DISCOUNT,
            "ضريبة الجدول النسبية": COL_TABLE_TAX,
            "الرسوم الأخرى": COL_OTHER_FEES,
        }
        standardized_data, mapped_columns, unknown_columns = _map_fixed_schema(
            raw_df, einv_map, EINV_META_COLUMNS, "بيان مرجعي",
        )

    else:
        for orig_col in raw_df.columns:
            std_name, recognized = map_to_standard_column(orig_col)
            if recognized:
                mapped_columns[orig_col] = std_name
                standardized_data.setdefault(std_name, raw_df[orig_col])
            else:
                unknown_columns.append(orig_col)
                standardized_data.setdefault(orig_col, raw_df[orig_col])

    final_df = pd.DataFrame(standardized_data).reset_index(drop=True)
    key_cols = [c for c in (COL_INVOICE, COL_DATE, COL_PARTY) if c in final_df.columns]
    if key_cols:  # pivot "Grand Total" / empty trailer rows are not invoices
        no_key = pd.concat([final_df[c].map(_is_blank) for c in key_cols], axis=1).all(axis=1)
        final_df = final_df[~no_key].reset_index(drop=True)
    return LoadedSource(
        path=path,
        source_type=user_source_type,
        transaction_type=transaction_type,
        schema_detected=schema_detected,
        sheets_read=sheets_read,
        raw_row_count=len(raw_df),
        raw_columns=clean_headers,
        mapped_columns=mapped_columns,
        unknown_columns=unknown_columns,
        frame=final_df,
    )


# =============================================================================
# 4) Invoice merging engine and smart matching
# =============================================================================

@dataclass(frozen=True)
class ComparisonOptions:
    ignore_small_cent_differences: bool = True
    ignore_tax_id_separators: bool = True
    ignore_minor_text_typos: bool = True
    merge_exempt_and_taxable_lines: bool = True
    cents_tolerance: Decimal = Decimal("0.05")
    party_similarity_threshold: float = PARTY_SIMILARITY_THRESHOLD
    selected_columns: tuple[str, ...] = tuple(COMPARABLE_COLUMNS)


@dataclass
class RowStyle:
    kind: str                          # pair | single | dup
    group_id: int
    diff_columns: frozenset = frozenset()


@dataclass
class LogEntry:
    timestamp: str
    category: str
    details: str


@dataclass
class DifferenceItem:
    period: str
    company_name: str
    transaction_type: str
    invoice_no: str
    invoice_date: str
    party_name: str
    tax_id: str
    diff_type: str
    diff_value: float
    source: str
    note: str
    signature: str


@dataclass
class ComparisonResult:
    label_1: str
    label_2: str
    columns: list[str]
    report_rows: list[dict]
    row_styles: list[RowStyle]
    matched_rows: list[dict]
    logs: list[LogEntry] = field(default_factory=list)
    compared_columns: list[str] = field(default_factory=list)
    ignored_columns: list[str] = field(default_factory=list)
    total_rows_1: int = 0
    total_rows_2: int = 0
    excluded_1: int = 0
    excluded_2: int = 0
    merged_invoices_1: int = 0
    merged_invoices_2: int = 0
    duplicates_1: int = 0
    duplicates_2: int = 0
    unique_1: int = 0
    unique_2: int = 0
    modified_count: int = 0
    only_1_count: int = 0
    only_2_count: int = 0
    vat_difference: Decimal = Decimal("0")
    total_difference: Decimal = Decimal("0")
    error_counter: Counter = field(default_factory=Counter)
    detected_period: str = ""
    difference_items: list[DifferenceItem] = field(default_factory=list)

    @property
    def matched_count(self) -> int:
        return len(self.matched_rows)

    @property
    def duplicates_count(self) -> int:
        return self.duplicates_1 + self.duplicates_2

    @property
    def missing_count(self) -> int:
        return self.only_1_count + self.only_2_count

    @property
    def reviewed_invoices_count(self) -> int:
        return self.matched_count + self.modified_count + self.missing_count + self.duplicates_count

    @property
    def differences_total_count(self) -> int:
        return self.modified_count + self.missing_count + self.duplicates_count


def _is_similar_text(a: str, b: str, threshold: float = TEXT_SIMILARITY_THRESHOLD) -> bool:
    matcher = difflib.SequenceMatcher(None, a, b, autojunk=False)
    return (
        matcher.real_quick_ratio() >= threshold
        and matcher.quick_ratio() >= threshold
        and matcher.ratio() >= threshold
    )


def _item_similarity_score(item_a: str, item_b: str) -> float:
    na, nb = normalize_arabic_text(item_a), normalize_arabic_text(item_b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 100.0
    return round(difflib.SequenceMatcher(None, na, nb, autojunk=False).ratio() * 100, 1)


class CellComparator:
    def __init__(self, options: ComparisonOptions):
        self.options = options

    def equal(self, column: str, a: str, b: str) -> bool:
        if a == b:
            return True
        if column == COL_DATE:
            return False
        if column == COL_PARTY:
            if not a or not b:
                return False
            if normalize_party_name(a) == normalize_party_name(b):
                return True
            if self.options.ignore_minor_text_typos:
                return party_similarity_ratio(a, b) >= self.options.party_similarity_threshold
            return False
        is_strict = column in STRICT_COLUMNS
        number_a = None if is_strict else parse_decimal(a)
        number_b = None if is_strict else parse_decimal(b)
        if number_a is not None and number_b is not None:
            return (
                self.options.ignore_small_cent_differences
                and abs(number_a - number_b) <= self.options.cents_tolerance
            )
        if not self.options.ignore_minor_text_typos or not a or not b:
            return False
        norm_a, norm_b = normalize_arabic_text(a), normalize_arabic_text(b)
        if norm_a == norm_b:
            return True
        if is_strict or number_a is not None or number_b is not None:
            return False
        return len(norm_a) > 3 and _is_similar_text(norm_a, norm_b)


def _row_key(row: dict, columns: list[str]) -> tuple:
    return tuple(row.get(column, "") for column in columns)


class InvoiceComparer:
    def __init__(self, options: ComparisonOptions, progress: Callable[[str], None] = lambda _msg: None):
        self.options = options
        self.progress = progress
        self.comparator = CellComparator(options)
        self.logs: list[LogEntry] = []

    def _log(self, category: str, details: str) -> None:
        self.logs.append(LogEntry(
            timestamp=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            category=category,
            details=details,
        ))

    @staticmethod
    def _is_einvoice_source(source: LoadedSource) -> bool:
        return (
            source.schema_detected.startswith(SCHEMA_EINV)
            or normalize_arabic_text(source.source_type) == normalize_arabic_text("الفاتورة الإلكترونية")
        )

    def _build_raw_records(
        self,
        source: LoadedSource,
        label: str,
    ) -> tuple[list[dict], int]:
        df = source.frame
        strip_tax = self.options.ignore_tax_id_separators
        has_tax_type = RAW_TAX_TYPE in df.columns
        has_tax_rate = RAW_TAX_RATE in df.columns
        has_total = COL_TOTAL in df.columns
        has_status = COL_STATUS in df.columns
        is_einv = self._is_einvoice_source(source)

        records: list[dict] = []
        excluded_count = 0

        for idx, row in enumerate(df.to_dict("records"), start=1):
            inv_no = normalize_invoice_id(row.get(COL_INVOICE, ""))
            inv_date = normalize_date(row.get(COL_DATE, ""))
            party = normalize_cell(row.get(COL_PARTY, ""))
            tax_id = normalize_cell(row.get(COL_TAX_ID, ""), strip_id_separators=strip_tax)
            doc_type = normalize_cell(row.get(COL_DOC_TYPE, ""))
            status = normalize_cell(row.get(COL_STATUS, ""))
            currency = normalize_cell(row.get(COL_CURRENCY, ""))
            item_name = normalize_cell(row.get(COL_ITEMS, ""))

            net_val = to_decimal(row.get(COL_NET, 0))
            wht_val = to_decimal(row.get(COL_WHT_DISCOUNT, 0))
            inv_disc_val = to_decimal(row.get(COL_INVOICE_DISCOUNT, 0))
            extra_disc_val = to_decimal(row.get(COL_EXTRA_DISCOUNT, 0))
            table_tax_val = to_decimal(row.get(COL_TABLE_TAX, 0))
            other_fees_val = to_decimal(row.get(COL_OTHER_FEES, 0))
            vat_val = to_decimal(row.get(COL_VAT, 0))
            tot_val = to_decimal(row.get(COL_TOTAL, 0)) if has_total else net_val + vat_val

            if is_einv and has_status:
                if status.strip().lower() != "valid":
                    excluded_count += 1
                    display_inv = inv_no or f"صف #{idx}"
                    display_status = status if status else "غير محددة"
                    self._log(
                        "استبعاد فاتورة",
                        f"[{label}] تم استبعاد الفاتورة ({display_inv}) | الحالة: ({display_status}) | "
                        f"السبب: حالة الفاتورة ليست Valid (لن تُعد خطأ مطابقة)",
                    )
                    continue

            tax_type = normalize_arabic_text(row.get(RAW_TAX_TYPE, "")) if has_tax_type else ""
            rate_raw = row.get(RAW_TAX_RATE, None) if has_tax_rate else None
            tax_rate = Decimal("-1") if _is_blank(rate_raw) else to_decimal(rate_raw)
            is_exempt = vat_val == _ZERO and (
                "معف" in tax_type
                or "exempt" in tax_type
                or tax_rate == _ZERO
                or not has_tax_type
            )

            records.append({
                COL_DATE: inv_date,
                COL_INVOICE: inv_no,
                COL_PARTY: party,
                COL_TAX_ID: tax_id,
                COL_EXEMPT_NET: net_val if is_exempt else _ZERO,
                COL_TAXABLE_NET: _ZERO if is_exempt else net_val,
                COL_NET: net_val,
                COL_WHT_DISCOUNT: wht_val,
                COL_INVOICE_DISCOUNT: inv_disc_val,
                COL_EXTRA_DISCOUNT: extra_disc_val,
                COL_TABLE_TAX: table_tax_val,
                COL_OTHER_FEES: other_fees_val,
                COL_VAT: vat_val,
                COL_TOTAL: tot_val,
                "_doc_type": doc_type,
                "_status": status,
                "_currency": currency,
                "_items": [item_name] if item_name else [],
                "_line_count": 1,
                "_raw_signature": (
                    inv_no, inv_date, party, tax_id, format_decimal(net_val),
                    format_decimal(wht_val), format_decimal(inv_disc_val),
                    format_decimal(extra_disc_val), format_decimal(table_tax_val),
                    format_decimal(other_fees_val), format_decimal(vat_val),
                    format_decimal(tot_val), item_name,
                ),
            })
        return records, excluded_count

    def _prepare_invoices(
        self,
        source: LoadedSource,
        label: str,
    ) -> tuple[list[dict], list[dict], int, int]:
        raw_records, excluded_count = self._build_raw_records(source, label)

        if not self.options.merge_exempt_and_taxable_lines:
            seen: set[tuple] = set()
            unique_list: list[dict] = []
            dup_list: list[dict] = []
            for rec in raw_records:
                finalized = self._finalize_record(rec)
                invoice = rec[COL_INVOICE]
                if invoice and invoice in seen:
                    dup_list.append(finalized)
                else:
                    if invoice:
                        seen.add(invoice)
                    unique_list.append(finalized)
            return unique_list, dup_list, 0, excluded_count

        grouped: dict[tuple, list[dict]] = defaultdict(list)
        unkeyed: list[dict] = []
        for rec in raw_records:
            if not rec[COL_INVOICE]:
                unkeyed.append(rec)
                continue
            group_key = (rec[COL_INVOICE], rec[COL_DATE], normalize_party_name(rec[COL_PARTY]))
            grouped[group_key].append(rec)

        unique_invoices: list[dict] = []
        duplicate_invoices: list[dict] = []
        merged_count = 0

        for lines in grouped.values():
            if len(lines) == 1:
                unique_invoices.append(self._finalize_record(lines[0]))
                continue

            signatures = {ln["_raw_signature"] for ln in lines}
            if len(signatures) == 1:
                unique_invoices.append(self._finalize_record(lines[0]))
                for dup_line in lines[1:]:
                    duplicate_invoices.append(self._finalize_record(dup_line))
                self._log("تحذير تكرار", f"[{label}] الفاتورة ({lines[0][COL_INVOICE]}) مكررة حرفياً {len(lines)} مرات.")
                continue

            merged = dict(lines[0])
            for column in (
                COL_EXEMPT_NET,
                COL_TAXABLE_NET,
                COL_NET,
                COL_WHT_DISCOUNT,
                COL_INVOICE_DISCOUNT,
                COL_EXTRA_DISCOUNT,
                COL_TABLE_TAX,
                COL_OTHER_FEES,
                COL_VAT,
                COL_TOTAL,
            ):
                merged[column] = sum((ln[column] for ln in lines), _ZERO)
            merged["_line_count"] = len(lines)
            merged["_items"] = [item for ln in lines for item in ln["_items"]]
            if not merged[COL_TAX_ID]:
                merged[COL_TAX_ID] = next((ln[COL_TAX_ID] for ln in lines if ln[COL_TAX_ID]), "")
            merged_count += 1
            unique_invoices.append(self._finalize_record(merged))
            self._log(
                "دمج بنود فاتورة",
                f"[{label}] تم دمج {len(lines)} بنود للفاتورة ({merged[COL_INVOICE]}) | "
                f"معفي: {format_decimal(merged[COL_EXEMPT_NET])} | "
                f"خاضع: {format_decimal(merged[COL_TAXABLE_NET])} | "
                f"ضريبة: {format_decimal(merged[COL_VAT])} | "
                f"إجمالي: {format_decimal(merged[COL_TOTAL])}",
            )

        for rec in unkeyed:
            unique_invoices.append(self._finalize_record(rec))
        return unique_invoices, duplicate_invoices, merged_count, excluded_count

    @staticmethod
    def _finalize_record(rec: dict) -> dict:
        return {
            COL_DATE: rec[COL_DATE],
            COL_INVOICE: rec[COL_INVOICE],
            COL_PARTY: rec[COL_PARTY],
            COL_TAX_ID: rec[COL_TAX_ID],
            COL_EXEMPT_NET: format_decimal(rec[COL_EXEMPT_NET]),
            COL_TAXABLE_NET: format_decimal(rec[COL_TAXABLE_NET]),
            COL_NET: format_decimal(rec[COL_NET]),
            COL_WHT_DISCOUNT: format_decimal(rec[COL_WHT_DISCOUNT]),
            COL_INVOICE_DISCOUNT: format_decimal(rec[COL_INVOICE_DISCOUNT]),
            COL_EXTRA_DISCOUNT: format_decimal(rec[COL_EXTRA_DISCOUNT]),
            COL_TABLE_TAX: format_decimal(rec[COL_TABLE_TAX]),
            COL_OTHER_FEES: format_decimal(rec[COL_OTHER_FEES]),
            COL_VAT: format_decimal(rec[COL_VAT]),
            COL_TOTAL: format_decimal(rec[COL_TOTAL]),
            "_doc_type": rec["_doc_type"],
            "_status": rec["_status"],
            "_currency": rec["_currency"],
            "_items": rec["_items"],
            "_line_count": rec["_line_count"],
        }

    def _resolve_columns(self, src_1: LoadedSource, src_2: LoadedSource) -> tuple[list[str], list[str], list[str]]:
        selected = [c for c in COMPARABLE_COLUMNS if c in self.options.selected_columns]
        ignored = [c for c in COMPARABLE_COLUMNS if c not in self.options.selected_columns]
        if not selected:
            raise ComparisonError("لم يتم تحديد أي عمود للمقارنة. اختر عموداً واحداً على الأقل.")

        all_present_1 = set(src_1.frame.columns)
        all_present_2 = set(src_2.frame.columns)
        columns: list[str] = []
        missing: list[str] = []
        for c in selected:
            if c in all_present_1 and c in all_present_2:
                columns.append(c)
            elif c in EXTRA_FINANCIAL_COLUMNS and (c in all_present_1 or c in all_present_2):
                columns.append(c)
            else:
                missing.append(c)

        if not columns:
            raise ComparisonError(
                "الأعمدة التي حددتها غير موجودة في الملفين معاً.\n\n"
                f"الأعمدة المحددة: {', '.join(selected)}\n\n"
                f"أعمدة الملف الأول: {', '.join(src_1.raw_columns)}\n"
                f"أعمدة الملف الثاني: {', '.join(src_2.raw_columns)}"
            )
        return columns, ignored, missing

    def compare(
        self,
        path_1: Path,
        path_2: Path,
        label_1: str,
        label_2: str,
        tx_type_1: str = "",
        tx_type_2: str = "",
        company_name: str = "شركة غير محددة",
        period: str = "",
    ) -> ComparisonResult:
        self.logs.clear()
        tx_desc = f" | النوع: [{tx_type_1 or 'غير محدد'} ↔ {tx_type_2 or 'غير محدد'}]"
        self._log("بدء العملية", f"بدء مقارنة [{label_1}] مع [{label_2}]{tx_desc}")

        self.progress("جاري قراءة الملف الأول وتحليل هيكله...")
        src_1 = load_invoice_file(path_1, label_1, tx_type_1)
        self._log_source("1", path_1, src_1)

        self.progress("جاري قراءة الملف الثاني وتحليل هيكله...")
        src_2 = load_invoice_file(path_2, label_2, tx_type_2)
        self._log_source("2", path_2, src_2)

        columns, ignored, missing = self._resolve_columns(src_1, src_2)
        self._log("الأعمدة المقارَنة", ", ".join(columns))
        if ignored:
            self._log("الأعمدة المتجاهلة", ", ".join(ignored))
        if missing:
            self._log("تحذير أعمدة ناقصة", f"أعمدة محددة لكنها غير موجودة في الملفين وتم تجاهلها: {', '.join(missing)}")

        has_breakdown = any(
            col in src.frame.columns for src in (src_1, src_2) for col in (RAW_TAX_TYPE, RAW_TAX_RATE)
        )
        display_columns = list(columns)
        if has_breakdown and COL_NET in display_columns:
            net_idx = display_columns.index(COL_NET)
            display_columns[net_idx:net_idx] = [COL_EXEMPT_NET, COL_TAXABLE_NET]

        self.progress("جاري تجميع البنود المعفاة والخاضعة وتنظيف الفواتير...")
        rows_1, duplicates_1, merged_1, excluded_1 = self._prepare_invoices(src_1, label_1)
        rows_2, duplicates_2, merged_2, excluded_2 = self._prepare_invoices(src_2, label_2)

        candidate_dates = [r.get(COL_DATE, "") for r in (*rows_1, *rows_2) if r.get(COL_DATE)]
        resolved_period = normalize_period(period, candidate_dates)

        result = ComparisonResult(
            label_1=label_1,
            label_2=label_2,
            columns=display_columns,
            report_rows=[],
            row_styles=[],
            matched_rows=[],
            logs=self.logs,
            compared_columns=columns,
            ignored_columns=ignored + missing,
            total_rows_1=src_1.raw_row_count,
            total_rows_2=src_2.raw_row_count,
            excluded_1=excluded_1,
            excluded_2=excluded_2,
            merged_invoices_1=merged_1,
            merged_invoices_2=merged_2,
            duplicates_1=len(duplicates_1),
            duplicates_2=len(duplicates_2),
            unique_1=len(rows_1),
            unique_2=len(rows_2),
            detected_period=resolved_period,
        )

        self._log_status_and_currency(label_1, rows_1, is_einv=self._is_einvoice_source(src_1))
        self._log_status_and_currency(label_2, rows_2, is_einv=self._is_einvoice_source(src_2))

        compare_order = sorted(columns, key=lambda c: 0 if c in STRICT_COLUMNS else 1)
        invoice_col = COL_INVOICE if COL_INVOICE in columns else None
        block_col = next((c for c in BLOCK_COLUMN_PRIORITY if c in columns), None)

        # --- Stage 1: exact matches ---
        self.progress("جاري البحث عن الفواتير المتطابقة تماماً...")
        index_2: dict[tuple, deque] = defaultdict(deque)
        for j, row in enumerate(rows_2):
            index_2[_row_key(row, columns)].append(j)

        used_2: set[int] = set()
        matched: list[tuple[int, dict]] = []
        unmatched_1: list[int] = []
        for i, row in enumerate(rows_1):
            bucket = index_2.get(_row_key(row, columns))
            if bucket:
                j_match = bucket.popleft()
                used_2.add(j_match)
                matched.append((i, self._merge_display_amounts(row, rows_2[j_match])))
            else:
                unmatched_1.append(i)

        # --- Stage 1b: tolerant matches ---
        fuzzy_enabled = self.options.ignore_small_cent_differences or self.options.ignore_minor_text_typos
        if fuzzy_enabled and unmatched_1:
            self.progress("جاري تطبيق قواعد التسامح الذكي (القروش والإملاء وتشابه الأسماء)...")

            def block_key(row: dict) -> Optional[str]:
                if block_col and row.get(block_col):
                    return normalize_arabic_text(row[block_col])
                return None

            blocks: dict[Optional[str], list[int]] = defaultdict(list)
            for j, row in enumerate(rows_2):
                if j not in used_2:
                    blocks[block_key(row)].append(j)

            still_unmatched: list[int] = []
            for i in unmatched_1:
                row_1 = rows_1[i]
                for j in blocks.get(block_key(row_1), ()):
                    if j in used_2:
                        continue
                    row_2 = rows_2[j]
                    if all(self.comparator.equal(c, row_1.get(c, ""), row_2.get(c, "")) for c in compare_order):
                        used_2.add(j)
                        matched.append((i, self._merge_display_amounts(row_1, row_2)))
                        break
                else:
                    still_unmatched.append(i)
            unmatched_1 = still_unmatched

        matched.sort(key=lambda item: item[0])
        result.matched_rows = [row for _, row in matched]

        # --- Stage 2: analyse different / missing invoices ---
        self.progress("جاري تحليل الفواتير المختلفة والناقصة...")
        remaining_2 = [j for j in range(len(rows_2)) if j not in used_2]
        typos_on = self.options.ignore_minor_text_typos

        def index_key(column: str, value: str) -> tuple[str, str]:
            if column == COL_PARTY:
                return column, normalize_party_name(value)
            return column, (normalize_arabic_text(value) if typos_on else value)

        value_index: dict[tuple, list[int]] = defaultdict(list)
        for j in remaining_2:
            for column in columns:
                value = rows_2[j].get(column, "")
                if value and value != "0":
                    value_index[index_key(column, value)].append(j)

        min_score = min(MIN_PAIR_SCORE, float(len(columns)))
        pairs: list[tuple] = []
        paired_2: set[int] = set()
        late_matched: list[dict] = []

        for i in unmatched_1:
            row_1 = rows_1[i]
            candidates: set[int] = set()
            for column in columns:
                value = row_1.get(column, "")
                if value and value != "0":
                    candidates.update(value_index.get(index_key(column, value), ()))

            best_j, best_score = None, 0.0
            for j in sorted(candidates):
                if j in paired_2:
                    continue
                row_2 = rows_2[j]
                score = float(sum(
                    1 for c in columns
                    if row_1.get(c, "") != "" and self.comparator.equal(c, row_1.get(c, ""), row_2.get(c, ""))
                ))
                if invoice_col and row_1.get(invoice_col, "") != "" and row_1.get(invoice_col, "") == row_2.get(invoice_col, ""):
                    score += 2.0
                if score > best_score:
                    best_score, best_j = score, j

            if best_j is not None and best_score >= min_score:
                paired_2.add(best_j)
                row_2 = rows_2[best_j]
                diff_columns = [c for c in columns if not self.comparator.equal(c, row_1.get(c, ""), row_2.get(c, ""))]
                if not diff_columns:
                    late_matched.append(self._merge_display_amounts(row_1, row_2))
                    continue

                details = []
                numeric_diff_sum = _ZERO
                for column in diff_columns:
                    result.error_counter[column] += 1
                    val_1 = row_1.get(column, "")
                    val_2 = row_2.get(column, "")
                    if column == COL_PARTY:
                        sim_pct = party_similarity_percent(val_1, val_2)
                        text = (
                            f"{column}: [{label_1}: «{val_1 or 'فارغ'}» ≠ {label_2}: «{val_2 or 'فارغ'}»] "
                            f"(نسبة التشابه: {sim_pct}% < {self.options.party_similarity_threshold * 100:.0f}%)"
                        )
                    else:
                        text = f"{column}: ({val_1} ≠ {val_2})"
                        if column not in STRICT_COLUMNS:
                            n1, n2 = parse_decimal(val_1), parse_decimal(val_2)
                            if n1 is not None and n2 is not None:
                                diff = n1 - n2
                                numeric_diff_sum += abs(diff)
                                if column == COL_VAT:
                                    result.vat_difference += diff
                                elif column == COL_TOTAL:
                                    result.total_difference += diff
                                text += f" [فرق: {diff:+,.2f}]"
                    details.append(text)

                extra_notes = self._build_context_notes(row_1, row_2)
                note_text = f"اختلاف في: {' | '.join(details)}"
                if extra_notes:
                    note_text += f" ({' ؛ '.join(extra_notes)})"
                pairs.append(("paired", row_1, row_2, note_text, diff_columns, float(numeric_diff_sum)))
            else:
                extra_notes = self._build_context_notes(row_1, None)
                note_text = f"موجودة في [{label_1}] فقط — لا يوجد ما يماثلها في [{label_2}]"
                if extra_notes:
                    note_text += f" ({' ؛ '.join(extra_notes)})"
                tot_val = float(to_decimal(row_1.get(COL_TOTAL, 0)))
                pairs.append(("only_1", row_1, None, note_text, [], tot_val))

        result.matched_rows.extend(late_matched)

        for j in remaining_2:
            if j not in paired_2:
                row_2 = rows_2[j]
                extra_notes = self._build_context_notes(None, row_2)
                note_text = f"موجودة في [{label_2}] فقط — لا يوجد ما يماثلها في [{label_1}]"
                if extra_notes:
                    note_text += f" ({' ؛ '.join(extra_notes)})"
                tot_val = float(to_decimal(row_2.get(COL_TOTAL, 0)))
                pairs.append(("only_2", None, row_2, note_text, [], tot_val))

        # --- Build report rows & structured difference items ---
        self.progress("جاري تجهيز صفوف التقرير...")
        group_id = 0
        for kind, row_1, row_2, note, diff_columns, diff_val in pairs:
            group_id += 1
            if kind == "paired":
                result.modified_count += 1
                result.report_rows.append({**row_1, REPORT_SOURCE_COL: label_1, REPORT_NOTE_COL: note})
                result.row_styles.append(RowStyle("pair", group_id, frozenset(diff_columns)))
                result.report_rows.append({**row_2, REPORT_SOURCE_COL: label_2, REPORT_NOTE_COL: "⬆️ مقارنة بالصف أعلاه"})
                result.row_styles.append(RowStyle("pair", group_id, frozenset(diff_columns)))
                diff_type = "اختلاف بيانات/مبالغ (" + "، ".join(diff_columns) + ")"
                result.difference_items.append(self._make_diff_item(
                    resolved_period, company_name, tx_type_1 or tx_type_2,
                    row_1, diff_type, diff_val, f"{label_1} ↔ {label_2}", note,
                ))
            elif kind == "only_1":
                result.only_1_count += 1
                result.report_rows.append({**row_1, REPORT_SOURCE_COL: label_1, REPORT_NOTE_COL: note})
                result.row_styles.append(RowStyle("single", group_id))
                result.difference_items.append(self._make_diff_item(
                    resolved_period, company_name, tx_type_1,
                    row_1, f"موجودة في [{label_1}] فقط", diff_val, label_1, note,
                ))
            else:
                result.only_2_count += 1
                result.report_rows.append({**row_2, REPORT_SOURCE_COL: label_2, REPORT_NOTE_COL: note})
                result.row_styles.append(RowStyle("single", group_id))
                result.difference_items.append(self._make_diff_item(
                    resolved_period, company_name, tx_type_2,
                    row_2, f"موجودة في [{label_2}] فقط", diff_val, label_2, note,
                ))

        for label, tx_lbl, dup_rows in ((label_1, tx_type_1, duplicates_1), (label_2, tx_type_2, duplicates_2)):
            for row in dup_rows:
                group_id += 1
                note_dup = f"⚠️ فاتورة مكررة داخل [{label}]"
                result.report_rows.append({
                    **row,
                    REPORT_SOURCE_COL: label,
                    REPORT_NOTE_COL: note_dup,
                })
                result.row_styles.append(RowStyle("dup", group_id))
                result.difference_items.append(self._make_diff_item(
                    resolved_period, company_name, tx_lbl,
                    row, "فاتورة مكررة", float(to_decimal(row.get(COL_TOTAL, 0))), label, note_dup,
                ))

        self._log(
            "ملخص النتائج",
            f"متطابقة: {result.matched_count} | مختلفة: {result.modified_count} | "
            f"ناقصة: {result.missing_count} | مكررة: {result.duplicates_count} | "
            f"مستبعدة: {excluded_1 + excluded_2} | مدمجة (معفي/خاضع): {merged_1 + merged_2}",
        )
        return result

    @staticmethod
    def _make_diff_item(
        period: str,
        company_name: str,
        tx_type: str,
        row: dict,
        diff_type: str,
        diff_value: float,
        source: str,
        note: str,
    ) -> DifferenceItem:
        inv_no = str(row.get(COL_INVOICE, ""))
        inv_date = str(row.get(COL_DATE, ""))
        party = str(row.get(COL_PARTY, ""))
        tax_id = str(row.get(COL_TAX_ID, ""))
        sig_src = f"{period}|{company_name}|{inv_no}|{inv_date}|{party}|{diff_type}|{note}"
        sig = hashlib.sha256(sig_src.encode("utf-8")).hexdigest()[:16]
        return DifferenceItem(
            period=period,
            company_name=company_name,
            transaction_type=tx_type,
            invoice_no=inv_no,
            invoice_date=inv_date,
            party_name=party,
            tax_id=tax_id,
            diff_type=diff_type,
            diff_value=round(diff_value, 2),
            source=source,
            note=note,
            signature=sig,
        )

    def _log_source(self, number: str, path: Path, src: LoadedSource) -> None:
        tx_info = f" | نوع المعاملة: {src.transaction_type}" if src.transaction_type else ""
        self._log(
            f"قراءة ملف {number}",
            f"الملف: {path.name}{tx_info} | الشيتات: {', '.join(src.sheets_read)} | "
            f"الهيكل: {src.schema_detected} | الصفوف: {src.raw_row_count}",
        )
        self._log(
            f"ربط أعمدة {number}",
            ", ".join(f"{k} -> {v}" for k, v in src.mapped_columns.items()) or "لا يوجد",
        )
        if src.unknown_columns:
            self._log(f"أعمدة غير معروفة {number}", ", ".join(src.unknown_columns))

    def _log_status_and_currency(self, label: str, rows: list[dict], *, is_einv: bool = False) -> None:
        if not is_einv:
            invalid_docs = [
                r[COL_INVOICE] for r in rows
                if r["_status"] and normalize_arabic_text(r["_status"]) not in VALID_STATUSES
            ]
            if invalid_docs:
                self._log(
                    "تنبيه حالة مستند",
                    f"[{label}] توجد {len(invalid_docs)} فاتورة بحالة غير معتمدة/ملغاة: {', '.join(invalid_docs[:15])}",
                )
        foreign_docs = [r[COL_INVOICE] for r in rows if r["_currency"] and r["_currency"].upper() != "EGP"]
        if foreign_docs:
            self._log(
                "تنبيه عملة أجنبية",
                f"[{label}] توجد {len(foreign_docs)} فاتورة بعملة غير EGP: {', '.join(foreign_docs[:15])}",
            )

    @staticmethod
    def _merge_display_amounts(row_1: dict, row_2: dict) -> dict:
        out = dict(row_1)
        if to_decimal(row_1.get(COL_EXEMPT_NET, 0)) == _ZERO and to_decimal(row_1.get(COL_TAXABLE_NET, 0)) == _ZERO:
            out[COL_EXEMPT_NET] = row_2.get(COL_EXEMPT_NET, "0")
            out[COL_TAXABLE_NET] = row_2.get(COL_TAXABLE_NET, "0")
        return out

    @staticmethod
    def _build_context_notes(row_1: Optional[dict], row_2: Optional[dict]) -> list[str]:
        notes: list[str] = []
        for row in (row_1, row_2):
            if not row:
                continue
            if row.get("_line_count", 1) > 1:
                notes.append(
                    f"مُجمّعة من {row['_line_count']} بنود "
                    f"(معفي: {row[COL_EXEMPT_NET]} / خاضع: {row[COL_TAXABLE_NET]})"
                )
            status = row.get("_status", "")
            if status and status.strip().lower() != "valid" and normalize_arabic_text(status) not in VALID_STATUSES:
                notes.append(f"حالة الفاتورة الإلكترونية: {status}")
            currency = row.get("_currency", "")
            if currency and currency.upper() != "EGP":
                notes.append(f"العملة: {currency}")
        if row_1 and row_2 and row_1.get("_items") and row_2.get("_items"):
            confidence = _item_similarity_score(" ".join(row_1["_items"]), " ".join(row_2["_items"]))
            if confidence > 0:
                notes.append(f"نسبة ثقة تطابق الصنف: {confidence}%")
        return notes


# =============================================================================
# 5) Persistent review store, Master Sheet & Multi-Month aggregation
# =============================================================================

HISTORY_FILENAME = "invoice_matcher_history.json"
REVIEWS_FILENAME = "invoice_matcher_reviews.json"
HISTORY_MAX_ENTRIES = 500
HISTORY_VISIBLE_ENTRIES = 100
REVIEWS_MAX_ENTRIES = 1000


def _storage_candidates(filename: str) -> list[Path]:
    if getattr(sys, "frozen", False):
        base = Path(sys.executable).resolve().parent
    else:
        base = Path(__file__).resolve().parent
    return [base / filename, Path.home() / filename]


def load_history() -> list[dict]:
    for path in _storage_candidates(HISTORY_FILENAME):
        try:
            if not path.exists():
                continue
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        if isinstance(data, list):
            return [
                entry for entry in data
                if isinstance(entry, dict) and "file_1" in entry and "file_2" in entry
            ]
    return []


def save_history(entries: list[dict]) -> bool:
    payload = json.dumps(entries[-HISTORY_MAX_ENTRIES:], ensure_ascii=False, indent=2)
    for path in _storage_candidates(HISTORY_FILENAME):
        try:
            temp_path = path.with_suffix(".tmp")
            temp_path.write_text(payload, encoding="utf-8")
            os.replace(temp_path, path)
            return True
        except OSError:
            continue
    return False


HISTORY_DETAIL_KEYS = (
    "file_1_path", "file_2_path", "file_1_type", "file_2_type",
    "report_path", "company_name", "period", "summary",
)

FILE_STATE_AVAILABLE = "available"
FILE_STATE_MISSING = "missing"
FILE_STATE_UNRECORDED = "unrecorded"


def add_history_entry(file_1: str, file_2: str, **details: object) -> None:
    """Append a history entry.

    `file_1` / `file_2` keep their original meaning (file names), so old history files stay valid.
    Optional details (full paths, source types, report path, ...) are stored only when provided.
    """
    entries = load_history()
    entry: dict = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "file_1": file_1,
        "file_2": file_2,
    }
    for key in HISTORY_DETAIL_KEYS:
        value = details.get(key)
        if value not in (None, ""):
            entry[key] = str(value)
    entries.append(entry)
    save_history(entries)


def classify_file_state(path_text: str) -> str:
    """Return whether a stored path is available, missing, or was never recorded."""
    if not path_text:
        return FILE_STATE_UNRECORDED
    try:
        return FILE_STATE_AVAILABLE if Path(path_text).exists() else FILE_STATE_MISSING
    except (OSError, ValueError):
        return FILE_STATE_MISSING


def _parse_history_timestamp(text: object) -> Optional[datetime]:
    for pattern in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            return datetime.strptime(str(text), pattern)
        except ValueError:
            continue
    return None


def find_review_for_entry(entry: dict, reviews: list[dict]) -> Optional[dict]:
    """Find the saved review that belongs to a history entry (used for entries saved by older versions)."""
    candidates = [
        review for review in reviews
        if review.get("file_1_name") == entry.get("file_1") and review.get("file_2_name") == entry.get("file_2")
    ]
    if not candidates:
        return None
    target = _parse_history_timestamp(entry.get("timestamp"))
    if target is None:
        return candidates[-1]

    def distance(review: dict) -> float:
        stamp = _parse_history_timestamp(review.get("timestamp"))
        return abs((stamp - target).total_seconds()) if stamp else float("inf")

    return min(candidates, key=distance)


def _guess_sibling_file(report_path_text: str, file_name: str) -> str:
    """Older entries stored only file names; reports are saved next to the first file by default."""
    if not report_path_text or not file_name:
        return ""
    try:
        candidate = Path(report_path_text).parent / file_name
        return str(candidate) if candidate.is_file() else ""
    except (OSError, ValueError):
        return ""


def describe_history_entry(entry: dict, reviews: Optional[list[dict]] = None) -> dict:
    """Turn a raw history entry into a display model (never raises for missing / moved files)."""
    reviews = reviews or []
    report_path = str(entry.get("report_path", "") or "")
    company = str(entry.get("company_name", "") or "")
    period = str(entry.get("period", "") or "")
    summary = str(entry.get("summary", "") or "")

    if not (report_path and company and summary):
        review = find_review_for_entry(entry, reviews)
        if review:
            report_path = report_path or str(review.get("report_path", "") or "")
            company = company or str(review.get("company_name", "") or "")
            period = period or str(review.get("period", "") or "")
            summary = summary or str(review.get("notes_summary", "") or "")

    files: list[dict] = []
    for slot in (1, 2):
        name = str(entry.get(f"file_{slot}", "") or "")
        if not name:
            continue
        path_text = str(entry.get(f"file_{slot}_path", "") or "")
        guessed = False
        if not path_text:
            path_text = _guess_sibling_file(report_path, name)
            guessed = bool(path_text)
        kind = str(entry.get(f"file_{slot}_type", "") or "")
        if kind not in SOURCE_TYPES:
            kind = ""
        files.append({
            "kind": kind,
            "label": kind or ("الملف الأول" if slot == 1 else "الملف الثاني"),
            "name": name,
            "path": path_text,
            "state": classify_file_state(path_text),
            "guessed": guessed,
        })

    kinds = [item["kind"] for item in files]
    if len(files) == 2 and all(kinds):
        title = f"{files[0]['kind']}  ↔  {files[1]['kind']}"
    else:
        title = "  ↔  ".join(shorten_filename(item["name"], 22) for item in files) or "مقارنة"

    return {
        "timestamp": str(entry.get("timestamp", "") or ""),
        "title": title,
        "subtitle": "  •  ".join(part for part in (company, period) if part),
        "summary": summary,
        "report": {
            "label": "تقرير المقارنة (Excel Report)",
            "name": Path(report_path).name if report_path else "",
            "path": report_path,
            "state": classify_file_state(report_path),
        },
        "files": files,
    }


def load_saved_reviews() -> list[dict]:
    for path in _storage_candidates(REVIEWS_FILENAME):
        try:
            if not path.exists():
                continue
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, list):
                return [r for r in data if isinstance(r, dict) and "review_id" in r]
        except (OSError, ValueError):
            continue
    return []


def save_reviews(records: list[dict]) -> bool:
    payload = json.dumps(records[-REVIEWS_MAX_ENTRIES:], ensure_ascii=False, indent=2)
    for path in _storage_candidates(REVIEWS_FILENAME):
        try:
            temp_path = path.with_suffix(".tmp")
            temp_path.write_text(payload, encoding="utf-8")
            os.replace(temp_path, path)
            return True
        except OSError:
            continue
    return False


def build_review_record(
    result: ComparisonResult,
    company_name: str,
    transaction_type: str,
    period: str,
    file_1_name: str,
    file_2_name: str,
    report_path: Optional[Path] = None,
) -> dict:
    clean_company = (company_name or "").strip() or "شركة غير محددة"
    clean_period = normalize_period(period, [result.detected_period])
    notes_parts = []
    if result.modified_count:
        notes_parts.append(f"اختلافات: {result.modified_count}")
    if result.missing_count:
        notes_parts.append(f"ناقصة: {result.missing_count} ({result.only_1_count}/{result.only_2_count})")
    if result.duplicates_count:
        notes_parts.append(f"مكررة: {result.duplicates_count}")
    if result.excluded_1 + result.excluded_2:
        notes_parts.append(f"مستبعدة غير Valid: {result.excluded_1 + result.excluded_2}")
    if result.error_counter:
        top_cols = "، ".join(f"{col} ({cnt})" for col, cnt in result.error_counter.most_common(4))
        notes_parts.append(f"أعمدة الاختلاف: {top_cols}")
    summary_note = " | ".join(notes_parts) if notes_parts else "مطابقة كاملة بدون ملاحظات"

    run_fingerprint = hashlib.sha256(
        f"{clean_company}|{transaction_type}|{clean_period}|{file_1_name}|{file_2_name}|"
        f"{result.matched_count}|{result.modified_count}|{result.missing_count}|{result.duplicates_count}".encode("utf-8")
    ).hexdigest()[:16]

    return {
        "review_id": f"REV-{datetime.now().strftime('%Y%m%d%H%M%S')}-{run_fingerprint[:6]}",
        "fingerprint": run_fingerprint,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "company_name": clean_company,
        "transaction_type": transaction_type,
        "period": clean_period,
        "file_1_name": file_1_name,
        "file_2_name": file_2_name,
        "reviewed_invoices_count": result.reviewed_invoices_count,
        "matched_count": result.matched_count,
        "differences_count": result.differences_total_count,
        "modified_count": result.modified_count,
        "missing_count": result.missing_count,
        "duplicates_count": result.duplicates_count,
        "notes_summary": summary_note,
        "vat_difference": float(result.vat_difference),
        "total_difference": float(result.total_difference),
        "report_path": str(report_path) if report_path else "",
        "difference_items": [asdict(item) for item in result.difference_items],
        "logs": [asdict(entry) for entry in result.logs],
    }


def persist_review_record(record: dict) -> list[dict]:
    """Save a review record without duplicating an identical run while allowing multiple files per month."""
    records = load_saved_reviews()
    fp = record.get("fingerprint")
    if fp and any(existing.get("fingerprint") == fp for existing in records):
        for idx, existing in enumerate(records):
            if existing.get("fingerprint") == fp:
                records[idx] = {**existing, "report_path": record.get("report_path") or existing.get("report_path", "")}
                break
        save_reviews(records)
        return records

    records.append(record)
    save_reviews(records)
    return records


def build_master_sheet_rows(records: list[dict]) -> list[dict]:
    """Build rows for the Master Sheet from saved review records without re-running comparisons."""
    rows: list[dict] = []
    for rec in records:
        rows.append({
            "اسم الشركة": rec.get("company_name", ""),
            "نوع الملف": rec.get("transaction_type", ""),
            "الشهر والسنة": rec.get("period", ""),
            "ملفات المراجعة": f"{rec.get('file_1_name', '')} ↔ {rec.get('file_2_name', '')}",
            "عدد الفواتير التي تمت مراجعتها": int(rec.get("reviewed_invoices_count", 0)),
            "عدد الفواتير المتطابقة": int(rec.get("matched_count", 0)),
            "عدد الفواتير التي بها اختلافات": int(rec.get("differences_count", 0)),
            "ملخص الملاحظات والاختلافات": rec.get("notes_summary", ""),
            "تاريخ المراجعة": rec.get("timestamp", ""),
        })
    return rows


def build_multimonth_difference_rows(
    records: list[dict],
    company_name: str,
    selected_periods: list[str],
) -> list[dict]:
    """Aggregate differences across 1+ selected months for a company from saved review records."""
    period_set = set(selected_periods)
    target_company_norm = normalize_arabic_text(company_name)

    grouped_diffs: dict[str, dict] = {}
    for rec in records:
        rec_company_norm = normalize_arabic_text(rec.get("company_name", ""))
        if target_company_norm and rec_company_norm != target_company_norm:
            continue
        rec_period = str(rec.get("period", ""))
        if period_set and rec_period not in period_set:
            continue

        for raw_item in rec.get("difference_items", []):
            if not isinstance(raw_item, dict):
                continue
            item_period = str(raw_item.get("period") or rec_period)
            if period_set and item_period not in period_set:
                continue

            inv_no = str(raw_item.get("invoice_no", ""))
            inv_date = str(raw_item.get("invoice_date", ""))
            party = str(raw_item.get("party_name", ""))
            tax_id = str(raw_item.get("tax_id", ""))
            diff_type = str(raw_item.get("diff_type", ""))
            note = str(raw_item.get("note", ""))
            tx_type = str(raw_item.get("transaction_type") or rec.get("transaction_type", ""))
            diff_val = float(raw_item.get("diff_value", 0.0) or 0.0)

            group_key = hashlib.sha256(
                f"{item_period}|{inv_no}|{inv_date}|{normalize_party_name(party)}|{diff_type}|{note}".encode("utf-8")
            ).hexdigest()

            if group_key not in grouped_diffs:
                grouped_diffs[group_key] = {
                    "الشهر": item_period,
                    "اسم الشركة": rec.get("company_name", company_name),
                    "نوع الملف": tx_type,
                    "رقم الفاتورة": inv_no,
                    "تاريخ الفاتورة": inv_date,
                    "اسم العميل / المورد": party,
                    "رقم التسجيل": tax_id,
                    "نوع الاختلاف": diff_type,
                    "قيمة الفرق": round(diff_val, 2),
                    "الملاحظات": note,
                    "عدد مرات التكرار": 1,
                }
            else:
                existing = grouped_diffs[group_key]
                existing["عدد مرات التكرار"] += 1
                if abs(diff_val) > abs(float(existing["قيمة الفرق"])):
                    existing["قيمة الفرق"] = round(diff_val, 2)

    rows = list(grouped_diffs.values())
    rows.sort(key=lambda r: (r.get("الشهر", ""), r.get("رقم الفاتورة", ""), r.get("نوع الاختلاف", "")))
    return rows


# =============================================================================
# 6) Excel report builder (including LOG, Master Sheet & Multi-Month reports)
# =============================================================================

_THIN = Side(style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_CENTER = Alignment(horizontal="center", vertical="center")
_FONT_NORMAL = Font(color="000000")
_FONT_BOLD = Font(bold=True, color="000000")
_MONEY_FORMAT = "#,##0.00"
_SIGNED_MONEY_FORMAT = "+#,##0.00;-#,##0.00;0.00"


@lru_cache(maxsize=64)
def _fill(hex_color: str) -> PatternFill:
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


def _set_cell(cell, value, *, is_amount: bool = False) -> None:
    if is_amount:
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            cell.value = float(value)
            cell.number_format = _MONEY_FORMAT
            return
        if isinstance(value, str):
            number = parse_decimal(value)
            if number is not None:
                cell.value = float(number)
                cell.number_format = _MONEY_FORMAT
                return
    cell.value = value
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"


def _style_header(ws, fill_hex: str, font: Font) -> None:
    for cell in ws[1]:
        cell.fill = _fill(fill_hex)
        cell.font = font
        cell.alignment = _CENTER
        cell.border = _BORDER


def _apply_widths(ws, widths: list[int], minimum: int = 12, maximum: int = 65) -> None:
    for position, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(position)].width = max(minimum, min(maximum, width + 5))


def _write_table(ws, headers: list[str], rows: list[dict], styler) -> None:
    ws.append(headers)
    widths = [len(str(h)) for h in headers]
    for row_number, row in enumerate(rows, start=2):
        for column_number, header in enumerate(headers, start=1):
            value = row.get(header, "")
            cell = ws.cell(row=row_number, column=column_number)
            _set_cell(cell, value, is_amount=(header in AMOUNT_COLUMNS or header == "قيمة الفرق"))
            cell.border = _BORDER
            styler(row_number - 2, header, cell)
            widths[column_number - 1] = max(widths[column_number - 1], len(str(value)))
    _apply_widths(ws, widths)
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.rightToLeft = True


def _populate_log_sheet(ws, logs: list[LogEntry]) -> None:
    ws.append(["التاريخ والوقت", "نوع العملية", "التفاصيل"])
    for idx, entry in enumerate(logs, start=2):
        c1 = ws.cell(row=idx, column=1, value=entry.timestamp)
        c2 = ws.cell(row=idx, column=2, value=entry.category)
        c3 = ws.cell(row=idx, column=3, value=entry.details)
        for cell in (c1, c2, c3):
            cell.border = _BORDER
            cell.font = _FONT_NORMAL
        c1.alignment = _CENTER
        c2.font = _FONT_BOLD
        if "خطأ" in entry.category:
            c2.fill = _fill("FFC7CE")
        elif "تحذير" in entry.category or "تنبيه" in entry.category or "غير معروفة" in entry.category:
            c2.fill = _fill("FFEB9C")
        elif "استبعاد" in entry.category:
            c2.fill = _fill("FCE4D6")
        elif "دمج" in entry.category:
            c2.fill = _fill("D9E1F2")
        elif "نجاح" in entry.category:
            c2.fill = _fill("C6EFCE")
    _style_header(ws, "333F4F", Font(color="FFFFFF", bold=True))
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 110
    ws.freeze_panes = "A2"
    ws.sheet_view.rightToLeft = True


def build_report_workbook(result: ComparisonResult) -> Workbook:
    workbook = Workbook()

    # 1. Differences and duplicates sheet
    details_ws = workbook.active
    details_ws.title = SHEET_DETAILS
    headers = result.columns + [REPORT_SOURCE_COL, REPORT_NOTE_COL]
    pair_colors = ("D9E1F2", "FFFFFF")

    def style_details(index: int, header: str, cell) -> None:
        style = result.row_styles[index]
        if header in style.diff_columns:
            cell.fill, cell.font = _fill("FFFF00"), _FONT_BOLD
            return
        if style.kind == "dup":
            cell.fill, cell.font = _fill("FCE4D6"), _FONT_BOLD
        else:
            cell.fill = _fill(pair_colors[(style.group_id - 1) % 2])
            cell.font = _FONT_NORMAL

    _write_table(details_ws, headers, result.report_rows, style_details)
    _style_header(details_ws, "D9D9D9", Font(color="000000", bold=True))

    # 2. Summary sheet
    summary_ws = workbook.create_sheet(SHEET_SUMMARY)
    l1, l2 = result.label_1, result.label_2
    summary: list[tuple[str, object, str, str]] = [
        ("طرفا المقارنة في هذا التقرير", f"{l1}  🆚  {l2}", "info", ""),
        ("الشهر والسنة", result.detected_period, "info", ""),
        ("الأعمدة التي تمت مقارنتها", " ، ".join(result.compared_columns), "info", ""),
    ]
    if result.ignored_columns:
        summary.append(("الأعمدة المتجاهلة", " ، ".join(result.ignored_columns), "info", ""))
    summary += [
        (f"إجمالي السطور الخام في [{l1}]", result.total_rows_1, "", ""),
        (f"إجمالي السطور الخام في [{l2}]", result.total_rows_2, "", ""),
        (f"فواتير مستبعدة (غير Valid) في [{l1}]", result.excluded_1, "info", ""),
        (f"فواتير مستبعدة (غير Valid) في [{l2}]", result.excluded_2, "info", ""),
        (f"فواتير تم دمج بنودها (معفي + خاضع) في [{l1}]", result.merged_invoices_1, "info", ""),
        (f"فواتير تم دمج بنودها (معفي + خاضع) في [{l2}]", result.merged_invoices_2, "info", ""),
        (f"عدد الفواتير المكررة حرفياً داخل [{l1}]", result.duplicates_1, "warn", ""),
        (f"عدد الفواتير المكررة حرفياً داخل [{l2}]", result.duplicates_2, "warn", ""),
        (f"صافي الفواتير الفريدة في [{l1}]", result.unique_1, "", ""),
        (f"صافي الفواتير الفريدة في [{l2}]", result.unique_2, "", ""),
        ("✅ الفواتير الصحيحة والمتطابقة تماماً في الملفين", result.matched_count, "ok", ""),
        ("⚠️ الفواتير المتقارنة وبها اختلافات في البيانات", result.modified_count, "warn", ""),
        (f"❌ فواتير موجودة في [{l1}] فقط", result.only_1_count, "bad", ""),
        (f"❌ فواتير موجودة في [{l2}] فقط", result.only_2_count, "bad", ""),
    ]
    if COL_VAT in result.compared_columns:
        summary.append((f"💰 صافي فروقات الضريبة ({l1} - {l2})", float(result.vat_difference), "money", _SIGNED_MONEY_FORMAT))
    if COL_TOTAL in result.compared_columns:
        summary.append((f"💰 صافي فروقات الإجمالي ({l1} - {l2})", float(result.total_difference), "money", _SIGNED_MONEY_FORMAT))

    if result.error_counter:
        summary.append(("--- تحليل تفصيلي لأنواع الأخطاء المكتشفة ---", "---", "sep", ""))
        for column, count in result.error_counter.most_common():
            summary.append((f"🔍 فواتير بها خطأ/اختلاف في عمود [{column}]", count, "detail", ""))

    fills = {
        "info": "E9EDF4", "sep": "EDEDED", "ok": "C6EFCE", "warn": "FFEB9C",
        "bad": "FFC7CE", "money": "D9E1F2", "detail": "FFF2CC",
    }
    summary_ws.append(["البند الإحصائي والمالي", "القيمة / العدد"])
    for row_number, (label, value, kind, number_format) in enumerate(summary, start=2):
        label_cell = summary_ws.cell(row=row_number, column=1, value=label)
        value_cell = summary_ws.cell(row=row_number, column=2, value=value)
        for cell in (label_cell, value_cell):
            cell.border = _BORDER
            cell.font = Font(bold=True, size=11)
        value_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if number_format:
            value_cell.number_format = number_format
        if kind in fills:
            value_cell.fill = _fill(fills[kind])
        if kind == "sep":
            label_cell.fill = _fill(fills[kind])
    _style_header(summary_ws, "2F5597", Font(color="FFFFFF", bold=True, size=12))
    summary_ws.column_dimensions["A"].width = 62
    summary_ws.column_dimensions["B"].width = 48
    summary_ws.sheet_view.rightToLeft = True

    # 3. Matched invoices sheet
    matched_ws = workbook.create_sheet(SHEET_MATCHED)
    _write_table(matched_ws, result.columns, result.matched_rows, lambda _i, _h, c: setattr(c, "font", _FONT_NORMAL))
    _style_header(matched_ws, "217346", Font(color="FFFFFF", bold=True))

    # 4. LOG sheet
    _populate_log_sheet(workbook.create_sheet(SHEET_LOG), result.logs)
    return workbook


def build_master_workbook(records: list[dict]) -> Workbook:
    workbook = Workbook()
    ws = workbook.active
    ws.title = SHEET_MASTER
    headers = [
        "اسم الشركة",
        "نوع الملف",
        "الشهر والسنة",
        "ملفات المراجعة",
        "عدد الفواتير التي تمت مراجعتها",
        "عدد الفواتير المتطابقة",
        "عدد الفواتير التي بها اختلافات",
        "ملخص الملاحظات والاختلافات",
        "تاريخ المراجعة",
    ]
    rows = build_master_sheet_rows(records)

    def style_master(row_idx: int, header: str, cell) -> None:
        cell.font = _FONT_BOLD if header in ("اسم الشركة", "عدد الفواتير التي بها اختلافات") else _FONT_NORMAL
        if row_idx % 2 == 1:
            cell.fill = _fill("F8FAFC")
        if header == "عدد الفواتير التي بها اختلافات" and isinstance(cell.value, (int, float)) and cell.value > 0:
            cell.fill = _fill("FFEB9C")
            cell.font = _FONT_BOLD

    _write_table(ws, headers, rows, style_master)
    _style_header(ws, "2F5597", Font(color="FFFFFF", bold=True))
    return workbook


def build_multimonth_workbook(records: list[dict], company_name: str, selected_periods: list[str]) -> Workbook:
    workbook = Workbook()
    ws = workbook.active
    ws.title = SHEET_MULTIMONTH
    headers = [
        "الشهر",
        "اسم الشركة",
        "نوع الملف",
        "رقم الفاتورة",
        "تاريخ الفاتورة",
        "اسم العميل / المورد",
        "رقم التسجيل",
        "نوع الاختلاف",
        "قيمة الفرق",
        "الملاحظات",
        "عدد مرات التكرار",
    ]
    rows = build_multimonth_difference_rows(records, company_name, selected_periods)

    def style_mm(row_idx: int, header: str, cell) -> None:
        cell.font = _FONT_BOLD if header in ("الشهر", "رقم الفاتورة", "قيمة الفرق") else _FONT_NORMAL
        if row_idx % 2 == 1:
            cell.fill = _fill("FFFDF5")
        if header == "قيمة الفرق":
            cell.fill = _fill("FFEB9C")

    _write_table(ws, headers, rows, style_mm)
    _style_header(ws, "1F4E78", Font(color="FFFFFF", bold=True))
    return workbook


def build_report_filename(label_1: str, label_2: str, prefix: str = "Report") -> str:
    def safe(label: str) -> str:
        return re.sub(r'[\\/:*?"<>|\s]+', "_", label).strip("_")

    stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    return f"{prefix}_{safe(label_1)}_{safe(label_2)}_{stamp}.xlsx"


def save_workbook(workbook: Workbook, filename: str, directories: list[Path]) -> Path:
    candidates = [*directories, Path.home() / "Documents", Path.home(), Path(tempfile.gettempdir())]
    last_error: Optional[Exception] = None
    for directory in candidates:
        try:
            directory.mkdir(parents=True, exist_ok=True)
            target = directory / filename
            workbook.save(target)
            return target
        except (PermissionError, OSError) as exc:
            last_error = exc
    raise ComparisonError(f"تعذر حفظ التقرير في أي مجلد.\nآخر خطأ: {last_error}")


def save_report(result: ComparisonResult, filename: str, directories: list[Path]) -> Path:
    return save_workbook(build_report_workbook(result), filename, directories)


# =============================================================================
# 7) General helpers
# =============================================================================

@dataclass
class ComparisonJob:
    """One pair of sources to compare (the UI may run one or two of them per click)."""

    type_1: str
    type_2: str
    path_1: Path
    path_2: Path
    tx_1: str
    tx_2: str


@dataclass
class ComparisonOutcome:
    """Everything the UI needs after one comparison finished and its report was saved."""

    result: ComparisonResult
    report_path: Path
    job: ComparisonJob
    company_name: str
    summary: str = ""


def plan_comparisons(selected_types: list[str]) -> list[tuple[str, str]]:
    """Decide which pairs of sources to compare for the chosen file slots.

    Two files -> one comparison (in the fixed order SAP, e-invoice, dump).
    Three files -> SAP vs e-invoice, then e-invoice vs dump: the e-invoice file is the common
    reference of both comparison workflows.
    """
    chosen = [source for source in SOURCE_TYPES if source in selected_types]
    if len(chosen) == 2:
        return [(chosen[0], chosen[1])]
    if len(chosen) == 3:
        return [(SOURCE_SAP, SOURCE_EINV), (SOURCE_EINV, SOURCE_DUMP)]
    return []


def same_file(path_a: Path, path_b: Path) -> bool:
    try:
        return path_a.resolve() == path_b.resolve()
    except OSError:
        return path_a == path_b


def resource_path(relative_path: str) -> str:
    base_path = getattr(sys, "_MEIPASS", None) or os.path.abspath(".")
    return os.path.join(base_path, relative_path)


def open_with_default_app(path: Path) -> bool:
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
        return True
    except Exception:
        return False


def shorten_filename(name: str, limit: int = 46) -> str:
    return name if len(name) <= limit else f"{name[:limit - 15]}…{name[-14:]}"


def log_exception(trace_text: str) -> Optional[Path]:
    try:
        log_path = Path(tempfile.gettempdir()) / "invoice_matcher_errors.log"
        with log_path.open("a", encoding="utf-8") as handle:
            handle.write(f"\n--- {datetime.now():%Y-%m-%d %H:%M:%S} ---\n{trace_text}\n")
        return log_path
    except OSError:
        return None


def describe_error(exc: Exception) -> str:
    if isinstance(exc, ComparisonError):
        return str(exc)
    if isinstance(exc, FileNotFoundError):
        return "تعذر العثور على أحد الملفات. ربما تم نقله أو حذفه، أعد اختياره من جديد."
    if isinstance(exc, PermissionError):
        return ("لا يمكن الوصول إلى الملف. تأكد أنه غير مفتوح في Excel أو برنامج آخر، "
                "وأن لديك صلاحية قراءته، ثم أعد المحاولة.")
    if isinstance(exc, ImportError):
        return (f"مكتبة مطلوبة غير مثبتة:\n{exc}\n\n"
                "لملفات .xls القديمة ثبّت:  pip install xlrd")
    if isinstance(exc, (zipfile.BadZipFile, ValueError)):
        return ("تعذرت قراءة الملف؛ قد يكون تالفاً أو محمياً بكلمة مرور أو ليس بصيغة Excel صحيحة.\n"
                "جرّب فتحه في Excel وحفظه بصيغة .xlsx ثم أعد المحاولة.")
    if isinstance(exc, MemoryError):
        return "حجم الملفات كبير جداً على ذاكرة الجهاز. أغلق البرامج الأخرى أو قسّم الملف إلى أجزاء."
    return f"حدث خطأ غير متوقع:\n{exc}"


def to_arabic_digits(value: int) -> str:
    return str(value).translate(str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩"))


# =============================================================================
# 8) Graphical interface (macOS-inspired, customtkinter)
# =============================================================================

# Palette: (light, dark) pairs understood by customtkinter.
C_BG = ("#F5F5F7", "#1C1C1E")
C_TITLEBAR = ("#EBEBEF", "#2A2A2D")
C_CARD = ("#FFFFFF", "#2C2C2E")
C_CARD_ALT = ("#F5F5F7", "#262628")
C_BORDER = ("#E1E1E6", "#3A3A3C")
C_BORDER_HOVER = ("#9CC2FF", "#2F6FD0")
C_BORDER_OK = ("#9ADBB0", "#2E7D4B")
C_TEXT = ("#1D1D1F", "#F5F5F7")
C_MUTED = ("#6E6E73", "#9A9AA0")
C_DANGER_TEXT = ("#B42318", "#FCA5A5")
C_PRIMARY = ("#007AFF", "#0A84FF")
C_PRIMARY_HOVER = ("#0062CC", "#3B97FF")
C_GREEN = ("#2FA84F", "#30D158")
C_GREEN_HOVER = ("#268A41", "#4ADE80")
C_BLUE = C_PRIMARY
C_BLUE_HOVER = C_PRIMARY_HOVER
C_NEUTRAL = ("#E8E8ED", "#3A3A3C")
C_NEUTRAL_HOVER = ("#DADAE0", "#4A4A4D")

TRAFFIC_RED = "#FF5F57"
TRAFFIC_YELLOW = "#FEBC2E"
TRAFFIC_GREEN = "#28C840"

TILE_COLORS = {
    "ok": ("#E4F6EA", "#1F4D35"),
    "warn": ("#FFF3D1", "#5C4A14"),
    "bad": ("#FFE1E4", "#5E2A30"),
    "dup": ("#FDE8DA", "#5A3A26"),
}

# Icon glyphs are plain BMP symbols so they render with the default Windows fonts (no image files needed).
SOURCE_META = {
    SOURCE_SAP: {
        "icon": "▦", "color": ("#007AFF", "#0A84FF"), "caption": "ملف Excel الخاص بـ SAP",
    },
    SOURCE_EINV: {
        "icon": "▤", "color": ("#2FA84F", "#30D158"), "caption": "ملف الفواتير الإلكترونية",
    },
    SOURCE_DUMP: {
        "icon": "⇩", "color": ("#F59E0B", "#FF9F0A"), "caption": "ملف Excel التفريغ",
    },
}

FILE_STATE_STYLE = {
    FILE_STATE_AVAILABLE: ("متاح", ("#DCF3E5", "#1F4D35"), ("#166534", "#86EFAC")),
    FILE_STATE_MISSING: ("غير موجود", ("#FEE2E2", "#5C2428"), ("#991B1B", "#FCA5A5")),
    FILE_STATE_UNRECORDED: ("غير مسجَّل", ("#ECECF0", "#3A3A3C"), ("#6E6E73", "#9A9AA0")),
}

COLUMNS_PER_ROW = 3
MIDDLE_WEIGHTS = (3, 5, 2)  # grid columns left -> right: reports | columns | options (RTL: options sit on the right)
CARD_RADIUS = 14
TITLEBAR_HEIGHT = 54
FOOTER_HEIGHT = 26
WINDOW_WIDTH = 1160
WINDOW_HEIGHT = 700
LOG_PANEL_WIDTH = 470
LOG_PANEL_HEIGHT = 360
HISTORY_PANEL_WIDTH = 480
HISTORY_PANEL_HEIGHT = 600
HISTORY_PAGE_SIZE = 12

RESULTS_HEIGHT = 86
OUTPUT_DEFAULT_TEXT = "بجوار أول ملف"
TOAST_MESSAGE = "✔  تمت المراجعة بنجاح"
TOAST_BG = "#1F9D55"
TOAST_FG = "#FFFFFF"
TOAST_VISIBLE_MS = 2000
TOAST_FADE_MS = 250
TOAST_FADE_STEPS = 10
TOAST_MARGIN = 16
TOAST_CORNER = "right"

# The borderless (overrideredirect) title bar made minimize / maximize flicker on Windows, so the native
# title bar is the default. Set INVOICE_MATCHER_CUSTOM_TITLEBAR=1 to get the old custom bar back.
USE_CUSTOM_TITLEBAR = (
    sys.platform.startswith("win") and os.environ.get("INVOICE_MATCHER_CUSTOM_TITLEBAR", "") == "1"
)

_WindowBase = ctk.CTk if ctk is not None else object


def get_work_area(widget) -> tuple[int, int, int, int]:
    """Screen area not covered by the taskbar: (left, top, right, bottom)."""
    if sys.platform.startswith("win"):
        try:
            import ctypes
            from ctypes import wintypes

            rect = wintypes.RECT()
            spi_get_work_area = 0x0030
            if ctypes.windll.user32.SystemParametersInfoW(spi_get_work_area, 0, ctypes.byref(rect), 0):
                return rect.left, rect.top, rect.right, rect.bottom
        except Exception:
            pass
    return 0, 0, widget.winfo_screenwidth(), widget.winfo_screenheight() - 48


def place_overlay(widget, **options) -> None:
    """Place an overlay widget.

    customtkinter forbids `width` / `height` in place(): they must be given to the widget constructor.
    Passing them here raised "'width' and 'height' arguments must be passed to the constructor of the
    widget, not the place method", so they are always stripped before calling place().
    """
    options.pop("width", None)
    options.pop("height", None)
    widget.place(**options)


def apply_theme_tweaks() -> None:
    """Round corners and soften borders of the default theme (affects widgets created afterwards)."""
    tweaks = {
        "CTkButton": {"corner_radius": 9, "border_width": 0},
        "CTkEntry": {"corner_radius": 9, "border_width": 1, "border_color": list(C_BORDER),
                     "fg_color": list(C_CARD_ALT)},
        "CTkOptionMenu": {"corner_radius": 9},
        "CTkCheckBox": {"corner_radius": 6, "border_width": 2},
        "CTkFrame": {"corner_radius": 12},
    }
    try:
        theme = ctk.ThemeManager.theme
        for widget_name, values in tweaks.items():
            section = theme.get(widget_name)
            if isinstance(section, dict):
                section.update(values)
    except (AttributeError, TypeError):
        pass


class ToastNotification:
    """Small borderless green notification that fades in, stays, and fades out."""

    def __init__(self, root) -> None:
        self.root = root
        self.window: Optional[tk.Toplevel] = None
        self._pending: list[str] = []

    def _schedule(self, delay: int, callback: Callable[[], None]) -> None:
        self._pending.append(self.root.after(delay, callback))

    def dismiss(self) -> None:
        for job in self._pending:
            try:
                self.root.after_cancel(job)
            except (tk.TclError, ValueError):
                pass
        self._pending.clear()
        if self.window is not None:
            try:
                self.window.destroy()
            except tk.TclError:
                pass
            self.window = None

    def show(self, message: str) -> None:
        self.dismiss()
        window = tk.Toplevel(self.root)
        window.withdraw()
        window.overrideredirect(True)
        try:
            window.attributes("-topmost", True)
        except tk.TclError:
            pass
        try:
            window.attributes("-alpha", 0.0)
        except tk.TclError:
            pass

        family = "Segoe UI" if sys.platform.startswith("win") else "Helvetica"
        frame = tk.Frame(window, bg=TOAST_BG, padx=26, pady=12)
        frame.pack()
        tk.Label(frame, text=message, bg=TOAST_BG, fg=TOAST_FG,
                 font=(family, 12, "bold")).pack()

        window.update_idletasks()
        width, height = window.winfo_reqwidth(), window.winfo_reqheight()
        left, _top, right, bottom = get_work_area(window)
        pos_x = left + TOAST_MARGIN if TOAST_CORNER == "left" else right - width - TOAST_MARGIN
        pos_y = bottom - height - TOAST_MARGIN
        window.geometry(f"{width}x{height}+{pos_x}+{pos_y}")
        window.deiconify()
        self.window = window

        hold_ms = max(0, TOAST_VISIBLE_MS - 2 * TOAST_FADE_MS)
        self._fade(0.0, 1.0, lambda: self._schedule(
            hold_ms, lambda: self._fade(1.0, 0.0, self.dismiss)))

    def _fade(self, start: float, end: float, on_done: Callable[[], None]) -> None:
        delay = max(1, TOAST_FADE_MS // TOAST_FADE_STEPS)

        def step(index: int) -> None:
            if self.window is None:
                return
            alpha = start + (end - start) * index / TOAST_FADE_STEPS
            try:
                self.window.attributes("-alpha", alpha)
            except tk.TclError:
                pass
            if index < TOAST_FADE_STEPS:
                self._schedule(delay, lambda: step(index + 1))
            else:
                on_done()

        step(0)


class InvoiceMatcherApp(_WindowBase):
    def __init__(self, custom_titlebar: Optional[bool] = None) -> None:
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        apply_theme_tweaks()
        super().__init__()
        self.custom_titlebar = USE_CUSTOM_TITLEBAR if custom_titlebar is None else bool(custom_titlebar)
        if self.custom_titlebar:
            try:
                self.overrideredirect(True)
            except tk.TclError:
                self.custom_titlebar = False
        self.title(f"{APP_TITLE} | {APP_SUBTITLE}")
        self._min_size = (WINDOW_WIDTH - 120, WINDOW_HEIGHT - 40)  # refined from the real content size below
        self.geometry(f"{WINDOW_WIDTH}x{WINDOW_HEIGHT}")
        self.minsize(*self._min_size)
        self.configure(fg_color=C_BG)
        self._apply_icon()

        family = "Segoe UI" if sys.platform.startswith("win") else None
        symbol_family = "Segoe UI Symbol" if sys.platform.startswith("win") else None
        self.font_title = ctk.CTkFont(family=family, size=20, weight="bold")
        self.font_heading = ctk.CTkFont(family=family, size=15, weight="bold")
        self.font_body = ctk.CTkFont(family=family, size=13)
        self.font_bold = ctk.CTkFont(family=family, size=13, weight="bold")
        self.font_big = ctk.CTkFont(family=family, size=15, weight="bold")
        self.font_stat = ctk.CTkFont(family=family, size=16, weight="bold")
        self.font_small = ctk.CTkFont(family=family, size=12)
        self.font_small_bold = ctk.CTkFont(family=family, size=12, weight="bold")
        self.font_footer = ctk.CTkFont(family=family, size=11)
        self.font_icon = ctk.CTkFont(family=symbol_family, size=20, weight="bold")
        self.font_icon_small = ctk.CTkFont(family=symbol_family, size=14, weight="bold")
        self.font_light = ctk.CTkFont(family=symbol_family, size=9, weight="bold")

        self.company_var = tk.StringVar(value="")
        self.period_var = tk.StringVar(value=datetime.now().strftime("%Y-%m"))
        self.file_paths: dict[str, Optional[Path]] = {source: None for source in SOURCE_TYPES}
        self.tx_type_vars: dict[str, tk.StringVar] = {source: tk.StringVar(value="") for source in SOURCE_TYPES}
        self.file_widgets: dict[str, dict] = {}
        self.merge_lines_var = tk.BooleanVar(value=True)
        self.ignore_cents_var = tk.BooleanVar(value=True)
        self.ignore_separators_var = tk.BooleanVar(value=True)
        self.ignore_typos_var = tk.BooleanVar(value=True)
        self.option_vars = [
            self.merge_lines_var,
            self.ignore_cents_var,
            self.ignore_separators_var,
            self.ignore_typos_var,
        ]
        self.column_vars: dict[str, tk.BooleanVar] = {
            column: tk.BooleanVar(value=True) for column in COMPARABLE_COLUMNS
        }
        self.output_dir: Optional[Path] = None
        self.last_report_path: Optional[Path] = None
        self.last_dialog_dir: Optional[str] = None
        self._busy = False
        self._events: "queue.Queue[tuple]" = queue.Queue()
        self._run_outcomes: list[ComparisonOutcome] = []
        self._session_logs: list[LogEntry] = []
        self._log_panel_open = False
        self._history_panel_open = False
        self._history_entries: list[dict] = []
        self._history_reviews: list[dict] = []
        self._history_shown = 0
        self._history_more_button: Optional[ctk.CTkButton] = None

        # custom window chrome state
        self._is_maximized = False
        self._normal_geometry: Optional[tuple[int, int, int, int]] = None
        self._drag_origin: Optional[tuple[int, int]] = None
        self._resize_origin: Optional[tuple[int, int, int, int]] = None
        self._minimized = False
        self._light_buttons: list[tuple[ctk.CTkButton, str]] = []

        self.toast = ToastNotification(self)

        self.shell = ctk.CTkFrame(self, fg_color=C_BG, corner_radius=0, border_width=1, border_color=C_BORDER)
        self.shell.pack(fill="both", expand=True)
        self._build_titlebar()
        self._build_footer()
        self.stage = ctk.CTkFrame(self.shell, fg_color="transparent", corner_radius=0)
        self.stage.pack(fill="both", expand=True)
        # One non-scrolling grid: the three middle cards share a row; every row keeps its own height.
        self.body = ctk.CTkFrame(self.stage, fg_color="transparent", corner_radius=0)
        self.body.pack(fill="both", expand=True, padx=14, pady=(8, 8))
        for col, weight in enumerate(MIDDLE_WEIGHTS):
            self.body.grid_columnconfigure(col, weight=weight)
        self.body.grid_rowconfigure(0, weight=0)
        self.body.grid_rowconfigure(1, weight=1)  # only the middle row absorbs extra height

        self._build_sources_section()
        self._build_options_section()
        self._build_columns_section()
        self._build_consolidated_section()
        self._build_results_card()
        self._build_action_area()
        self._build_floating_log_panel()
        self._build_history_panel()

        self._watch_summaries()
        self._refresh_summaries()
        self._refresh_multimonth_controls()
        self._apply_listbox_theme()

        self.bind("<Escape>", self._on_escape)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._fit_to_content()
        self._center_on_screen()
        if self.custom_titlebar:
            self._finish_custom_chrome()

    # ------------------------------------------------------------------ unexpected UI errors
    def report_callback_exception(self, exc_type, exc_value, exc_tb) -> None:
        """Tk calls this for any exception raised inside a callback: log it instead of dumping to the console."""
        trace_text = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        log_exception(trace_text)
        try:
            self._append_session_log("خطأ", f"خطأ غير متوقع في الواجهة: {exc_value}")
        except Exception:
            pass

    # ------------------------------------------------------------------ window parts
    def _apply_icon(self) -> None:
        icon_path = resource_path("app_icon.ico")
        if os.path.exists(icon_path) and sys.platform.startswith("win"):
            self.after(250, lambda: self._safe_set_icon(icon_path))

    def _safe_set_icon(self, icon_path: str) -> None:
        try:
            self.iconbitmap(icon_path)
        except tk.TclError:
            pass

    def _window_scale(self) -> float:
        try:
            return float(self._get_window_scaling())
        except Exception:
            return 1.0

    def _fit_to_content(self) -> None:
        """The window can never be smaller than its content, so nothing is ever clipped or needs a scrollbar."""
        self.update_idletasks()
        scale = self._window_scale()
        need_w = int(self.winfo_reqwidth() / scale) + 2
        need_h = int(self.winfo_reqheight() / scale) + 2
        self._min_size = (need_w, need_h)
        self.minsize(*self._min_size)

    def _center_on_screen(self) -> None:
        try:
            left, top, right, bottom = get_work_area(self)
            scale = self._window_scale()
            available_w, available_h = right - left, bottom - top
            width = min(int(max(WINDOW_WIDTH, self._min_size[0]) * scale), available_w - 20)
            height = min(int(max(WINDOW_HEIGHT, self._min_size[1]) * scale), available_h - 20)
            pos_x = left + max(0, (available_w - width) // 2)
            pos_y = top + max(0, (available_h - height) // 2)
            tk.Wm.wm_geometry(self, f"{width}x{height}+{pos_x}+{pos_y}")
        except (tk.TclError, ValueError, TypeError):
            pass

    def _pointer_inside(self, widget, event) -> bool:
        """True when the mouse pointer is over `widget` or one of its descendants."""
        try:
            current = widget.winfo_containing(event.x_root, event.y_root)
        except (KeyError, tk.TclError):
            return False
        while current is not None:
            if current is widget:
                return True
            current = getattr(current, "master", None)
        return False

    def _bind_card_hover(self, card, normal_color: Callable[[], object]) -> None:
        """Highlight a card border while the pointer is over it (hover effect)."""
        card.bind("<Enter>", lambda _e: card.configure(border_color=C_BORDER_HOVER), add="+")

        def on_leave(event) -> None:
            if not self._pointer_inside(card, event):
                card.configure(border_color=normal_color())

        card.bind("<Leave>", on_leave, add="+")

    def _build_titlebar(self) -> None:
        bar = ctk.CTkFrame(self.shell, fg_color=C_TITLEBAR, corner_radius=0, height=TITLEBAR_HEIGHT)
        bar.pack(side="top", fill="x")
        bar.pack_propagate(False)
        self.titlebar = bar
        drag_widgets = [bar]

        if self.custom_titlebar:
            lights = ctk.CTkFrame(bar, fg_color="transparent")
            lights.pack(side="left", padx=(14, 6))
            specs = (
                (TRAFFIC_RED, "✕", self._on_close),
                (TRAFFIC_YELLOW, "–", self._minimize_window),
                (TRAFFIC_GREEN, "+", self._toggle_maximize),
            )
            for color, glyph, command in specs:
                button = ctk.CTkButton(
                    lights, text="", width=14, height=14, corner_radius=7, border_width=0,
                    fg_color=color, hover_color=color, text_color="#3B1F00", font=self.font_light,
                    command=command,
                )
                button.pack(side="left", padx=4, pady=16)
                self._light_buttons.append((button, glyph))

            def show_glyphs(_event=None) -> None:
                for light, symbol in self._light_buttons:
                    light.configure(text=symbol)

            def hide_glyphs(event=None) -> None:
                if event is not None and self._pointer_inside(lights, event):
                    return
                for light, _symbol in self._light_buttons:
                    light.configure(text="")

            lights.bind("<Enter>", show_glyphs, add="+")
            lights.bind("<Leave>", hide_glyphs, add="+")
            for light, _symbol in self._light_buttons:
                light.bind("<Enter>", show_glyphs, add="+")
                light.bind("<Leave>", hide_glyphs, add="+")

        actions = ctk.CTkFrame(bar, fg_color="transparent")
        actions.pack(side="right", padx=(8, 14))

        self.history_button = ctk.CTkButton(
            actions, text="◷  السجل", width=104, height=30, font=self.font_bold,
            fg_color=C_NEUTRAL, hover_color=C_NEUTRAL_HOVER, text_color=C_TEXT,
            command=self._toggle_history_panel,
        )
        self.history_button.pack(side="right", padx=(8, 0), pady=8)

        self.log_button = ctk.CTkButton(
            actions, text="☰  Log", width=88, height=30, font=self.font_bold,
            fg_color=C_NEUTRAL, hover_color=C_NEUTRAL_HOVER, text_color=C_TEXT,
            command=self._toggle_log_panel,
        )
        self.log_button.pack(side="right", padx=(8, 0), pady=8)

        self.theme_switch = ctk.CTkSwitch(
            actions, text="الوضع الداكن", font=self.font_small, text_color=C_TEXT,
            command=self._toggle_theme,
        )
        self.theme_switch.pack(side="right", padx=(8, 8), pady=8)

        brand = ctk.CTkFrame(bar, fg_color="transparent")
        brand.pack(side="left", fill="both", expand=True, padx=(10, 6))
        title_label = ctk.CTkLabel(brand, text=APP_TITLE, font=self.font_title, text_color=C_TEXT,
                                   anchor="w", justify="left")
        title_label.pack(fill="x", pady=(6, 0))
        subtitle_label = ctk.CTkLabel(brand, text=APP_SUBTITLE, font=self.font_small, text_color=C_MUTED,
                                      anchor="w", justify="left")
        subtitle_label.pack(fill="x")
        drag_widgets.extend([brand, title_label, subtitle_label])

        if self.custom_titlebar:
            for widget in drag_widgets:
                widget.bind("<ButtonPress-1>", self._drag_start, add="+")
                widget.bind("<B1-Motion>", self._drag_move, add="+")
                widget.bind("<ButtonRelease-1>", self._drag_end, add="+")
                widget.bind("<Double-Button-1>", lambda _e: self._toggle_maximize(), add="+")

    def _build_footer(self) -> None:
        separator = ctk.CTkFrame(self.shell, fg_color=C_BORDER, height=1, corner_radius=0)
        separator.pack(side="bottom", fill="x")
        footer = ctk.CTkFrame(self.shell, fg_color=C_BG, height=FOOTER_HEIGHT, corner_radius=0)
        footer.pack(side="bottom", fill="x")
        footer.pack_propagate(False)
        ctk.CTkLabel(footer, text=FOOTER_TEXT, font=self.font_footer,
                     text_color=C_MUTED).pack(expand=True)

    # ------------------------------------------------------------------ custom window chrome (Windows)
    def _drag_start(self, event) -> None:
        if self._is_maximized:
            return
        self._drag_origin = (event.x_root - tk.Misc.winfo_x(self), event.y_root - tk.Misc.winfo_y(self))

    def _drag_move(self, event) -> None:
        if self._drag_origin is None or self._is_maximized:
            return
        pos_x = event.x_root - self._drag_origin[0]
        pos_y = event.y_root - self._drag_origin[1]
        tk.Wm.wm_geometry(self, f"+{pos_x}+{pos_y}")

    def _drag_end(self, _event=None) -> None:
        self._drag_origin = None

    def _toggle_maximize(self) -> None:
        if not self.custom_titlebar:
            return
        try:
            if self._is_maximized:
                if self._normal_geometry is not None:
                    width, height, pos_x, pos_y = self._normal_geometry
                    tk.Wm.wm_geometry(self, f"{width}x{height}+{pos_x}+{pos_y}")
                self._is_maximized = False
            else:
                self._normal_geometry = (
                    tk.Misc.winfo_width(self), tk.Misc.winfo_height(self),
                    tk.Misc.winfo_x(self), tk.Misc.winfo_y(self),
                )
                left, top, right, bottom = get_work_area(self)
                tk.Wm.wm_geometry(self, f"{right - left}x{bottom - top}+{left}+{top}")
                self._is_maximized = True
        except tk.TclError:
            pass
        grip = getattr(self, "resize_grip", None)
        if grip is not None:
            if self._is_maximized:
                grip.place_forget()
            else:
                place_overlay(grip, relx=1.0, rely=1.0, anchor="se")
                grip.tkraise()

    def _minimize_window(self) -> None:
        if not self.custom_titlebar:
            self.iconify()
            return
        try:
            self._minimized = True
            self.update_idletasks()
            self.overrideredirect(False)
            self.iconify()
        except tk.TclError:
            self._minimized = False

    def _on_map(self, event) -> None:
        """When the window comes back from the taskbar, hide the native frame again."""
        if event.widget is not self or not self._minimized:
            return
        self._minimized = False
        self.after(15, self._restore_borderless)

    def _restore_borderless(self) -> None:
        try:
            self.update_idletasks()
            self.overrideredirect(True)
            tk.Wm.wm_state(self, "normal")
            self._enable_taskbar_entry()
        except tk.TclError:
            pass

    def _enable_taskbar_entry(self) -> None:
        """Borderless windows get no taskbar button by default; mark this one as a normal application window."""
        if not sys.platform.startswith("win"):
            return
        try:
            import ctypes

            gwl_exstyle = -20
            ws_ex_appwindow = 0x00040000
            ws_ex_toolwindow = 0x00000080
            user32 = ctypes.windll.user32
            hwnd = user32.GetParent(self.winfo_id()) or self.winfo_id()
            style = user32.GetWindowLongW(hwnd, gwl_exstyle)
            style = (style & ~ws_ex_toolwindow) | ws_ex_appwindow
            user32.SetWindowLongW(hwnd, gwl_exstyle, style)
            self.withdraw()
            self.after(30, self._after_taskbar_refresh)
        except Exception:
            pass

    def _after_taskbar_refresh(self) -> None:
        try:
            self.deiconify()
            self.focus_force()
        except tk.TclError:
            pass

    def _apply_rounded_corners(self) -> None:
        """Ask Windows 11 for rounded window corners (silently ignored on older Windows versions)."""
        if not sys.platform.startswith("win"):
            return
        try:
            import ctypes

            hwnd = ctypes.windll.user32.GetParent(self.winfo_id()) or self.winfo_id()
            dwmwa_window_corner_preference = 33
            dwmwcp_round = ctypes.c_int(2)
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, dwmwa_window_corner_preference, ctypes.byref(dwmwcp_round), ctypes.sizeof(dwmwcp_round)
            )
        except Exception:
            pass

    def _ensure_focus(self, _event=None) -> None:
        """Borderless windows do not always receive keyboard focus on Windows; force it on click."""
        try:
            if self.focus_displayof() is None:
                self.focus_force()
        except (KeyError, tk.TclError):
            pass

    def _resize_start(self, event) -> None:
        self._resize_origin = (event.x_root, event.y_root, tk.Misc.winfo_width(self), tk.Misc.winfo_height(self))

    def _resize_move(self, event) -> None:
        if self._resize_origin is None or self._is_maximized:
            return
        start_x, start_y, start_w, start_h = self._resize_origin
        scale = self._window_scale()
        width = max(int(self._min_size[0] * scale), start_w + event.x_root - start_x)
        height = max(int(self._min_size[1] * scale), start_h + event.y_root - start_y)
        tk.Wm.wm_geometry(self, f"{width}x{height}")

    def _resize_end(self, _event=None) -> None:
        self._resize_origin = None

    def _finish_custom_chrome(self) -> None:
        self.bind("<Map>", self._on_map, add="+")
        self.bind_all("<ButtonPress-1>", self._ensure_focus, add="+")
        self.resize_grip = ctk.CTkLabel(
            self.shell, text="◢", width=18, height=18, font=self.font_footer,
            text_color=C_MUTED, fg_color="transparent", cursor="size_nw_se",
        )
        place_overlay(self.resize_grip, relx=1.0, rely=1.0, anchor="se")
        self.resize_grip.bind("<ButtonPress-1>", self._resize_start, add="+")
        self.resize_grip.bind("<B1-Motion>", self._resize_move, add="+")
        self.resize_grip.bind("<ButtonRelease-1>", self._resize_end, add="+")
        self.resize_grip.tkraise()
        self.after(150, self._enable_taskbar_entry)
        self.after(250, self._apply_rounded_corners)

    # ------------------------------------------------------------------ cards (all always visible)
    def _card(self, title: str, row: int, column: int, columnspan: int = 1) -> tuple[ctk.CTkFrame, ctk.CTkLabel]:
        card = ctk.CTkFrame(self.body, fg_color=C_CARD, corner_radius=CARD_RADIUS,
                            border_width=1, border_color=C_BORDER)
        card.grid(row=row, column=column, columnspan=columnspan, sticky="nsew", padx=4, pady=4)
        header = ctk.CTkFrame(card, fg_color="transparent")
        header.pack(fill="x", padx=14, pady=(10, 4))
        ctk.CTkLabel(header, text=title, font=self.font_heading, text_color=C_TEXT,
                     anchor="e", justify="right").pack(side="right")
        summary = ctk.CTkLabel(header, text="", font=self.font_small, text_color=C_MUTED)
        summary.pack(side="right", padx=8)
        content = ctk.CTkFrame(card, fg_color="transparent")
        content.pack(fill="both", expand=True)
        content.header = header  # small tools (select all / none) are packed into the header
        return content, summary

    def _watch_summaries(self) -> None:
        for variable in [*self.option_vars, *self.column_vars.values()]:
            variable.trace_add("write", lambda *_args: self._refresh_summaries())

    def _refresh_summaries(self) -> None:
        enabled = sum(1 for variable in self.option_vars if variable.get())
        self.options_summary.configure(text=f"({to_arabic_digits(enabled)} من {to_arabic_digits(len(self.option_vars))})")
        chosen = sum(1 for variable in self.column_vars.values() if variable.get())
        self.columns_summary.configure(text=f"({to_arabic_digits(chosen)} من {to_arabic_digits(len(self.column_vars))})")

    # ------------------------------------------------------------------ section 1: company/period + three fixed source tiles
    def _build_sources_section(self) -> None:
        card = ctk.CTkFrame(self.body, fg_color=C_CARD, corner_radius=CARD_RADIUS,
                            border_width=1, border_color=C_BORDER)
        card.grid(row=0, column=0, columnspan=len(MIDDLE_WEIGHTS), sticky="nsew", padx=4, pady=4)

        meta_row = ctk.CTkFrame(card, fg_color="transparent")
        meta_row.pack(fill="x", padx=14, pady=(10, 4))
        ctk.CTkLabel(meta_row, text="ملفات المقارنة", font=self.font_heading,
                     text_color=C_TEXT).pack(side="right", padx=(0, 18))
        ctk.CTkLabel(meta_row, text="اسم الشركة", font=self.font_small_bold, text_color=C_TEXT).pack(side="right", padx=(0, 6))
        ctk.CTkEntry(meta_row, textvariable=self.company_var, placeholder_text="مثال: شركة النور للتجارة",
                     width=200, height=30, font=self.font_body, justify="right").pack(side="right", padx=(0, 12))
        ctk.CTkLabel(meta_row, text="الشهر (YYYY-MM)", font=self.font_small_bold, text_color=C_TEXT).pack(side="right", padx=(0, 6))
        ctk.CTkEntry(meta_row, textvariable=self.period_var, placeholder_text="2026-11",
                     width=96, height=30, font=self.font_body, justify="center").pack(side="right")
        out = ctk.CTkFrame(meta_row, fg_color="transparent")
        out.pack(side="left")
        ctk.CTkLabel(out, text="مجلد الحفظ", font=self.font_small_bold, text_color=C_TEXT).pack(side="right")
        self.output_label = ctk.CTkLabel(out, text=OUTPUT_DEFAULT_TEXT, font=self.font_small, text_color=C_MUTED,
                                         width=140, anchor="e", justify="right")
        self.output_label.pack(side="right", padx=6)
        ctk.CTkButton(out, text="تغيير…", width=60, height=26, font=self.font_small,
                      fg_color=C_NEUTRAL, hover_color=C_NEUTRAL_HOVER, text_color=C_TEXT,
                      command=self._choose_output_dir).pack(side="right")
        ctk.CTkButton(out, text="افتراضي", width=60, height=26, font=self.font_small,
                      fg_color="transparent", hover_color=C_NEUTRAL, text_color=C_MUTED,
                      command=self._reset_output_dir).pack(side="right", padx=(0, 4))

        tiles = ctk.CTkFrame(card, fg_color="transparent")
        tiles.pack(fill="x", padx=8, pady=(0, 8))
        for position, source_type in enumerate(SOURCE_TYPES):
            column = len(SOURCE_TYPES) - 1 - position  # right-to-left: the first source sits on the right
            tiles.grid_columnconfigure(column, weight=1, uniform="source_tile")
            self._build_file_tile(tiles, column, source_type)

    def _build_file_tile(self, parent, column: int, source_type: str) -> None:
        meta = SOURCE_META[source_type]
        tile = ctk.CTkFrame(parent, fg_color=C_CARD_ALT, corner_radius=CARD_RADIUS,
                            border_width=1, border_color=C_BORDER)
        tile.grid(row=0, column=column, padx=4, pady=2, sticky="nsew")
        self._bind_card_hover(tile, lambda s=source_type: self._tile_border_color(s))

        head = ctk.CTkFrame(tile, fg_color="transparent")
        head.pack(fill="x", padx=12, pady=(6, 2))
        ctk.CTkLabel(
            head, text=meta["icon"], width=34, height=34, corner_radius=9,
            fg_color=meta["color"], text_color="white", font=self.font_icon,
        ).pack(side="right")
        texts = ctk.CTkFrame(head, fg_color="transparent")
        texts.pack(side="right", fill="x", expand=True, padx=(0, 10))
        ctk.CTkLabel(texts, text=source_type, font=self.font_heading, text_color=C_TEXT,
                     anchor="e", justify="right").pack(fill="x")
        ctk.CTkLabel(texts, text=meta["caption"], font=self.font_small, text_color=C_MUTED,
                     anchor="e", justify="right").pack(fill="x")

        info = ctk.CTkFrame(tile, fg_color="transparent")
        info.pack(fill="x", padx=14, pady=(0, 2))
        name_label = ctk.CTkLabel(info, text="", font=self.font_small, text_color=C_MUTED,
                                  anchor="e", justify="right")
        name_label.pack(side="right")
        tx_caption = ctk.CTkLabel(info, text="", font=self.font_small, anchor="w", justify="left")
        tx_caption.pack(side="left")
        toggle = ctk.CTkFrame(tile, fg_color=C_NEUTRAL, corner_radius=10)
        toggle.pack(fill="x", padx=12, pady=(2, 6))
        tx_buttons: dict[str, ctk.CTkButton] = {}
        for value in TRANSACTION_TYPES:
            button = ctk.CTkButton(
                toggle, text=value, height=26, corner_radius=8, font=self.font_small_bold,
                fg_color="transparent", hover_color=C_NEUTRAL_HOVER, text_color=C_TEXT,
                command=lambda v=value, s=source_type: self._set_tx_type(s, v),
            )
            button.pack(side="right", fill="x", expand=True, padx=3, pady=2)
            tx_buttons[value] = button

        actions = ctk.CTkFrame(tile, fg_color="transparent")
        actions.pack(fill="x", padx=12, pady=(0, 8))
        choose = ctk.CTkButton(
            actions, text="اختيار الملف…", height=30, font=self.font_bold,
            fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER,
            command=lambda s=source_type: self._choose_file(s),
        )
        choose.pack(side="right", fill="x", expand=True)
        remove = ctk.CTkButton(
            actions, text="✕  إزالة", width=84, height=30, font=self.font_body,
            fg_color=C_NEUTRAL, hover_color=C_NEUTRAL_HOVER, text_color=C_TEXT,
            text_color_disabled=C_MUTED, state="disabled",
            command=lambda s=source_type: self._clear_file(s),
        )
        remove.pack(side="right", padx=(0, 8))

        self.file_widgets[source_type] = {
            "tile": tile, "name": name_label, "tx_caption": tx_caption,
            "tx_buttons": tx_buttons, "choose": choose, "remove": remove,
        }
        self._refresh_file_tile(source_type)

    def _tile_border_color(self, source_type: str):
        return C_BORDER_OK if self.file_paths.get(source_type) is not None else C_BORDER

    def _refresh_file_tile(self, source_type: str) -> None:
        widgets = self.file_widgets[source_type]
        path = self.file_paths[source_type]
        if path is None:
            widgets["name"].configure(text="لم يتم اختيار ملف بعد", text_color=C_MUTED, font=self.font_small)
            widgets["choose"].configure(text="اختيار الملف…")
            widgets["remove"].configure(state="disabled")
        else:
            widgets["name"].configure(text=shorten_filename(path.name, 24), text_color=C_TEXT, font=self.font_small_bold)
            widgets["choose"].configure(text="تغيير الملف…")
            widgets["remove"].configure(state="normal")
        widgets["tile"].configure(border_color=self._tile_border_color(source_type))

        tx_value = self.tx_type_vars[source_type].get()
        chosen = tx_value in TRANSACTION_TYPES
        widgets["tx_caption"].configure(
            text="✓ نوع الملف محدد" if chosen else "نوع الملف (إلزامي)*",
            text_color=C_MUTED if chosen else C_DANGER_TEXT,
        )
        for value, button in widgets["tx_buttons"].items():
            selected = value == tx_value
            button.configure(
                fg_color=C_PRIMARY if selected else "transparent",
                hover_color=C_PRIMARY_HOVER if selected else C_NEUTRAL_HOVER,
                text_color="white" if selected else C_TEXT,
            )

    def _set_tx_type(self, source_type: str, value: str) -> None:
        self.tx_type_vars[source_type].set(value)
        self._refresh_file_tile(source_type)

    def _choose_file(self, source_type: str) -> None:
        selected = filedialog.askopenfilename(
            title=f"اختر ملف {source_type}",
            initialdir=self.last_dialog_dir,
            filetypes=[("ملفات Excel و CSV", "*.xlsx *.xlsm *.xls *.csv"), ("كل الملفات", "*.*")],
        )
        if not selected:
            return
        path = Path(selected)
        self.file_paths[source_type] = path
        self.last_dialog_dir = str(path.parent)
        self._refresh_file_tile(source_type)

    def _clear_file(self, source_type: str) -> None:
        self.file_paths[source_type] = None
        self._refresh_file_tile(source_type)

    # ------------------------------------------------------------------ section 2: options
    def _add_option(self, card, text: str, variable: tk.BooleanVar) -> None:
        row = ctk.CTkFrame(card, fg_color="transparent")
        row.pack(fill="x", padx=14, pady=3)
        ctk.CTkCheckBox(row, text="", variable=variable, width=24,
                        checkbox_width=20, checkbox_height=20).pack(side="right")
        label = ctk.CTkLabel(row, text=text, font=self.font_small, text_color=C_TEXT, wraplength=200,
                             anchor="e", justify="right", cursor="hand2")
        label.pack(side="right", fill="x", expand=True)
        label.bind("<Button-1>", lambda _e: variable.set(not variable.get()))

    def _build_options_section(self) -> None:
        content, self.options_summary = self._card("خيارت المراجعة", row=1, column=2)
        self._add_option(content, "دمج بنود الفاتورة الواحدة (معفي + خاضع)", self.merge_lines_var)
        self._add_option(content, "تجاهل فروق القروش (حتى 0.05 جنيه)", self.ignore_cents_var)
        self._add_option(content, "تجاهل الشرطات والمسافات في رقم التسجيل", self.ignore_separators_var)
        self._add_option(content, "تجاهل الأخطاء الإملائية البسيطة (تشابه 65%+)", self.ignore_typos_var)

    # ------------------------------------------------------------------ section 3: columns
    def _build_columns_section(self) -> None:
        content, self.columns_summary = self._card("الاعمدة المطلوب مقارنتها", row=1, column=1)
        for text, flag in (("إلغاء الكل", False), ("تحديد الكل", True)):
            ctk.CTkButton(content.header, text=text, width=78, height=24, font=self.font_small,
                          fg_color=C_NEUTRAL, hover_color=C_NEUTRAL_HOVER, text_color=C_TEXT,
                          command=lambda v=flag: self._set_all_columns(v)).pack(side="left", padx=(4, 0))
        grid = ctk.CTkFrame(content, fg_color="transparent")
        grid.pack(fill="x", padx=14, pady=(2, 0))
        for grid_col in range(COLUMNS_PER_ROW):
            grid.grid_columnconfigure(grid_col, weight=1, uniform="column_choice")
        for position, column in enumerate(COMPARABLE_COLUMNS):
            grid_row, offset = divmod(position, COLUMNS_PER_ROW)
            ctk.CTkCheckBox(
                grid, text=column, variable=self.column_vars[column], font=self.font_small,
                checkbox_width=20, checkbox_height=20,
            ).grid(row=grid_row, column=COLUMNS_PER_ROW - 1 - offset, padx=2, pady=3, sticky="e")
        ctk.CTkLabel(content, text="غير المحدد يُتجاهل كلياً", font=self.font_small, text_color=C_MUTED,
                     ).pack(side="bottom", pady=(0, 4))

    def _set_all_columns(self, value: bool) -> None:
        for variable in self.column_vars.values():
            variable.set(value)

    def _selected_columns(self) -> tuple[str, ...]:
        return tuple(c for c in COMPARABLE_COLUMNS if self.column_vars[c].get())

    # ------------------------------------------------------------------ section 4: Master Sheet & Multi-Month Reports
    def _build_consolidated_section(self) -> None:
        content, _summary = self._card("التقارير المجمعة", row=1, column=0)
        ctk.CTkButton(
            content.header, text="⟳", width=30, height=24, font=self.font_body,
            fg_color=C_NEUTRAL, hover_color=C_NEUTRAL_HOVER, text_color=C_TEXT,
            command=self._refresh_multimonth_controls,
        ).pack(side="left")

        ctk.CTkButton(
            content, text="شيت مجمع لكل المراجعات", height=32, font=self.font_bold,
            fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, command=self._generate_master_sheet,
        ).pack(fill="x", padx=14, pady=(2, 6))

        picker = ctk.CTkFrame(content, fg_color="transparent")
        picker.pack(fill="x", padx=14)
        self.mm_company_menu = ctk.CTkOptionMenu(
            picker, values=["لا توجد مراجعات محفوظة"], width=130, height=30,
            font=self.font_small, dropdown_font=self.font_small,
            fg_color=C_CARD_ALT, button_color=C_NEUTRAL_HOVER, button_hover_color=C_NEUTRAL_HOVER,
            text_color=C_TEXT, dropdown_text_color=C_TEXT,
            command=lambda _c: self._refresh_periods_for_company(),
        )
        self.mm_company_menu.pack(side="right", anchor="n")
        lb_frame = tk.Frame(picker, bg="#FFFFFF", bd=1, relief="solid")
        lb_frame.pack(side="left", fill="both", expand=True, padx=(0, 8))
        self.mm_periods_listbox = tk.Listbox(
            lb_frame, selectmode=tk.EXTENDED, height=3, exportselection=False,
            font=("Segoe UI", 10) if sys.platform.startswith("win") else ("Helvetica", 10), justify="right",
        )
        self.mm_periods_listbox.pack(side="left", fill="both", expand=True)
        lb_scroll = tk.Scrollbar(lb_frame, orient="vertical", command=self.mm_periods_listbox.yview)
        lb_scroll.pack(side="right", fill="y")
        self.mm_periods_listbox.configure(yscrollcommand=lb_scroll.set)

        ctk.CTkButton(
            content, text="تقرير مجمع للشهور المحددة", height=32, font=self.font_bold,
            fg_color=C_GREEN, hover_color=C_GREEN_HOVER, command=self._generate_multimonth_report,
        ).pack(fill="x", padx=14, pady=(6, 10))

    def _refresh_multimonth_controls(self) -> None:
        records = load_saved_reviews()
        companies = sorted({str(r.get("company_name", "")).strip() for r in records if str(r.get("company_name", "")).strip()})
        if not companies:
            self.mm_company_menu.configure(values=["لا توجد مراجعات محفوظة"])
            self.mm_company_menu.set("لا توجد مراجعات محفوظة")
            self.mm_periods_listbox.delete(0, tk.END)
            return

        current = self.mm_company_menu.get()
        typed_company = self.company_var.get().strip()
        selected_company = (
            typed_company if typed_company in companies
            else current if current in companies
            else companies[0]
        )
        self.mm_company_menu.configure(values=companies)
        self.mm_company_menu.set(selected_company)
        self._refresh_periods_for_company()

    def _refresh_periods_for_company(self) -> None:
        company = self.mm_company_menu.get()
        records = load_saved_reviews()
        company_norm = normalize_arabic_text(company)
        periods = sorted({
            str(r.get("period", "")).strip()
            for r in records
            if normalize_arabic_text(r.get("company_name", "")) == company_norm and str(r.get("period", "")).strip()
        })
        self.mm_periods_listbox.delete(0, tk.END)
        for p in periods:
            self.mm_periods_listbox.insert(tk.END, p)
        if periods:
            self.mm_periods_listbox.select_set(0, tk.END)

    def _target_output_dirs(self) -> list[Path]:
        if self.output_dir is not None:
            return [self.output_dir]
        for source_type in SOURCE_TYPES:
            chosen = self.file_paths[source_type]
            if chosen is not None:
                return [chosen.parent]
        if self.last_report_path is not None:
            return [self.last_report_path.parent]
        return [Path.home() / "Documents"]

    def _generate_master_sheet(self) -> None:
        records = load_saved_reviews()
        if not records:
            messagebox.showinfo("لا توجد بيانات", "لا توجد مراجعات محفوظة لإنشاء الشيت المجمع.")
            return
        try:
            wb = build_master_workbook(records)
            filename = f"Master_Reviewed_Files_{datetime.now():%Y-%m-%d_%H-%M-%S}.xlsx"
            saved_path = save_workbook(wb, filename, self._target_output_dirs())
            self.last_report_path = saved_path
            self._append_session_log("نجاح", f"تم إنشاء الشيت المجمع ({len(records)} مراجعة محفوظة) في: {saved_path.name}")
            if messagebox.askyesno("تم إنشاء الشيت المجمع", f"تم حفظ الشيت المجمع بنجاح:\n{saved_path.name}\n\nهل تريد فتحه الآن؟"):
                open_with_default_app(saved_path)
        except Exception as exc:
            self._append_session_log("خطأ", f"فشل إنشاء الشيت المجمع: {exc}")
            messagebox.showerror("خطأ", describe_error(exc))

    def _generate_multimonth_report(self) -> None:
        company = self.mm_company_menu.get()
        if not company or company == "لا توجد مراجعات محفوظة":
            messagebox.showwarning("بيانات ناقصة", "اختر شركة لديها مراجعات سابقة محفوظة.")
            return
        indices = self.mm_periods_listbox.curselection()
        selected_periods = [self.mm_periods_listbox.get(i) for i in indices]
        if not selected_periods:
            messagebox.showwarning("تحديد الشهور", "حدد شهراً واحداً أو أكثر من القائمة لإنشاء التقرير المجمع.")
            return

        records = load_saved_reviews()
        diff_rows = build_multimonth_difference_rows(records, company, selected_periods)
        if not diff_rows:
            messagebox.showinfo("لا توجد اختلافات", "لا توجد اختلافات محفوظة للشركة والشهور المحددة.")
            return

        try:
            wb = build_multimonth_workbook(records, company, selected_periods)
            periods_tag = "_".join(selected_periods[:4]) + ("_etc" if len(selected_periods) > 4 else "")
            filename = build_report_filename(company, periods_tag, prefix="MultiMonth_Diffs")
            saved_path = save_workbook(wb, filename, self._target_output_dirs())
            self.last_report_path = saved_path
            self._append_session_log(
                "نجاح",
                f"تم إنشاء التقرير المجمع للشركة [{company}] للشهور ({', '.join(selected_periods)}) | عدد بنود الاختلاف: {len(diff_rows)} | الملف: {saved_path.name}",
            )
            if messagebox.askyesno(
                "تم إنشاء التقرير المجمع",
                f"تم إنشاء التقرير المجمع بنجاح ({len(diff_rows)} بند اختلاف):\n{saved_path.name}\n\nهل تريد فتحه الآن؟",
            ):
                open_with_default_app(saved_path)
        except Exception as exc:
            self._append_session_log("خطأ", f"فشل إنشاء التقرير المجمع: {exc}")
            messagebox.showerror("خطأ", describe_error(exc))

    # ------------------------------------------------------------------ run area and results
    def _build_results_card(self) -> None:
        """Fixed-height strip (two comparison rows at most) so showing results never moves the layout."""
        self.results_card = ctk.CTkFrame(self.body, fg_color=C_CARD, corner_radius=CARD_RADIUS,
                                         border_width=1, border_color=C_BORDER, height=RESULTS_HEIGHT)
        self.results_card.grid(row=2, column=0, columnspan=len(MIDDLE_WEIGHTS), sticky="ew", padx=4, pady=4)
        self.results_card.pack_propagate(False)
        ctk.CTkLabel(self.results_card, text="نتيجة المطابقة", font=self.font_heading,
                     text_color=C_TEXT, anchor="e", justify="right").pack(fill="x", padx=14, pady=(6, 0))
        self.results_inner = ctk.CTkFrame(self.results_card, fg_color="transparent")
        self.results_inner.pack(fill="both", expand=True)
        self._clear_results()

    def _clear_results(self) -> None:
        for child in list(self.results_inner.winfo_children()):
            child.destroy()
        ctk.CTkLabel(self.results_inner, text="ستظهر ملخصات المطابقة وأزرار فتح التقارير هنا بعد التشغيل.",
                     font=self.font_small, text_color=C_MUTED, anchor="e", justify="right",
                     ).pack(fill="x", padx=14, pady=(6, 0))

    def _build_action_area(self) -> None:
        bar = ctk.CTkFrame(self.body, fg_color="transparent")
        bar.grid(row=3, column=0, columnspan=len(MIDDLE_WEIGHTS), sticky="ew", padx=4, pady=(4, 0))
        self.run_button = ctk.CTkButton(
            bar, text="بدء المطابقة وإنشاء التقرير", width=270, height=40, font=self.font_big,
            fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER, corner_radius=12, command=self._start,
        )
        self.run_button.pack(side="right")
        self.status_label = ctk.CTkLabel(bar, text="", font=self.font_small, text_color=C_MUTED,
                                         anchor="e", justify="right")
        self.status_label.pack(side="right", fill="x", expand=True, padx=14)
        self.progress_bar = ctk.CTkProgressBar(bar, mode="indeterminate", height=6, width=240)
        self.progress_bar.set(0)  # packed only while a comparison runs

    def _render_results(self) -> None:
        for child in list(self.results_inner.winfo_children()):
            child.destroy()
        for outcome in self._run_outcomes:
            self._build_result_block(self.results_inner, outcome, show_title=len(self._run_outcomes) > 1)

    def _build_result_block(self, parent, outcome: ComparisonOutcome, show_title: bool) -> None:
        result = outcome.result
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", padx=14, pady=1)
        title = f"{outcome.job.type_1}  ↔  {outcome.job.type_2}" if show_title else "نتيجة المقارنة"
        ctk.CTkLabel(row, text=title, font=self.font_bold, text_color=C_TEXT, width=210,
                     anchor="e", justify="right").pack(side="right")
        definitions = [
            ("متطابقة تماماً", "ok", result.matched_count),
            ("بها اختلافات", "warn", result.modified_count),
            ("في ملف واحد فقط", "bad", result.missing_count),
            ("فواتير مكررة", "dup", result.duplicates_count),
        ]
        for caption, tone, value in definitions:
            ctk.CTkLabel(row, text=f"{caption}: {value:,}", font=self.font_small_bold, text_color=C_TEXT,
                         fg_color=TILE_COLORS[tone], corner_radius=9, width=150, height=30,
                         ).pack(side="right", padx=3)
        ctk.CTkButton(row, text="فتح التقرير", width=100, height=30, font=self.font_small_bold,
                      fg_color=C_GREEN, hover_color=C_GREEN_HOVER,
                      command=lambda p=outcome.report_path: self._open_report_path(p)).pack(side="left")
        ctk.CTkButton(row, text="فتح المجلد", width=90, height=30, font=self.font_small,
                      fg_color=C_NEUTRAL, hover_color=C_NEUTRAL_HOVER, text_color=C_TEXT,
                      command=lambda p=outcome.report_path: self._open_folder_of(p)).pack(side="left", padx=6)

    # ------------------------------------------------------------------ floating Log panel
    def _build_floating_log_panel(self) -> None:
        self.log_panel = ctk.CTkFrame(
            self.stage,
            width=LOG_PANEL_WIDTH,
            height=LOG_PANEL_HEIGHT,
            corner_radius=12,
            fg_color=C_CARD,
            border_width=2,
            border_color=C_PRIMARY,
        )
        self.log_panel.pack_propagate(False)

        head = ctk.CTkFrame(self.log_panel, fg_color="transparent")
        head.pack(fill="x", padx=12, pady=(10, 4))

        ctk.CTkLabel(head, text="سجل العمليات والملاحظات (Log)", font=self.font_bold,
                     text_color=C_TEXT, anchor="e").pack(side="right")

        ctk.CTkButton(head, text="✕", width=30, height=28, font=self.font_body,
                      fg_color="transparent", hover_color=C_NEUTRAL, text_color=C_MUTED,
                      command=self._close_log_panel).pack(side="left")

        ctk.CTkButton(head, text="مسح العرض", width=85, height=28, font=self.font_small,
                      fg_color=C_NEUTRAL, hover_color=C_NEUTRAL_HOVER, text_color=C_TEXT,
                      command=self._clear_session_logs).pack(side="left", padx=(0, 6))

        text_container = tk.Frame(self.log_panel, bg="#1E222A")
        text_container.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        v_scroll = tk.Scrollbar(text_container, orient="vertical")
        h_scroll = tk.Scrollbar(text_container, orient="horizontal")

        self.log_text = tk.Text(
            text_container,
            wrap="none",
            font=("Consolas", 10) if sys.platform.startswith("win") else ("Menlo", 10),
            bg="#1E222A",
            fg="#E5E7EB",
            insertbackground="#FFFFFF",
            relief="flat",
            padx=8,
            pady=6,
            yscrollcommand=v_scroll.set,
            xscrollcommand=h_scroll.set,
        )
        v_scroll.configure(command=self.log_text.yview)
        h_scroll.configure(command=self.log_text.xview)

        h_scroll.pack(side="bottom", fill="x")
        v_scroll.pack(side="right", fill="y")
        self.log_text.pack(side="left", fill="both", expand=True)

        self.log_text.tag_configure("info", foreground="#93C5FD")
        self.log_text.tag_configure("success", foreground="#86EFAC")
        self.log_text.tag_configure("warning", foreground="#FDE047")
        self.log_text.tag_configure("error", foreground="#FCA5A5")
        self.log_text.tag_configure("exclude", foreground="#FDBA74")
        self.log_text.tag_configure("merge", foreground="#C4B5FD")

    def _classify_log_tag(self, category: str) -> str:
        if "خطأ" in category:
            return "error"
        if "تحذير" in category or "تنبيه" in category or "غير معروفة" in category:
            return "warning"
        if "استبعاد" in category:
            return "exclude"
        if "دمج" in category:
            return "merge"
        if "نجاح" in category or "ملخص" in category:
            return "success"
        return "info"

    def _append_session_log(self, category: str, details: str, timestamp: Optional[str] = None) -> None:
        entry = LogEntry(
            timestamp=timestamp or datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            category=category,
            details=details,
        )
        self._session_logs.append(entry)
        self._render_log_entry(entry)

    def _render_log_entry(self, entry: LogEntry) -> None:
        tag = self._classify_log_tag(entry.category)
        line = f"[{entry.timestamp}] [{entry.category}] {entry.details}\n"
        self.log_text.configure(state="normal")
        self.log_text.insert(tk.END, line, tag)
        self.log_text.see(tk.END)
        self.log_text.configure(state="disabled")

    def _clear_session_logs(self) -> None:
        self._session_logs.clear()
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state="disabled")

    def _toggle_log_panel(self) -> None:
        if self._log_panel_open:
            self._close_log_panel()
        else:
            self._open_log_panel()

    def _open_log_panel(self) -> None:
        self._close_history_panel()
        self._log_panel_open = True
        place_overlay(self.log_panel, relx=0.02, rely=0.03, anchor="nw")
        self.log_panel.tkraise()

    def _close_log_panel(self) -> None:
        self._log_panel_open = False
        self.log_panel.place_forget()

    # ------------------------------------------------------------------ History drawer
    def _build_history_panel(self) -> None:
        # width / height belong to the constructor; place() below only receives relative geometry.
        self.history_panel = ctk.CTkFrame(
            self.stage, width=HISTORY_PANEL_WIDTH, height=HISTORY_PANEL_HEIGHT, corner_radius=0,
            fg_color=C_CARD, border_width=1, border_color=C_BORDER,
        )
        self.history_panel.pack_propagate(False)

        head = ctk.CTkFrame(self.history_panel, fg_color="transparent")
        head.pack(fill="x", padx=14, pady=(12, 4))
        ctk.CTkLabel(head, text="سجل المقارنات (History)", font=self.font_heading,
                     text_color=C_TEXT, anchor="e").pack(side="right")
        ctk.CTkButton(head, text="✕", width=30, height=28, font=self.font_body,
                      fg_color="transparent", hover_color=C_NEUTRAL, text_color=C_MUTED,
                      command=self._close_history_panel).pack(side="left")
        self.history_count_label = ctk.CTkLabel(head, text="", font=self.font_small, text_color=C_MUTED)
        self.history_count_label.pack(side="left", padx=(0, 8))

        ctk.CTkLabel(
            self.history_panel,
            text="افتح التقرير أو أي ملف أصلي لكل عملية مقارنة. الملفات المنقولة أو المحذوفة تظهر بحالة «غير موجود».",
            font=self.font_small, text_color=C_MUTED, anchor="e", justify="right", wraplength=HISTORY_PANEL_WIDTH - 50,
        ).pack(fill="x", padx=16, pady=(0, 6))

        self.history_list = ctk.CTkScrollableFrame(self.history_panel, fg_color="transparent")
        self.history_list.pack(fill="both", expand=True, padx=8, pady=(0, 10))

    def _toggle_history_panel(self) -> None:
        if self._history_panel_open:
            self._close_history_panel()
        else:
            self._open_history_panel()

    def _open_history_panel(self) -> None:
        self._close_log_panel()
        self._history_panel_open = True
        self._refresh_history_panel()
        place_overlay(self.history_panel, relx=0.0, rely=0.0, relheight=1.0, anchor="nw")
        self.history_panel.tkraise()

    def _close_history_panel(self) -> None:
        self._history_panel_open = False
        self.history_panel.place_forget()

    def _refresh_history_panel(self) -> None:
        for child in list(self.history_list.winfo_children()):
            child.destroy()
        self._history_more_button = None
        entries = load_history()
        self._history_reviews = load_saved_reviews()
        self._history_entries = list(reversed(entries))[:HISTORY_VISIBLE_ENTRIES]
        self._history_shown = 0
        self.history_count_label.configure(text=f"({to_arabic_digits(len(entries))} عملية)")
        if not self._history_entries:
            ctk.CTkLabel(
                self.history_list, text="لا توجد عمليات مقارنة محفوظة في السجل بعد.",
                font=self.font_body, text_color=C_MUTED,
            ).pack(pady=40)
            return
        self._render_history_page()

    def _render_history_page(self) -> None:
        if self._history_more_button is not None:
            self._history_more_button.destroy()
            self._history_more_button = None
        end = min(self._history_shown + HISTORY_PAGE_SIZE, len(self._history_entries))
        for entry in self._history_entries[self._history_shown:end]:
            self._build_history_card(describe_history_entry(entry, self._history_reviews))
        self._history_shown = end
        remaining = len(self._history_entries) - end
        if remaining > 0:
            self._history_more_button = ctk.CTkButton(
                self.history_list, text=f"عرض المزيد ({to_arabic_digits(remaining)})", height=34,
                font=self.font_body, fg_color=C_NEUTRAL, hover_color=C_NEUTRAL_HOVER, text_color=C_TEXT,
                command=self._render_history_page,
            )
            self._history_more_button.pack(fill="x", padx=8, pady=8)

    def _build_history_card(self, info: dict) -> None:
        card = ctk.CTkFrame(self.history_list, fg_color=C_CARD_ALT, corner_radius=12,
                            border_width=1, border_color=C_BORDER)
        card.pack(fill="x", padx=4, pady=6)
        self._bind_card_hover(card, lambda: C_BORDER)

        top = ctk.CTkFrame(card, fg_color="transparent")
        top.pack(fill="x", padx=12, pady=(10, 0))
        ctk.CTkLabel(top, text=info["title"], font=self.font_bold, text_color=C_TEXT,
                     anchor="e").pack(side="right")
        ctk.CTkLabel(top, text=info["timestamp"], font=self.font_small, text_color=C_MUTED).pack(side="left")
        if info["subtitle"]:
            ctk.CTkLabel(card, text=info["subtitle"], font=self.font_small, text_color=C_MUTED,
                         anchor="e", justify="right").pack(fill="x", padx=12)
        if info["summary"]:
            ctk.CTkLabel(card, text=info["summary"], font=self.font_small, text_color=C_MUTED,
                         anchor="e", justify="right", wraplength=HISTORY_PANEL_WIDTH - 90).pack(
                fill="x", padx=12, pady=(2, 0))

        report = info["report"]
        self._build_history_row(
            card, icon="▥", color=C_GREEN, label=report["label"], name=report["name"],
            path=report["path"], state=report["state"], guessed=False,
        )
        for item in info["files"]:
            meta = SOURCE_META.get(item["kind"])
            self._build_history_row(
                card, icon=meta["icon"] if meta else "▤", color=meta["color"] if meta else C_MUTED,
                label=item["label"], name=item["name"], path=item["path"], state=item["state"],
                guessed=item["guessed"],
            )
        ctk.CTkFrame(card, fg_color="transparent", height=6).pack()

    def _build_history_row(self, card, icon: str, color, label: str, name: str, path: str,
                           state: str, guessed: bool) -> None:
        row = ctk.CTkFrame(card, fg_color=C_CARD, corner_radius=10)
        row.pack(fill="x", padx=10, pady=3)

        ctk.CTkLabel(row, text=icon, width=30, height=30, corner_radius=8, fg_color=color,
                     text_color="white", font=self.font_icon_small).pack(side="right", padx=(8, 6), pady=8)

        status_text, status_bg, status_fg = FILE_STATE_STYLE[state]
        folder_button = ctk.CTkButton(
            row, text="المجلد", width=58, height=28, font=self.font_small,
            fg_color=C_NEUTRAL, hover_color=C_NEUTRAL_HOVER, text_color=C_TEXT,
            command=lambda p=path, l=label: self._open_folder_with_feedback(p, l),
        )
        folder_button.pack(side="left", padx=(8, 0))
        ctk.CTkButton(
            row, text="فتح", width=52, height=28, font=self.font_small_bold,
            fg_color=C_PRIMARY, hover_color=C_PRIMARY_HOVER,
            command=lambda p=path, l=label: self._open_file_with_feedback(p, l),
        ).pack(side="left", padx=(6, 0))
        ctk.CTkLabel(row, text=status_text, width=70, height=24, corner_radius=8, fg_color=status_bg,
                     text_color=status_fg, font=self.font_small).pack(side="left", padx=(6, 0))

        texts = ctk.CTkFrame(row, fg_color="transparent")
        texts.pack(side="right", fill="x", expand=True, pady=6)
        ctk.CTkLabel(texts, text=label, font=self.font_small_bold, text_color=C_TEXT,
                     anchor="e", justify="right").pack(fill="x")
        shown_name = shorten_filename(name, 26) if name else "—"
        ctk.CTkLabel(texts, text=shown_name, font=self.font_small, text_color=C_MUTED,
                     anchor="e", justify="right").pack(fill="x")
        if state == FILE_STATE_MISSING:
            ctk.CTkLabel(texts, text="غير موجود في المسار المسجل (ربما نُقل أو حُذف)", font=self.font_footer,
                         text_color=C_DANGER_TEXT, anchor="e", justify="right").pack(fill="x")
        elif guessed:
            ctk.CTkLabel(texts, text="المسار مستنتج من مجلد التقرير", font=self.font_footer,
                         text_color=C_MUTED, anchor="e", justify="right").pack(fill="x")

    # ------------------------------------------------------------------ opening files with clear feedback
    def _open_file_with_feedback(self, path_text: str, label: str) -> bool:
        if not path_text:
            messagebox.showinfo(
                "المسار غير مسجل",
                f"مسار «{label}» غير مسجل في السجل لأن هذه العملية أُجريت قبل تفعيل حفظ مسارات الملفات.",
            )
            return False
        if classify_file_state(path_text) != FILE_STATE_AVAILABLE:
            messagebox.showwarning(
                "الملف غير موجود",
                f"تعذر العثور على «{label}» في المسار المسجل:\n{path_text}\n\n"
                "ربما تم نقل الملف أو حذفه أو إعادة تسميته.",
            )
            return False
        if not open_with_default_app(Path(path_text)):
            messagebox.showinfo("تعذر فتح الملف", f"تعذر فتح الملف تلقائياً. موقعه:\n{path_text}")
            return False
        return True

    def _open_folder_with_feedback(self, path_text: str, label: str) -> None:
        if not path_text:
            messagebox.showinfo(
                "المسار غير مسجل",
                f"مسار «{label}» غير مسجل في السجل لأن هذه العملية أُجريت قبل تفعيل حفظ مسارات الملفات.",
            )
            return
        folder = Path(path_text).parent
        try:
            folder_exists = folder.exists()
        except OSError:
            folder_exists = False
        if not folder_exists:
            messagebox.showwarning(
                "المجلد غير موجود",
                f"تعذر العثور على مجلد «{label}»:\n{folder}\n\nربما تم نقله أو حذفه.",
            )
            return
        if not open_with_default_app(folder):
            messagebox.showinfo("تعذر فتح المجلد", f"تعذر فتح المجلد تلقائياً. موقعه:\n{folder}")

    def _open_report_path(self, path: Path) -> None:
        self._open_file_with_feedback(str(path), "التقرير")

    def _open_folder_of(self, path: Path) -> None:
        self._open_folder_with_feedback(str(path), "التقرير")

    def _open_report(self) -> None:
        if self.last_report_path:
            self._open_report_path(self.last_report_path)

    def _open_report_folder(self) -> None:
        if self.last_report_path:
            self._open_folder_of(self.last_report_path)

    # ------------------------------------------------------------------ keyboard / theme
    def _on_escape(self, _event=None) -> None:
        if self._history_panel_open:
            self._close_history_panel()
        elif self._log_panel_open:
            self._close_log_panel()

    def _toggle_theme(self) -> None:
        ctk.set_appearance_mode("dark" if self.theme_switch.get() else "light")
        self._apply_listbox_theme()

    def _apply_listbox_theme(self) -> None:
        """The periods list is a plain tk widget, so it needs explicit colours for light / dark mode."""
        dark = str(ctk.get_appearance_mode()).lower() == "dark"
        try:
            self.mm_periods_listbox.configure(
                bg="#2C2C2E" if dark else "#FFFFFF", fg="#F5F5F7" if dark else "#1D1D1F",
                selectbackground="#0A84FF", selectforeground="#FFFFFF",
                highlightthickness=0, borderwidth=0, relief="flat",
            )
            self.mm_periods_listbox.master.configure(bg="#3A3A3C" if dark else "#D1D1D6")
        except (tk.TclError, AttributeError):
            pass

    # ------------------------------------------------------------------ actions
    def _choose_output_dir(self) -> None:
        selected = filedialog.askdirectory(title="اختر مجلد حفظ التقرير", initialdir=self.last_dialog_dir)
        if selected:
            self.output_dir = Path(selected)
            self.output_label.configure(text=shorten_filename(selected, 24), text_color=C_TEXT)
            self._refresh_summaries()

    def _reset_output_dir(self) -> None:
        self.output_dir = None
        self.output_label.configure(text=OUTPUT_DEFAULT_TEXT, text_color=C_MUTED)
        self._refresh_summaries()

    def _set_busy(self, busy: bool) -> None:
        self._busy = busy
        if busy:
            self.run_button.configure(state="disabled", text="جاري الفحص والمطابقة...")
            self.progress_bar.pack(side="left", padx=(6, 0))
            self.progress_bar.start()
        else:
            self.run_button.configure(state="normal", text="بدء المطابقة وإنشاء التقرير")
            self.progress_bar.stop()
            self.progress_bar.pack_forget()

    def _start(self) -> None:
        if self._busy:
            return
        selected_types = [source for source in SOURCE_TYPES if self.file_paths[source] is not None]
        pairs = plan_comparisons(selected_types)
        if not pairs:
            messagebox.showwarning(
                "بيانات ناقصة",
                "اختر ملفين على الأقل من الأقسام الثلاثة (SAP / الفاتورة الإلكترونية / إكسل التفريغ) قبل البدء.",
            )
            return
        missing_type = [s for s in selected_types if self.tx_type_vars[s].get() not in TRANSACTION_TYPES]
        if missing_type:
            messagebox.showwarning(
                "نوع الملف إلزامي",
                "يجب تحديد نوع الملف (بيع Sales أو شراء Purchases) لكل ملف مختار قبل بدء المقارنة:\n"
                + "\n".join(f"• {source}" for source in missing_type),
            )
            return
        for source in selected_types:
            path = self.file_paths[source]
            if path is None or not path.exists():
                messagebox.showerror("ملف غير موجود", f"تعذر العثور على ملف {source}:\n{path}")
                return

        jobs = [
            ComparisonJob(
                type_1=first, type_2=second,
                path_1=self.file_paths[first], path_2=self.file_paths[second],
                tx_1=self.tx_type_vars[first].get(), tx_2=self.tx_type_vars[second].get(),
            )
            for first, second in pairs
        ]
        if any(same_file(job.path_1, job.path_2) for job in jobs):
            if not messagebox.askyesno("نفس الملف", "اخترت الملف نفسه مرتين. هل تريد المتابعة؟"):
                return

        selected_columns = self._selected_columns()
        if not selected_columns:
            messagebox.showwarning("لا توجد أعمدة", "حدد عموداً واحداً على الأقل للمقارنة.")
            return

        company_name = self.company_var.get().strip() or "شركة غير محددة"
        period = self.period_var.get().strip()
        options = ComparisonOptions(
            ignore_small_cent_differences=self.ignore_cents_var.get(),
            ignore_tax_id_separators=self.ignore_separators_var.get(),
            ignore_minor_text_typos=self.ignore_typos_var.get(),
            merge_exempt_and_taxable_lines=self.merge_lines_var.get(),
            party_similarity_threshold=PARTY_SIMILARITY_THRESHOLD,
            selected_columns=selected_columns,
        )

        self._run_outcomes = []
        self._clear_results()
        self._set_busy(True)
        self.status_label.configure(text="جاري البدء...")
        threading.Thread(
            target=self._worker,
            args=(jobs, company_name, period, options, self.output_dir),
            daemon=True,
        ).start()
        self.after(100, self._poll_events)

    def _worker(
        self,
        jobs: list[ComparisonJob],
        company_name: str,
        period: str,
        options: ComparisonOptions,
        output_dir: Optional[Path],
    ) -> None:
        try:
            total = len(jobs)
            default_dir = jobs[0].path_1.parent
            for index, job in enumerate(jobs, start=1):
                prefix = f"({index}/{total}) " if total > 1 else ""
                label_1 = f"{job.type_1} ({job.tx_1})"
                label_2 = f"{job.type_2} ({job.tx_2})"
                comparer = InvoiceComparer(
                    options, progress=lambda msg, p=prefix: self._events.put(("progress", p + msg)),
                )
                result = comparer.compare(
                    job.path_1, job.path_2, label_1, label_2, job.tx_1, job.tx_2,
                    company_name=company_name, period=period,
                )
                self._events.put(("progress", f"{prefix}جاري إنشاء تقرير Excel وتنسيقه..."))
                report_prefix = "Report" if total == 1 else f"Report_{index}"
                filename = build_report_filename(company_name, result.detected_period, prefix=report_prefix)
                report_path = save_report(result, filename, [output_dir or default_dir])
                record = build_review_record(
                    result=result,
                    company_name=company_name,
                    transaction_type=job.tx_1,
                    period=result.detected_period,
                    file_1_name=job.path_1.name,
                    file_2_name=job.path_2.name,
                    report_path=report_path,
                )
                persist_review_record(record)
                self._events.put(("outcome", ComparisonOutcome(
                    result=result, report_path=report_path, job=job,
                    company_name=company_name, summary=str(record.get("notes_summary", "")),
                )))
            self._events.put(("done",))
        except Exception as exc:
            self._events.put(("error", exc, traceback.format_exc()))

    def _poll_events(self) -> None:
        try:
            while True:
                event = self._events.get_nowait()
                kind = event[0]
                try:
                    if kind == "progress":
                        self.status_label.configure(text=event[1])
                    elif kind == "outcome":
                        self._on_outcome(event[1])
                    elif kind == "done":
                        self._on_success()
                        return
                    elif kind == "error":
                        self._on_error(event[1], event[2])
                        return
                except Exception as ui_exc:  # never leave the window stuck in the busy state
                    self._on_error(ui_exc, traceback.format_exc())
                    return
        except queue.Empty:
            pass
        if self._busy:
            self.after(100, self._poll_events)

    def _on_outcome(self, outcome: ComparisonOutcome) -> None:
        """One comparison finished: store it, log it and add it to the History."""
        self._run_outcomes.append(outcome)
        self.last_report_path = outcome.report_path
        for entry in outcome.result.logs:
            self._append_session_log(entry.category, entry.details, entry.timestamp)
        self._append_session_log("نجاح", f"اكتملت المراجعة وحُفظ التقرير: {outcome.report_path.name}")
        job = outcome.job
        add_history_entry(
            job.path_1.name, job.path_2.name,
            file_1_path=job.path_1, file_2_path=job.path_2,
            file_1_type=job.type_1, file_2_type=job.type_2,
            report_path=outcome.report_path, company_name=outcome.company_name,
            period=outcome.result.detected_period, summary=outcome.summary,
        )

    def _on_success(self) -> None:
        self._set_busy(False)
        outcomes = self._run_outcomes
        if not outcomes:
            self.status_label.configure(text="")
            return
        names = "، ".join(outcome.report_path.name for outcome in outcomes)
        self.status_label.configure(text=f"تم حفظ التقرير: {names}")
        self._render_results()
        self._refresh_multimonth_controls()
        if self._history_panel_open:
            self._refresh_history_panel()
        self.toast.show(TOAST_MESSAGE)

        if len(outcomes) == 1:
            question = f"تم إنشاء التقرير بنجاح:\n{outcomes[0].report_path.name}\n\nهل تريد فتحه الآن؟"
        else:
            listing = "\n".join(outcome.report_path.name for outcome in outcomes)
            question = f"تم إنشاء {len(outcomes)} تقارير بنجاح:\n{listing}\n\nهل تريد فتحها الآن؟"
        if messagebox.askyesno("اكتملت المطابقة", question):
            for outcome in outcomes:
                self._open_report_path(outcome.report_path)

    def _on_error(self, exc: Exception, trace_text: str) -> None:
        self._set_busy(False)
        self.status_label.configure(text="")
        if self._run_outcomes:
            self._render_results()
            self._refresh_multimonth_controls()
        log_path = log_exception(trace_text)
        message = describe_error(exc)
        self._append_session_log("خطأ", message.replace("\n", " | "))
        if log_path and not isinstance(exc, ComparisonError):
            message += f"\n\n(التفاصيل التقنية محفوظة في:\n{log_path})"
        messagebox.showerror("تعذر إكمال المطابقة", message)

    def _on_close(self) -> None:
        if self._busy and not messagebox.askokcancel(
            "إغلاق البرنامج", "المطابقة ما زالت جارية. هل تريد الإغلاق وإلغاءها؟"
        ):
            return
        self.toast.dismiss()
        self.destroy()


def main() -> int:
    if ctk is None:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            "مكتبة مفقودة",
            "مكتبة الواجهة customtkinter غير مثبتة.\n\nثبّتها بالأمر التالي ثم أعد التشغيل:\n\n"
            "pip install customtkinter",
        )
        return 1
    app = InvoiceMatcherApp()
    app.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
