#!/usr/bin/env python3
"""stmtcat - merge bank / credit-card statement exports into one categorized table.

Offline CLI, Python 3.9+, standard library only.  Reads CSV, OFX 1.x (SGML),
OFX 2.x (XML) and QFX files, normalizes them (ISO dates, Decimal amounts,
negative = money out), cleans merchant names, categorizes, de-duplicates
overlapping statements, optionally converts foreign currencies with frozen
per-date FX rates, and writes CSV (and optionally XLSX) outputs.

Exit codes: 0 ok, 3 completed with skipped files / missing FX rates,
2 usage or configuration error.
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import fnmatch
import io
import json
import os
import re
import sys
import urllib.parse
import urllib.request
import zipfile
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from xml.sax.saxutils import escape as _xml_escape

VERSION = "1.0.0"

CENT = Decimal("0.01")
DEFAULT_API_URL = "https://api.frankfurter.dev/v1"
FX_WINDOW_DAYS = 7
FETCH_TIMEOUT = 10
REGEX_TEXT_LIMIT = 500

TX_COLUMNS = [
    "date", "merchant", "description_raw", "amount", "currency",
    "original_amount", "original_currency", "fx_rate", "fx_rate_date",
    "fx_status", "account", "category", "source_file",
]
SUMMARY_COLUMNS = ["month", "account", "category", "total", "count"]
INPUT_EXTENSIONS = (".csv", ".ofx", ".qfx", ".pdf")

DATE_SYNS = ["date", "transaction date", "posting date", "posted date", "post date"]
DESC_SYNS = ["description", "details", "memo", "payee", "name"]
AMOUNT_SYNS = ["amount"]
DEBIT_SYNS = ["debit", "withdrawal", "debits", "withdrawals"]
CREDIT_SYNS = ["credit", "deposit", "credits", "deposits"]
CURRENCY_SYNS = ["currency"]

PROFILE_KEYS = {"account", "sign", "date_order", "currency", "columns"}
COLUMN_KEYS = {"date", "description", "amount", "debit", "credit"}

_DANGEROUS_START = ("=", "+", "-", "@", "\t", "\r")


class UsageError(Exception):
    """Bad flags / config files: exit code 2."""


class SkipFile(Exception):
    """An input file that cannot be processed; carries a one-line reason."""


class PdfSkip(SkipFile):
    pass


# --------------------------------------------------------------------------
# small helpers
# --------------------------------------------------------------------------

def q2(value):
    """Round half-up (away from zero on ties) to 2 places; never '-0.00'."""
    r = value.quantize(CENT, rounding=ROUND_HALF_UP)
    if r == 0:
        r = Decimal("0.00")
    return r


def fmt2(value):
    return format(q2(value), "f")


def fmt_rate(rate):
    rate = Decimal(rate)
    if rate.as_tuple().exponent > -2:
        rate = rate.quantize(CENT)
    return format(rate, "f")


def safe_text(value):
    """Neutralize spreadsheet formula injection in a text cell."""
    if value and value[0] in _DANGEROUS_START:
        return "'" + value
    return value


def one_line(text):
    return " ".join(str(text).split())


def decode_bytes(data):
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        pass
    try:
        return data.decode("cp1252")
    except UnicodeDecodeError:
        return data.decode("latin-1")


def load_json(path, label):
    try:
        with open(path, "rb") as fh:
            return json.loads(decode_bytes(fh.read()))
    except OSError as exc:
        raise UsageError("cannot read %s file %s: %s" % (label, path, exc.strerror or exc))
    except ValueError as exc:
        raise UsageError("%s file %s is not valid JSON: %s" % (label, path, exc))


def parse_iso_date(text):
    """Strict YYYY-MM-DD only (newer Pythons also accept compact forms)."""
    if not isinstance(text, str) or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        return None
    try:
        return dt.date.fromisoformat(text)
    except ValueError:
        return None


# --------------------------------------------------------------------------
# amounts and dates
# --------------------------------------------------------------------------

_AMT_RE = re.compile(r"^(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?|\.\d+)$")
_CURRENCY_SYMBOLS = "$\u20ac\u00a3\u00a5"


def parse_amount(text):
    """Parse '1,234.56', '(12.30)', '-12.30', '$12.30', '12.30-' to Decimal(2dp)."""
    if text is None:
        return None
    s = text.strip().replace("\u00a0", " ").replace("\u2212", "-")
    if not s:
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()
    if s.endswith("-"):
        neg = True
        s = s[:-1].strip()
    elif s.endswith("+"):
        s = s[:-1].strip()
    for _ in range(3):
        if s[:1] == "-":
            neg = True
            s = s[1:].strip()
        elif s[:1] == "+":
            s = s[1:].strip()
        elif s[:1] and s[0] in _CURRENCY_SYMBOLS:
            s = s[1:].strip()
        else:
            break
    if not _AMT_RE.match(s):
        return None
    try:
        value = Decimal(s.replace(",", ""))
        value = q2(-value if neg else value)
    except InvalidOperation:
        return None
    return value


_ISO_RE = re.compile(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s].*)?$")
_SLASH_RE = re.compile(r"^(\d{1,2})([/.\-])(\d{1,2})\2(\d{2}|\d{4})(?:[T\s].*)?$")
_COMPACT_RE = re.compile(r"^(\d{4})(\d{2})(\d{2})$")


def parse_date(text, order):
    """Parse a CSV date cell to 'YYYY-MM-DD' (None if unparseable)."""
    s = (text or "").strip()
    if not s:
        return None
    m = _ISO_RE.match(s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    else:
        m = _SLASH_RE.match(s)
        if m:
            a, b, y = int(m.group(1)), int(m.group(3)), int(m.group(4))
            if len(m.group(4)) == 2:
                y += 2000
            if order == "dmy":
                d, mo = a, b
            elif order == "mdy":
                mo, d = a, b
            else:
                return None
        else:
            m = _COMPACT_RE.match(s)
            if not m:
                return None
            y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return dt.date(y, mo, d).isoformat()
    except ValueError:
        return None


def detect_date_order(cells):
    """auto: dmy if any value has first field > 12, else mdy."""
    for cell in cells:
        m = _SLASH_RE.match((cell or "").strip())
        if m and int(m.group(1)) > 12:
            return "dmy"
    return "mdy"


# --------------------------------------------------------------------------
# profiles
# --------------------------------------------------------------------------

def load_profiles(path):
    data = load_json(path, "profiles")
    if not isinstance(data, dict):
        raise UsageError("profiles file %s must be a JSON object mapping glob -> profile" % path)
    result = []
    for pattern, prof in data.items():
        where = "profiles file %s, entry '%s'" % (path, pattern)
        if not isinstance(prof, dict):
            raise UsageError("%s: must be an object" % where)
        for key in prof:
            if key not in PROFILE_KEYS:
                raise UsageError("%s: unknown key '%s' (allowed: %s)"
                                 % (where, key, ", ".join(sorted(PROFILE_KEYS))))
        norm = {"account": None, "sign": "normal", "date_order": None,
                "currency": None, "columns": {}}
        if "account" in prof:
            if not isinstance(prof["account"], str) or not prof["account"].strip():
                raise UsageError("%s: 'account' must be a non-empty string" % where)
            norm["account"] = prof["account"]
        if "sign" in prof:
            if prof["sign"] not in ("normal", "invert"):
                raise UsageError("%s: 'sign' must be 'normal' or 'invert'" % where)
            norm["sign"] = prof["sign"]
        if "date_order" in prof:
            if prof["date_order"] not in ("mdy", "dmy", "ymd"):
                raise UsageError("%s: 'date_order' must be 'mdy', 'dmy' or 'ymd'" % where)
            norm["date_order"] = prof["date_order"]
        if "currency" in prof:
            cur = prof["currency"]
            if not isinstance(cur, str) or not re.fullmatch(r"[A-Za-z]{3}", cur.strip()):
                raise UsageError("%s: 'currency' must be a 3-letter code" % where)
            norm["currency"] = cur.strip().upper()
        if "columns" in prof:
            cols = prof["columns"]
            if not isinstance(cols, dict):
                raise UsageError("%s: 'columns' must be an object" % where)
            for ckey, cval in cols.items():
                if ckey not in COLUMN_KEYS:
                    raise UsageError("%s: unknown columns key '%s' (allowed: %s)"
                                     % (where, ckey, ", ".join(sorted(COLUMN_KEYS))))
                if not isinstance(cval, str) or not cval.strip():
                    raise UsageError("%s: columns.%s must be a header name" % (where, ckey))
                norm["columns"][ckey] = cval.strip().lower()
        result.append((pattern, norm))
    return result


def profile_for(profiles, name):
    for pattern, prof in profiles:
        if fnmatch.fnmatchcase(name, pattern):
            return prof
    return None


# --------------------------------------------------------------------------
# rules / categorization
# --------------------------------------------------------------------------

_RISKY_REGEX = re.compile(
    r"\((?:[^()\\]|\\.)*(?:[+*]|\{\d*,\d*\})(?:[^()\\]|\\.)*\)(?:[+*]|\{)")


class Rule:
    __slots__ = ("match", "category", "field", "regex", "account",
                 "min_amount", "max_amount", "pattern")

    def matches(self, merchant, description, account, amount):
        if self.account is not None:
            if not fnmatch.fnmatchcase(account.lower(), self.account.lower()):
                return False
        if amount is not None:
            absval = abs(amount)
            if self.min_amount is not None and absval < self.min_amount:
                return False
            if self.max_amount is not None and absval > self.max_amount:
                return False
        elif self.min_amount is not None or self.max_amount is not None:
            return False
        text = merchant if self.field == "merchant" else description
        if self.pattern is not None:
            return self.pattern.search(text[:REGEX_TEXT_LIMIT]) is not None
        return self.match in text.lower()


def _rule_decimal(value):
    if isinstance(value, bool) or not isinstance(value, (int, float, str)):
        raise ValueError("must be a number")
    try:
        d = Decimal(str(value))
    except InvalidOperation:
        raise ValueError("must be a number")
    if not d.is_finite() or d < 0:
        raise ValueError("must be a non-negative number")
    return d


def load_rules(path):
    data = load_json(path, "rules")
    if not isinstance(data, list):
        raise UsageError("rules file %s must be a JSON list of rule objects" % path)
    rules = []
    for i, item in enumerate(data):
        def bad(msg, i=i):
            return UsageError("rules file %s: rule index %d: %s" % (path, i, msg))
        if not isinstance(item, dict):
            raise bad("must be an object")
        for key in ("match", "category"):
            if key not in item:
                raise bad("missing required key '%s'" % key)
        if not isinstance(item["match"], str):
            raise bad("'match' must be a string")
        if not isinstance(item["category"], str) or not item["category"].strip():
            raise bad("'category' must be a non-empty string")
        known = {"match", "category", "field", "regex", "account", "min_amount", "max_amount"}
        for key in item:
            if key not in known:
                print("stmtcat: warning: rules file %s: rule index %d: unknown key '%s' ignored"
                      % (path, i, key), file=sys.stderr)
        r = Rule()
        r.match = item["match"]
        r.category = item["category"]
        r.field = item.get("field", "merchant")
        if r.field not in ("merchant", "description"):
            raise bad("'field' must be 'merchant' or 'description'")
        is_regex = item.get("regex", False)
        if not isinstance(is_regex, bool):
            raise bad("'regex' must be true or false")
        r.regex = is_regex
        r.account = item.get("account")
        if r.account is not None and not isinstance(r.account, str):
            raise bad("'account' must be a glob string")
        r.min_amount = r.max_amount = None
        for key in ("min_amount", "max_amount"):
            if key in item and item[key] is not None:
                try:
                    setattr(r, key, _rule_decimal(item[key]))
                except ValueError as exc:
                    raise bad("'%s' %s" % (key, exc))
        r.pattern = None
        if is_regex:
            if _RISKY_REGEX.search(r.match):
                raise bad("regex %r has nested quantifiers (risk of catastrophic backtracking)"
                          % r.match)
            try:
                r.pattern = re.compile(r.match, re.IGNORECASE)
            except re.error as exc:
                raise bad("invalid regex %r: %s" % (r.match, exc))
        else:
            r.match = r.match.lower()
        rules.append(r)
    return rules


_DEFAULT_RULE_SOURCES = [
    ("Transfers", r"transfer|xfer|zelle|venmo|cash app|payment thank you|online payment|"
                  r"credit card payment|autopay"),
    ("Income", r"payroll|salary|paycheck|direct dep(?:osit)?|dividend|interest (?:paid|earned)|bonus"),
    ("Fees", r"fees?|overdraft|nsf|service charge|interest charge|finance charge"),
    ("Subscriptions", r"netflix|spotify|hulu|disney|icloud|apple\.com/bill|youtube premium|"
                      r"prime video|amazon prime|adobe|dropbox|subscription|membership|patreon|audible"),
    ("Utilities", r"electric(?:ity)?|utility|utilities|water (?:bill|dept|district|utility)|"
                  r"gas company|comcast|xfinity|verizon|internet|pg&e|pge|sewer|waste management"),
    ("Groceries", r"grocery|groceries|supermarket|whole foods|trader joe'?s?|safeway|kroger|aldi|"
                  r"costco|publix|wegmans|lidl"),
    ("Restaurants", r"restaurant|caf[e\u00e9]|coffee|starbucks|mcdonald'?s?|burger|pizza|pizzeria|"
                    r"diner|bakery|bistro|grill|taqueria|sushi|doordash|grubhub|uber eats|chipotle|"
                    r"kitchen|brewery|tavern"),
    ("Transport", r"uber|lyft|taxi|shell|chevron|exxon|mobil|bp|gas station|fuel|parking|transit|"
                  r"metro|bart|mta|amtrak|toll"),
]
DEFAULT_RULES = [
    (cat, re.compile(r"(?<!\w)(?:%s)(?!\w)" % src, re.IGNORECASE))
    for cat, src in _DEFAULT_RULE_SOURCES
]


def categorize(rules, merchant, description, account, amount):
    for rule in rules:
        if rule.matches(merchant, description, account, amount):
            return rule.category
    text = (merchant + " " + description)[:REGEX_TEXT_LIMIT]
    for category, pattern in DEFAULT_RULES:
        if pattern.search(text):
            return category
    return "Uncategorized"


# --------------------------------------------------------------------------
# merchant cleanup
# --------------------------------------------------------------------------

_US_STATES = frozenset(
    "AL AK AZ AR CA CO CT DE FL GA HI ID IL IN IA KS KY LA ME MD MA MI MN MS MO MT NE NV NH NJ "
    "NM NY NC ND OH OK OR PA RI SC SD TN TX UT VT VA WA WV WI WY DC PR VI GU AS MP".split())
_CITY_PREFIXES = frozenset(
    "SAN SANTA LOS LAS NEW ST SAINT FORT FT MOUNT MT EL PORT SALT LAKE PALM LONG WEST EAST "
    "NORTH SOUTH RIO DES".split())
_PREFIX_RES = [re.compile(p) for p in (
    r"^PURCHASE AUTHORIZED ON\s+\d{1,2}/\d{1,2}(?:/\d{2,4})?\b\s*",
    r"^DEBIT CARD PURCHASE\b\s*",
    r"^CHECK ?CARD(?: PURCHASE)?\b\s*",
    r"^POS (?:DEBIT|PURCHASE|WITHDRAWAL)\b\s*",
    r"^POS\b\s*",
    r"^(?:SQ|TST|PAYPAL|PP)\s*\*\s*",
)]
_LEAD_DATE_RE = re.compile(r"^\d{1,2}/\d{1,2}(?:/\d{2,4})?\b\s*")
_DATE_TOKEN_RE = re.compile(
    r"^(?:\d{1,2}/\d{1,2}(?:/\d{2,4})?|\d{4}-\d{2}-\d{2}|\d{1,2}-\d{1,2}-\d{2,4}"
    r"|\d{1,2}\.\d{1,2}\.\d{2,4})$")
_WORD_RE = re.compile(r"[^\W\d_]+(?:'[^\W\d_]+)?")


def clean_merchant(raw):
    """Deterministic merchant cleanup; falls back to the raw text if nothing is left."""
    s = " ".join(raw.upper().split())
    changed = True
    while changed:
        changed = False
        for rx in _PREFIX_RES:
            m = rx.match(s)
            if m and m.end() > 0:
                s = s[m.end():]
                lead = _LEAD_DATE_RE.match(s)
                if lead:
                    s = s[lead.end():]
                changed = True
                break
    s = re.sub(r"^AMZN\s+MKTP(?:LACE)?\b", "AMAZON", s)
    s = re.sub(r"^AMAZON\.COM\b", "AMAZON", s)

    tokens = []
    for tok in s.split():
        if tok.startswith("#"):
            continue
        if not any(ch.isalnum() for ch in tok):
            continue
        if "*" in tok and any(ch.isdigit() for ch in tok):
            left = tok.split("*", 1)[0]
            if len(left) >= 4:
                tokens.append(left)
            continue
        if not any(ch.isalpha() for ch in tok) and sum(ch.isdigit() for ch in tok) >= 4:
            continue
        if _DATE_TOKEN_RE.match(tok):
            continue
        tokens.append(tok)

    if len(tokens) >= 2 and tokens[-1] in _US_STATES:
        tokens.pop()
        if len(tokens) >= 2:
            tokens.pop()  # one trailing city word
            if len(tokens) >= 2 and tokens[-1] in _CITY_PREFIXES:
                tokens.pop()  # multi-word city, e.g. SAN FRANCISCO

    result = " ".join(tokens)
    result = _WORD_RE.sub(lambda m: m.group(0).capitalize(), result)
    if not result.strip():
        return raw.strip()
    return result


# --------------------------------------------------------------------------
# parsing: CSV
# --------------------------------------------------------------------------

class Txn:
    __slots__ = ("date", "desc", "amount", "currency", "account", "fitid")

    def __init__(self, date, desc, amount, currency, account, fitid=None):
        self.date = date
        self.desc = desc
        self.amount = amount
        self.currency = currency
        self.account = account
        self.fitid = fitid


class ParsedFile:
    def __init__(self):
        self.txns = []
        self.rows_read = 0
        self.bad_rows = 0


def _find_header(rows, date_syns, desc_syns):
    for i, row in enumerate(rows):
        norm = [c.strip().lower() for c in row]
        if any(n in date_syns for n in norm) and any(n in desc_syns for n in norm):
            return i, norm
    return None


def _col(norm, syns):
    for s in syns:
        if s in norm:
            return norm.index(s)
    return None


def _cell(row, idx):
    if idx is None or idx >= len(row):
        return ""
    return row[idx]


def parse_csv_bytes(data, name, profile, cli_order):
    if b"\x00" in data[:4096]:
        raise SkipFile("not a text file")
    text = decode_bytes(data)
    cols = profile["columns"] if profile else {}

    def syns(key, defaults):
        return [cols[key]] if key in cols else defaults

    date_syns, desc_syns = syns("date", DATE_SYNS), syns("description", DESC_SYNS)
    best = None
    for delim in (",", ";", "\t"):
        try:
            rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delim))
        except csv.Error:
            continue
        found = _find_header(rows, date_syns, desc_syns)
        if found is None:
            continue
        key = (found[0], -len(found[1]))
        if best is None or key < best[0]:
            best = (key, rows, found)
    if best is None:
        raise SkipFile("no recognizable header row (need a date and a description column)")
    _, rows, (hdr_idx, norm) = best

    def resolve(key, defaults):
        if key in cols:
            idx = _col(norm, [cols[key]])
            if idx is None:
                raise SkipFile("profile column '%s' not found in header" % cols[key])
            return idx
        return _col(norm, defaults)

    i_date = resolve("date", DATE_SYNS)
    i_desc = resolve("description", DESC_SYNS)
    i_amount = resolve("amount", AMOUNT_SYNS)
    i_debit = resolve("debit", DEBIT_SYNS)
    i_credit = resolve("credit", CREDIT_SYNS)
    i_cur = _col(norm, CURRENCY_SYNS)
    if i_amount is None and i_debit is None and i_credit is None:
        raise SkipFile("no usable amount columns (need Amount or Debit/Credit)")

    account = (profile or {}).get("account") or os.path.splitext(name)[0]
    invert = bool(profile) and profile["sign"] == "invert"
    prof_cur = profile["currency"] if profile else None

    data_rows = [r for r in rows[hdr_idx + 1:] if any(c.strip() for c in r)]
    out = ParsedFile()
    out.rows_read = len(data_rows)

    order = (profile or {}).get("date_order") or (cli_order if cli_order != "auto" else None)
    if order is None:
        order = detect_date_order([_cell(r, i_date) for r in data_rows])

    for row in data_rows:
        date = parse_date(_cell(row, i_date), order)
        amount = None
        if i_amount is not None:
            amount = parse_amount(_cell(row, i_amount))
            if amount is None and _cell(row, i_amount).strip():
                date = None  # unparseable amount text -> bad row
        if amount is None and date is not None and (i_debit is not None or i_credit is not None):
            dtxt, ctxt = _cell(row, i_debit).strip(), _cell(row, i_credit).strip()
            debit = parse_amount(dtxt) if dtxt else Decimal("0.00")
            credit = parse_amount(ctxt) if ctxt else Decimal("0.00")
            if debit is not None and credit is not None and (dtxt or ctxt):
                amount = q2(abs(credit) - abs(debit))
        if date is None or amount is None:
            out.bad_rows += 1
            continue
        if invert:
            amount = q2(-amount)
        cur = prof_cur
        if cur is None and i_cur is not None:
            raw_cur = _cell(row, i_cur).strip().upper()
            if raw_cur:
                if not re.fullmatch(r"[A-Z]{3}", raw_cur):
                    out.bad_rows += 1
                    continue
                cur = raw_cur
        out.txns.append(Txn(date, _cell(row, i_desc), amount, cur, account))
    return out


# --------------------------------------------------------------------------
# parsing: OFX / QFX
# --------------------------------------------------------------------------

_OFX_TOKEN_RE = re.compile(r"<(/?)([A-Za-z][A-Za-z0-9_.]*)\s*/?>([^<]*)")
_ENTITY_RE = re.compile(r"&(amp|lt|gt|quot|apos|#\d+|#[xX][0-9a-fA-F]+);")
_ENTITIES = {"amp": "&", "lt": "<", "gt": ">", "quot": '"', "apos": "'"}


def _unescape(text):
    def repl(m):
        ent = m.group(1)
        if ent in _ENTITIES:
            return _ENTITIES[ent]
        try:
            return chr(int(ent[2:], 16) if ent[1] in "xX" else int(ent[1:]))
        except (ValueError, OverflowError):
            return m.group(0)
    return _ENTITY_RE.sub(repl, text)


def _ofx_amount(text):
    s = text.strip()
    if "," in s and "." not in s and re.fullmatch(r"[+-]?\d+,\d{1,2}", s):
        s = s.replace(",", ".")
    return parse_amount(s)


def parse_ofx_bytes(data, name, profile):
    text = decode_bytes(data)
    if not re.search(r"<OFX\b", text, re.IGNORECASE):
        raise SkipFile("not a valid OFX/QFX file (no <OFX> element)")

    org = None
    ctx = {"curdef": None, "acctid": None, "bankid": None}
    cur = None
    records = []

    def finish():
        nonlocal cur
        if cur is not None:
            records.append(cur)
        cur = None

    for m in _OFX_TOKEN_RE.finditer(text):
        closing, tag, val = m.group(1), m.group(2).upper(), _unescape(m.group(3).strip())
        if closing:
            if tag in ("STMTTRN", "BANKTRANLIST", "STMTRS", "CCSTMTRS"):
                finish()
            continue
        if tag == "STMTTRN":
            finish()
            cur = {"ctx": dict(ctx, org=org), "f": {}}
        elif tag in ("STMTRS", "CCSTMTRS"):
            finish()
            ctx = {"curdef": None, "acctid": None, "bankid": None}
        elif tag in ("LEDGERBAL", "AVAILBAL"):
            finish()
        elif tag == "ORG":
            org = val or org
        elif cur is not None:
            if tag in ("TRNTYPE", "DTPOSTED", "TRNAMT", "FITID", "NAME", "MEMO"):
                cur["f"][tag] = val
        elif tag == "CURDEF":
            ctx["curdef"] = val.upper() or None
        elif tag == "ACCTID":
            ctx["acctid"] = val or None
        elif tag == "BANKID":
            ctx["bankid"] = val or None
    finish()

    out = ParsedFile()
    out.rows_read = len(records)
    invert = bool(profile) and profile["sign"] == "invert"
    for rec in records:
        f, c = rec["f"], rec["ctx"]
        dm = re.match(r"^(\d{4})(\d{2})(\d{2})", f.get("DTPOSTED", ""))
        date = None
        if dm:
            try:
                date = dt.date(int(dm.group(1)), int(dm.group(2)), int(dm.group(3))).isoformat()
            except ValueError:
                date = None
        amount = _ofx_amount(f["TRNAMT"]) if "TRNAMT" in f else None
        if date is None or amount is None:
            out.bad_rows += 1
            continue
        if invert:
            amount = q2(-amount)
        nm, memo = f.get("NAME", ""), f.get("MEMO", "")
        if nm and memo and memo != nm:
            desc = nm + " " + memo
        else:
            desc = nm or memo
        if profile and profile["account"]:
            account = profile["account"]
        else:
            label = c["org"] or c["bankid"] or "OFX"
            acct = c["acctid"]
            account = "%s \u2026%s" % (label, acct[-4:]) if acct else label
        currency = (profile["currency"] if profile and profile["currency"] else c["curdef"])
        if currency and not re.fullmatch(r"[A-Z]{3}", currency):
            currency = None
        out.txns.append(Txn(date, desc, amount, currency, account, f.get("FITID") or None))
    return out


def load_input_file(path, name, profile, cli_order):
    try:
        with open(path, "rb") as fh:
            data = fh.read()
    except OSError as exc:
        raise SkipFile("cannot read file: %s" % (exc.strerror or exc))
    ext = os.path.splitext(name)[1].lower()
    if ext == ".pdf" or data.startswith(b"%PDF"):
        raise PdfSkip("PDF not supported in this version")
    head = data[:4096].lower()
    try:
        if ext in (".ofx", ".qfx") or b"<ofx" in head or b"ofxheader" in head:
            return parse_ofx_bytes(data, name, profile)
        return parse_csv_bytes(data, name, profile, cli_order)
    except SkipFile:
        raise
    except Exception as exc:  # any other parse failure -> skip, never crash
        raise SkipFile("could not parse file: %s: %s" % (type(exc).__name__, one_line(exc)))


# --------------------------------------------------------------------------
# FX
# --------------------------------------------------------------------------

def _parse_rate_value(text):
    try:
        rate = Decimal(text.strip())
    except (InvalidOperation, AttributeError):
        return None
    if not rate.is_finite() or rate <= 0:
        return None
    return rate


def load_rates_file(path):
    """date,currency,rate  ->  {currency: {iso_date: Decimal}}"""
    try:
        with open(path, "rb") as fh:
            text = decode_bytes(fh.read())
    except OSError as exc:
        raise UsageError("cannot read rates file %s: %s" % (path, exc.strerror or exc))
    table = {}
    reader = csv.reader(io.StringIO(text, newline=""))
    header = None
    for lineno, row in enumerate(reader, 1):
        if not any(c.strip() for c in row):
            continue
        if header is None:
            header = [c.strip().lower() for c in row]
            for need in ("date", "currency", "rate"):
                if need not in header:
                    raise UsageError("rates file %s: header must contain date,currency,rate" % path)
            continue
        rec = dict(zip(header, row))
        date = (rec.get("date") or "").strip()
        cur = (rec.get("currency") or "").strip().upper()
        rate = _parse_rate_value(rec.get("rate") or "")
        if parse_iso_date(date) is None or not re.fullmatch(r"[A-Z]{3}", cur) or rate is None:
            raise UsageError("rates file %s: line %d: invalid date/currency/rate" % (path, lineno))
        table.setdefault(cur, {})[date] = rate
    return table


LOCK_HEADER = "date,currency,base,rate,source"


def load_lock_file(path, base):
    table = {}
    if not os.path.exists(path):
        return table
    if os.path.isdir(path):
        raise UsageError("fx lock path %s is a directory" % path)
    try:
        with open(path, "rb") as fh:
            text = decode_bytes(fh.read())
    except OSError as exc:
        raise UsageError("cannot read fx lock file %s: %s" % (path, exc.strerror or exc))
    header = None
    for lineno, row in enumerate(csv.reader(io.StringIO(text, newline="")), 1):
        if not any(c.strip() for c in row):
            continue
        if header is None:
            header = [c.strip().lower() for c in row]
            for need in ("date", "currency", "base", "rate"):
                if need not in header:
                    raise UsageError("fx lock file %s: header must be %s" % (path, LOCK_HEADER))
            continue
        rec = dict(zip(header, row))
        date = (rec.get("date") or "").strip()
        cur = (rec.get("currency") or "").strip().upper()
        lbase = (rec.get("base") or "").strip().upper()
        rate = _parse_rate_value(rec.get("rate") or "")
        if parse_iso_date(date) is None or not lbase or rate is None:
            raise UsageError("fx lock file %s: line %d: invalid entry" % (path, lineno))
        if lbase == base:
            table.setdefault(cur, {}).setdefault(date, rate)
    return table


def append_lock_entries(path, base, entries):
    if not entries:
        return
    parent = os.path.dirname(path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    fresh = (not os.path.exists(path)) or os.path.getsize(path) == 0
    prefix = ""
    if not fresh:
        with open(path, "rb") as fh:
            fh.seek(-1, os.SEEK_END)
            if fh.read(1) != b"\n":
                prefix = "\n"
    with open(path, "a", encoding="utf-8", newline="") as fh:
        if fresh:
            fh.write(LOCK_HEADER + "\n")
        fh.write(prefix)
        for (date, cur), (rate, source) in sorted(entries.items()):
            fh.write("%s,%s,%s,%s,%s\n" % (date, cur, base, fmt_rate(rate), source))


def _read_response(resp):
    status = getattr(resp, "status", None)
    if isinstance(status, int) and not 200 <= status < 300:
        raise ValueError("HTTP status %d" % status)
    raw = resp.read()
    if not isinstance(raw, (bytes, bytearray, str)):
        raw = resp.__enter__().read()
    try:
        close = getattr(resp, "close", None)
        if callable(close):
            close()
    except Exception:
        pass
    return raw


class FxResolver:
    def __init__(self, base, lock, rates, api_url):
        self.base = base
        self.lock = lock
        self.rates = rates
        self.api_url = api_url  # None -> fetching disabled
        self.new_entries = {}   # (rate_date, currency) -> (rate, source)
        self._memo = {}

    def resolve(self, date, cur):
        """Rate for `cur` on `date`: the date itself first, then the latest earlier date
        within 7 days.  At every candidate date the lock file is consulted before
        --fx-rates; the network is only used when neither has anything in the window.
        """
        key = (date, cur)
        if key in self._memo:
            return self._memo[key]
        result = None
        lock_tbl, rate_tbl = self.lock.get(cur, {}), self.rates.get(cur, {})
        d0 = parse_iso_date(date)
        for off in range(FX_WINDOW_DAYS + 1):
            ds = (d0 - dt.timedelta(days=off)).isoformat()
            if ds in lock_tbl:
                result = (lock_tbl[ds], ds, "lock")
                break
            if ds in rate_tbl:
                result = (rate_tbl[ds], ds, "rates-file")
                break
        if result is None and self.api_url:
            result = self._fetch(date, cur)
        if result and result[2] != "lock":
            self.new_entries.setdefault((result[1], cur), (result[0], result[2]))
        self._memo[key] = result
        return result

    def _fetch(self, date, cur):
        url = "%s/%s?base=%s&symbols=%s" % (
            self.api_url, urllib.parse.quote(date), urllib.parse.quote(cur),
            urllib.parse.quote(self.base))
        try:
            req = urllib.request.Request(
                url, headers={"Accept": "application/json", "User-Agent": "stmtcat/" + VERSION})
            resp = urllib.request.urlopen(req, timeout=FETCH_TIMEOUT)
            raw = _read_response(resp)
            if isinstance(raw, (bytes, bytearray)):
                raw = bytes(raw).decode("utf-8")
            payload = json.loads(raw, parse_float=Decimal)
            if not isinstance(payload, dict) or not isinstance(payload.get("rates"), dict):
                raise ValueError("response has no 'rates' object")
            value = payload["rates"].get(self.base)
            if isinstance(value, bool) or not isinstance(value, (int, Decimal)):
                raise ValueError("rate for %s is not numeric" % self.base)
            rate = Decimal(value)
            if not rate.is_finite() or rate <= 0:
                raise ValueError("rate for %s is not positive" % self.base)
        except Exception as exc:
            print("stmtcat: FX fetch failed for %s %s: %s: %s"
                  % (date, cur, type(exc).__name__, one_line(exc)), file=sys.stderr)
            return None
        rate_date = date
        resp_date = payload.get("date")
        if isinstance(resp_date, str):
            rd, td = parse_iso_date(resp_date), parse_iso_date(date)
            if rd and td and 0 <= (td - rd).days <= FX_WINDOW_DAYS:
                rate_date = resp_date
        return rate, rate_date, "fetch"


def check_api_url(env_value):
    url = (env_value or "").strip() or DEFAULT_API_URL
    parts = urllib.parse.urlsplit(url)
    if parts.scheme.lower() != "https" or not parts.netloc:
        raise UsageError("FX_API_URL must be an https:// URL (got %r)" % url)
    return url.rstrip("/")


# --------------------------------------------------------------------------
# outputs
# --------------------------------------------------------------------------

def _csv_bytes(header, rows):
    buf = io.StringIO(newline="")
    w = csv.writer(buf, lineterminator="\n")
    w.writerow(header)
    w.writerows(rows)
    return buf.getvalue().encode("utf-8")


def tx_text_cells(row):
    """Output cells for a transaction row, with injection protection on text."""
    amount = fmt2(row["amount"]) if row["amount"] is not None else ""
    orig = fmt2(row["original_amount"]) if row["original_amount"] is not None else ""
    return [
        row["date"], safe_text(row["merchant"]), safe_text(row["description_raw"]), amount,
        safe_text(row["currency"]), orig, safe_text(row["original_currency"]),
        row["fx_rate"], row["fx_rate_date"], safe_text(row["fx_status"]),
        safe_text(row["account"]), safe_text(row["category"]), safe_text(row["source_file"]),
    ]


def build_summary(rows):
    groups = {}
    for r in rows:
        if r["amount"] is None:
            continue
        key = (r["date"][:7], r["account"], r["category"])
        tot, cnt = groups.get(key, (Decimal("0.00"), 0))
        groups[key] = (tot + r["amount"], cnt + 1)
    return [(k[0], k[1], k[2], v[0], v[1]) for k, v in sorted(groups.items())]


def build_pivot(summary):
    months = sorted({s[0] for s in summary})
    cats = sorted({s[2] for s in summary}, key=lambda c: (c.casefold(), c))
    cell = {}
    for month, _acct, cat, total, _cnt in summary:
        cell[(cat, month)] = cell.get((cat, month), Decimal("0.00")) + total
    body = []
    col_tot = {m: Decimal("0.00") for m in months}
    grand = Decimal("0.00")
    for cat in cats:
        vals = [cell.get((cat, m), Decimal("0.00")) for m in months]
        for m, v in zip(months, vals):
            col_tot[m] += v
        rt = sum(vals, Decimal("0.00"))
        grand += rt
        body.append((cat, vals, rt))
    return months, body, [col_tot[m] for m in months], grand


def pivot_rows(months, body, col_totals, grand):
    header = ["category"] + months + ["Total"]
    rows = [[safe_text(cat)] + [fmt2(v) for v in vals] + [fmt2(rt)] for cat, vals, rt in body]
    rows.append(["Total"] + [fmt2(v) for v in col_totals] + [fmt2(grand)])
    return header, rows


# ---- XLSX (hand-written SpreadsheetML) -----------------------------------

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
_XML_BAD_CHARS = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
_EXCEL_EPOCH = dt.date(1899, 12, 30)
STYLE_DEFAULT, STYLE_DATE, STYLE_AMOUNT, STYLE_HEADER = 0, 1, 2, 3


def _col_letters(idx):
    letters = ""
    idx += 1
    while idx:
        idx, rem = divmod(idx - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def _xml_text(text):
    return _xml_escape(_XML_BAD_CHARS.sub("", text)[:32767])


def _xlsx_cell(ref, kind, value):
    """kind: s=text, h=header, n=number, a=amount, f=plain number, d=date."""
    if value is None or value == "":
        if kind in ("s", "h"):
            return '<c r="%s" t="inlineStr"><is><t></t></is></c>' % ref
        style = {"a": STYLE_AMOUNT, "d": STYLE_DATE}.get(kind, STYLE_DEFAULT)
        return '<c r="%s" s="%d"/>' % (ref, style)
    if kind in ("s", "h"):
        style = ' s="%d"' % STYLE_HEADER if kind == "h" else ""
        return '<c r="%s"%s t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (
            ref, style, _xml_text(value))
    if kind == "d":
        serial = (dt.date.fromisoformat(value) - _EXCEL_EPOCH).days
        return '<c r="%s" s="%d"><v>%d</v></c>' % (ref, STYLE_DATE, serial)
    style = STYLE_AMOUNT if kind == "a" else STYLE_DEFAULT
    return '<c r="%s" s="%d"><v>%s</v></c>' % (ref, style, value)


def _sheet_xml(header, rows):
    """rows: list of lists of (kind, value); header: list of strings."""
    out = [_XML_DECL, '<worksheet xmlns="%s">' % _NS_MAIN,
           '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" '
           'activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetData>']
    out.append('<row r="1">%s</row>' % "".join(
        _xlsx_cell("%s1" % _col_letters(i), "h", h) for i, h in enumerate(header)))
    for n, row in enumerate(rows, 2):
        cells = "".join(_xlsx_cell("%s%d" % (_col_letters(i), n), kind, val)
                        for i, (kind, val) in enumerate(row))
        out.append('<row r="%d">%s</row>' % (n, cells))
    out.append("</sheetData></worksheet>")
    return "".join(out)


_STYLES_XML = (
    _XML_DECL + '<styleSheet xmlns="%s">' % _NS_MAIN +
    '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/></numFmts>'
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
    '<fills count="2"><fill><patternFill patternType="none"/></fill>'
    '<fill><patternFill patternType="gray125"/></fill></fills>'
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="4">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    '</styleSheet>')


def build_xlsx(rows, summary, pivot):
    # Transactions
    tx_rows = []
    for r in rows:
        c = tx_text_cells(r)
        tx_rows.append([
            ("d", c[0]), ("s", c[1]), ("s", c[2]), ("a", c[3]), ("s", c[4]), ("a", c[5]),
            ("s", c[6]), ("f", c[7]), ("d", c[8]), ("s", c[9]), ("s", c[10]), ("s", c[11]),
            ("s", c[12])])
    sheet1 = _sheet_xml(TX_COLUMNS, tx_rows)
    # Monthly summary
    sum_rows = [[("s", m), ("s", safe_text(a)), ("s", safe_text(c)), ("a", fmt2(t)), ("f", str(n))]
                for m, a, c, t, n in summary]
    sheet2 = _sheet_xml(SUMMARY_COLUMNS, sum_rows)
    # Pivot
    p_header, p_rows = pivot_rows(*pivot)
    piv = [[("s", row[0])] + [("a", v) for v in row[1:]] for row in p_rows]
    sheet3 = _sheet_xml(p_header, piv)

    names = ["Transactions", "Monthly Summary", "Pivot"]
    content_types = (
        _XML_DECL + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        "".join('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % i
                for i in (1, 2, 3)) +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '</Types>')
    root_rels = (
        _XML_DECL + '<Relationships xmlns="%s">' % _NS_PKG_REL +
        '<Relationship Id="rId1" Type="%s/officeDocument" Target="xl/workbook.xml"/>' % _NS_REL +
        '</Relationships>')
    workbook = (
        _XML_DECL + '<workbook xmlns="%s" xmlns:r="%s"><sheets>' % (_NS_MAIN, _NS_REL) +
        "".join('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (n, i, i)
                for i, n in enumerate(names, 1)) + '</sheets></workbook>')
    wb_rels = (
        _XML_DECL + '<Relationships xmlns="%s">' % _NS_PKG_REL +
        "".join('<Relationship Id="rId%d" Type="%s/worksheet" Target="worksheets/sheet%d.xml"/>'
                % (i, _NS_REL, i) for i in (1, 2, 3)) +
        '<Relationship Id="rId4" Type="%s/styles" Target="styles.xml"/>' % _NS_REL +
        '</Relationships>')
    parts = [
        ("[Content_Types].xml", content_types), ("_rels/.rels", root_rels),
        ("xl/workbook.xml", workbook), ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", _STYLES_XML), ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/worksheets/sheet2.xml", sheet2), ("xl/worksheets/sheet3.xml", sheet3),
    ]
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, content in parts:
            info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            zf.writestr(info, content.encode("utf-8"))
    return buf.getvalue()


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

class _Parser(argparse.ArgumentParser):
    def error(self, message):
        self.print_usage(sys.stderr)
        print("stmtcat: error: %s" % message, file=sys.stderr)
        raise SystemExit(2)


def build_parser():
    p = _Parser(
        prog="stmtcat.py", allow_abbrev=False,
        description="Merge bank/credit-card CSV/OFX/QFX statements into one categorized table.")
    p.add_argument("inputs", nargs="+", metavar="INPUT",
                   help="statement files or directories (non-recursive)")
    p.add_argument("--out-dir", required=True, help="output directory (created if absent)")
    p.add_argument("--rules", help="rules.json (ordered categorization rules)")
    p.add_argument("--profiles", help="profiles.json (per-file overrides)")
    p.add_argument("--base-currency", default="USD", help="reporting currency (default USD)")
    p.add_argument("--fx-rates", help="CSV date,currency,rate (base units per 1 foreign unit)")
    p.add_argument("--fx-lock", help="frozen-rates CSV, appended to and always preferred")
    p.add_argument("--fx-fetch", action="store_true",
                   help="fetch missing rates over HTTPS (only network use)")
    p.add_argument("--formats", default="csv", help="comma list of csv,xlsx (default csv)")
    p.add_argument("--date-order", default="auto", choices=["auto", "mdy", "dmy"],
                   help="ambiguous date order (default auto)")
    return p


def expand_inputs(inputs, protected):
    """Return (candidates [(path, name)], skipped [(name, reason)])."""
    cands, skipped = [], []
    for item in inputs:
        if os.path.isdir(item):
            for entry in sorted(os.listdir(item)):
                full = os.path.join(item, entry)
                if (os.path.isfile(full) and entry.lower().endswith(INPUT_EXTENSIONS)
                        and os.path.realpath(full) not in protected):
                    cands.append((full, entry))
        elif os.path.isfile(item):
            cands.append((item, os.path.basename(item)))
        else:
            skipped.append((os.path.basename(item.rstrip("/\\")) or item, "file not found"))
    return cands, skipped


def run(args):
    base = args.base_currency.strip().upper()
    if not re.fullmatch(r"[A-Z]{3}", base):
        raise UsageError("--base-currency must be a 3-letter currency code")
    formats = [f.strip().lower() for f in args.formats.split(",") if f.strip()]
    if not formats or any(f not in ("csv", "xlsx") for f in formats):
        raise UsageError("--formats must be a comma list of: csv, xlsx")
    api_url = None
    if args.fx_fetch:
        api_url = check_api_url(os.environ.get("FX_API_URL"))

    profiles = load_profiles(args.profiles) if args.profiles else []
    rules = load_rules(args.rules) if args.rules else []
    rates = load_rates_file(args.fx_rates) if args.fx_rates else {}
    lock = load_lock_file(args.fx_lock, base) if args.fx_lock else {}

    out_dir = args.out_dir
    protected = {os.path.realpath(os.path.join(out_dir, n)) for n in
                 ("transactions.csv", "monthly_summary.csv", "monthly_pivot.csv",
                  "run_report.json", "statement_summary.xlsx")}
    cands, skipped = expand_inputs(args.inputs, protected)
    if not cands:
        raise UsageError("no input files found")

    # ---- parse + de-duplicate ------------------------------------------
    report = {"files_processed": 0, "skipped_files": [], "rows_read": 0, "rows_written": 0,
              "bad_rows": 0, "duplicates_removed": 0, "uncategorized": 0,
              "fx_converted": 0, "fx_missing": 0}
    for name, reason in skipped:
        print("stmtcat: skipped %s: %s" % (name, reason), file=sys.stderr)
        report["skipped_files"].append({"file": name, "reason": reason})

    seen = set()
    kept = []  # (Txn, source_file)
    for path, name in cands:
        profile = profile_for(profiles, name)
        try:
            parsed = load_input_file(path, name, profile, args.date_order)
        except PdfSkip as exc:
            print("PDF not supported in this version: %s" % name, file=sys.stderr)
            report["skipped_files"].append({"file": name, "reason": str(exc)})
            continue
        except SkipFile as exc:
            print("stmtcat: skipped %s: %s" % (name, one_line(exc)), file=sys.stderr)
            report["skipped_files"].append({"file": name, "reason": one_line(exc)})
            continue
        report["files_processed"] += 1
        report["rows_read"] += parsed.rows_read
        report["bad_rows"] += parsed.bad_rows
        counters, file_keys = {}, []
        for t in parsed.txns:
            if t.fitid:
                key = ("fitid", t.account, t.fitid)
            else:
                base_key = (t.account, t.date, format(t.amount, "f"), t.desc)
                idx = counters.get(base_key, 0)
                counters[base_key] = idx + 1
                key = ("row",) + base_key + (idx,)
            file_keys.append(key)
            if key in seen:
                report["duplicates_removed"] += 1
            else:
                kept.append((t, name))
        seen.update(file_keys)

    # ---- FX ----------------------------------------------------------------
    resolver = FxResolver(base, lock, rates, api_url)
    pairs = sorted({(t.date, t.currency) for t, _ in kept
                    if t.currency and t.currency != base})
    for date, cur in pairs:
        resolver.resolve(date, cur)

    rows = []
    for seq, (t, name) in enumerate(kept):
        row = {"date": t.date, "merchant": clean_merchant(t.desc), "description_raw": t.desc,
               "amount": t.amount, "currency": base, "original_amount": None,
               "original_currency": "", "fx_rate": "", "fx_rate_date": "", "fx_status": "",
               "account": t.account, "category": "", "source_file": name, "_seq": seq}
        if t.currency and t.currency != base:
            row["original_amount"] = t.amount
            row["original_currency"] = t.currency
            res = resolver.resolve(t.date, t.currency)
            if res is None:
                row["amount"] = None
                row["fx_status"] = "missing_rate"
                report["fx_missing"] += 1
            else:
                rate, rate_date, _src = res
                row["amount"] = q2(t.amount * rate)
                row["fx_rate"] = fmt_rate(rate)
                row["fx_rate_date"] = rate_date
                row["fx_status"] = "converted"
                report["fx_converted"] += 1
        eff = row["amount"] if row["amount"] is not None else row["original_amount"]
        row["category"] = categorize(rules, row["merchant"], row["description_raw"],
                                     row["account"], eff)
        if row["category"] == "Uncategorized":
            report["uncategorized"] += 1
        rows.append(row)
    rows.sort(key=lambda r: (r["date"], r["account"], r["description_raw"], r["_seq"]))
    report["rows_written"] = len(rows)

    # ---- build outputs in memory ------------------------------------------
    summary = build_summary(rows)
    pivot = build_pivot(summary)
    files = {
        "transactions.csv": _csv_bytes(TX_COLUMNS, [tx_text_cells(r) for r in rows]),
        "monthly_summary.csv": _csv_bytes(
            SUMMARY_COLUMNS,
            [[m, safe_text(a), safe_text(c), fmt2(t), n] for m, a, c, t, n in summary]),
    }
    p_header, p_rows = pivot_rows(*pivot)
    files["monthly_pivot.csv"] = _csv_bytes(p_header, p_rows)
    files["run_report.json"] = (json.dumps(report, indent=2, ensure_ascii=False) + "\n").encode("utf-8")
    if "xlsx" in formats:
        files["statement_summary.xlsx"] = build_xlsx(rows, summary, pivot)

    try:
        os.makedirs(out_dir, exist_ok=True)
        for fname, content in files.items():
            with open(os.path.join(out_dir, fname), "wb") as fh:
                fh.write(content)
        if args.fx_lock:
            append_lock_entries(args.fx_lock, base, resolver.new_entries)
    except OSError as exc:
        raise UsageError("cannot write outputs: %s" % (exc.strerror or exc))

    shown = out_dir.rstrip("/\\") or out_dir
    print("%d transactions, %d duplicates removed, %d uncategorized -> %s/"
          % (report["rows_written"], report["duplicates_removed"], report["uncategorized"], shown))
    return 3 if (report["skipped_files"] or report["fx_missing"]) else 0


def main(argv=None):
    try:
        args = build_parser().parse_args(argv)
    except SystemExit as exc:
        return exc.code if isinstance(exc.code, int) else 2
    try:
        return run(args)
    except UsageError as exc:
        print("stmtcat: error: %s" % exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
