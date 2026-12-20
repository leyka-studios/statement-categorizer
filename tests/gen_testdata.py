"""Synthetic test-data generator for the stmtcat test-suite.

Everything is written into a directory given by the caller (the tests use a
temporary directory).  No real financial data is involved.  The module-level
tables below are the single source of truth: tests compute their expected
values from these tables, never from tool output.

Run directly to inspect the data:   python tests/gen_testdata.py OUTDIR
"""
import json
import os
import sys

# ---------------------------------------------------------------------------
# data tables
# ---------------------------------------------------------------------------
# bank_a.csv  (Date,Description,Amount) - ISO dates, signed amounts.
# (date, raw description, amount, expected merchant, expected default category)
BANK_A = [
    ("2026-03-01", "ACME CORP PAYROLL", "2500.00", "Acme Corp Payroll", "Income"),
    ("2026-03-02", "SQ *BLUE BOTTLE COFFEE #1234 SAN FRANCISCO CA", "-4.50",
     "Blue Bottle Coffee", "Restaurants"),
    ("2026-03-03", "POS DEBIT 04/12 AMZN MKTP US*2K4 WA", "-23.99", "Amazon", "Uncategorized"),
    ("2026-03-04", "CITY ELECTRIC UTILITY BILL", "-85.20", "City Electric Utility Bill", "Utilities"),
    ("2026-03-05", '=HYPERLINK("http://x","y")', "-1.00", '=Hyperlink("Http://X","Y")',
     "Uncategorized"),
    ("2026-03-06", "Caf\u00e9 M\u00fcller", "-12.40", "Caf\u00e9 M\u00fcller", "Restaurants"),
    ("2026-03-07", "WHOLE FOODS MARKET #123 AUSTIN TX", "-54.10", "Whole Foods Market", "Groceries"),
    ("2026-03-08", "SHELL OIL 57444 HOUSTON TX", "-40.00", "Shell Oil", "Transport"),
    ("2026-03-09", "NETFLIX.COM", "-15.49", "Netflix.Com", "Subscriptions"),
    ("2026-03-10", "MONTHLY SERVICE FEE", "-12.00", "Monthly Service Fee", "Fees"),
    ("2026-03-11", "TRANSFER TO SAVINGS", "-200.00", "Transfer To Savings", "Transfers"),
    ("2026-03-12", "RANDOM HARDWARE STORE", "-33.33", "Random Hardware Store", "Uncategorized"),
    ("2026-03-13", "CORNER MARKET", "-8.00", "Corner Market", "Uncategorized"),
]
BANK_A_BAD_DATE_ROW = ("not-a-date", "ROW WITH BAD DATE", "-1.00")

# card_b.csv: charges are positive in the file (sign: invert in the profile).
# (transaction date MM/DD/YYYY, post date, description, bank category, file amount,
#  expected iso date, expected normalized amount, expected merchant, expected category)
CARD_B = [
    ("03/02/2026", "03/03/2026", "SPOTIFY USA 8775", "Entertainment", "11.99",
     "2026-03-02", "-11.99", "Spotify Usa", "Subscriptions"),
    ("03/15/2026", "03/16/2026", "STARBUCKS #4411 SEATTLE WA", "Dining", "6.75",
     "2026-03-15", "-6.75", "Starbucks", "Restaurants"),
    ("03/20/2026", "03/20/2026", "ONLINE PAYMENT THANK YOU", "Payment", "-300.00",
     "2026-03-20", "300.00", "Online Payment Thank You", "Transfers"),
    ("03/22/2026", "03/23/2026", "SAFEWAY STORE 1234 PORTLAND OR", "Groceries", "82.10",
     "2026-03-22", "-82.10", "Safeway Store", "Groceries"),
]
CARD_B_ACCOUNT = "Visa 4242"

# bank_c.csv: semicolon, 2 preamble lines, DD/MM/YYYY, Debit/Credit columns.
# (date, details, debit, credit, expected iso date, expected amount, expected category)
BANK_C = [
    ("13/02/2026", "RENT PAYMENT FEB", "1,234.56", "", "2026-02-13", "-1234.56", "Uncategorized"),
    ("14/02/2026", "SALARY FEBRUARY", "", "3,000.00", "2026-02-14", "3000.00", "Income"),
    ("01/03/2026", "GROCERY OUTLET SAN JOSE CA", "(12.30)", "", "2026-03-01", "-12.30",
     "Groceries"),
]
BANK_C_ACCOUNT = "bank_c"

# OFX statement (USD).  (DTPOSTED, TRNTYPE, TRNAMT, FITID, NAME, MEMO)
OFX_ORG = "ACME BANK"
OFX_ACCTID = "000123456789"
OFX_ACCOUNT = "ACME BANK \u20266789"
OFX_TXNS = [
    ("20260302", "DEBIT", "-45.67", "FIT0001", "TRADER JOES #55", "SEATTLE WA"),
    ("20260304", "CREDIT", "1500.00", "FIT0002", "DIRECT DEPOSIT ACME", ""),
    ("20260305", "DEBIT", "-9.99", "FIT0003", "SPOTIFY", "SPOTIFY"),
    ("20260310120000.000[-5:EST]", "DEBIT", "-60.00", "FIT0004", "PG&E", "Utility payment"),
]
# expected (iso date, amount, description, merchant, category)
OFX_EXPECTED = [
    ("2026-03-02", "-45.67", "TRADER JOES #55 SEATTLE WA", "Trader Joes", "Groceries"),
    ("2026-03-04", "1500.00", "DIRECT DEPOSIT ACME", "Direct Deposit Acme", "Income"),
    ("2026-03-05", "-9.99", "SPOTIFY", "Spotify", "Subscriptions"),
    ("2026-03-10", "-60.00", "PG&E Utility payment", "Pg&E Utility Payment", "Utilities"),
]

# One EUR statement (stmt_eur.ofx)
EUR_OFX_TXNS = [("20260306", "DEBIT", "-100.00", "EUR0001", "PARIS BOULANGERIE", "")]

# eur_card.csv: (date, description, amount, currency)
EUR_CARD = [
    ("2026-03-02", "BERLIN BAKERY", "-10.00", "EUR"),
    ("2026-03-06", "PARIS BOULANGERIE", "-100.00", "EUR"),   # Friday: exact rate 1.20
    ("2026-03-08", "LISBON KIOSK", "-50.00", "EUR"),         # Sunday: falls back to 03-06
    ("2026-05-20", "FAR OFF PURCHASE", "-10.00", "EUR"),     # no rate within 7 days
    ("2026-03-06", "LOCAL USD PURCHASE", "-5.00", "USD"),    # base currency
]
RATES = [("2026-03-02", "EUR", "1.10"), ("2026-03-06", "EUR", "1.20")]
RATES_CHANGED = [("2026-03-02", "EUR", "1.50"), ("2026-03-06", "EUR", "1.60"),
                 ("2026-03-20", "EUR", "1.70")]

# bank_a_overlap.csv: first 10 rows of BANK_A + two identical coffee rows
OVERLAP_DUP_COUNT = 10
OVERLAP_COFFEE = ("2026-03-20", "CORNER COFFEE", "-3.00")

# rules.json: user rule, regex rule, account-scoped rule, min_amount rule.
RULES = [
    {"match": "blue bottle", "category": "Coffee"},
    {"match": "^amazon", "regex": True, "category": "Online Shopping"},
    {"match": "payment", "account": "Visa*", "category": "Card Payments"},
    {"match": "market", "min_amount": 50, "category": "Big Shop"},
]
# raw description -> category produced by RULES (everything else keeps its default)
RULES_OVERRIDES = {
    "SQ *BLUE BOTTLE COFFEE #1234 SAN FRANCISCO CA": "Coffee",
    "POS DEBIT 04/12 AMZN MKTP US*2K4 WA": "Online Shopping",
    "ONLINE PAYMENT THANK YOU": "Card Payments",
    "WHOLE FOODS MARKET #123 AUSTIN TX": "Big Shop",
}
BAD_RULES = [
    {"match": "ok", "category": "Fine"},
    {"match": "(unclosed", "regex": True, "category": "Broken"},
]
BAD_RULES_MISSING_CATEGORY = [
    {"match": "ok", "category": "Fine"},
    {"match": "no category here"},
]

PROFILES = {"card_b*": {"account": CARD_B_ACCOUNT, "sign": "invert"}}
PROFILES_DEDUP = {"bank_a*": {"account": "Bank A"}}


# ---------------------------------------------------------------------------
# writers
# ---------------------------------------------------------------------------

def _write(path, text, newline="\n"):
    with open(path, "w", encoding="utf-8", newline="") as fh:
        fh.write(text.replace("\n", newline))
    return path


def csv_quote(value):
    if any(ch in value for ch in ',;"\n'):
        return '"' + value.replace('"', '""') + '"'
    return value


def write_bank_a(path, rows=None, with_bad_row=True):
    rows = BANK_A if rows is None else rows
    lines = ["Date,Description,Amount"]
    for r in rows:
        lines.append("%s,%s,%s" % (r[0], csv_quote(r[1]), r[2]))
    if with_bad_row:
        lines.append("%s,%s,%s" % BANK_A_BAD_DATE_ROW)
    return _write(path, "\n".join(lines) + "\n")


def write_card_b(path):
    lines = ["Transaction Date,Post Date,Description,Category,Amount"]
    for r in CARD_B:
        lines.append("%s,%s,%s,%s,%s" % (r[0], r[1], csv_quote(r[2]), r[3], r[4]))
    return _write(path, "\n".join(lines) + "\n")


def write_bank_c(path):
    lines = ["Bank C - Statement export", "Account holder: SYNTHETIC PERSON; period Feb-Mar 2026",
             "Date;Details;Debit;Credit"]
    for r in BANK_C:
        lines.append("%s;%s;%s;%s" % (r[0], r[1], r[2], r[3]))
    # BOM + CRLF to prove tolerance
    text = "\n".join(lines) + "\n"
    with open(path, "wb") as fh:
        fh.write(b"\xef\xbb\xbf" + text.replace("\n", "\r\n").encode("utf-8"))
    return path


def write_overlap(path):
    rows = list(BANK_A[:OVERLAP_DUP_COUNT]) + [OVERLAP_COFFEE, OVERLAP_COFFEE]
    return write_bank_a(path, rows, with_bad_row=False)


def write_eur_card(path):
    lines = ["Date,Description,Amount,Currency"]
    for r in EUR_CARD:
        lines.append("%s,%s,%s,%s" % r)
    return _write(path, "\n".join(lines) + "\n")


def write_rates(path, rates):
    return _write(path, "date,currency,rate\n" + "".join("%s,%s,%s\n" % r for r in rates))


def _sgml_stmt(org, acctid, curdef, txns, bankid="111000025"):
    out = ["<STMTTRNRS><TRNUID>1<STATUS><CODE>0<SEVERITY>INFO</STATUS><STMTRS>",
           "<CURDEF>%s" % curdef,
           "<BANKACCTFROM><BANKID>%s<ACCTID>%s<ACCTTYPE>CHECKING</BANKACCTFROM>" % (bankid, acctid),
           "<BANKTRANLIST><DTSTART>20260301<DTEND>20260331"]
    for dtp, typ, amt, fit, name, memo in txns:
        out.append("<STMTTRN><TRNTYPE>%s<DTPOSTED>%s<TRNAMT>%s<FITID>%s<NAME>%s%s</STMTTRN>" % (
            typ, dtp, amt, fit, name.replace("&", "&amp;"),
            ("<MEMO>" + memo.replace("&", "&amp;")) if memo else ""))
    out.append("</BANKTRANLIST><LEDGERBAL><BALAMT>1000.00<DTASOF>20260331</LEDGERBAL></STMTRS></STMTTRNRS>")
    return "\n".join(out)


def ofx_sgml(org=OFX_ORG, acctid=OFX_ACCTID, curdef="USD", txns=OFX_TXNS):
    return (
        "OFXHEADER:100\nDATA:OFXSGML\nVERSION:102\nSECURITY:NONE\nENCODING:USASCII\n"
        "CHARSET:1252\nCOMPRESSION:NONE\nOLDFILEUID:NONE\nNEWFILEUID:NONE\n\n"
        "<OFX>\n<SIGNONMSGSRSV1><SONRS><STATUS><CODE>0<SEVERITY>INFO</STATUS>"
        "<DTSERVER>20260331<LANGUAGE>ENG<FI><ORG>%s<FID>1234</FI></SONRS></SIGNONMSGSRSV1>\n"
        "<BANKMSGSRSV1>\n%s\n</BANKMSGSRSV1>\n</OFX>\n" % (org, _sgml_stmt(org, acctid, curdef, txns)))


def ofx_xml(org=OFX_ORG, acctid=OFX_ACCTID, curdef="USD", txns=OFX_TXNS):
    def esc(s):
        return s.replace("&", "&amp;")
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="no"?>',
        '<?OFX OFXHEADER="200" VERSION="220" SECURITY="NONE" OLDFILEUID="NONE" NEWFILEUID="NONE"?>',
        "<OFX>", "  <SIGNONMSGSRSV1><SONRS><STATUS><CODE>0</CODE><SEVERITY>INFO</SEVERITY></STATUS>",
        "    <DTSERVER>20260331</DTSERVER><LANGUAGE>ENG</LANGUAGE>",
        "    <FI><ORG>%s</ORG><FID>1234</FID></FI></SONRS></SIGNONMSGSRSV1>" % org,
        "  <BANKMSGSRSV1><STMTTRNRS><TRNUID>1</TRNUID>",
        "    <STATUS><CODE>0</CODE><SEVERITY>INFO</SEVERITY></STATUS>",
        "    <STMTRS><CURDEF>%s</CURDEF>" % curdef,
        "      <BANKACCTFROM><BANKID>111000025</BANKID><ACCTID>%s</ACCTID>"
        "<ACCTTYPE>CHECKING</ACCTTYPE></BANKACCTFROM>" % acctid,
        "      <BANKTRANLIST><DTSTART>20260301</DTSTART><DTEND>20260331</DTEND>"]
    for dtp, typ, amt, fit, name, memo in txns:
        lines.append(
            "        <STMTTRN><TRNTYPE>%s</TRNTYPE><DTPOSTED>%s</DTPOSTED><TRNAMT>%s</TRNAMT>"
            "<FITID>%s</FITID><NAME>%s</NAME>%s</STMTTRN>" % (
                typ, dtp, amt, fit, esc(name),
                ("<MEMO>%s</MEMO>" % esc(memo)) if memo else ""))
    lines += ["      </BANKTRANLIST>",
              "      <LEDGERBAL><BALAMT>1000.00</BALAMT><DTASOF>20260331</DTASOF></LEDGERBAL>",
              "    </STMTRS></STMTTRNRS></BANKMSGSRSV1>", "</OFX>", ""]
    return "\n".join(lines)


def generate(directory):
    """Create every synthetic input in `directory`; return a dict name -> path."""
    os.makedirs(directory, exist_ok=True)
    p = lambda name: os.path.join(directory, name)  # noqa: E731
    paths = {
        "bank_a": write_bank_a(p("bank_a.csv")),
        "card_b": write_card_b(p("card_b.csv")),
        "bank_c": write_bank_c(p("bank_c.csv")),
        "ofx": _write(p("stmt.ofx"), ofx_sgml()),
        "qfx": _write(p("stmt2.qfx"), ofx_xml()),
        "ofx_eur": _write(p("stmt_eur.ofx"),
                          ofx_sgml("EURO BANK", "DE0099998877", "EUR", EUR_OFX_TXNS)),
        "overlap": write_overlap(p("bank_a_overlap.csv")),
        "eur_card": write_eur_card(p("eur_card.csv")),
        "rates": write_rates(p("rates.csv"), RATES),
        "rates_changed": write_rates(p("rates_changed.csv"), RATES_CHANGED),
        "rules": _write(p("rules.json"), json.dumps(RULES, indent=2)),
        "bad_rules": _write(p("bad_rules.json"), json.dumps(BAD_RULES, indent=2)),
        "bad_rules_missing": _write(p("bad_rules_missing.json"),
                                    json.dumps(BAD_RULES_MISSING_CATEGORY, indent=2)),
        "profiles": _write(p("profiles.json"), json.dumps(PROFILES, indent=2)),
        "profiles_dedup": _write(p("profiles_dedup.json"),
                                 json.dumps(dict(PROFILES, **PROFILES_DEDUP), indent=2)),
        "garbage": _write(p("garbage.csv"), "foo,bar,baz\n1,2,3\nnothing,useful,here\n"),
    }
    with open(p("statement.pdf"), "wb") as fh:
        fh.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n1 0 obj\n<< /Type /Catalog >>\nendobj\n")
    paths["pdf"] = p("statement.pdf")
    return paths


def expected_rows_main():
    """Expected normalized rows for bank_a + card_b + bank_c + stmt.ofx (default rules).

    Returns list of dicts: date, amount (str), raw, merchant, category, account.
    """
    rows = []
    for d, raw, amt, merch, cat in BANK_A:
        rows.append(dict(date=d, amount=amt, raw=raw, merchant=merch, category=cat,
                         account="bank_a"))
    for r in CARD_B:
        rows.append(dict(date=r[5], amount=r[6], raw=r[2], merchant=r[7], category=r[8],
                         account=CARD_B_ACCOUNT))
    for r in BANK_C:
        rows.append(dict(date=r[4], amount=r[5], raw=r[1], merchant=None, category=r[6],
                         account=BANK_C_ACCOUNT))
    for (dtp, _t, _a, _f, _n, _m), (d, amt, raw, merch, cat) in zip(OFX_TXNS, OFX_EXPECTED):
        rows.append(dict(date=d, amount=amt, raw=raw, merchant=merch, category=cat,
                         account=OFX_ACCOUNT))
    return rows


if __name__ == "__main__":
    target = sys.argv[1] if len(sys.argv) > 1 else "testdata_out"
    for key, value in sorted(generate(target).items()):
        print("%-14s %s" % (key, value))
