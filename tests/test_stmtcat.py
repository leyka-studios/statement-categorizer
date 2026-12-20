"""Automated tests for stmtcat.py (stdlib unittest, offline, self-generated data)."""
import contextlib
import csv
import datetime as dt
import io
import json
import os
import re
import socket
import subprocess
import sys
import tempfile
import unittest
import urllib.error
import xml.etree.ElementTree as ET
import zipfile
from decimal import Decimal
from pathlib import Path
from unittest import mock

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(HERE))

import gen_testdata as gen  # noqa: E402
import stmtcat  # noqa: E402

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
ISO_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
AMOUNT_RE = re.compile(r"^-?\d+\.\d{2}$")


def run_tool(*argv, env=None):
    """Run stmtcat.main in-process; returns (exit_code, stdout, stderr)."""
    out, err = io.StringIO(), io.StringIO()
    argv = [str(a) for a in argv]
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        if env:
            with mock.patch.dict(os.environ, env):
                code = stmtcat.main(argv)
        else:
            code = stmtcat.main(argv)
    return code, out.getvalue(), err.getvalue()


def read_csv(path):
    with open(path, encoding="utf-8", newline="") as fh:
        return list(csv.DictReader(fh))


def read_json(path):
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def fake_response(payload):
    body = payload if isinstance(payload, bytes) else json.dumps(payload).encode("utf-8")
    resp = mock.MagicMock()
    resp.read.return_value = body
    resp.__enter__.return_value = resp
    return resp


def quoted(raw):
    """Expected text cell after spreadsheet-injection protection."""
    return "'" + raw if raw[:1] in ("=", "+", "-", "@") else raw


def request_url(call):
    req = call.args[0]
    return getattr(req, "full_url", req)


class Base(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self._tmp.cleanup)
        self.dir = Path(self._tmp.name)
        self.inp = self.dir / "in"
        self.p = {k: Path(v) for k, v in gen.generate(str(self.inp)).items()}
        self.out = self.dir / "out"

    def write(self, name, text):
        path = self.dir / name
        path.write_text(text, encoding="utf-8", newline="")
        return path

    def run_main(self, *inputs, out=None, extra=(), env=None):
        out = out or self.out
        return run_tool(*inputs, "--out-dir", out, *extra, env=env)

    def tx(self, out=None):
        return read_csv(Path(out or self.out) / "transactions.csv")

    def report(self, out=None):
        return read_json(Path(out or self.out) / "run_report.json")

    def four_files(self):
        return [self.p["bank_a"], self.p["card_b"], self.p["bank_c"], self.p["ofx"]]

    def run_four(self, extra=()):
        return self.run_main(*self.four_files(),
                             extra=("--profiles", self.p["profiles"]) + tuple(extra))


# ---------------------------------------------------------------------------
class TestFourFileRun(Base):
    def test_rows_of_all_four_files(self):
        code, stdout, _err = self.run_four()
        self.assertEqual(code, 0)
        expected = gen.expected_rows_main()
        rows = self.tx()
        self.assertEqual(len(rows), len(expected))
        got = sorted((r["date"], r["account"], r["description_raw"], r["amount"]) for r in rows)
        want = sorted((e["date"], e["account"], quoted(e["raw"]), e["amount"]) for e in expected)
        self.assertEqual(got, want)
        for r in rows:
            self.assertRegex(r["date"], ISO_RE)
            self.assertRegex(r["amount"], AMOUNT_RE)
        # every spending row (negative in the generator table) is negative in the output
        spending = [e for e in expected if e["amount"].startswith("-")]
        self.assertGreater(len(spending), 10)
        by_key = {(r["date"], r["account"], r["description_raw"]): r for r in rows}
        for e in spending:
            self.assertTrue(
                by_key[(e["date"], e["account"], quoted(e["raw"]))]["amount"].startswith("-"))
        rep = self.report()
        self.assertEqual(rep["files_processed"], 4)
        self.assertEqual(rep["bad_rows"], 1)
        self.assertEqual(rep["rows_written"], len(expected))
        self.assertEqual(rep["rows_read"], len(expected) + 1)
        self.assertEqual(rep["skipped_files"], [])
        self.assertRegex(stdout.strip(),
                         r"^%d transactions, 0 duplicates removed, \d+ uncategorized -> .+/$"
                         % len(expected))

    def test_card_sign_inverted_only_with_profile(self):
        self.run_four()
        card = [r for r in self.tx() if r["account"] == gen.CARD_B_ACCOUNT]
        self.assertEqual(len(card), len(gen.CARD_B))
        self.assertTrue(any(r["amount"] == "300.00" for r in card))
        out2 = self.dir / "out2"
        self.run_main(self.p["card_b"], out=out2)
        plain = self.tx(out2)
        self.assertEqual({r["account"] for r in plain}, {"card_b"})
        self.assertIn("11.99", {r["amount"] for r in plain})

    def test_default_accounts_and_columns(self):
        self.run_four()
        accounts = {r["account"] for r in self.tx()}
        self.assertEqual(accounts, {"bank_a", gen.CARD_B_ACCOUNT, "bank_c", gen.OFX_ACCOUNT})
        with open(self.out / "transactions.csv", encoding="utf-8") as fh:
            header = fh.readline().rstrip("\n")
        self.assertEqual(header, "date,merchant,description_raw,amount,currency,original_amount,"
                                 "original_currency,fx_rate,fx_rate_date,fx_status,account,"
                                 "category,source_file")

    def test_default_categories_and_merchants(self):
        self.run_four()
        by_key = {(r["date"], r["account"], r["description_raw"]): r for r in self.tx()}
        for e in gen.expected_rows_main():
            row = by_key[(e["date"], e["account"], quoted(e["raw"]))]
            self.assertEqual(row["category"], e["category"], e["raw"])
            if e["merchant"] is not None:
                self.assertEqual(row["merchant"], quoted(e["merchant"]))

    def test_sorted_by_date_account_raw(self):
        self.run_four()
        keys = [(r["date"], r["account"], r["description_raw"]) for r in self.tx()]
        self.assertEqual(keys, sorted(keys))

    def test_directory_input_is_non_recursive(self):
        d = self.dir / "stmts"
        (d / "nested").mkdir(parents=True)
        (d / "bank_a.csv").write_bytes(self.p["bank_a"].read_bytes())
        (d / "statement.pdf").write_bytes(self.p["pdf"].read_bytes())
        (d / "notes.txt").write_text("ignored")
        (d / "nested" / "bank_c.csv").write_bytes(self.p["bank_c"].read_bytes())
        code, _o, err = self.run_main(d)
        self.assertEqual(code, 3)
        rep = self.report()
        self.assertEqual(rep["files_processed"], 1)
        self.assertEqual([s["file"] for s in rep["skipped_files"]], ["statement.pdf"])
        self.assertIn("PDF not supported in this version: statement.pdf", err)

    def test_cli_subprocess_and_stdout_summary(self):
        proc = subprocess.run(
            [sys.executable, str(ROOT / "stmtcat.py"), str(self.p["bank_a"]),
             "--out-dir", str(self.out)],
            capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertRegex(proc.stdout.strip(),
                         r"^13 transactions, 0 duplicates removed, 4 uncategorized -> .+/$")


# ---------------------------------------------------------------------------
class TestAmounts(Base):
    def test_amount_formats_exact(self):
        f = self.write("fmt.csv", 'Date,Description,Amount\n'
                                  '2026-03-01,a,(12.30)\n2026-03-02,b,"$1,234.56"\n'
                                  '2026-03-03,c,12.30-\n2026-03-04,d,-5\n')
        self.assertEqual(self.run_main(f)[0], 0)
        self.assertEqual([r["amount"] for r in self.tx()],
                         ["-12.30", "1234.56", "-12.30", "-5.00"])

    def test_parse_amount_unit(self):
        pa = stmtcat.parse_amount
        self.assertEqual(pa("1,234.56"), Decimal("1234.56"))
        self.assertEqual(pa("-$12.30"), Decimal("-12.30"))
        self.assertEqual(pa("+7"), Decimal("7.00"))
        self.assertEqual(pa(" 0.1 "), Decimal("0.10"))
        self.assertIsNone(pa("12,30"))      # decimal comma is not guessed
        self.assertIsNone(pa("abc"))
        self.assertIsNone(pa(""))
        self.assertEqual(str(pa("-0.00")), "0.00")

    def test_decimal_sums_have_no_float_artifacts(self):
        f = self.write("sums.csv", "Date,Description,Amount\n2026-03-01,GROCERY STORE,0.10\n"
                                   "2026-03-02,GROCERY STORE,0.20\n2026-03-03,GROCERY STORE,0.10\n"
                                   "2026-03-04,GROCERY STORE,-0.30\n2026-03-05,GROCERY STORE,0.10\n")
        self.run_main(f)
        summ = read_csv(self.out / "monthly_summary.csv")
        self.assertEqual(len(summ), 1)
        self.assertEqual(summ[0]["total"], "0.20")
        self.assertEqual(summ[0]["count"], "5")
        f2 = self.write("sums2.csv", "Date,Description,Amount\n2026-03-01,GROCERY STORE,0.10\n"
                                     "2026-03-02,GROCERY STORE,0.20\n")
        out2 = self.dir / "out2"
        self.run_main(f2, out=out2)
        self.assertEqual(read_csv(out2 / "monthly_summary.csv")[0]["total"], "0.30")
        self.assertEqual(read_csv(out2 / "monthly_pivot.csv")[-1]["Total"], "0.30")

    def test_debit_credit_columns(self):
        self.run_main(self.p["bank_c"])
        rows = {r["description_raw"]: r["amount"] for r in self.tx()}
        for _d, det, _deb, _cred, _iso, amt, _c in gen.BANK_C:
            self.assertEqual(rows[det], amt)

    def test_bad_amount_row_counted(self):
        f = self.write("bad.csv", "Date,Description,Amount\n2026-03-01,ok,1.00\n"
                                  '2026-03-02,bad,"12,30"\n2026-03-03,bad2,abc\n2026-03-04,empty,\n')
        code, _o, _e = self.run_main(f)
        self.assertEqual(code, 0)
        rep = self.report()
        self.assertEqual((rep["rows_read"], rep["rows_written"], rep["bad_rows"]), (4, 1, 3))


# ---------------------------------------------------------------------------
class TestDates(Base):
    def test_auto_detects_dmy(self):
        f = self.write("d.csv", "Date,Description,Amount\n13/02/2026,a,-1.00\n01/03/2026,b,-2.00\n")
        self.run_main(f)
        self.assertEqual([r["date"] for r in self.tx()], ["2026-02-13", "2026-03-01"])

    def test_all_ambiguous_is_mdy_and_flag_overrides(self):
        f = self.write("amb.csv", "Date,Description,Amount\n03/04/2026,a,-1.00\n")
        self.run_main(f)
        self.assertEqual(self.tx()[0]["date"], "2026-03-04")
        out2 = self.dir / "out2"
        self.run_main(f, out=out2, extra=("--date-order", "dmy"))
        self.assertEqual(self.tx(out2)[0]["date"], "2026-04-03")

    def test_profile_date_order_overrides_flag(self):
        f = self.write("amb2.csv", "Date,Description,Amount\n03/04/2026,a,-1.00\n")
        prof = self.write("p.json", json.dumps({"amb2*": {"date_order": "dmy"}}))
        self.run_main(f, extra=("--profiles", prof, "--date-order", "mdy"))
        self.assertEqual(self.tx()[0]["date"], "2026-04-03")

    def test_other_formats(self):
        f = self.write("fmts.csv", "Date,Description,Amount\n2026-03-01,iso,-1.00\n"
                                   "25.03.2026,dotted,-2.00\n20260305,compact,-3.00\n"
                                   "2026-03-06T10:11:12,stamp,-4.00\n31/02/2026,invalid,-5.00\n")
        self.run_main(f)
        self.assertEqual([r["date"] for r in self.tx()],
                         ["2026-03-01", "2026-03-05", "2026-03-06", "2026-03-25"])
        self.assertEqual(self.report()["bad_rows"], 1)

    def test_bank_c_semicolon_preamble_bom(self):
        self.run_main(self.p["bank_c"])
        self.assertEqual([r["date"] for r in self.tx()],
                         sorted(e[4] for e in gen.BANK_C))


# ---------------------------------------------------------------------------
class TestOfx(Base):
    def normalized(self, path, out):
        self.assertEqual(self.run_main(path, out=out)[0], 0)
        rows = self.tx(out)
        for r in rows:
            r.pop("source_file")
        return rows

    def test_sgml_and_xml_give_identical_rows(self):
        a = self.normalized(self.p["ofx"], self.dir / "o1")
        b = self.normalized(self.p["qfx"], self.dir / "o2")
        self.assertEqual(a, b)
        self.assertEqual(len(a), len(gen.OFX_TXNS))

    def test_values(self):
        self.run_main(self.p["ofx"])
        rows = self.tx()
        for r, e in zip(rows, gen.OFX_EXPECTED):
            self.assertEqual((r["date"], r["amount"], r["description_raw"], r["merchant"],
                              r["category"]), e)
        self.assertEqual({r["account"] for r in rows}, {gen.OFX_ACCOUNT})
        self.assertTrue(gen.OFX_ACCOUNT.endswith("6789"))
        self.assertEqual({r["currency"] for r in rows}, {"USD"})

    def test_memo_same_as_name_is_not_repeated(self):
        row = [r for r in (self.run_main(self.p["ofx"]) and self.tx())
               if r["description_raw"].startswith("SPOTIFY")][0]
        self.assertEqual(row["description_raw"], "SPOTIFY")

    def test_fitid_dedup_across_sgml_and_xml(self):
        code, _o, _e = self.run_main(self.p["ofx"], self.p["qfx"])
        self.assertEqual(code, 0)
        self.assertEqual(len(self.tx()), len(gen.OFX_TXNS))
        self.assertEqual(self.report()["duplicates_removed"], len(gen.OFX_TXNS))

    def test_fitid_dedup_ignores_description_changes(self):
        changed = [(d, t, a, f, n + " RENAMED", m) for d, t, a, f, n, m in gen.OFX_TXNS]
        alt = self.write("alt.qfx", gen.ofx_xml(txns=changed))
        self.run_main(self.p["ofx"], alt)
        self.assertEqual(len(self.tx()), len(gen.OFX_TXNS))
        self.assertEqual(self.report()["duplicates_removed"], len(gen.OFX_TXNS))

    def test_account_falls_back_to_bankid(self):
        text = gen.ofx_sgml().replace("<FI><ORG>ACME BANK<FID>1234</FI>", "<FI><FID>1234</FI>")
        f = self.write("noorg.ofx", text)
        self.run_main(f)
        self.assertEqual(self.tx()[0]["account"], "111000025 \u20266789")

    def test_corrupt_ofx_is_skipped(self):
        f = self.write("broken.ofx", "this is not an OFX file at all")
        code, _o, err = self.run_main(f, self.p["ofx"])
        self.assertEqual(code, 3)
        self.assertIn("broken.ofx", err)
        self.assertEqual(len(self.tx()), len(gen.OFX_TXNS))


# ---------------------------------------------------------------------------
class TestMerchant(Base):
    CASES = [
        ("SQ *BLUE BOTTLE COFFEE #1234 SAN FRANCISCO CA", "Blue Bottle Coffee"),
        ("TST* TACO PLACE 04/05", "Taco Place"),
        ("PAYPAL *SPOTIFY 4029357733", "Spotify"),
        ("CHECKCARD 0412 STARBUCKS 800-782-7282 WA", "Starbucks"),
        ("PURCHASE AUTHORIZED ON 04/12 TRADER JOES #55 SEATTLE WA", "Trader Joes"),
        ("DEBIT CARD PURCHASE SAFEWAY #1 PORTLAND OR", "Safeway"),
        ("ACME STORE LONDON", "Acme Store London"),      # no state code: city kept
        ("MCDONALD'S #123", "Mcdonald's"),
        ("Caf\u00e9 M\u00fcller", "Caf\u00e9 M\u00fcller"),
        ("POS #1234 5678", "POS #1234 5678"),            # all noise: raw fallback
        ("   ", ""),
    ]

    def test_cases(self):
        for raw, want in self.CASES:
            self.assertEqual(stmtcat.clean_merchant(raw), want, raw)

    def test_amazon(self):
        m = stmtcat.clean_merchant("POS DEBIT 04/12 AMZN MKTP US*2K4 WA")
        self.assertTrue(m.startswith("Amazon"), m)
        self.assertEqual(m, "Amazon")

    def test_raw_description_is_untouched(self):
        raw = "  SQ *BLUE BOTTLE  COFFEE #1234 SAN FRANCISCO CA "
        f = self.write("raw.csv", 'Date,Description,Amount\n2026-03-01,"%s",-4.50\n' % raw)
        self.run_main(f)
        row = self.tx()[0]
        self.assertEqual(row["description_raw"], raw)
        self.assertEqual(row["merchant"], "Blue Bottle Coffee")


# ---------------------------------------------------------------------------
class TestRules(Base):
    def test_user_rule_beats_builtin(self):
        rules = self.write("r1.json", json.dumps([{"match": "blue bottle", "category": "Coffee"}]))
        self.run_main(self.p["bank_a"], extra=("--rules", rules))
        row = [r for r in self.tx() if "BLUE BOTTLE" in r["description_raw"]][0]
        self.assertEqual(row["category"], "Coffee")
        out2 = self.dir / "out2"
        self.run_main(self.p["bank_a"], out=out2)
        row = [r for r in self.tx(out2) if "BLUE BOTTLE" in r["description_raw"]][0]
        self.assertEqual(row["category"], "Restaurants")

    def test_regex_account_and_min_amount_rules_hit_only_their_rows(self):
        code, _o, _e = self.run_four(extra=("--rules", self.p["rules"]))
        self.assertEqual(code, 0)
        by_raw = {r["description_raw"]: r for r in self.tx()}
        for e in gen.expected_rows_main():
            want = gen.RULES_OVERRIDES.get(e["raw"], e["category"])
            self.assertEqual(by_raw[quoted(e["raw"])]["category"], want, e["raw"])
        cats = [r["category"] for r in self.tx()]
        self.assertEqual(cats.count("Online Shopping"), 1)   # regex rule
        self.assertEqual(cats.count("Card Payments"), 1)     # account-scoped (not bank_c RENT PAYMENT)
        self.assertEqual(cats.count("Big Shop"), 1)          # min_amount (not CORNER MARKET)
        self.assertEqual(by_raw["CORNER MARKET"]["category"], "Uncategorized")
        self.assertEqual(by_raw["RENT PAYMENT FEB"]["category"], "Uncategorized")

    def test_max_amount_and_description_field(self):
        rules = self.write("r2.json", json.dumps([
            {"match": "random", "field": "description", "max_amount": 10, "category": "Small"},
            {"match": "corner", "field": "description", "max_amount": 10, "category": "Small"}]))
        self.run_main(self.p["bank_a"], extra=("--rules", rules))
        by = {r["description_raw"]: r["category"] for r in self.tx()}
        self.assertEqual(by["CORNER MARKET"], "Small")
        self.assertEqual(by["RANDOM HARDWARE STORE"], "Uncategorized")  # 33.33 > max 10

    def test_uncategorized_count_matches_report(self):
        self.run_four()
        n = sum(1 for r in self.tx() if r["category"] == "Uncategorized")
        self.assertGreater(n, 0)
        self.assertEqual(self.report()["uncategorized"], n)
        want = sum(1 for e in gen.expected_rows_main() if e["category"] == "Uncategorized")
        self.assertEqual(n, want)

    def test_invalid_rules_exit_2_and_write_nothing(self):
        for key, needle in (("bad_rules", "rule index 1"), ("bad_rules_missing", "rule index 1")):
            out = self.dir / ("out_" + key)
            code, stdout, err = self.run_main(self.p["bank_a"], out=out,
                                              extra=("--rules", self.p[key]))
            self.assertEqual(code, 2)
            self.assertIn(needle, err)
            self.assertFalse(out.exists())
            self.assertEqual(stdout, "")
        code, _o, err = self.run_main(self.p["bank_a"], extra=("--rules", self.p["bad_rules_missing"]))
        self.assertIn("category", err)

    def test_other_invalid_rule_files(self):
        cases = {
            "notjson": "{oops",
            "notlist": '{"match": "a"}',
            "badfield": '[{"match": "a", "category": "X", "field": "nope"}]',
            "badmin": '[{"match": "a", "category": "X", "min_amount": "lots"}]',
            "nested": '[{"match": "(a+)+$", "regex": true, "category": "X"}]',
            "notobj": '["a"]',
        }
        for name, text in cases.items():
            f = self.write(name + ".json", text)
            out = self.dir / ("o_" + name)
            code, _o, err = self.run_main(self.p["bank_a"], out=out, extra=("--rules", f))
            self.assertEqual(code, 2, name)
            self.assertFalse(out.exists(), name)
            self.assertIn("rules", err)

    def test_regex_matching_does_not_hang(self):
        long_desc = "A" * 5000 + "B"
        f = self.write("long.csv", "Date,Description,Amount\n2026-03-01,%s,-1.00\n" % long_desc)
        rules = self.write("r3.json", json.dumps([
            {"match": "(?:foo|bar)+x", "regex": True, "category": "X"},
            {"match": "^a+c$", "regex": True, "category": "Y"}]))
        code, _o, _e = self.run_main(f, extra=("--rules", rules))
        self.assertEqual(code, 0)
        self.assertEqual(self.tx()[0]["category"], "Uncategorized")


# ---------------------------------------------------------------------------
class TestDedup(Base):
    def test_csv_overlap(self):
        code, _o, _e = self.run_main(self.p["bank_a"], self.p["overlap"],
                                     extra=("--profiles", self.p["profiles_dedup"]))
        self.assertEqual(code, 0)
        rows = self.tx()
        self.assertEqual(len(rows), len(gen.BANK_A) + 2)
        self.assertEqual(self.report()["duplicates_removed"], gen.OVERLAP_DUP_COUNT)
        for raw in (r[1] for r in gen.BANK_A):
            self.assertEqual(sum(1 for r in rows if r["description_raw"] == quoted(raw)), 1, raw)
        self.assertEqual(sum(1 for r in rows if r["description_raw"] == gen.OVERLAP_COFFEE[1]), 2)
        self.assertEqual({r["account"] for r in rows}, {"Bank A"})

    def test_identical_rows_in_one_file_are_all_kept(self):
        f = self.write("one.csv", "Date,Description,Amount\n2026-03-01,COFFEE,-3.00\n"
                                  "2026-03-01,COFFEE,-3.00\n2026-03-01,COFFEE,-3.00\n")
        self.run_main(f)
        self.assertEqual(len(self.tx()), 3)
        self.assertEqual(self.report()["duplicates_removed"], 0)
        # ... and a second statement that repeats them only removes the same three
        g = self.write("one_again.csv", "Date,Description,Amount\n2026-03-01,COFFEE,-3.00\n"
                                        "2026-03-01,COFFEE,-3.00\n2026-03-01,COFFEE,-3.00\n"
                                        "2026-03-01,COFFEE,-3.00\n")
        prof = self.write("pd.json", json.dumps({"one*": {"account": "A"}}))
        out2 = self.dir / "out2"
        self.run_main(f, g, out=out2, extra=("--profiles", prof))
        self.assertEqual(len(self.tx(out2)), 4)
        self.assertEqual(self.report(out2)["duplicates_removed"], 3)

    def test_different_accounts_are_not_duplicates(self):
        # no profile: account = filename stem, so these are different accounts
        self.run_main(self.p["bank_a"], self.p["overlap"])
        self.assertEqual(self.report()["duplicates_removed"], 0)

    def test_counts_balance(self):
        self.run_main(self.p["bank_a"], self.p["overlap"],
                      extra=("--profiles", self.p["profiles_dedup"]))
        rep = self.report()
        self.assertEqual(rep["rows_read"],
                         rep["rows_written"] + rep["duplicates_removed"] + rep["bad_rows"])


# ---------------------------------------------------------------------------
class TestFx(Base):
    def eur_run(self, rates="rates", out=None, extra=(), env=None):
        return self.run_main(self.p["eur_card"], out=out,
                             extra=("--fx-rates", self.p[rates]) + tuple(extra), env=env)

    def by_raw(self, out=None):
        return {r["description_raw"]: r for r in self.tx(out)}

    def test_conversion_and_weekend_fallback(self):
        code, _o, _e = self.eur_run()
        self.assertEqual(code, 3)   # the far-off row has no rate
        rows = self.by_raw()
        rate = {d: Decimal(r) for d, c, r in gen.RATES}
        r = rows["PARIS BOULANGERIE"]
        self.assertEqual((r["amount"], r["fx_rate"], r["fx_rate_date"], r["original_amount"],
                          r["original_currency"], r["fx_status"], r["currency"]),
                         ("-120.00", "1.20", "2026-03-06", "-100.00", "EUR", "converted", "USD"))
        r = rows["LISBON KIOSK"]   # Sunday 2026-03-08
        self.assertEqual((r["amount"], r["fx_rate"], r["fx_rate_date"]),
                         (str((Decimal("-50.00") * rate["2026-03-06"]).quantize(Decimal("0.01"))),
                          "1.20", "2026-03-06"))
        r = rows["BERLIN BAKERY"]
        self.assertEqual((r["amount"], r["fx_rate"], r["fx_rate_date"]),
                         ("-11.00", "1.10", "2026-03-02"))
        usd = rows["LOCAL USD PURCHASE"]
        self.assertEqual(usd["amount"], "-5.00")
        for col in ("original_amount", "original_currency", "fx_rate", "fx_rate_date", "fx_status"):
            self.assertEqual(usd[col], "", col)

    def test_missing_rate_row(self):
        code, _o, _e = self.eur_run()
        self.assertEqual(code, 3)
        row = self.by_raw()["FAR OFF PURCHASE"]
        self.assertEqual((row["amount"], row["fx_status"], row["original_amount"],
                          row["original_currency"]), ("", "missing_rate", "-10.00", "EUR"))
        rep = self.report()
        self.assertEqual(rep["fx_missing"], 1)
        self.assertEqual(rep["fx_converted"], 3)
        self.assertEqual(rep["rows_written"], len(gen.EUR_CARD))
        summ = read_csv(self.out / "monthly_summary.csv")
        self.assertEqual(sum(int(s["count"]) for s in summ), len(gen.EUR_CARD) - 1)
        self.assertNotIn("2026-05", {s["month"] for s in summ})

    def test_half_up_rounding(self):
        f = self.write("round.csv", "Date,Description,Amount,Currency\n"
                                    "2026-03-06,A,-0.05,EUR\n2026-03-06,B,0.05,EUR\n")
        rates = self.write("rr.csv", "date,currency,rate\n2026-03-06,EUR,1.5\n")
        self.run_main(f, extra=("--fx-rates", rates))
        rows = self.by_raw()
        self.assertEqual(rows["A"]["amount"], "-0.08")   # -0.075 -> half-up (away from zero)
        self.assertEqual(rows["B"]["amount"], "0.08")
        self.assertEqual(rows["A"]["fx_rate"], "1.50")

    def test_no_rate_source_marks_foreign_rows_missing_without_network(self):
        with mock.patch("urllib.request.urlopen") as urlopen:
            code, _o, _e = self.run_main(self.p["eur_card"])
        self.assertEqual(code, 3)
        urlopen.assert_not_called()
        self.assertEqual(self.report()["fx_missing"], 4)

    def test_offline_ofx_eur_statement(self):
        self.run_main(self.p["ofx_eur"], extra=("--fx-rates", self.p["rates"]))
        row = self.tx()[0]
        self.assertEqual((row["amount"], row["original_currency"]), ("-120.00", "EUR"))

    def test_other_base_currency(self):
        f = self.write("usd.csv", "Date,Description,Amount,Currency\n"
                                  "2026-03-06,A,-100.00,USD\n2026-03-06,B,-5.00,EUR\n")
        rates = self.write("r_usd.csv", "date,currency,rate\n2026-03-06,USD,0.90\n")
        code, _o, _e = self.run_main(f, extra=("--fx-rates", rates, "--base-currency", "eur"))
        rows = self.by_raw()
        self.assertEqual((rows["A"]["amount"], rows["A"]["currency"]), ("-90.00", "EUR"))
        self.assertEqual(rows["B"]["amount"], "-5.00")
        self.assertEqual(code, 0)

    # ---- frozen rates ---------------------------------------------------
    def test_lock_freezes_rates(self):
        lock = self.dir / "lock.csv"
        out1, out2 = self.dir / "o1", self.dir / "o2"
        self.eur_run("rates", out1, ("--fx-lock", lock))
        lock1 = lock.read_text(encoding="utf-8")
        self.assertEqual(lock1.splitlines(), [
            "date,currency,base,rate,source",
            "2026-03-02,EUR,USD,1.10,rates-file",
            "2026-03-06,EUR,USD,1.20,rates-file"])
        code, _o, _e = self.eur_run("rates_changed", out2, ("--fx-lock", lock))
        self.assertEqual(code, 3)
        self.assertEqual((out1 / "transactions.csv").read_bytes(),
                         (out2 / "transactions.csv").read_bytes())
        self.assertEqual(lock.read_text(encoding="utf-8"), lock1)
        # without the lock the changed rates *would* change the output
        out3 = self.dir / "o3"
        self.eur_run("rates_changed", out3)
        self.assertNotEqual((out1 / "transactions.csv").read_bytes(),
                            (out3 / "transactions.csv").read_bytes())

    def test_lock_only_appends_new_pairs(self):
        lock = self.dir / "lock.csv"
        self.eur_run("rates", self.dir / "o1", ("--fx-lock", lock))
        before = lock.read_text(encoding="utf-8")
        new = self.write("eur_new.csv", "Date,Description,Amount,Currency\n"
                                        "2026-03-20,NEW EUR ROW,-20.00,EUR\n")
        out2 = self.dir / "o2"
        code, _o, _e = self.run_main(self.p["eur_card"], new, out=out2, extra=(
            "--fx-rates", self.p["rates_changed"], "--fx-lock", lock))
        after = lock.read_text(encoding="utf-8")
        self.assertTrue(after.startswith(before))
        self.assertEqual(after[len(before):], "2026-03-20,EUR,USD,1.70,rates-file\n")
        self.assertEqual(self.by_raw(out2)["NEW EUR ROW"]["amount"], "-34.00")
        self.assertEqual(self.by_raw(out2)["PARIS BOULANGERIE"]["amount"], "-120.00")

    def test_lock_without_trailing_newline_is_appended_safely(self):
        lock = self.write("lock2.csv", "date,currency,base,rate,source\n"
                                       "2026-03-02,EUR,USD,1.10,rates-file")
        self.eur_run("rates", extra=("--fx-lock", lock))
        lines = lock.read_text(encoding="utf-8").splitlines()
        self.assertEqual(lines[1], "2026-03-02,EUR,USD,1.10,rates-file")
        self.assertEqual(lines[2], "2026-03-06,EUR,USD,1.20,rates-file")

    def test_lock_alone_is_enough(self):
        lock = self.write("lock3.csv", "date,currency,base,rate,source\n"
                                       "2026-03-06,EUR,USD,1.25,fetch\n")
        self.run_main(self.p["eur_card"], extra=("--fx-lock", lock))
        self.assertEqual(self.by_raw()["PARIS BOULANGERIE"]["amount"], "-125.00")

    def test_bad_fx_files_exit_2(self):
        bad_rates = self.write("badrates.csv", "date,currency,rate\n2026-03-06,EUR,-1\n")
        bad_lock = self.write("badlock.csv", "when,what\nx,y\n")
        for flag, path in (("--fx-rates", bad_rates), ("--fx-lock", bad_lock),
                           ("--fx-rates", self.dir / "missing.csv")):
            out = self.dir / "o_bad"
            code, _o, err = self.run_main(self.p["eur_card"], out=out, extra=(flag, path))
            self.assertEqual(code, 2)
            self.assertFalse(out.exists())
            self.assertTrue(err.strip())

    # ---- --fx-fetch (urlopen is always mocked) ---------------------------
    def test_fetch_fills_missing_rate(self):
        lock = self.dir / "lock.csv"
        with mock.patch("urllib.request.urlopen",
                        return_value=fake_response({"rates": {"USD": 1.08}})) as urlopen:
            code, _o, err = self.eur_run("rates", extra=("--fx-fetch", "--fx-lock", lock),
                                         env={"FX_API_URL": ""})
        self.assertEqual(code, 0, err)
        self.assertEqual(urlopen.call_count, 1)   # only the one missing (date, currency)
        call = urlopen.call_args
        url = request_url(call)
        self.assertTrue(url.startswith("https://api.frankfurter.dev/v1/"), url)
        self.assertIn("2026-05-20", url)
        self.assertIn("base=EUR", url)
        self.assertIn("symbols=USD", url)
        for secret in ("FAR", "OFF", "PURCHASE", "10.00", "-10"):
            self.assertNotIn(secret, url)
        self.assertEqual(call.kwargs.get("timeout"), 10)
        row = self.by_raw()["FAR OFF PURCHASE"]
        self.assertEqual((row["amount"], row["fx_rate"], row["fx_rate_date"], row["fx_status"]),
                         ("-10.80", "1.08", "2026-05-20", "converted"))
        self.assertIn("2026-05-20,EUR,USD,1.08,fetch", lock.read_text(encoding="utf-8"))
        self.assertEqual(self.report()["fx_missing"], 0)

    def test_fetch_one_get_per_missing_pair_and_respects_response_date(self):
        payload = {"amount": 1.0, "base": "EUR", "date": "2026-03-06", "rates": {"USD": 1.2}}
        with mock.patch("urllib.request.urlopen", return_value=fake_response(payload)) as urlopen:
            self.run_main(self.p["eur_card"], extra=("--fx-fetch",))
        self.assertEqual(urlopen.call_count, 4)   # 4 distinct EUR dates
        urls = sorted(request_url(c) for c in urlopen.call_args_list)
        self.assertEqual(len(set(urls)), 4)
        row = self.by_raw()["LISBON KIOSK"]       # requested Sunday, API answered Friday
        self.assertEqual((row["fx_rate_date"], row["amount"]), ("2026-03-06", "-60.00"))

    def test_fetch_failures_leave_rate_missing_without_traceback(self):
        http500 = urllib.error.HTTPError("https://x/", 500, "Server Error", {}, io.BytesIO(b""))
        self.addCleanup(http500.close)
        cases = {
            "timeout": dict(side_effect=socket.timeout("timed out")),
            "urlerror": dict(side_effect=urllib.error.URLError("no route")),
            "http500": dict(side_effect=http500),
            "badjson": dict(return_value=fake_response(b"<html>oops</html>")),
            "nonnumeric": dict(return_value=fake_response({"rates": {"USD": "abc"}})),
            "negative": dict(return_value=fake_response({"rates": {"USD": -2}})),
            "zero": dict(return_value=fake_response({"rates": {"USD": 0}})),
            "norates": dict(return_value=fake_response({"rates": {"GBP": 1.3}})),
            "notdict": dict(return_value=fake_response(b"[1, 2]")),
        }
        for name, kwargs in cases.items():
            out = self.dir / ("o_" + name)
            with mock.patch("urllib.request.urlopen", **kwargs):
                code, _o, err = self.eur_run("rates", out, ("--fx-fetch",))
            self.assertEqual(code, 3, name)
            self.assertNotIn("Traceback", err, name)
            self.assertEqual(self.report(out)["fx_missing"], 1, name)
            self.assertEqual(self.by_raw(out)["FAR OFF PURCHASE"]["amount"], "", name)
            self.assertEqual(self.by_raw(out)["PARIS BOULANGERIE"]["amount"], "-120.00", name)

    def test_non_https_api_url_is_rejected(self):
        for bad in ("http://api.example.com/v1", "ftp://x/y", "file:///etc/passwd"):
            out = self.dir / "o_http"
            with mock.patch("urllib.request.urlopen") as urlopen:
                code, _o, err = self.eur_run("rates", out, ("--fx-fetch",), env={"FX_API_URL": bad})
            self.assertEqual(code, 2, bad)
            urlopen.assert_not_called()
            self.assertIn("https", err)
            self.assertFalse(out.exists())

    def test_custom_https_api_url(self):
        with mock.patch("urllib.request.urlopen",
                        return_value=fake_response({"rates": {"USD": 1.5}})) as urlopen:
            self.eur_run("rates", extra=("--fx-fetch",),
                         env={"FX_API_URL": "https://fx.example.test/api/"})
        self.assertTrue(request_url(urlopen.call_args).startswith("https://fx.example.test/api/2026-05-20?"))

    def test_fetch_not_used_when_rate_is_in_lock_or_rates(self):
        with mock.patch("urllib.request.urlopen") as urlopen:
            self.run_main(self.p["ofx_eur"], extra=("--fx-rates", self.p["rates"], "--fx-fetch"))
        urlopen.assert_not_called()


# ---------------------------------------------------------------------------
class TestSummaries(Base):
    def setUp(self):
        super().setUp()
        self.code, _o, _e = self.run_main(
            *self.four_files(), self.p["eur_card"],
            extra=("--profiles", self.p["profiles"], "--fx-rates", self.p["rates"]))

    def test_summary_equals_grouped_transactions(self):
        self.assertEqual(self.code, 3)
        groups = {}
        for r in self.tx():
            if r["amount"] == "":
                continue
            k = (r["date"][:7], r["account"], r["category"])
            tot, n = groups.get(k, (Decimal("0"), 0))
            groups[k] = (tot + Decimal(r["amount"]), n + 1)
        summ = read_csv(self.out / "monthly_summary.csv")
        self.assertEqual(list(summ[0].keys()), ["month", "account", "category", "total", "count"])
        got = {(s["month"], s["account"], s["category"]): (Decimal(s["total"]), int(s["count"]))
               for s in summ}
        self.assertEqual(got, groups)
        self.assertEqual([(s["month"], s["account"], s["category"]) for s in summ],
                         sorted(got))
        for s in summ:
            self.assertRegex(s["total"], AMOUNT_RE)

    def test_summary_matches_generator_table(self):
        expected = {}
        for e in gen.expected_rows_main():
            k = (e["date"][:7], e["account"], e["category"])
            expected[k] = expected.get(k, Decimal("0")) + Decimal(e["amount"])
        summ = read_csv(self.out / "monthly_summary.csv")
        got = {(s["month"], s["account"], s["category"]): Decimal(s["total"]) for s in summ}
        for k, v in expected.items():
            self.assertEqual(got[k], v, k)

    def test_pivot(self):
        txs = [r for r in self.tx() if r["amount"] != ""]
        months = sorted({r["date"][:7] for r in txs})
        cats = sorted({r["category"] for r in txs}, key=lambda c: (c.casefold(), c))
        with open(self.out / "monthly_pivot.csv", encoding="utf-8", newline="") as fh:
            rows = list(csv.reader(fh))
        self.assertEqual(rows[0], ["category"] + months + ["Total"])
        self.assertEqual([r[0] for r in rows[1:-1]], cats)
        self.assertEqual(rows[-1][0], "Total")
        grand = sum((Decimal(r["amount"]) for r in txs), Decimal("0"))
        for r in rows[1:-1]:
            for j, m in enumerate(months, 1):
                want = sum((Decimal(t["amount"]) for t in txs
                            if t["category"] == r[0] and t["date"][:7] == m), Decimal("0"))
                self.assertEqual(Decimal(r[j]), want)
            self.assertEqual(Decimal(r[-1]), sum((Decimal(x) for x in r[1:-1]), Decimal("0")))
        for j in range(1, len(months) + 1):
            self.assertEqual(Decimal(rows[-1][j]),
                             sum((Decimal(r[j]) for r in rows[1:-1]), Decimal("0")))
        self.assertEqual(Decimal(rows[-1][-1]), grand)
        self.assertEqual(sum(Decimal(r[-1]) for r in rows[1:-1]), grand)


# ---------------------------------------------------------------------------
INJECTION_CSV = (
    'Date,Description,Amount\n'
    '2026-03-01,"=HYPERLINK(""http://x"")",-3.00\n'
    '2026-03-02,+1,-4.00\n'
    '2026-03-03,-cmd,-5.00\n'
    '2026-03-04,@SUM(A1),-6.00\n'
    '2026-03-05,normal shop,-7.00\n')


class TestInjectionSafety(Base):
    def test_csv_cells_are_quoted(self):
        f = self.write("inj.csv", INJECTION_CSV)
        prof = self.write("pi.json", json.dumps({"inj*": {"account": "=evil"}}))
        self.run_main(f, extra=("--profiles", prof))
        rows = self.tx()
        for r, raw in zip(rows[:4], ['=HYPERLINK("http://x")', "+1", "-cmd", "@SUM(A1)"]):
            self.assertEqual(r["description_raw"], "'" + raw)
            self.assertTrue(r["merchant"].startswith("'"), r["merchant"])
            self.assertEqual(r["account"], "'=evil")
        self.assertEqual([r["amount"] for r in rows], ["-3.00", "-4.00", "-5.00", "-6.00", "-7.00"])
        self.assertEqual(rows[4]["description_raw"], "normal shop")
        summ = read_csv(self.out / "monthly_summary.csv")
        self.assertTrue(all(s["account"] == "'=evil" for s in summ))

    def test_category_is_protected(self):
        f = self.write("cat.csv", "Date,Description,Amount\n2026-03-01,widget,-1.00\n")
        rules = self.write("rc.json", json.dumps([{"match": "widget", "category": "=SUM(1)"}]))
        self.run_main(f, extra=("--rules", rules, "--formats", "csv,xlsx"))
        self.assertEqual(self.tx()[0]["category"], "'=SUM(1)")
        self.assertEqual(read_csv(self.out / "monthly_summary.csv")[0]["category"], "'=SUM(1)")
        self.assertEqual(read_csv(self.out / "monthly_pivot.csv")[0]["category"], "'=SUM(1)")
        texts = self.xlsx_texts("xl/worksheets/sheet3.xml")
        self.assertIn("'=SUM(1)", texts)

    def xlsx_texts(self, part):
        with zipfile.ZipFile(self.out / "statement_summary.xlsx") as zf:
            root = ET.fromstring(zf.read(part))
        return [t.text or "" for t in root.iterfind(".//m:is/m:t", NS)]

    def test_xlsx_cells_are_quoted_and_amounts_numeric(self):
        f = self.write("inj.csv", INJECTION_CSV)
        self.run_main(f, extra=("--formats", "xlsx"))
        texts = self.xlsx_texts("xl/worksheets/sheet1.xml")
        for raw in ['=HYPERLINK("http://x")', "+1", "-cmd", "@SUM(A1)"]:
            self.assertIn("'" + raw, texts)
        for t in texts:
            self.assertFalse(t and t[0] in "=+-@\t\r", t)
        with zipfile.ZipFile(self.out / "statement_summary.xlsx") as zf:
            root = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
        amounts = []
        for row in root.iterfind(".//m:row", NS):
            for c in row.iterfind("m:c", NS):
                if c.get("r").startswith("D") and c.get("r") != "D1":
                    self.assertIn(c.get("t"), (None, "n"))
                    amounts.append(c.find("m:v", NS).text)
        self.assertEqual(amounts, ["-3.00", "-4.00", "-5.00", "-6.00", "-7.00"])

    def test_formula_text_in_ofx_is_protected(self):
        txns = [("20260301", "DEBIT", "-1.00", "X1", "=cmd|' /C calc'!A0", "")]
        f = self.write("inj.ofx", gen.ofx_sgml(txns=txns))
        self.run_main(f)
        self.assertTrue(self.tx()[0]["description_raw"].startswith("'="))


# ---------------------------------------------------------------------------
class TestXlsx(Base):
    def setUp(self):
        super().setUp()
        self.code, _o, _e = self.run_four(extra=("--formats", "csv,xlsx"))
        self.path = self.out / "statement_summary.xlsx"

    def test_zip_parts_and_xml(self):
        self.assertTrue(zipfile.is_zipfile(self.path))
        with zipfile.ZipFile(self.path) as zf:
            self.assertIsNone(zf.testzip())
            names = set(zf.namelist())
            for need in ("[Content_Types].xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml",
                         "xl/worksheets/sheet2.xml", "xl/worksheets/sheet3.xml"):
                self.assertIn(need, names)
            for n in names:
                ET.fromstring(zf.read(n))
            wb = ET.fromstring(zf.read("xl/workbook.xml"))
            self.assertEqual([s.get("name") for s in wb.iterfind(".//m:sheet", NS)],
                             ["Transactions", "Monthly Summary", "Pivot"])

    def test_transactions_sheet_rows_and_cells(self):
        n_csv = len(self.tx())
        with zipfile.ZipFile(self.path) as zf:
            root = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
        rows = list(root.iterfind(".//m:row", NS))
        self.assertEqual(len(rows), n_csv + 1)
        csv_rows = self.tx()
        for xrow, crow in zip(rows[1:], csv_rows):
            cells = {c.get("r")[0]: c for c in xrow.iterfind("m:c", NS)}
            self.assertIn(cells["D"].get("t"), (None, "n"))
            self.assertEqual(Decimal(cells["D"].find("m:v", NS).text), Decimal(crow["amount"]))
            # date cell: numeric serial, not a string
            self.assertIsNone(cells["A"].get("t"))
            serial = int(cells["A"].find("m:v", NS).text)
            self.assertEqual((dt.date(1899, 12, 30) + dt.timedelta(days=serial)).isoformat(),
                             crow["date"])
            self.assertEqual(cells["B"].get("t"), "inlineStr")

    def test_summary_and_pivot_sheets(self):
        with zipfile.ZipFile(self.path) as zf:
            s2 = ET.fromstring(zf.read("xl/worksheets/sheet2.xml"))
            s3 = ET.fromstring(zf.read("xl/worksheets/sheet3.xml"))
        summ = read_csv(self.out / "monthly_summary.csv")
        self.assertEqual(len(list(s2.iterfind(".//m:row", NS))), len(summ) + 1)
        with open(self.out / "monthly_pivot.csv", encoding="utf-8", newline="") as fh:
            pivot_rows = list(csv.reader(fh))
        self.assertEqual(len(list(s3.iterfind(".//m:row", NS))), len(pivot_rows))

    def test_csv_only_by_default(self):
        out2 = self.dir / "out2"
        self.run_main(self.p["bank_a"], out=out2)
        self.assertFalse((out2 / "statement_summary.xlsx").exists())

    def test_unknown_format_is_usage_error(self):
        out2 = self.dir / "out2"
        code, _o, err = self.run_main(self.p["bank_a"], out=out2, extra=("--formats", "csv,pdf"))
        self.assertEqual(code, 2)
        self.assertFalse(out2.exists())
        self.assertIn("formats", err)


# ---------------------------------------------------------------------------
class TestSkippedFiles(Base):
    def test_pdf_and_garbage_are_skipped_others_processed(self):
        code, _o, err = self.run_main(self.p["bank_a"], self.p["pdf"], self.p["garbage"])
        self.assertEqual(code, 3)
        self.assertIn("PDF not supported in this version: statement.pdf", err)
        rep = self.report()
        skipped = {s["file"]: s["reason"] for s in rep["skipped_files"]}
        self.assertEqual(set(skipped), {"statement.pdf", "garbage.csv"})
        self.assertIn("PDF", skipped["statement.pdf"])
        self.assertTrue(skipped["garbage.csv"])
        self.assertEqual(rep["files_processed"], 1)
        self.assertEqual(len(self.tx()), len(gen.BANK_A))
        for line in err.strip().splitlines():
            self.assertNotIn("Traceback", line)

    def test_missing_file_is_skipped_but_all_missing_is_usage_error(self):
        code, _o, err = self.run_main(self.p["bank_a"], self.dir / "nope.csv")
        self.assertEqual(code, 3)
        self.assertIn("nope.csv", err)
        out2 = self.dir / "o2"
        code, _o, err = self.run_main(self.dir / "nope.csv", out=out2)
        self.assertEqual(code, 2)
        self.assertFalse(out2.exists())

    def test_csv_without_amount_columns_and_binary_are_skipped(self):
        f1 = self.write("noamt.csv", "Date,Description\n2026-03-01,x\n")
        f2 = self.dir / "bin.csv"
        f2.write_bytes(b"\x00\x01\x02Date,Description\x00")
        code, _o, _e = self.run_main(f1, f2, self.p["bank_a"])
        self.assertEqual(code, 3)
        self.assertEqual({s["file"] for s in self.report()["skipped_files"]}, {"noamt.csv", "bin.csv"})


# ---------------------------------------------------------------------------
class TestProfiles(Base):
    def test_column_overrides(self):
        f = self.write("odd.csv", "Booked,Text,Sum\n2026-03-01,SHOP ONE,-5.00\n")
        prof = self.write("pc.json", json.dumps(
            {"odd*": {"columns": {"date": "booked", "description": "TEXT", "amount": "Sum"}}}))
        self.assertEqual(self.run_main(f, extra=("--profiles", prof))[0], 0)
        self.assertEqual(self.tx()[0]["description_raw"], "SHOP ONE")

    def test_missing_profile_column_skips_file(self):
        f = self.write("odd2.csv", "Date,Description,Amount\n2026-03-01,X,-5.00\n")
        prof = self.write("pc2.json", json.dumps({"odd2*": {"columns": {"amount": "Nope"}}}))
        code, _o, err = self.run_main(f, self.p["bank_a"], extra=("--profiles", prof))
        self.assertEqual(code, 3)
        self.assertIn("nope", err.lower())

    def test_profile_currency_applies(self):
        f = self.write("eurfile.csv", "Date,Description,Amount\n2026-03-06,SHOP,-10.00\n")
        prof = self.write("pcur.json", json.dumps({"eurfile*": {"currency": "eur"}}))
        self.run_main(f, extra=("--profiles", prof, "--fx-rates", self.p["rates"]))
        self.assertEqual(self.tx()[0]["amount"], "-12.00")

    def test_unknown_profile_keys_are_usage_errors(self):
        cases = [
            {"x*": {"colour": "red"}},
            {"x*": {"sign": "flip"}},
            {"x*": {"date_order": "ydm"}},
            {"x*": {"columns": {"price": "Amt"}}},
            {"x*": "nope"},
            ["not", "an", "object"],
        ]
        for i, data in enumerate(cases):
            prof = self.write("bp%d.json" % i, json.dumps(data))
            out = self.dir / ("o%d" % i)
            code, _o, err = self.run_main(self.p["bank_a"], out=out, extra=("--profiles", prof))
            self.assertEqual(code, 2, data)
            self.assertFalse(out.exists())
            self.assertTrue(err.strip())


# ---------------------------------------------------------------------------
class TestOutputsAndUsage(Base):
    OUTPUTS = ("transactions.csv", "monthly_summary.csv", "monthly_pivot.csv", "run_report.json")

    def test_two_runs_are_byte_identical(self):
        o1, o2 = self.dir / "r1", self.dir / "r2"
        extra = ("--rules", self.p["rules"], "--fx-rates", self.p["rates"], "--formats", "csv,xlsx")
        inputs = self.four_files() + [self.p["eur_card"], self.p["ofx_eur"]]
        for out in (o1, o2):
            self.run_main(*inputs, out=out, extra=("--profiles", self.p["profiles"]) + extra)
        for name in self.OUTPUTS + ("statement_summary.xlsx",):
            self.assertEqual((o1 / name).read_bytes(), (o2 / name).read_bytes(), name)

    def test_utf8_lf_and_non_ascii_round_trip(self):
        self.run_main(self.p["bank_a"], extra=("--formats", "csv,xlsx"))
        for name in self.OUTPUTS:
            data = (self.out / name).read_bytes()
            data.decode("utf-8")
            self.assertNotIn(b"\r", data, name)
            self.assertTrue(data.endswith(b"\n"), name)
        rows = self.tx()
        cafe = [r for r in rows if r["description_raw"] == "Caf\u00e9 M\u00fcller"]
        self.assertEqual(len(cafe), 1)
        self.assertEqual(cafe[0]["merchant"], "Caf\u00e9 M\u00fcller")
        raw = (self.out / "transactions.csv").read_bytes()
        self.assertIn("Caf\u00e9 M\u00fcller".encode("utf-8"), raw)
        with zipfile.ZipFile(self.out / "statement_summary.xlsx") as zf:
            self.assertIn("Caf\u00e9 M\u00fcller", zf.read("xl/worksheets/sheet1.xml").decode("utf-8"))

    def test_run_report_keys(self):
        self.run_four()
        rep = self.report()
        self.assertEqual(list(rep), ["files_processed", "skipped_files", "rows_read", "rows_written",
                                     "bad_rows", "duplicates_removed", "uncategorized",
                                     "fx_converted", "fx_missing"])

    def test_out_dir_created(self):
        nested = self.dir / "a" / "b" / "c"
        self.assertEqual(self.run_main(self.p["bank_a"], out=nested)[0], 0)
        for name in self.OUTPUTS:
            self.assertTrue((nested / name).is_file())

    def test_usage_errors_exit_2_with_no_outputs(self):
        empty = self.dir / "empty"
        empty.mkdir()
        cases = {
            "no_inputs_found": ((empty,), ()),
            "bad_date_order": ((self.p["bank_a"],), ("--date-order", "ymd")),
            "bad_base_currency": ((self.p["bank_a"],), ("--base-currency", "DOLLARS")),
            "unknown_flag": ((self.p["bank_a"],), ("--frobnicate",)),
            "missing_profiles_file": ((self.p["bank_a"],), ("--profiles", self.dir / "none.json")),
            "missing_rules_file": ((self.p["bank_a"],), ("--rules", self.dir / "none.json")),
        }
        for name, (inputs, extra) in cases.items():
            out = self.dir / ("o_" + name)
            code, stdout, err = self.run_main(*inputs, out=out, extra=extra)
            self.assertEqual(code, 2, name)
            self.assertTrue(err.strip(), name)
            self.assertFalse(out.exists(), name)
            self.assertEqual(stdout, "", name)

    def test_missing_out_dir_flag_and_no_inputs_are_usage_errors(self):
        code, _o, err = run_tool(self.p["bank_a"])
        self.assertEqual(code, 2)
        code, _o, err = run_tool("--out-dir", self.out)
        self.assertEqual(code, 2)
        self.assertFalse(self.out.exists())

    def test_no_network_without_fx_fetch(self):
        with mock.patch("urllib.request.urlopen") as urlopen:
            self.run_four(extra=("--fx-rates", self.p["rates"]))
        urlopen.assert_not_called()

    def test_empty_but_valid_statement(self):
        f = self.write("empty.csv", "Date,Description,Amount\n")
        code, stdout, _e = self.run_main(f)
        self.assertEqual(code, 0)
        self.assertTrue(stdout.startswith("0 transactions, 0 duplicates removed, 0 uncategorized"))
        self.assertEqual(self.tx(), [])
        with open(self.out / "monthly_pivot.csv", encoding="utf-8") as fh:
            self.assertEqual(fh.read(), "category,Total\nTotal,0.00\n")

    def test_header_after_blank_and_preamble_lines(self):
        f = self.write("pre.csv", "\n\nMy Bank export\n\nPosted Date,Payee,Amount\n"
                                  "2026-03-01,SHOP,-1.00\n")
        self.assertEqual(self.run_main(f)[0], 0)
        self.assertEqual(self.tx()[0]["description_raw"], "SHOP")

    def test_tab_delimited_and_latin1(self):
        f = self.dir / "tab.csv"
        f.write_bytes("Date\tDescription\tAmount\n2026-03-01\tCaf\u00e9 Noir\t-1.00\n".encode("cp1252"))
        self.assertEqual(self.run_main(f)[0], 0)
        self.assertEqual(self.tx()[0]["description_raw"], "Caf\u00e9 Noir")


if __name__ == "__main__":
    unittest.main()
