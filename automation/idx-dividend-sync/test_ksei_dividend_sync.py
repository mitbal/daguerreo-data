#!/usr/bin/env python3
"""Behavior tests for the KSEI cash-dividend fallback updater."""

import csv
import sys
import tempfile
import threading
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from idx_dividend_sync import sync_cash_events
from ksei_dividend_sync import (
    event_from_record, fetch_day_with_retry, fetch_events, parse_amount, sync_events,
)

HEADER = "ex_date,dividend,payment_date,fiscal_year,dividend_type\n"


def _record(code, cum, record, payment, description):
    return {
        "type_of_ca": "CASH DIVIDEND",
        "security_code": code,
        "cum_date": f"{cum} 00:00:00",
        "record_date": f"{record} 00:00:00",
        "distribution_date": f"{payment} 00:00:00",
        "description": description,
    }


def _rows(path):
    with path.open(newline="") as handle:
        return list(csv.DictReader(handle))


class ParseAmountTests(unittest.TestCase):
    def test_spelled_out_decimals_disambiguate_mixed_formats(self):
        cases = {
            "Rp 1,286.83 (seribu dua ratus delapan puluh enam koma delapan tiga Rupiah)": "1286.83",
            "Rp 35,6 (tiga puluh lima koma enam Rupiah)": "35.6",
            "Rp 14.5 (empat belas koma lima Rupiah)": "14.5",
            "Rp 0.27 (nol koma dua tujuh Rupiah)": "0.27",
            "Rp22,0252 (dua puluh dua koma nol dua lima dua Rupiah)": "22.0252",
            "Rp 406,16090 (empat ratus enam koma satu enam nol sembilan nol Rupiah)": "406.16090",
            "Rp 3000 (tiga ribu Rupiah)": "3000",
            "Rp 1.000 (seribu Rupiah)": "1000",
            "Rp 66 (enam puluh enam Rupiah)": "66",
            "Rp 38,- (tiga puluh delapan Rupi\nah)": "38",
            "Rp 116,- (seratus enam belas Rupiah)": "116",
            "Rp 1.250,- (seribu dua ratus lima puluh Rupiah)": "1250",
            "Rp 1,64 (satu kome enam empat Rupiah)": "1.64",
            "Rp 10,1 (sepuluh Rupiah)": "10.1",
            "Rp 1,500 (seribu lima ratus Rupiah)": "1500",
        }
        for description, expected in cases.items():
            with self.subTest(description=description):
                self.assertEqual(parse_amount("memperoleh " + description), Decimal(expected))

    def test_missing_rupiah_amount_is_rejected(self):
        self.assertIsNone(parse_amount("memperoleh USD 0,0123 (nol koma nol satu dua tiga Dollar)"))


class EventFromRecordTests(unittest.TestCase):
    def test_ex_date_is_the_weekday_before_the_record_date(self):
        # PORT: cum Fri 13 Nov, record Wed 18 Nov; IDX ex-date was Tue 17 Nov.
        event = event_from_record(_record(
            "PORT", "2026-11-13", "2026-11-18", "2026-12-03",
            "Rasio Dividen Interim adalah setiap 1 (satu) saham akan memperoleh Rp 35,6 (tiga puluh lima koma enam Rupiah)",
        ))
        self.assertEqual(event["ex_date"], "2026-11-17")
        self.assertEqual(event["dividend"], "35.6")
        self.assertEqual(event["payment_date"], "2026-12-03")

    def test_record_date_on_monday_gives_friday_ex_date(self):
        event = event_from_record(_record(
            "AALI", "2026-10-07", "2026-10-12", "2026-10-26",
            "Rasio Dividen Interim ... memperoleh Rp 233 (dua ratus tiga puluh tiga Rupiah)",
        ))
        self.assertEqual(event["ex_date"], "2026-10-09")

    def test_fetch_events_ignores_other_actions_and_survives_a_failed_day(self):
        cash = _record("ITMG", "2026-11-09", "2026-11-12", "2026-11-18",
                       "Rasio Dividen Interim memperoleh Rp 1,286.83 (seribu dua ratus delapan puluh enam koma delapan tiga Rupiah)")

        def fetch_day(day):
            if day == date(2026, 11, 16):
                raise OSError("timeout")
            return [cash, {"type_of_ca": "INTEREST", "security_code": "X"}]

        events, warnings, failed = fetch_events(
            [date(2026, 11, 13), date(2026, 11, 14), date(2026, 11, 16), date(2026, 11, 18)],
            fetch_day, pause=0, backoff=0,
        )
        self.assertEqual(len(events), 1)
        self.assertEqual(events[0]["dividend"], "1286.83")
        self.assertEqual(len(warnings), 1)
        self.assertEqual(failed, 1)

    def test_transient_failure_is_retried(self):
        calls = []

        def fetch_day(day):
            calls.append(day)
            if len(calls) < 3:
                raise OSError("nodename nor servname provided")
            return []

        sleeps = []
        records = fetch_day_with_retry(date(2026, 11, 16), fetch_day, attempts=3,
                                       backoff=2, sleep=sleeps.append)
        self.assertEqual(records, [])
        self.assertEqual(len(calls), 3)
        self.assertEqual(sleeps, [2, 4])

    def test_retry_gives_up_after_the_last_attempt(self):
        calls = []

        def fetch_day(day):
            calls.append(day)
            raise OSError("down")

        with self.assertRaises(OSError):
            fetch_day_with_retry(date(2026, 11, 16), fetch_day, attempts=2, backoff=0)
        self.assertEqual(len(calls), 2)

    def test_hung_request_is_cut_off_by_the_deadline(self):
        release = threading.Event()

        def fetch_day(day):
            release.wait(5)  # stands in for a DNS lookup the socket timeout misses
            return []

        try:
            with self.assertRaises(TimeoutError):
                fetch_day_with_retry(date(2026, 11, 16), fetch_day, attempts=1,
                                     backoff=0, deadline=0.05)
        finally:
            release.set()

    def test_run_budget_skips_remaining_days_and_counts_them_failed(self):
        now = [0.0]
        queried = []

        def fetch_day(day):
            queried.append(day)
            now[0] += 200  # each KSEI answer takes 200 fake seconds
            return []

        days = [date(2026, 11, 16), date(2026, 11, 17), date(2026, 11, 18), date(2026, 11, 19)]
        events, warnings, failed = fetch_events(days, fetch_day, pause=0, max_runtime=300,
                                                clock=lambda: now[0])
        self.assertEqual(queried, days[:2])
        self.assertEqual(failed, 2)
        self.assertIn("2 weekdays not queried (2026-11-18 to 2026-11-19)", warnings[-1])

    def test_no_retry_starts_after_the_budget_runs_out(self):
        now = [0.0]
        calls = []

        def fetch_day(day):
            calls.append(day)
            now[0] += 100
            raise OSError("timed out")

        with self.assertRaises(OSError):
            fetch_day_with_retry(date(2026, 11, 16), fetch_day, attempts=3, backoff=0,
                                 give_up_at=150, clock=lambda: now[0])
        self.assertEqual(len(calls), 2)

    def test_parallel_fetch_keeps_every_day_and_reports_failures_in_day_order(self):
        cash = _record("ITMG", "2026-11-09", "2026-11-12", "2026-11-18",
                       "Rasio Dividen Interim memperoleh Rp 35 (tiga puluh lima Rupiah)")

        def fetch_day(day):
            if day.day % 2:
                raise OSError(f"down {day}")
            return [cash]

        days = [date(2026, 11, d) for d in range(16, 21)]
        events, warnings, failed = fetch_events(days, fetch_day, pause=0, backoff=0, workers=4)
        self.assertEqual(len(events), 1)
        self.assertEqual(failed, 2)
        self.assertEqual(warnings, ["KSEI query for 2026-11-17 failed: down 2026-11-17",
                                    "KSEI query for 2026-11-19 failed: down 2026-11-19"])


class SyncEventsTests(unittest.TestCase):
    def _repo(self, tmp, files):
        repo = Path(tmp)
        folder = repo / "jkse" / "dividends"
        folder.mkdir(parents=True)
        for name, body in files.items():
            (folder / name).write_text(HEADER + body)
        return repo, folder

    def _event(self, ticker, ex_date, dividend, description="Rasio Dividen Interim"):
        return {"ticker": ticker, "ex_date": ex_date, "dividend": dividend,
                "payment_date": "2026-12-01", "description": description}

    def test_missing_event_is_appended_newest_first_with_inferred_fiscal_year(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo, folder = self._repo(tmp, {"ITMG.csv": "2026-04-28,992.0,2026-05-19,2025,final\n"})
            result = sync_events(repo, [self._event("ITMG", "2026-11-11", "1286.83")])
            self.assertEqual(len(result["added"]), 1)
            rows = _rows(folder / "ITMG.csv")
            self.assertEqual(rows[0], {"ex_date": "2026-11-11", "dividend": "1286.83",
                                       "payment_date": "2026-12-01", "fiscal_year": "2026",
                                       "dividend_type": "interim"})
            self.assertEqual(rows[1]["ex_date"], "2026-04-28")

    def test_same_amount_near_existing_ex_date_is_left_alone(self):
        with tempfile.TemporaryDirectory() as tmp:
            body = "2026-11-17,35.6,2026-12-03,2026,interim\n"
            repo, folder = self._repo(tmp, {"PORT.csv": body})
            result = sync_events(repo, [self._event("PORT", "2026-11-16", "35.60")])
            self.assertEqual(result["added"], [])
            self.assertEqual((folder / "PORT.csv").read_text(), HEADER + body)

    def test_different_amount_on_same_ex_date_is_reported_not_overwritten(self):
        with tempfile.TemporaryDirectory() as tmp:
            body = "2026-11-17,35.6,2026-12-03,2026,interim\n"
            repo, folder = self._repo(tmp, {"PORT.csv": body})
            result = sync_events(repo, [self._event("PORT", "2026-11-17", "40")])
            self.assertEqual(result["added"], [])
            self.assertEqual(len(result["conflicts"]), 1)
            self.assertEqual((folder / "PORT.csv").read_text(), HEADER + body)

    def test_crowdfunding_codes_do_not_create_new_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo, folder = self._repo(tmp, {})
            sync_events(repo, [self._event("GIZIECF", "2026-11-05", "19.4"),
                               self._event("XCID", "2026-11-05", "0.1504")])
            self.assertFalse((folder / "GIZIECF.csv").exists())
            self.assertFalse((folder / "XCID.csv").exists())

    def test_new_listed_ticker_creates_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo, folder = self._repo(tmp, {})
            sync_events(repo, [self._event("KMDS", "2026-11-24", "16")])
            self.assertEqual(_rows(folder / "KMDS.csv")[0]["dividend"], "16")

    def test_cash_dividend_type_follows_same_season_history(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo, folder = self._repo(tmp, {"AUTO.csv": (
                "2025-10-15,60,2025-10-28,2025,interim\n"
                "2025-04-20,100,2025-05-10,2024,final\n"
            )})
            sync_events(repo, [self._event("AUTO", "2026-10-14", "72.52", "Rasio Dividen Tunai")])
            self.assertEqual(_rows(folder / "AUTO.csv")[0]["dividend_type"], "interim")

    def test_final_dividend_is_attributed_to_the_previous_fiscal_year(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo, folder = self._repo(tmp, {})
            sync_events(repo, [self._event("SOHO", "2026-06-03", "39.5", "Rasio Dividen Tunai")])
            row = _rows(folder / "SOHO.csv")[0]
            self.assertEqual((row["dividend_type"], row["fiscal_year"]), ("final", "2025"))

    def test_cash_dividend_after_this_years_final_is_an_interim(self):
        # ULTJ, BNGA, BLES 2026: the FY2025 final went ex in May, so a later
        # "Dividen Tunai" the same year cannot be another FY2025 final.
        with tempfile.TemporaryDirectory() as tmp:
            repo, folder = self._repo(tmp, {"ULTJ.csv": (
                "2026-05-04,130,2026-05-22,2025,final\n"
                "2025-05-15,45.0,2025-05-28,2024,final\n"
            )})
            sync_events(repo, [self._event("ULTJ", "2026-11-17", "100", "Rasio Dividen Tunai")])
            row = _rows(folder / "ULTJ.csv")[0]
            self.assertEqual((row["dividend_type"], row["fiscal_year"]), ("interim", "2026"))

    def test_offset_fiscal_year_final_follows_same_season_history(self):
        # AMOR pays its final in November; last year's final is not this year's.
        with tempfile.TemporaryDirectory() as tmp:
            repo, folder = self._repo(tmp, {"AMOR.csv": (
                "2026-02-11,13.0,2026-02-24,2026,interim\n"
                "2025-11-14,18.5,2025-11-24,2025,final\n"
            )})
            sync_events(repo, [self._event("AMOR", "2026-11-13", "23", "Rasio Dividen Tunai")])
            self.assertEqual(_rows(folder / "AMOR.csv")[0]["dividend_type"], "final")

    def test_late_year_cash_dividend_without_history_defaults_to_interim(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo, folder = self._repo(tmp, {})
            sync_events(repo, [self._event("JASS", "2026-12-10", "290", "Rasio Dividen Tunai")])
            row = _rows(folder / "JASS.csv")[0]
            self.assertEqual((row["dividend_type"], row["fiscal_year"]), ("interim", "2026"))

    def test_dry_run_writes_nothing(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo, folder = self._repo(tmp, {})
            result = sync_events(repo, [self._event("KMDS", "2026-11-24", "16")], dry_run=True)
            self.assertEqual(len(result["added"]), 1)
            self.assertFalse((folder / "KMDS.csv").exists())

    def test_idx_sync_later_corrects_a_guessed_type_instead_of_duplicating(self):
        with tempfile.TemporaryDirectory() as tmp:
            repo, folder = self._repo(tmp, {"HEXA.csv": "2026-09-28,239.3,2026-10-21,,interim\n"})
            sync_cash_events(repo, [{"code": "HEXA", "cashDividend": "239.3", "exDividend": "2026-09-28",
                                     "paymentDate": "2026-10-21", "fiscalYear": "2026", "note": "F"}])
            rows = _rows(folder / "HEXA.csv")
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]["dividend_type"], "final")
            self.assertEqual(rows[0]["fiscal_year"], "2026")


if __name__ == "__main__":
    unittest.main()
