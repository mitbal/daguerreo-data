#!/usr/bin/env python3
"""Synchronize cash dividends from KSEI corporate actions into JKSE per-ticker CSVs.

This is the fallback for ``idx_dividend_sync.py`` when idx.co.id blocks access.
KSEI's public ``/api/corporate_actions`` endpoint lists every CASH DIVIDEND event
whose cum, record or distribution date falls on the queried day. Each record has:

* ``cum_date``, ``record_date`` and ``distribution_date`` (the payment date);
* a description like ``Rasio Dividen Interim ... memperoleh Rp 35,6 (tiga puluh
  lima koma enam Rupiah)``.

KSEI does not publish the ex-date. On IDX the ex-date is the trading day before
the record date; it matched every IDX-sourced row checked (Sep–Nov 2026). This
script uses the weekday before ``record_date``, so a public holiday in that gap
would put the ex-date a day early.

The policy is conservative. Existing rows are never changed. An event is
appended only when the ticker has no row of the same amount within a few days
of the derived ex-date. KSEI does not state the fiscal year, so it is inferred:
the ex-date's year for an interim, the year before for a final. When
``idx_dividend_sync.py`` works again, it corrects a guessed dividend_type in
place (a fiscal year already in the row is kept).
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import threading
import time
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Callable, Iterable

sys.path.insert(0, str(Path(__file__).resolve().parent))
from idx_dividend_sync import _read_rows, _write_rows  # noqa: E402

KSEI_CORPORATE_ACTIONS_URL = "https://www.ksei.co.id/api/corporate_actions"
DEFAULT_REPO = Path(__file__).resolve().parents[2]
DEFAULT_DAYS_BACK = 14
DEFAULT_DAYS_AHEAD = 45
# KSEI usually answers in about 5s but often stalls for ~60s before replying
# (Nov 2026), so the timeouts leave room for that. The socket timeout bounds
# connect and each read, but not the DNS lookup or a server that drips bytes,
# so every attempt also runs under a wall-clock deadline.
REQUEST_TIMEOUT = 75
ATTEMPT_DEADLINE = 90
MAX_ATTEMPTS = 3
RETRY_BACKOFF = 2.0
# Days are queried concurrently: one slow day no longer delays the rest.
DEFAULT_WORKERS = 6
# No new query or retry starts once the run has taken this long, so a run ends
# within about this plus one ATTEMPT_DEADLINE. The next run covers the skipped
# days because the window slides forward daily.
DEFAULT_MAX_RUNTIME = 600
# A row of the same amount this close to the derived ex-date is the same event
# (IDX-sourced, or a holiday shifted the ex-date).
NEAR_MATCH_DAYS = 4
# Listed IDX equities have four-letter codes. KSEI also lists crowdfunding
# securities (e.g. GIZIECF) and ETFs (X-prefixed, e.g. XCID) that the JKSE
# folder does not track, so neither creates a new file.
NEW_TICKER_PATTERN = re.compile(r"[A-WYZ][A-Z]{3}")
# A whole amount may end in ",-" (e.g. "Rp 38,- (tiga puluh delapan Rupiah)").
AMOUNT_PATTERN = re.compile(r"Rp\.?\s*([0-9][0-9.,]*)(?:\s*-)?\s*\(([^)]*)\)", re.IGNORECASE)
DIGIT_WORDS = {
    "nol", "kosong", "satu", "dua", "tiga", "empat",
    "lima", "enam", "tujuh", "delapan", "sembilan",
}


def parse_amount(description: str) -> Decimal | None:
    """Parse the IDR-per-share amount, using the spelled-out words to find decimals.

    KSEI mixes formats: "Rp 1,286.83", "Rp 35,6", "Rp 14.5", "Rp 406,16090", "Rp 38,-".
    The words in brackets settle which separator is the decimal mark: digits
    after "koma" are read one by one, so their count is the number of decimals.
    """
    match = AMOUNT_PATTERN.search(description)
    if match is None:
        return None
    raw = match.group(1).rstrip(".,")
    words = re.findall(r"[a-z]+", match.group(2).lower())

    # KSEI sometimes misspells "koma" (VAST: "satu kome enam empat").
    koma_index = next((i for i, word in enumerate(words) if re.fullmatch(r"kom[a-z]", word)), None)
    if koma_index is not None:
        after = words[koma_index + 1:]
        decimals = 0
        for word in after:
            if word not in DIGIT_WORDS:
                break
            decimals += 1
        separators = [i for i, ch in enumerate(raw) if ch in ".,"]
        decimal_index = next(
            (i for i in reversed(separators) if len(raw) - i - 1 == decimals),
            separators[-1] if separators else None,
        )
        if decimal_index is None:
            return None
        integer_part = re.sub(r"[.,]", "", raw[:decimal_index])
        normalized = f"{integer_part or '0'}.{raw[decimal_index + 1:]}"
    elif (short_fraction := re.fullmatch(r"(.*?)[.,](\d{1,2})", raw)) is not None:
        # Thousands groups always have three digits, so a separator followed by
        # one or two digits is a decimal mark even if the words don't say "koma".
        integer_part = re.sub(r"[.,]", "", short_fraction.group(1))
        normalized = f"{integer_part or '0'}.{short_fraction.group(2)}"
    else:
        # No "koma" in the words: a whole number, so every separator groups thousands.
        normalized = re.sub(r"[.,]", "", raw)

    try:
        amount = Decimal(normalized)
    except InvalidOperation:
        return None
    if not amount.is_finite() or amount <= 0:
        return None
    return amount.normalize() if amount == amount.to_integral() else amount


def _previous_weekday(day: date) -> date:
    day -= timedelta(days=1)
    while day.weekday() >= 5:
        day -= timedelta(days=1)
    return day


def _infer_type(description: str, ex_date: str, history: list[dict[str, str]]) -> str:
    """Map KSEI's wording to the CSV's dividend_type.

    "Dividen Interim" and "Dividen Final" are explicit. "Dividen Tunai" (cash
    dividend) is not. If the ticker already paid last fiscal year's final, it is
    an interim. Otherwise copy the type of the ticker's row nearest the same
    time of year in earlier years, falling back to "interim" for Oct-Dec and
    "final" before that.
    """
    lower = description.lower()
    if "interim" in lower:
        return "interim"
    if "final" in lower:
        return "final"
    target = date.fromisoformat(ex_date)
    # One final a year: if a final already went ex earlier this calendar year,
    # a later cash dividend is an interim (BNGA, BLES, ULTJ in 2026). Calendar
    # year rather than fiscal_year, because some issuers (AMOR) have offset
    # fiscal years and pay their final late in the year.
    year_start = f"{target.year}-01-01"
    if any(
        row.get("dividend_type") == "final" and year_start <= (row.get("ex_date") or "") < ex_date
        for row in history
    ):
        return "interim"
    best: tuple[int, str] | None = None
    for row in history:
        try:
            past = date.fromisoformat(row.get("ex_date") or "")
        except ValueError:
            continue
        if past >= target - timedelta(days=60) or not row.get("dividend_type"):
            continue
        distance = abs(past.timetuple().tm_yday - target.timetuple().tm_yday)
        distance = min(distance, 365 - distance)
        if distance <= 60 and (best is None or distance < best[0]):
            best = (distance, row["dividend_type"])
    if best:
        return best[1]
    # No history near this time of year. Finals follow the AGM, held by June;
    # across the JKSE CSVs, most Oct-Dec dividends are interims.
    return "interim" if target.month >= 10 else "final"


def _infer_fiscal_year(ex_date: str, dividend_type: str) -> str:
    """Interims pay out the current year's profit; finals pay out last year's.

    This matched 99% of the IDX-sourced rows with a known fiscal year.
    """
    year = int(ex_date[:4])
    if dividend_type == "interim":
        return str(year)
    if dividend_type == "final":
        return str(year - 1)
    return ""


def event_from_record(record: dict[str, Any]) -> dict[str, str] | None:
    """Turn a KSEI CASH DIVIDEND record into a raw event, or None if unusable."""
    if record.get("type_of_ca") != "CASH DIVIDEND":
        return None
    ticker = str(record.get("security_code") or "").strip().upper()
    record_date = str(record.get("record_date") or "")[:10]
    payment_date = str(record.get("distribution_date") or "")[:10]
    description = re.sub(r"\s+", " ", str(record.get("description") or ""))
    try:
        ex_date = _previous_weekday(date.fromisoformat(record_date)).isoformat()
        date.fromisoformat(payment_date)
    except ValueError:
        return None
    amount = parse_amount(description)
    if not ticker or amount is None:
        return None
    return {
        "ticker": ticker,
        "ex_date": ex_date,
        "dividend": format(amount, "f"),
        "payment_date": payment_date,
        "description": description,
    }


def fetch_records_for_day(day: date) -> list[dict[str, Any]]:
    query = urllib.parse.urlencode({"locale": "id", "filter[ca_date]": day.isoformat()})
    request = urllib.request.Request(
        f"{KSEI_CORPORATE_ACTIONS_URL}?{query}",
        # The KSEI backend rejects requests that do not ask for JSON.
        headers={"Accept": "application/json", "User-Agent": "Mozilla/5.0"},
    )
    with urllib.request.urlopen(request, timeout=REQUEST_TIMEOUT) as response:
        return json.load(response).get("data") or []


def call_with_deadline(fn: Callable[[], Any], deadline: float) -> Any:
    """Run ``fn`` in a daemon thread and raise TimeoutError if it overruns.

    A hung lookup keeps its thread, but a daemon thread never blocks exit.
    """
    outcome: dict[str, Any] = {}

    def target() -> None:
        try:
            outcome["value"] = fn()
        except BaseException as exc:  # re-raised in the caller's thread
            outcome["error"] = exc

    worker = threading.Thread(target=target, daemon=True)
    worker.start()
    worker.join(deadline)
    if worker.is_alive():
        raise TimeoutError(f"no response within {deadline:g}s")
    if "error" in outcome:
        raise outcome["error"]
    return outcome["value"]


def fetch_day_with_retry(
    day: date,
    fetch_day: Callable[[date], list[dict[str, Any]]],
    attempts: int = MAX_ATTEMPTS,
    backoff: float = RETRY_BACKOFF,
    deadline: float = ATTEMPT_DEADLINE,
    give_up_at: float | None = None,
    sleep: Callable[[float], None] = time.sleep,
    clock: Callable[[], float] = time.monotonic,
) -> list[dict[str, Any]]:
    """Fetch one day, retrying failures with linear backoff (2s, 4s, ...).

    No retry starts after ``give_up_at`` (a ``clock`` reading).
    """
    for attempt in range(1, attempts + 1):
        try:
            return call_with_deadline(lambda: fetch_day(day), deadline)
        except Exception:
            out_of_time = give_up_at is not None and clock() + backoff * attempt >= give_up_at
            if attempt == attempts or out_of_time:
                raise
            if backoff:
                sleep(backoff * attempt)
    raise AssertionError("unreachable")


_SKIPPED = object()


def fetch_events(
    days: Iterable[date],
    fetch_day: Callable[[date], list[dict[str, Any]]] = fetch_records_for_day,
    pause: float = 0.3,
    attempts: int = MAX_ATTEMPTS,
    backoff: float = RETRY_BACKOFF,
    attempt_deadline: float = ATTEMPT_DEADLINE,
    max_runtime: float | None = None,
    workers: int = 1,
    clock: Callable[[], float] = time.monotonic,
) -> tuple[list[dict[str, str]], list[str], int]:
    """Query each weekday and return unique cash-dividend events, warnings and
    the number of weekdays that could not be queried."""
    weekdays = [day for day in days if day.weekday() < 5]
    give_up_at = None if max_runtime is None else clock() + max_runtime

    def query(day: date) -> tuple[date, Any]:
        if give_up_at is not None and clock() >= give_up_at:
            return day, _SKIPPED
        try:
            records: Any = fetch_day_with_retry(
                day, fetch_day, attempts=attempts, backoff=backoff,
                deadline=attempt_deadline, give_up_at=give_up_at, clock=clock,
            )
        except Exception as exc:  # one bad day should not abort the whole window
            records = exc
        if pause:
            time.sleep(pause)
        return day, records

    if workers > 1:
        # Workers never hang: every attempt is bounded by call_with_deadline.
        with ThreadPoolExecutor(max_workers=workers) as pool:
            results = list(pool.map(query, weekdays))
    else:
        results = [query(day) for day in weekdays]

    events: dict[tuple[str, str, str], dict[str, str]] = {}
    warnings: list[str] = []
    skipped = [day for day, records in results if records is _SKIPPED]
    failed = len(skipped)
    for day, records in results:
        if records is _SKIPPED:
            continue
        if isinstance(records, Exception):
            warnings.append(f"KSEI query for {day} failed: {records}")
            failed += 1
            continue
        for record in records:
            if record.get("type_of_ca") != "CASH DIVIDEND":
                continue
            event = event_from_record(record)
            if event is None:
                warnings.append(
                    f"skipped unparseable KSEI record {record.get('security_code')}: "
                    f"{str(record.get('description'))[:120]}"
                )
                continue
            events[(event["ticker"], event["ex_date"], event["dividend"])] = event
    if skipped:
        warnings.append(
            f"stopped after {max_runtime:g}s; {len(skipped)} weekdays not queried "
            f"({skipped[0]} to {skipped[-1]})"
        )
    return list(events.values()), warnings, failed


def sync_events(repo: Path, events: list[dict[str, str]], dry_run: bool = False) -> dict[str, Any]:
    """Append events missing from the ticker CSVs; never modify existing rows."""
    dividend_dir = repo / "jkse" / "dividends"
    added: list[str] = []
    conflicts: list[str] = []
    skipped = 0

    for event in sorted(events, key=lambda e: (e["ticker"], e["ex_date"])):
        target = dividend_dir / f"{event['ticker']}.csv"
        if not target.exists() and not NEW_TICKER_PATTERN.fullmatch(event["ticker"]):
            skipped += 1
            continue
        rows = _read_rows(target)
        ex_date = date.fromisoformat(event["ex_date"])
        amount = Decimal(event["dividend"])

        def near(row: dict[str, str]) -> bool:
            try:
                return abs((date.fromisoformat(row.get("ex_date") or "") - ex_date).days) <= NEAR_MATCH_DAYS
            except ValueError:
                return False

        def same_amount(row: dict[str, str]) -> bool:
            try:
                return Decimal(row.get("dividend") or "") == amount
            except InvalidOperation:
                return False

        nearby = [row for row in rows if near(row)]
        if any(same_amount(row) for row in nearby):
            skipped += 1
            continue
        same_day = [row for row in nearby if row.get("ex_date") == event["ex_date"]]
        if same_day:
            conflicts.append(
                f"{event['ticker']} {event['ex_date']}: CSV has {same_day[0].get('dividend')}, "
                f"KSEI says {event['dividend']}; left unchanged"
            )
            continue

        dividend_type = _infer_type(event["description"], event["ex_date"], rows)
        rows.append({
            "ex_date": event["ex_date"],
            "dividend": event["dividend"],
            "payment_date": event["payment_date"],
            "fiscal_year": _infer_fiscal_year(event["ex_date"], dividend_type),
            "dividend_type": dividend_type,
        })
        if not dry_run:
            dividend_dir.mkdir(parents=True, exist_ok=True)
            _write_rows(target, rows)
        added.append(f"{event['ticker']} {event['ex_date']} {event['dividend']} ({rows[-1]['dividend_type']})")

    return {"added": added, "conflicts": conflicts, "skipped": skipped}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--repo", type=Path, default=DEFAULT_REPO, help="daguerreo-data repository path")
    parser.add_argument("--days-back", type=int, default=DEFAULT_DAYS_BACK, help="days before today to query")
    parser.add_argument("--days-ahead", type=int, default=DEFAULT_DAYS_AHEAD, help="days after today to query")
    parser.add_argument("--max-runtime", type=float, default=DEFAULT_MAX_RUNTIME,
                        help="seconds to spend querying KSEI before skipping the remaining days")
    parser.add_argument("--workers", type=int, default=DEFAULT_WORKERS,
                        help="days to query concurrently")
    parser.add_argument("--dry-run", action="store_true", help="report changes without writing CSVs")
    parser.add_argument("--verbose", action="store_true", help="print a successful no-change check")
    args = parser.parse_args(argv)

    today = date.today()
    days = [today + timedelta(days=offset) for offset in range(-args.days_back, args.days_ahead + 1)]
    events, warnings, failed = fetch_events(days, max_runtime=args.max_runtime, workers=args.workers)
    for warning in warnings:
        print(f"KSEI dividend sync: {warning}", file=sys.stderr)
    if not events and failed >= sum(1 for d in days if d.weekday() < 5):
        print("KSEI dividend sync failed: every KSEI query failed", file=sys.stderr)
        return 1

    result = sync_events(args.repo.resolve(), events, dry_run=args.dry_run)
    for conflict in result["conflicts"]:
        print(f"KSEI dividend sync: conflict {conflict}", file=sys.stderr)
    prefix = "KSEI dividend sync (dry run)" if args.dry_run else "KSEI dividend sync"
    if result["added"]:
        print(f"{prefix}: {len(events)} KSEI cash dividends checked; {len(result['added'])} added.")
        for line in result["added"]:
            print(f"  - {line}")
    elif args.verbose:
        print(f"{prefix}: {len(events)} KSEI cash dividends checked; no CSV changes.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
