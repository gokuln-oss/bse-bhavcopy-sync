"""Download active NSDL securities; publish a validated CSV and master JSON.

Exit codes: 0 success, 2 dependency/configuration, 3 portal/download,
4 invalid report, 5 filesystem/Drive Desktop. No credentials or CAPTCHA bypass.
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import logging
from logging.handlers import RotatingFileHandler
import math
import os
from pathlib import Path
import re
import sys
import tempfile
import time
from datetime import date, datetime
from html.parser import HTMLParser

LOG = logging.getLogger("nsdl")
PORTAL = "https://www.indiabondinfo.nsdl.com/"
OUTPUT = Path(r"G:\My Drive\Bond Holdings Cache\nsdl_master_latest.csv")
ISIN_HEADERS = {"isin", "isinno", "isincode"}
FACE_HEADERS = {"facevalue", "facevalueinrs", "facevaluers", "fv", "issueprice", "parvalue"}
# The live NSDL XLSX uses these labels. Publish the canonical labels understood
# by the existing Apps Script importer/exporter while retaining other columns.
CANONICAL_HEADERS = {
    "facevalueinrs": "Face Value", "facevaluers": "Face Value",
    "dateofredemptionconversion": "Maturity Date",
    "dateofredemption": "Maturity Date",
}
NSDL_MASTER_FIELDS = (
    ("isin", ("isin", "isinno", "isincode"), "text", True),
    ("issuer_name", ("issuername", "companyname", "nameofissuer"), "text", False),
    ("series", ("series",), "text", False),
    ("security_description", ("securitydescription", "instrumentdescription", "securityname"), "text", False),
    ("instrument_type", ("instrumenttype", "typeofinstrument"), "text", False),
    ("issue_mode", ("issuemode", "modeofissue"), "text", False),
    ("face_value", ("facevalue", "facevalueinrs", "facevaluers", "fv", "issueprice", "parvalue"), "number", False),
    ("issue_size", ("issuesize", "issuesizeinrs"), "number", False),
    ("allotment_date", ("allotmentdate", "dateofallotment"), "text", False),
    ("maturity_date", ("maturitydate", "redemptiondate", "dateofmaturity", "dateofredemptionconversion"), "text", False),
    ("coupon_rate", ("couponrate", "coupon", "interestrate", "rateofinterest"), "coupon", False),
    ("coupon_type", ("coupontype",), "text", False),
    ("payment_frequency", ("paymentfrequency", "frequencyofinterestpayment"), "text", False),
    ("credit_rating", ("creditrating", "rating"), "text", False),
    ("security_status", ("securitystatus", "instrumentstatus"), "text", False),
)


class PipelineError(Exception):
    def __init__(self, message, code):
        super().__init__(message)
        self.code = code


def key(value):
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def cell(value):
    if value is None:
        return ""
    if isinstance(value, (date, datetime)):
        return value.strftime("%Y-%m-%d")
    return str(value)


class ReportTable(HTMLParser):
    """Some Excel exports contain HTML tables rather than binary workbooks."""
    def __init__(self):
        super().__init__()
        self.rows, self.row, self.parts = [], None, None

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self.row = []
        elif tag in ("th", "td") and self.row is not None:
            self.parts = []
        elif tag == "br" and self.parts is not None:
            self.parts.append(" ")

    def handle_data(self, data):
        if self.parts is not None:
            self.parts.append(data)

    def handle_endtag(self, tag):
        if tag in ("th", "td") and self.parts is not None:
            self.row.append("".join(self.parts).strip())
            self.parts = None
        elif tag == "tr" and self.row is not None:
            self.rows.append(self.row)
            self.row = None


def report_rows(path):
    raw = path.read_bytes()
    if raw.startswith(b"PK\x03\x04"):
        try:
            from openpyxl import load_workbook
        except ImportError as exc:
            raise PipelineError("Install openpyxl to convert XLSX reports.", 2) from exc
        # A file object permits format detection even when a portal uses .xls.
        book = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        try:
            return [[cell(v) for v in row] for row in book.worksheets[0].iter_rows(values_only=True)]
        finally:
            book.close()
    if raw.startswith(b"\xd0\xcf\x11\xe0"):
        try:
            import xlrd
        except ImportError as exc:
            raise PipelineError("Install xlrd to convert legacy XLS reports.", 2) from exc
        book = xlrd.open_workbook(file_contents=raw)
        sheet = book.sheet_by_index(0)
        rows = []
        for r in range(sheet.nrows):
            values = []
            for c in range(sheet.ncols):
                item = sheet.cell(r, c)
                value = xlrd.xldate_as_datetime(item.value, book.datemode) if item.ctype == xlrd.XL_CELL_DATE else item.value
                values.append(cell(value))
            rows.append(values)
        book.release_resources()
        return rows
    encodings = ["utf-16"] if raw.startswith((b"\xff\xfe", b"\xfe\xff")) else ["utf-8-sig", "cp1252"]
    for encoding in encodings:
        try:
            text = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise PipelineError("Report encoding is unsupported.", 4)
    if "<table" in text[:20000].lower():
        parser = ReportTable()
        parser.feed(text)
        return parser.rows
    if "<html" in text[:2000].lower() or "<!doctype" in text[:2000].lower():
        raise PipelineError("NSDL returned an HTML page instead of a securities report.", 4)
    try:
        dialect = csv.Sniffer().sniff(text[:64000], delimiters=",;\t|")
    except csv.Error:
        dialect = csv.excel
    return list(csv.reader(io.StringIO(text, newline=""), dialect))


def validate_rows(rows):
    rows = [[cell(v) for v in row] for row in rows]
    for offset, row in enumerate(rows[:100]):
        names = [key(v) for v in row]
        if ISIN_HEADERS.intersection(names) and FACE_HEADERS.intersection(names):
            break
    else:
        raise PipelineError("Report lacks an ISIN / face-value header row; previous CSV retained.", 4)
    headers = rows[offset]
    # Empty trailing Excel columns are not part of the report.
    while headers and not headers[-1]:
        headers.pop()
    headers = [CANONICAL_HEADERS.get(key(header), header) for header in headers]
    names = [key(v) for v in headers]
    isin_col = next(i for i, v in enumerate(names) if v in ISIN_HEADERS)
    face_col = next(i for i, v in enumerate(names) if v in FACE_HEADERS)
    status_col = next((i for i, v in enumerate(names) if v == "instrumentstatus"), 19)
    result, valid_positive, excluded = [headers], False, 0
    for row in rows[offset + 1:]:
        if any(row[len(headers):]):
            raise PipelineError("Report row has more columns than its header.", 4)
        row = row[:len(headers)] + [""] * max(0, len(headers) - len(row))
        if status_col >= len(headers) or row[status_col].strip().lower() != "active":
            excluded += 1
            continue
        try:
            if re.fullmatch(r"IN[A-Z0-9]{10}", row[isin_col].strip().upper()):
                valid_positive |= float(re.sub(r"[₹,%\s,]", "", row[face_col])) > 0
        except ValueError:
            pass
        result.append(row)
    active_count = len(result) - 1
    LOG.info("Excluded %s non-active rows; %s active rows remain", excluded, active_count)
    if not active_count or not valid_positive:
        raise PipelineError("Report contains no active ISINs with positive denominations.", 4)
    return result


def holding_field(headers, row, aliases):
    fields = {}
    for index, header in enumerate(headers):
        if header:
            fields[header] = row[index] if index < len(row) else ""
    for alias in aliases:
        for header, value in fields.items():
            if key(header) == alias and value is not None and str(value).strip() != "":
                return value
    return None


def sheet_number(value):
    if value is None or not str(value).strip():
        return None
    text = re.sub(r"[₹,%\s,]", "", str(value))
    try:
        number = float(text) if text else 0
    except ValueError:
        return None
    return number if math.isfinite(number) else None


def nsdl_master_payload(rows):
    headers = rows[0]
    names = [key(header) for header in headers]
    status_column = next((i for i, name in enumerate(names) if name == "instrumentstatus"), 19)
    payload = []
    for row in rows[1:]:
        if status_column >= len(row) or row[status_column].strip().lower() != "active":
            continue
        entry = {}
        for output_name, aliases, value_type, uppercase in NSDL_MASTER_FIELDS:
            value = holding_field(headers, row, aliases)
            if value_type == "number":
                value = sheet_number(value)
            elif value_type == "coupon":
                value = sheet_number(value)
                if value is not None and 0 < value < 1:
                    value *= 100
            else:
                value = "" if value is None else str(value).strip()
                if uppercase:
                    value = value.upper()
            entry[output_name] = value
        payload.append(entry)
    return payload


def publish_master_json(rows, output):
    payload = nsdl_master_payload(rows)
    target = output.parent / "NSDL Bond Master.json"
    staged = None
    try:
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", newline="", dir=target.parent,
                                         prefix=".nsdl-master-", suffix=".tmp", delete=False) as stream:
            staged = Path(stream.name)
            json.dump(payload, stream, ensure_ascii=False, separators=(",", ":"), allow_nan=False)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(staged, target)
    finally:
        if staged and staged.exists():
            staged.unlink()
    LOG.info("Published %s securities to %s", len(payload), target)
    return len(payload)


def publish_csv(source, output):
    rows = validate_rows(report_rows(source))
    if not output.parent.is_dir():
        raise PipelineError(f"Output folder unavailable: {output.parent}. Mount Drive Desktop first.", 5)
    staged = None
    try:
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", newline="", dir=output.parent,
                                         prefix=".nsdl-", suffix=".tmp", delete=False) as stream:
            staged = Path(stream.name)
            csv.writer(stream).writerows(rows)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(staged, output)
    finally:
        if staged and staged.exists():
            staged.unlink()
    LOG.info("Published %s securities to %s", len(rows) - 1, output)
    publish_master_json(rows, output)
    return len(rows) - 1


def click_named(page, text):
    pattern = re.compile(r"^\s*" + text + r"\s*$", re.I)
    deadline = time.monotonic() + 15
    while time.monotonic() < deadline:
        for frame in page.frames:
            for locator in (frame.get_by_role("link", name=pattern), frame.get_by_role("button", name=pattern), frame.get_by_text(pattern)):
                for item in locator.all():
                    if item.is_visible():
                        item.click(timeout=15000)
                        return
        page.wait_for_timeout(250)
    raise PipelineError(f"Portal control not found: {text}", 3)


def select_named(page, field, choice):
    pattern = re.compile(r"^\s*" + re.escape(choice) + r"\s*$", re.I)
    deadline = time.monotonic() + 15
    while time.monotonic() < deadline:
        for frame in page.frames:
            # Discover native selects through actual option labels even when
            # the portal labels do not have HTML 'for' attributes.
            for select in frame.locator("select").all():
                if not select.is_visible():
                    continue
                for option in select.locator("option").all():
                    if pattern.fullmatch(option.inner_text()):
                        select.select_option(value=option.get_attribute("value") or option.inner_text())
                        LOG.info("Selected %s = %s (value %s)", field, choice, select.input_value())
                        return
            for combo in frame.get_by_role("combobox", name=re.compile(field, re.I)).all():
                if combo.is_visible():
                    combo.click()
                    frame.get_by_role("option", name=pattern).click()
                    return
        page.wait_for_timeout(250)
    raise PipelineError(f"Could not select {field} = {choice}. Portal layout may have changed.", 3)


def download_report(args, directory):
    try:
        from playwright.sync_api import sync_playwright
    except ImportError as exc:
        raise PipelineError("Install scripts/requirements-nsdl.txt, including Playwright.", 2) from exc
    with sync_playwright() as playwright:
        channels = ["msedge", "chrome", None] if args.browser == "auto" else [{"edge": "msedge", "chrome": "chrome", "chromium": None}[args.browser]]
        # Retry a reset in the other installed browser, rather than launching
        # the same failing channel on every attempt. Keep Chromium as fallback.
        if args.browser == "auto" and getattr(args, "attempt", 1) % 2 == 0:
            channels = ["chrome", "msedge", None]
        browser = None
        for channel in channels:
            try:
                launch_args = ["--disable-blink-features=AutomationControlled", "--disable-http2"]
                if not args.headed:
                    launch_args.append("--headless=new")
                browser = playwright.chromium.launch(channel=channel, headless=False, args=launch_args)
                LOG.info("Launched browser: %s %s (%s), HTTP/2 disabled", channel or "chromium", browser.version, "visible" if args.headed else "new headless")
                break
            except Exception as exc:
                LOG.warning("Browser %s unavailable: %s", channel, str(exc).splitlines()[0])
        if browser is None:
            raise PipelineError("Install Edge/Chrome, or run python -m playwright install chromium.", 2)
        try:
            user_agent = (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                f"Chrome/{browser.version} Safari/537.36"
            )
            if channel == "msedge":
                user_agent += f" Edg/{browser.version}"
            context = browser.new_context(
                accept_downloads=True, timezone_id="Asia/Kolkata", locale="en-IN",
                viewport={"width": 1366, "height": 768}, user_agent=user_agent,
            )
            downloads = []
            context.on("page", lambda page: page.on("download", downloads.append))
            page = context.new_page()
            page.set_default_timeout(args.timeout * 1000)
            page.goto(args.url, wait_until="domcontentloaded")
            LOG.info("Opening Data & Reports > Instrument List Reports")
            click_named(page, r"Data\s*&\s*Reports")
            click_named(page, r"Instrument\s+List\s+Reports")
            page = context.pages[-1]
            page.wait_for_load_state("domcontentloaded")
            select_named(page, "Report Title", "List of Securities Report")
            select_named(page, "Security Status", "Active")
            LOG.info("Generating List of Securities Report, status Active")
            click_named(page, r"Generate\s+Report")
            deadline = time.monotonic() + args.timeout
            clicked_export = False
            while not downloads and time.monotonic() < deadline:
                page.wait_for_timeout(500)
                if context.pages:
                    page = context.pages[-1]
                # Report generators sometimes expose a download/export link
                # after generation instead of immediately sending a file.
                if not clicked_export:
                    for frame in page.frames:
                        for role in ("link", "button"):
                            locator = frame.get_by_role(role, name=re.compile(r"^(Download(?: Report)?|Export(?: to)? (?:CSV|Excel)|CSV|Excel)$", re.I))
                            if locator.count() and locator.first.is_visible():
                                locator.first.click()
                                clicked_export = True
                                break
                        if clicked_export:
                            break
            if not downloads:
                raise PipelineError("No report download received. Check portal availability, CAPTCHA/login requirements or changed controls.", 3)
            download = downloads[0]
            if download.failure():
                raise PipelineError("NSDL download failed: " + download.failure(), 3)
            target = directory / Path(download.suggested_filename).name
            download.save_as(target)
            LOG.info("Downloaded %s (%s bytes)", target.name, target.stat().st_size)
            return target
        except PipelineError:
            raise
        except Exception as exc:
            raise PipelineError("Portal download failed: " + str(exc), 3) from exc
        finally:
            browser.close()


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=OUTPUT)
    parser.add_argument("--input", type=Path, help="Convert/validate an existing report without accessing the portal")
    parser.add_argument("--url", default=PORTAL)
    parser.add_argument("--browser", choices=["auto", "edge", "chrome", "chromium"], default="auto")
    display = parser.add_mutually_exclusive_group()
    display.add_argument("--headed", action="store_true", dest="headed", help="Use a visible installed browser (default)")
    display.add_argument("--headless", action="store_false", dest="headed", help="Use Chromium's new headless mode")
    parser.set_defaults(headed=True)
    parser.add_argument("--timeout", type=int, default=120, help="Navigation/download timeout in seconds")
    parser.add_argument("--retries", type=int, default=3)
    parser.add_argument("--log-file", type=Path, default=Path(__file__).resolve().parents[1] / "tmp" / "nsdl-fetch.log")
    args = parser.parse_args(argv)
    if args.retries < 1 or args.timeout < 1:
        parser.error("timeout and retries must be positive")
    try:
        args.log_file.parent.mkdir(parents=True, exist_ok=True)
        logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
                            handlers=[logging.StreamHandler(), RotatingFileHandler(args.log_file, maxBytes=2_000_000, backupCount=5, encoding="utf-8")])
        LOG.info("Starting daily NSDL fetch")
        if args.input:
            publish_csv(args.input, args.output)
            return 0
        if not args.output.parent.is_dir():
            raise PipelineError(f"Drive Desktop output folder is unavailable: {args.output.parent}", 5)
        for attempt in range(1, args.retries + 1):
            args.attempt = attempt
            LOG.info("Portal attempt %s/%s", attempt, args.retries)
            try:
                with tempfile.TemporaryDirectory(prefix="nsdl-download-") as directory:
                    downloaded = download_report(args, Path(directory))
                    publish_csv(downloaded, args.output)
                return 0
            except PipelineError as exc:
                if exc.code != 3 or attempt == args.retries:
                    raise
                LOG.warning("Attempt %s/%s failed: %s", attempt, args.retries, exc)
                time.sleep(5)
    except PipelineError as exc:
        LOG.error("FAILED [%s]: %s", exc.code, exc)
        return exc.code
    except OSError as exc:
        LOG.error("Filesystem failure: %s", exc)
        return 5
    except Exception:
        LOG.exception("Invalid/unreadable report; previous CSV retained")
        return 4


if __name__ == "__main__":
    sys.exit(main())
