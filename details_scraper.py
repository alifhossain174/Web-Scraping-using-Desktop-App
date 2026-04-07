import json
import os
import re
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

APP_TITLE = "ServerSupply Detail URL Scraper"
SETTINGS_FILE = "detail_scraper_settings.json"
DEFAULTS = {
    "cdp_url": "http://127.0.0.1:9222",
    "output_file": "serversupply_memory.xlsx",
    "sheet_name": "data",
    "start_row": "2",
    "end_row": "3",
}

DETAIL_HEADERS = [
    "General Information",
    "Technical Information",
    "Physical Characteristics",
    "Condition",
    "Availability",
    "Usually Ships",
    "Serversupply Warranty",
]


SECTION_ALIASES = {
    "general": [
        "general information",
        "product details",
        "product detail",
        "product overview",
    ],
    "technical": [
        "technical information",
        "technical details",
        "technical specification",
        "technical specifications",
    ],
    "physical": [
        "physical characteristics",
        "physical information",
        "physical details",
        "physical specifications",
    ],
}

FIELD_ALIASES = {
    "Condition": ["condition"],
    "Availability": ["availability", "availability in stock"],
    "Usually Ships": ["usually ships", "shipping time", "ships"],
    "Serversupply Warranty": ["serversupply warranty", "warranty"],
}


def load_settings():
    if os.path.exists(SETTINGS_FILE):
        try:
            with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            merged = DEFAULTS.copy()
            merged.update(data)
            return merged
        except Exception:
            pass
    return DEFAULTS.copy()


def save_settings(data):
    with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)


def clean_text(value):
    if value is None:
        return ""
    text = str(value).replace("\xa0", " ")
    text = re.sub(r"[ \t\r\f\v]+", " ", text)
    text = re.sub(r"\n+", "\n", text)
    return text.strip()


def clean_single_line(value):
    return re.sub(r"\s+", " ", clean_text(value)).strip(" ,;|:-")


def normalize_url(url):
    return clean_single_line(url).rstrip("/")


def list_tabs(cdp_url):
    playwright = None
    browser = None
    try:
        playwright = sync_playwright().start()
        browser = playwright.chromium.connect_over_cdp(cdp_url)

        tabs = []
        for context_index, context in enumerate(browser.contexts):
            for page_index, page in enumerate(context.pages):
                url = page.url or ""
                title = ""
                try:
                    title = page.title()
                except Exception:
                    pass
                tabs.append({
                    "context_index": context_index,
                    "page_index": page_index,
                    "title": title,
                    "url": url,
                })
        return tabs
    finally:
        try:
            if browser:
                browser.close()
        except Exception:
            pass
        try:
            if playwright:
                playwright.stop()
        except Exception:
            pass


def open_workbook_with_headers(path, sheet_name):
    if not os.path.exists(path):
        raise RuntimeError(f"Excel file not found: {path}")

    wb = load_workbook(path)
    if sheet_name not in wb.sheetnames:
        raise RuntimeError(f"Sheet not found: {sheet_name}")

    ws = wb[sheet_name]
    header_to_col = {}

    for col in range(1, ws.max_column + 1):
        header = clean_single_line(ws.cell(row=1, column=col).value)
        if header:
            header_to_col[header] = col

    if "product_url" not in header_to_col:
        raise RuntimeError("The selected sheet does not contain a 'product_url' column.")

    next_col = ws.max_column + 1
    for header in DETAIL_HEADERS:
        if header not in header_to_col:
            ws.cell(row=1, column=next_col).value = header
            header_to_col[header] = next_col
            next_col += 1

    width_map = {
        "General Information": 80,
        "Technical Information": 110,
        "Physical Characteristics": 80,
        "Condition": 18,
        "Availability": 18,
        "Usually Ships": 18,
        "Serversupply Warranty": 22,
    }
    for header, width in width_map.items():
        col_idx = header_to_col.get(header)
        if col_idx:
            col_letter = ws.cell(row=1, column=col_idx).column_letter
            ws.column_dimensions[col_letter].width = width

    return wb, ws, header_to_col


def build_excel_url_rows(ws, product_url_col, start_row=2, end_row=None):
    items = []
    start_row = max(2, int(start_row or 2))
    end_row = ws.max_row if end_row in (None, "") else min(ws.max_row, int(end_row))

    if end_row < start_row:
        raise RuntimeError(
            f"End row must be greater than or equal to start row. Got start={start_row}, end={end_row}"
        )

    for row_idx in range(start_row, end_row + 1):
        url = normalize_url(ws.cell(row=row_idx, column=product_url_col).value)
        if not url:
            continue
        items.append((row_idx, url))
    return items


def write_details_to_row(ws, row_idx, header_to_col, detail):
    for key in DETAIL_HEADERS:
        ws.cell(row=row_idx, column=header_to_col[key]).value = clean_single_line(detail.get(key, ""))


def choose_work_page(browser):
    pages = []
    for context in browser.contexts:
        for page in context.pages:
            url = (page.url or "").lower()
            if (
                url.startswith("devtools://")
                or url.startswith("chrome://")
                or url.startswith("chrome-extension://")
                or url.startswith("edge://")
                or url.startswith("about:")
            ):
                continue
            pages.append(page)

    if not pages:
        raise RuntimeError("Connected to Chrome, but no normal website tab was found.")

    for page in pages:
        if "serversupply.com" in (page.url or "").lower():
            return page
    return pages[0]


def alert_user(log, message, app=None):
    log(message)
    try:
        import winsound
        for _ in range(3):
            winsound.Beep(1600, 350)
            time.sleep(0.15)
    except Exception:
        pass

    if app is not None:
        try:
            for _ in range(3):
                app.root.bell()
                app.root.update_idletasks()
                time.sleep(0.15)
        except Exception:
            pass


def page_has_verification(page):
    try:
        text = clean_single_line(page.locator("body").inner_text(timeout=3000)).lower()
    except Exception:
        text = ""

    try:
        title = clean_single_line(page.title()).lower()
    except Exception:
        title = ""

    combined = f"{title} {text}"
    checks = [
        "verify you are human",
        "verification",
        "captcha",
        "cloudflare",
        "attention required",
        "are you human",
        "robot",
        "security check",
        "press and hold",
        "please wait while we verify",
    ]
    return any(x in combined for x in checks)


def page_looks_like_product(page):
    try:
        page.wait_for_load_state("domcontentloaded", timeout=20000)
    except Exception:
        pass
    try:
        page.wait_for_load_state("networkidle", timeout=8000)
    except Exception:
        pass
    page.wait_for_timeout(1000)

    if page_has_verification(page):
        return False

    try:
        title = clean_single_line(page.title()).lower()
        body = clean_single_line(page.locator("body").inner_text(timeout=3000)).lower()
    except Exception:
        return False

    product_markers = [
        "product overview",
        "technical information",
        "physical characteristics",
        "availability",
        "serversupply warranty",
        "part number",
        "manufacturer",
        "add to cart",
    ]
    score = sum(1 for m in product_markers if m in body)
    return score >= 3 or ("serversupply" in title and len(body) > 200)


def ensure_detail_page_ready(page, product_url, log, app=None):
    page.goto(product_url, wait_until="domcontentloaded", timeout=45000)

    alerted = False
    while True:
        try:
            page.wait_for_load_state("networkidle", timeout=6000)
        except Exception:
            pass
        page.wait_for_timeout(1200)

        if page_looks_like_product(page):
            if alerted:
                log("Verification passed. Continuing scrape...")
            return

        current_url = page.url or ""
        if not alerted:
            alert_user(
                log,
                f"Manual verification needed. Complete it in Chrome for: {current_url or product_url}",
                app=app,
            )
            alerted = True
        else:
            alert_user(log, "Still waiting for manual verification...", app=app)

        time.sleep(3)


def scrape_raw_overview_text(page):
    js = r'''
    () => {
        function normalizeText(text) {
            return (text || '')
                .replace(/\u00a0/g, ' ')
                .replace(/\r/g, '\n')
                .replace(/[ \t\f\v]+/g, ' ')
                .replace(/\n{3,}/g, '\n\n')
                .trim();
        }

        const candidates = [
            '.detail_overviewd',
            '.card-body.detail_overviewd',
            '.productOverview',
            '#tabs-1',
            '.tab-content'
        ];

        let block = null;
        for (const selector of candidates) {
            const el = document.querySelector(selector);
            if (el) {
                block = el;
                break;
            }
        }

        if (!block) {
            const all = Array.from(document.querySelectorAll('div, section, article'));
            block = all.find(el => /product overview/i.test((el.innerText || el.textContent || '')));
        }

        if (!block) {
            return {
                detail_page_title: document.title || '',
                detail_page_url: location.href,
                raw_overview_text: '',
                overview_selector_found: ''
            };
        }

        return {
            detail_page_title: document.title || '',
            detail_page_url: location.href,
            raw_overview_text: normalizeText(block.innerText || block.textContent || ''),
            overview_selector_found: block.className || block.id || block.tagName || ''
        };
    }
    '''
    return page.evaluate(js)


def _insert_newlines_before_labels(text):
    labels = [
        "product overview",
        "product details",
        "general information",
        "technical information",
        "physical characteristics",
        "condition",
        "availability in stock",
        "availability",
        "usually ships",
        "serversupply warranty",
    ]
    out = text
    for label in sorted(labels, key=len, reverse=True):
        pattern = re.compile(rf"(?i)(?<!\n)\b({re.escape(label)})\s*:")
        out = pattern.sub(r"\n\1:", out)
    return out


def _normalize_overview_text(raw_text):
    text = raw_text.replace("\xa0", " ")
    text = text.replace("\r", "\n")
    text = _insert_newlines_before_labels(text)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{2,}", "\n", text)
    return text.strip()


def _is_heading(line, aliases):
    low = clean_single_line(line).lower().rstrip(":")
    for alias in aliases:
        if low == alias or low.startswith(alias + ":"):
            return True
    return False


def _extract_label_value(line):
    match = re.match(r"^\s*([^:]{1,80})\s*:\s*(.+?)\s*$", line)
    if not match:
        return None, None
    label = clean_single_line(match.group(1))
    value = clean_single_line(match.group(2))
    if not label or not value:
        return None, None
    return label, value


def _canonical_field_name(label):
    low = clean_single_line(label).lower().strip(" .")
    for canonical, aliases in FIELD_ALIASES.items():
        if low in aliases:
            return canonical
    return None


def parse_overview_text(raw_text):
    text = _normalize_overview_text(raw_text)
    lines = [clean_single_line(x) for x in text.split("\n") if clean_single_line(x)]

    result = {
        "General Information": [],
        "Technical Information": [],
        "Physical Characteristics": [],
        "Condition": "",
        "Availability": "",
        "Usually Ships": "",
        "Serversupply Warranty": "",
    }

    current_section = "General Information"
    last_label_in_section = None

    for line in lines:
        low = line.lower().strip(" .")

        if _is_heading(line, SECTION_ALIASES["technical"]):
            current_section = "Technical Information"
            last_label_in_section = None
            continue
        if _is_heading(line, SECTION_ALIASES["physical"]):
            current_section = "Physical Characteristics"
            last_label_in_section = None
            continue
        if _is_heading(line, SECTION_ALIASES["general"]):
            current_section = "General Information"
            last_label_in_section = None
            continue

        label, value = _extract_label_value(line)
        if label and value:
            field_name = _canonical_field_name(label)
            if field_name:
                result[field_name] = value.rstrip(".")
                last_label_in_section = None
                continue

            entry = f"{label}: {value.rstrip('.')}"
            result[current_section].append(entry)
            last_label_in_section = label
            continue

        if current_section in ("General Information", "Technical Information", "Physical Characteristics"):
            if last_label_in_section and result[current_section]:
                result[current_section][-1] = clean_single_line(result[current_section][-1] + " " + line)
            else:
                # Unlabeled descriptive line. Keep only in General Information.
                if current_section == "General Information":
                    result[current_section].append(line.rstrip("."))
            last_label_in_section = None

    for key in ["General Information", "Technical Information", "Physical Characteristics"]:
        seen = []
        for item in result[key]:
            item = clean_single_line(item)
            if item and item not in seen:
                seen.append(item)
        result[key] = ", ".join(seen)

    return result


def scrape_detail_page(page):
    raw = scrape_raw_overview_text(page)
    parsed = parse_overview_text(raw.get("raw_overview_text", ""))
    parsed["_debug_selector"] = raw.get("overview_selector_found", "")
    parsed["_debug_raw_preview"] = clean_single_line(raw.get("raw_overview_text", "")[:300])
    return parsed


def scrape_details_from_excel_urls(cdp_url, excel_path, sheet_name, log, app=None, start_row=2, end_row=None):
    playwright = None
    browser = None
    try:
        wb, ws, header_to_col = open_workbook_with_headers(excel_path, sheet_name)
        items = build_excel_url_rows(ws, header_to_col["product_url"], start_row=start_row, end_row=end_row)
        if not items:
            raise RuntimeError("No product_url values were found in the selected Excel sheet.")

        playwright = sync_playwright().start()
        browser = playwright.chromium.connect_over_cdp(cdp_url)
        page = choose_work_page(browser)

        log(f"Working tab title: {clean_single_line(page.title())}")
        log(f"Working tab URL:   {page.url}")
        log(f"Excel row range: {start_row} to {end_row if end_row not in (None, '') else ws.max_row}")
        log(f"Excel URLs to process: {len(items)}")
        log("The script will rewrite the 7 detail columns for every matching row in the selected range.")

        processed = 0
        updated = 0
        failed = 0

        for i, (row_idx, product_url) in enumerate(items, start=1):
            try:
                log(f"[{i}/{len(items)}] Opening row {row_idx}: {product_url}")
                ensure_detail_page_ready(page, product_url, log, app=app)
                detail = scrape_detail_page(page)
                write_details_to_row(ws, row_idx, header_to_col, detail)
                wb.save(excel_path)
                processed += 1
                updated += 1
                summary_bits = [
                    f"general={'yes' if detail.get('General Information') else 'no'}",
                    f"technical={'yes' if detail.get('Technical Information') else 'no'}",
                    f"physical={'yes' if detail.get('Physical Characteristics') else 'no'}",
                    f"selector={detail.get('_debug_selector', '')}",
                ]
                log(f"[{i}/{len(items)}] Saved row {row_idx} | " + " | ".join(summary_bits))
                if not any(detail.get(h, "") for h in DETAIL_HEADERS):
                    log(f"[{i}/{len(items)}] Warning: no overview values were detected on this page.")
            except Exception as e:
                failed += 1
                log(f"[{i}/{len(items)}] ERROR on row {row_idx}: {e}")

        wb.save(excel_path)
        return {
            "total_urls": len(items),
            "processed": processed,
            "updated": updated,
            "failed": failed,
        }
    finally:
        try:
            if browser:
                browser.close()
        except Exception:
            pass
        try:
            if playwright:
                playwright.stop()
        except Exception:
            pass


class DetailScraperApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("960x640")

        self.settings = load_settings()
        self.cdp_var = tk.StringVar(value=self.settings["cdp_url"])
        self.output_var = tk.StringVar(value=self.settings["output_file"])
        self.sheet_var = tk.StringVar(value=self.settings["sheet_name"])
        self.start_row_var = tk.StringVar(value=str(self.settings.get("start_row", "2")))
        self.end_row_var = tk.StringVar(value=str(self.settings.get("end_row", "")))

        self.build_ui()

    def build_ui(self):
        pad = {"padx": 8, "pady": 6}

        frame = ttk.Frame(self.root)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text="CDP URL").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(frame, textvariable=self.cdp_var, width=78).grid(row=0, column=1, sticky="we", **pad)

        ttk.Label(frame, text="Excel file").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(frame, textvariable=self.output_var, width=78).grid(row=1, column=1, sticky="we", **pad)
        ttk.Button(frame, text="Browse", command=self.pick_output).grid(row=1, column=2, sticky="we", **pad)

        ttk.Label(frame, text="Sheet name").grid(row=2, column=0, sticky="w", **pad)
        ttk.Entry(frame, textvariable=self.sheet_var, width=24).grid(row=2, column=1, sticky="w", **pad)

        row_range = ttk.Frame(frame)
        row_range.grid(row=3, column=0, columnspan=3, sticky="w", padx=8, pady=2)
        ttk.Label(row_range, text="Start row").pack(side="left", padx=(0, 6))
        ttk.Entry(row_range, textvariable=self.start_row_var, width=10).pack(side="left")
        ttk.Label(row_range, text="End row").pack(side="left", padx=(16, 6))
        ttk.Entry(row_range, textvariable=self.end_row_var, width=10).pack(side="left")
        ttk.Label(row_range, text="(leave End row blank to check till last used row)").pack(side="left", padx=(12, 0))

        ttk.Separator(frame, orient="horizontal").grid(row=4, column=0, columnspan=3, sticky="ew", padx=8, pady=10)

        btns = ttk.Frame(frame)
        btns.grid(row=5, column=0, columnspan=3, sticky="we", padx=8, pady=6)

        ttk.Button(btns, text="Save Settings", command=self.save_current_settings).pack(side="left", padx=4)
        ttk.Button(btns, text="Test Chrome Connection", command=self.test_connection_thread).pack(side="left", padx=4)
        ttk.Button(btns, text="Scrape Excel URLs", command=self.scrape_thread).pack(side="left", padx=4)

        info = (
            "1) Keep Chrome open with remote debugging enabled.\n"
            "2) Click 'Scrape Excel URLs'.\n"
            "3) The script opens each product_url from Excel in the current Chrome tab.\n"
            "4) If manual verification appears, the script will beep so you can complete it.\n"
            "5) It extracts the Product Overview block and rewrites the 7 detail columns.\n"
            "6) General / Technical / Physical values are saved as comma-separated Label: Value text."
        )
        ttk.Label(frame, text=info, justify="left").grid(row=6, column=0, columnspan=3, sticky="w", padx=8, pady=6)

        self.status = tk.Text(frame, height=26, wrap="word")
        self.status.grid(row=7, column=0, columnspan=3, sticky="nsew", padx=8, pady=8)

        frame.columnconfigure(1, weight=1)
        frame.rowconfigure(7, weight=1)

        self.log("Ready.")

    def pick_output(self):
        path = filedialog.askopenfilename(
            title="Choose Excel file",
            filetypes=[("Excel Workbook", "*.xlsx")]
        )
        if path:
            self.output_var.set(path)

    def log(self, text):
        self.status.insert("end", text + "\n")
        self.status.see("end")
        self.root.update_idletasks()

    def save_current_settings(self):
        start_row = self.start_row_var.get().strip() or "2"
        end_row = self.end_row_var.get().strip()

        if not start_row.isdigit() or int(start_row) < 2:
            raise ValueError("Start row must be a number 2 or greater.")
        if end_row and (not end_row.isdigit() or int(end_row) < int(start_row)):
            raise ValueError("End row must be blank or a number greater than or equal to Start row.")

        data = {
            "cdp_url": self.cdp_var.get().strip(),
            "output_file": self.output_var.get().strip(),
            "sheet_name": self.sheet_var.get().strip() or "data",
            "start_row": start_row,
            "end_row": end_row,
        }
        save_settings(data)
        self.log("Settings saved.")

    def test_connection_thread(self):
        threading.Thread(target=self.test_connection_now, daemon=True).start()

    def scrape_thread(self):
        threading.Thread(target=self.scrape_now, daemon=True).start()

    def test_connection_now(self):
        try:
            self.save_current_settings()
            cdp_url = self.cdp_var.get().strip()

            self.log("Testing Chrome connection...")
            tabs = list_tabs(cdp_url)
            if not tabs:
                self.log("Connected, but found no tabs.")
                self.log("-" * 60)
                return

            self.log(f"Connected successfully. Tabs found: {len(tabs)}")
            for i, tab in enumerate(tabs, start=1):
                url = tab["url"] or ""
                low = url.lower()
                kind = "WEB"
                if low.startswith("chrome://") or low.startswith("devtools://") or low.startswith("chrome-extension://"):
                    kind = "INTERNAL"
                self.log(f"[{i}] ({kind}) {tab['title']} | {tab['url']}")
            self.log("-" * 60)
        except Exception as e:
            self.log(f"TEST ERROR: {e}")
            messagebox.showerror(APP_TITLE, str(e))

    def scrape_now(self):
        try:
            self.save_current_settings()
            cdp_url = self.cdp_var.get().strip()
            output_file = self.output_var.get().strip()
            sheet_name = self.sheet_var.get().strip() or "data"
            start_row = int((self.start_row_var.get().strip() or "2"))
            end_row_raw = self.end_row_var.get().strip()
            end_row = int(end_row_raw) if end_row_raw else None

            self.log("Starting scrape from Excel product URLs...")
            summary = scrape_details_from_excel_urls(
                cdp_url=cdp_url,
                excel_path=output_file,
                sheet_name=sheet_name,
                log=self.log,
                app=self,
                start_row=start_row,
                end_row=end_row,
            )

            self.log("-" * 60)
            self.log(f"Total Excel URLs: {summary['total_urls']}")
            self.log(f"Processed: {summary['processed']}")
            self.log(f"Updated: {summary['updated']}")
            self.log(f"Failed: {summary['failed']}")
            self.log(f"Excel file: {output_file}")
            self.log("Done.")
            self.log("-" * 60)
        except Exception as e:
            self.log(f"SCRAPE ERROR: {e}")
            messagebox.showerror(APP_TITLE, str(e))


if __name__ == "__main__":
    root = tk.Tk()
    app = DetailScraperApp(root)
    root.mainloop()
