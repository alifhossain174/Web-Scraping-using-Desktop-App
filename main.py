import base64
import json
import os
import re
import threading
import uuid
from PIL import Image, ImageEnhance
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

from openpyxl import Workbook, load_workbook
from playwright.sync_api import sync_playwright


APP_TITLE = "ServerSupply Manual Scraper"
DEFAULT_OUTPUT = "serversupply_memory.xlsx"
SETTINGS_FILE = "scraper_settings.json"
IMAGE_DIR = "downloaded_product_images"

HEADERS = [
    "captured_at",
    "page_title",
    "page_url",
    "name",
    "price",
    "product_url",
    "image_name",
]

DEFAULTS = {
    "cdp_url": "http://127.0.0.1:9222",
    "output_file": DEFAULT_OUTPUT,
    "sheet_name": "data",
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
            return DEFAULTS.copy()
    return DEFAULTS.copy()


def save_settings(data):
    with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)


def clean_text(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def ensure_workbook(path, sheet_name):
    if os.path.exists(path):
        wb = load_workbook(path)
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.create_sheet(sheet_name)
            ws.append(HEADERS)
        return wb, ws

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(HEADERS)

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 45
    ws.column_dimensions["D"].width = 70
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 55
    ws.column_dimensions["G"].width = 30

    wb.save(path)
    return wb, ws


def append_rows(path, sheet_name, rows):
    wb, ws = ensure_workbook(path, sheet_name)

    added = 0
    for row in rows:
        ws.append([
            row["captured_at"],
            row["page_title"],
            row["page_url"],
            row["name"],
            row["price"],
            row["product_url"],
            row.get("image_name", ""),
        ])
        added += 1

    wb.save(path)
    return added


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


def enhance_image(image_path):
    try:
        img = Image.open(image_path)

        img = img.resize(
            (img.width * 2, img.height * 2),
            Image.Resampling.LANCZOS
        )

        enhancer = ImageEnhance.Sharpness(img)
        img = enhancer.enhance(1.5)

        enhancer = ImageEnhance.Contrast(img)
        img = enhancer.enhance(1.1)

        img.save(image_path)
    except Exception:
        pass


def capture_product_image_from_view(page, screenshot_id):
    os.makedirs(IMAGE_DIR, exist_ok=True)

    image_name = f"{uuid.uuid4().hex}.png"
    image_path = os.path.join(IMAGE_DIR, image_name)

    locator = page.locator(f'img[data-oai-shot-id="{screenshot_id}"]').first
    if locator.count() == 0:
        return ""

    try:
        locator.scroll_into_view_if_needed(timeout=5000)
        page.wait_for_timeout(500)
    except Exception:
        pass

    try:
        handle = locator.element_handle()
        if not handle:
            return ""

        data_url = page.evaluate(
            """
            async (img) => {
                try {
                    if (!img) return "";

                    img.loading = "eager";
                    img.decoding = "sync";

                    const realSrc =
                        img.currentSrc ||
                        img.getAttribute("src") ||
                        img.getAttribute("data-src") ||
                        img.getAttribute("data-original") ||
                        "";

                    if (!realSrc) return "";

                    if (!img.complete) {
                        await new Promise(resolve => {
                            const done = () => resolve();
                            img.addEventListener("load", done, { once: true });
                            img.addEventListener("error", done, { once: true });
                            setTimeout(done, 4000);
                        });
                    }

                    if (img.decode) {
                        try {
                            await img.decode();
                        } catch (e) {}
                    }

                    const w = img.naturalWidth || img.width || 0;
                    const h = img.naturalHeight || img.height || 0;
                    if (!w || !h) return "";

                    const canvas = document.createElement("canvas");
                    canvas.width = w;
                    canvas.height = h;

                    const ctx = canvas.getContext("2d");
                    ctx.drawImage(img, 0, 0, w, h);

                    return canvas.toDataURL("image/png");
                } catch (e) {
                    return "";
                }
            }
            """,
            handle
        )

        if data_url and data_url.startswith("data:image/"):
            _, b64data = data_url.split(",", 1)
            with open(image_path, "wb") as f:
                f.write(base64.b64decode(b64data))
            enhance_image(image_path)
            return image_name

        locator.screenshot(path=image_path, scale="device")
        enhance_image(image_path)
        return image_name

    except Exception:
        return ""


def scrape_current_page(cdp_url):
    playwright = None
    browser = None
    try:
        playwright = sync_playwright().start()

        try:
            browser = playwright.chromium.connect_over_cdp(cdp_url)
        except Exception as e:
            raise RuntimeError(
                f"Could not connect to Chrome CDP at {cdp_url}. Original error: {e}"
            )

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

        target_page = None
        for page in pages:
            url = (page.url or "").lower()
            if "serversupply.com/memory" in url:
                target_page = page
                break

        if target_page is None:
            target_page = pages[0]

        page = target_page

        try:
            page.wait_for_load_state("domcontentloaded", timeout=15000)
        except Exception:
            pass

        try:
            page.wait_for_load_state("networkidle", timeout=5000)
        except Exception:
            pass

        page.wait_for_timeout(1500)

        js = r"""
        () => {
            function clean(t) {
                return (t || "").replace(/\s+/g, " ").trim();
            }

            function absUrl(base, href) {
                try {
                    return href ? new URL(href, base).href : "";
                } catch (e) {
                    return href || "";
                }
            }

            function isVisible(el) {
                if (!el) return false;
                const style = window.getComputedStyle(el);
                if (style.display === "none" || style.visibility === "hidden" || style.opacity === "0") {
                    return false;
                }
                const rect = el.getBoundingClientRect();
                return rect.width > 0 && rect.height > 0;
            }

            function textOf(el) {
                return clean(el ? (el.innerText || el.textContent || "") : "");
            }

            function priceTextFrom(node) {
                if (!node) return "";

                const clone = node.cloneNode(true);
                const oldPrices = clone.querySelectorAll(".wpcost");
                oldPrices.forEach(el => el.remove());

                const els = [clone, ...Array.from(clone.querySelectorAll("*"))];

                for (const el of els) {
                    const text = clean(el.innerText || el.textContent || "");
                    if (!text) continue;

                    if (/^\$\s*\d[\d,]*(?:\.\d{2})?$/.test(text)) {
                        return text;
                    }
                }

                return "";
            }

            function countVisiblePrices(node) {
                if (!node) return 0;
                let count = 0;
                const els = [node, ...Array.from(node.querySelectorAll("*"))];
                for (const el of els) {
                    if (!isVisible(el)) continue;
                    const t = textOf(el);
                    if (/^\$\s*\d[\d,]*(?:\.\d{2})?$/.test(t)) {
                        count += 1;
                    }
                }
                return count;
            }

            function getTitleAnchors(node) {
                return Array.from(node.querySelectorAll('a[href]'))
                    .filter(a => isVisible(a))
                    .map(a => {
                        const name = textOf(a);
                        const href = a.getAttribute("href") || "";
                        const rect = a.getBoundingClientRect();
                        return { a, name, href, rect };
                    })
                    .filter(x =>
                        x.name &&
                        x.name.length >= 10 &&
                        !/^\$\s*\d/.test(x.name) &&
                        !/^(first|prev|next|last)$/i.test(x.name) &&
                        !/^(apply|more)$/i.test(x.name) &&
                        !/by sub category|by price|by manufacturer|by condition/i.test(x.name)
                    );
            }

            function cardScore(node) {
                const rect = node.getBoundingClientRect();
                const prices = countVisiblePrices(node);
                const titles = getTitleAnchors(node);
                const imgs = Array.from(node.querySelectorAll("img")).filter(isVisible);

                let score = 0;

                if (rect.width >= 140 && rect.width <= 420) score += 3;
                if (rect.height >= 160 && rect.height <= 560) score += 3;
                if (prices === 1) score += 4;
                if (titles.length >= 1 && titles.length <= 3) score += 3;
                if (imgs.length >= 1 && imgs.length <= 3) score += 3;

                const txt = textOf(node);
                if (txt.length <= 320) score += 2;
                if (/^\$\s*\d/.test(txt)) score -= 2;
                if (/total number of products|by sub category|by manufacturer|by condition/i.test(txt)) score -= 10;

                return score;
            }

            function findBestCardFromImage(img) {
                let node = img;
                let best = null;
                let bestScore = -999;

                for (let i = 0; i < 8 && node; i++) {
                    const rect = node.getBoundingClientRect();
                    if (
                        rect.width >= 120 &&
                        rect.width <= 420 &&
                        rect.height >= 120 &&
                        rect.height <= 560
                    ) {
                        const score = cardScore(node);
                        if (score > bestScore) {
                            bestScore = score;
                            best = node;
                        }
                    }
                    node = node.parentElement;
                }

                return best;
            }

            function chooseBestTitle(card, imgRect) {
                const titles = getTitleAnchors(card);
                if (!titles.length) return null;

                titles.sort((x, y) => {
                    const dx = Math.abs(x.rect.top - imgRect.bottom) + Math.abs(x.rect.left - imgRect.left);
                    const dy = Math.abs(y.rect.top - imgRect.bottom) + Math.abs(y.rect.left - imgRect.left);
                    return dx - dy;
                });

                for (const t of titles) {
                    const full = absUrl(location.href, t.href).toLowerCase();
                    if (full.includes("/memory/") || full.endsWith(".htm")) {
                        return {
                            name: t.name,
                            product_url: absUrl(location.href, t.href),
                            rect: t.rect
                        };
                    }
                }

                const first = titles[0];
                return {
                    name: first.name,
                    product_url: absUrl(location.href, first.href),
                    rect: first.rect
                };
            }

            const pageTitle = document.title || "";
            const pageUrl = location.href;
            const capturedAt = new Date().toISOString();

            const allImages = Array.from(document.querySelectorAll("img"))
                .filter(img => isVisible(img))
                .map(img => {
                    const rect = img.getBoundingClientRect();
                    const src =
                        img.currentSrc ||
                        img.getAttribute("src") ||
                        img.getAttribute("data-src") ||
                        img.getAttribute("data-original") ||
                        "";
                    return { img, rect, src };
                })
                .filter(x => x.src)
                .filter(x => x.rect.width >= 60 && x.rect.height >= 40)
                .filter(x => x.rect.width <= 320 && x.rect.height <= 240)
                .filter(x => x.rect.top > 80);

            const rows = [];
            const seen = new Set();

            for (let index = 0; index < allImages.length; index++) {
                const item = allImages[index];
                const card = findBestCardFromImage(item.img);
                if (!card) continue;

                const rect = card.getBoundingClientRect();

                const price = priceTextFrom(card);
                if (!price) continue;

                const titleInfo = chooseBestTitle(card, item.rect);
                if (!titleInfo || !titleInfo.name || !titleInfo.product_url) continue;

                const key = titleInfo.product_url;
                if (seen.has(key)) continue;
                seen.add(key);

                const shotId = "oai-shot-" + index + "-" + Math.random().toString(36).slice(2, 10);
                item.img.setAttribute("data-oai-shot-id", shotId);

                rows.push({
                    captured_at: capturedAt,
                    page_title: pageTitle,
                    page_url: pageUrl,
                    name: titleInfo.name,
                    price: price,
                    product_url: titleInfo.product_url,
                    screenshot_id: shotId,
                    _top: rect.top,
                    _left: rect.left
                });
            }

            rows.sort((a, b) => {
                if (Math.abs(a._top - b._top) > 20) {
                    return a._top - b._top;
                }
                return a._left - b._left;
            });

            const finalRows = rows
                .filter(r => r.name && r.price && r.product_url)
                .slice(0, 20)
                .map(r => ({
                    captured_at: r.captured_at,
                    page_title: r.page_title,
                    page_url: r.page_url,
                    name: r.name,
                    price: r.price,
                    product_url: r.product_url,
                    screenshot_id: r.screenshot_id
                }));

            return {
                page_title: pageTitle,
                page_url: pageUrl,
                count: finalRows.length,
                rows: finalRows,
                debug: {
                    total_imgs: allImages.length
                }
            };
        }
        """

        try:
            result = page.evaluate(js)
        except Exception as e:
            raise RuntimeError(f"Connected to page, but JS extraction failed: {e}")

        rows = result.get("rows", [])

        for row in rows:
            screenshot_id = row.get("screenshot_id", "")
            image_name = ""
            if screenshot_id:
                try:
                    image_name = capture_product_image_from_view(page, screenshot_id)
                except Exception:
                    image_name = ""
            row["image_name"] = image_name
            row.pop("screenshot_id", None)

        return result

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


class ScraperApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("860x580")

        self.settings = load_settings()

        self.cdp_var = tk.StringVar(value=self.settings["cdp_url"])
        self.output_var = tk.StringVar(value=self.settings["output_file"])
        self.sheet_var = tk.StringVar(value=self.settings["sheet_name"])

        self.build_ui()

    def build_ui(self):
        pad = {"padx": 8, "pady": 6}

        frm = ttk.Frame(self.root)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text="CDP URL").grid(row=0, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.cdp_var, width=72).grid(row=0, column=1, sticky="we", **pad)

        ttk.Label(frm, text="Excel file").grid(row=1, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.output_var, width=72).grid(row=1, column=1, sticky="we", **pad)
        ttk.Button(frm, text="Browse", command=self.pick_output).grid(row=1, column=2, sticky="we", **pad)

        ttk.Label(frm, text="Sheet name").grid(row=2, column=0, sticky="w", **pad)
        ttk.Entry(frm, textvariable=self.sheet_var, width=25).grid(row=2, column=1, sticky="w", **pad)

        ttk.Separator(frm, orient="horizontal").grid(
            row=3, column=0, columnspan=3, sticky="ew", padx=8, pady=10
        )

        btns = ttk.Frame(frm)
        btns.grid(row=4, column=0, columnspan=3, sticky="we", padx=8, pady=6)

        ttk.Button(btns, text="Save Settings", command=self.save_current_settings).pack(side="left", padx=4)
        ttk.Button(btns, text="Test Chrome Connection", command=self.test_connection_thread).pack(side="left", padx=4)
        ttk.Button(btns, text="Scrape Current Tab", command=self.scrape_thread).pack(side="left", padx=4)

        info = (
            "Open ServerSupply manually in Chrome, pass verification yourself, "
            "go to the page you want, then click Scrape Current Tab."
        )
        ttk.Label(frm, text=info, justify="left").grid(
            row=5, column=0, columnspan=3, sticky="w", padx=8, pady=6
        )

        self.status = tk.Text(frm, height=22, wrap="word")
        self.status.grid(row=6, column=0, columnspan=3, sticky="nsew", padx=8, pady=8)

        frm.columnconfigure(1, weight=1)
        frm.rowconfigure(6, weight=1)

        self.log("Ready.")

    def pick_output(self):
        path = filedialog.asksaveasfilename(
            title="Choose Excel file",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")]
        )
        if path:
            self.output_var.set(path)

    def log(self, text):
        self.status.insert("end", text + "\n")
        self.status.see("end")

    def save_current_settings(self):
        data = {
            "cdp_url": self.cdp_var.get().strip(),
            "output_file": self.output_var.get().strip(),
            "sheet_name": self.sheet_var.get().strip() or "data",
        }
        save_settings(data)
        self.log("Settings saved.")

    def test_connection_thread(self):
        t = threading.Thread(target=self.test_connection_now, daemon=True)
        t.start()

    def scrape_thread(self):
        t = threading.Thread(target=self.scrape_now, daemon=True)
        t.start()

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

            self.log("Connecting to Chrome and scraping current tab...")
            result = scrape_current_page(cdp_url)

            rows = result.get("rows", [])
            debug = result.get("debug", {})
            self.log(f"Detected product rows on page: {len(rows)}")
            self.log(f"Page title: {result.get('page_title', '')}")
            self.log(f"Page URL:   {result.get('page_url', '')}")
            if debug:
                self.log(f"Debug: {debug}")

            if rows:
                self.log("Preview:")
                for idx, row in enumerate(rows[:5], start=1):
                    self.log(f"{idx}. {row['name']} | {row['price']} | {row.get('image_name', '')}")

            if not rows:
                self.log("No product rows found on this page.")
                self.log("-" * 60)
                return

            added = append_rows(output_file, sheet_name, rows)
            self.log(f"Rows written to Excel: {added}")
            self.log(f"Excel file: {output_file}")
            self.log(f"Image folder: {os.path.abspath(IMAGE_DIR)}")
            self.log("-" * 60)

        except Exception as e:
            self.log(f"SCRAPE ERROR: {e}")
            messagebox.showerror(APP_TITLE, str(e))


if __name__ == "__main__":
    root = tk.Tk()
    app = ScraperApp(root)
    root.mainloop()