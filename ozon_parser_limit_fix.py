import os
import sys
import time
import json
import warnings
import logging
import asyncio
import aiohttp
from datetime import datetime
from selenium import webdriver
from selenium_stealth import stealth
from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font, PatternFill
from tqdm import tqdm

# --- Полное подавление вывода DevTools и absl ---
os.environ["TF_CPP_MIN_LOG_LEVEL"] = "3"
logging.getLogger('tensorflow').setLevel(logging.FATAL)
logging.getLogger('absl').setLevel(logging.FATAL)

# Перенаправляем stderr, но фильтруем нужное
def stderr_filter_write(data):
    if (
        "DevTools listening" in data
        or "WARNING: All log messages before absl::InitializeLog() is called are written to STDERR I0000 00:00:1754932702.720685    8448 voice_transcription.cc:58] Registering VoiceTranscriptionCapability" in data
        or "Registering VoiceTranscriptionCapability" in data
    ):
        return  # пропускаем этот мусор
    sys.__stderr__.write(data)

class StderrFilter:
    def write(self, data):
        stderr_filter_write(data)
    def flush(self):
        pass

sys.stderr = StderrFilter()

# --- Конфиг ---
SEARCH_LIST = ["Netis+NX10"]
RESULTS_XLSX = f"results_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx"
RESULTS_JSON = "results.json"
API_TIMEOUT = 10
MAX_CONCURRENCY = 15
MAX_PRODUCTS = 50
SCROLL_PAUSE = 0.3

warnings.filterwarnings("ignore")
logging.basicConfig(level=logging.INFO, format="%(message)s")

# --- Здесь далее идёт код класса OzonParser без изменений от предыдущей версии ---


class OzonParser:
    def __init__(self):
        self.driver = self.init_webdriver()
        self.session_headers = {}
        self.session_cookies = {}

    @staticmethod
    def init_webdriver():
        options = webdriver.ChromeOptions()
        options.add_argument("--headless=new")
        options.add_argument("--log-level=3")
        options.add_experimental_option('excludeSwitches', ['enable-logging'])
        options.add_experimental_option('excludeSwitches', ['enable-automation'])
        options.add_argument("--disable-blink-features=AutomationControlled")
        options.add_argument("--disable-gpu")
        options.add_argument("--window-size=1920,1080")
        driver = webdriver.Chrome(options=options)
        stealth(driver,
                languages=["en-US", "en"],
                vendor="Google Inc.",
                platform="Win32",
                webgl_vendor="Intel Inc.",
                renderer="Intel Iris OpenGL Engine",
                fix_hairline=True)
        return driver

    def update_session_cookies(self):
        cookies = {c['name']: c['value'] for c in self.driver.get_cookies()}
        headers = {
            "User-Agent": self.driver.execute_script("return navigator.userAgent;"),
            "Accept": "application/json, text/plain, */*",
            "Accept-Language": "ru,en;q=0.9",
            "Connection": "keep-alive"
        }
        self.session_headers = headers
        self.session_cookies = cookies

    @staticmethod
    def save_results_json(new_data):
        if os.path.exists(RESULTS_JSON):
            try:
                with open(RESULTS_JSON, "r", encoding="utf-8") as f:
                    all_data = json.load(f)
            except json.JSONDecodeError:
                all_data = {}
        else:
            all_data = {}
        all_data.update(new_data)
        with open(RESULTS_JSON, "w", encoding="utf-8") as f:
            json.dump(all_data, f, ensure_ascii=False, indent=2)
        logging.info(f"[INFO] Результаты сохранены в {RESULTS_JSON}")

    @staticmethod
    def adjust_xlsx_format(ws):
        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
            max_length = max((len(str(cell.value)) for cell in col if cell.value), default=0)
            ws.column_dimensions[col_letter].width = 60 if col_letter == "D" else min(max_length + 2, 50)
        header_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.auto_filter.ref = ws.dimensions

    @staticmethod
    def save_results_xlsx(data_dict):
        headers = ["ID", "Короткое название", "Полное название", "Описание", "URL", "Рейтинг",
                   "Кол-во отзывов", "Цена", "Ссылка на изображение"]
        if os.path.exists(RESULTS_XLSX):
            wb = load_workbook(RESULTS_XLSX)
            ws = wb.active
        else:
            wb = Workbook()
            ws = wb.active
            ws.append(headers)
        for pid, pdata in data_dict.items():
            ws.append([
                pid,
                pdata.get("short_name", ""),
                pdata.get("full_name", ""),
                pdata.get("description", ""),
                pdata.get("url", ""),
                pdata.get("rating", ""),
                pdata.get("rating_counter", ""),
                pdata.get("price", ""),
                pdata.get("image_url", "")
            ])
        OzonParser.adjust_xlsx_format(ws)
        wb.save(RESULTS_XLSX)
        logging.info(f"[INFO] Результаты сохранены в {RESULTS_XLSX}")

    @staticmethod
    def extract_short_name(link):
        selectors = ["span.tsBody500Medium", "span.tile-title", "h3", "h4", ".name", "[data-test-id='tile-name']"]
        for sel in selectors:
            el = link.select_one(sel)
            if el and el.get_text(strip=True):
                return el.get_text(strip=True)
        parent = link.parent
        for _ in range(3):
            if not parent:
                break
            for sel in selectors:
                el = parent.select_one(sel)
                if el and el.get_text(strip=True):
                    return el.get_text(strip=True)
            parent = parent.parent
        img = link.find("img")
        if img:
            for attr in ("alt", "title"):
                if img.get(attr):
                    return img.get(attr).strip()
        text = link.get_text(" ", strip=True)
        return text[:200] if text else "Без названия"

    async def fetch_product_info(self, session, product_url):
        try:
            api_url = f"https://www.ozon.ru/api/composer-api.bx/page/json/v2?url={product_url}"
            async with session.get(api_url, timeout=API_TIMEOUT) as resp:
                if resp.status != 200:
                    return None
                json_data = await resp.json()
                full_name = json_data.get("seo", {}).get("title")
                if json_data.get("layout", [{}])[0].get("component") == "userAdultModal":
                    return {"full_name": full_name, "description": "Товар для лиц старше 18 лет"}
                script_raw = json_data.get("seo", {}).get("script", [{}])[0].get("innerHTML", "{}")
                try:
                    script_data = json.loads(script_raw)
                except:
                    script_data = {}
                offers = script_data.get("offers", {})
                price = f"{offers['price']} {offers['priceCurrency']}" if offers.get("price") and offers.get("priceCurrency") else None
                aggregate_rating = script_data.get("aggregateRating", {})
                return {
                    "product_id": script_data.get("sku"),
                    "full_name": full_name,
                    "description": script_data.get("description"),
                    "price": price,
                    "rating": aggregate_rating.get("ratingValue"),
                    "rating_counter": aggregate_rating.get("reviewCount"),
                    "image_url": script_data.get("image")
                }
        except:
            return None

    async def get_cards_from_urls_async(self, urls_map):
        cards = {}
        connector = aiohttp.TCPConnector(limit=MAX_CONCURRENCY)
        async with aiohttp.ClientSession(headers=self.session_headers, cookies=self.session_cookies, connector=connector) as session:
            async def fetch_with_name(href, short_name):
                pdata = await self.fetch_product_info(session, href)
                return href, short_name, pdata
            tasks = [fetch_with_name(href, short_name) for href, short_name in urls_map.items()]
            for coro in tqdm(asyncio.as_completed(tasks), total=len(tasks), desc="Загрузка карточек", unit="шт"):
                href, short_name, pdata = await coro
                if pdata and pdata.get("product_id"):
                    pid = pdata["product_id"]
                    if pid not in cards:
                        cards[pid] = {
                            "short_name": short_name,
                            "full_name": pdata.get("full_name"),
                            "description": pdata.get("description"),
                            "url": "https://ozon.ru" + href if href.startswith("/") else href,
                            "rating": pdata.get("rating"),
                            "rating_counter": pdata.get("rating_counter"),
                            "price": pdata.get("price"),
                            "image_url": pdata.get("image_url")
                        }
        return cards

    def get_searchpage_cards(self, url):
        self.driver.get(url)
        time.sleep(2)
        all_links = {}
        last_count = -1
        scroll_attempts = 0
        max_scroll_attempts = 30
        total_target = MAX_PRODUCTS if MAX_PRODUCTS else None
        with tqdm(total=total_target, desc="Сбор ссылок", unit="товар") as pbar:
            while scroll_attempts < max_scroll_attempts:
                self.driver.execute_script('window.scrollBy(0, 500)')
                time.sleep(SCROLL_PAUSE)
                soup = BeautifulSoup(self.driver.page_source, "html.parser")
                for a in soup.select("a[href*='/product/']"):
                    href = a.get("href")
                    if not href:
                        continue
                    if href not in all_links:
                        short_name = self.extract_short_name(a)
                        all_links[href] = short_name
                        pbar.update(1)
                        if MAX_PRODUCTS and len(all_links) >= MAX_PRODUCTS:
                            return asyncio.run(self.get_cards_from_urls_async(all_links))
                if len(all_links) == last_count:
                    scroll_attempts += 1
                else:
                    scroll_attempts = 0
                    last_count = len(all_links)
        logging.info(f"[INFO] Собрано {len(all_links)} уникальных ссылок на товары")
        return asyncio.run(self.get_cards_from_urls_async(all_links))

    def run(self):
        self.driver.get("https://www.ozon.ru")
        time.sleep(3)
        self.update_session_cookies()
        for search_tag in SEARCH_LIST:
            url_search = f"https://www.ozon.ru/search/?text={search_tag}&from_global=true"
            try:
                search_cards = self.get_searchpage_cards(url_search)
                logging.info(f"[INFO] Нашёл {len(search_cards)} товаров по запросу {search_tag}")
                self.save_results_json(search_cards)
                self.save_results_xlsx(search_cards)
            except Exception as e:
                logging.error(f"Ошибка на запросе {search_tag}: {e}")
        self.driver.quit()

if __name__ == "__main__":
    parser = OzonParser()
    parser.run()
