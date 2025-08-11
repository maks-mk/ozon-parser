import time
import json
import os
import warnings
import logging
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium_stealth import stealth
from bs4 import BeautifulSoup
from curl_cffi import requests
from openpyxl import Workbook, load_workbook

# Отключаем лишние предупреждения
warnings.filterwarnings("ignore", message="`secure` changed to True")
warnings.filterwarnings("ignore", category=UserWarning)

# --- Конфиг ---
SEARCH_LIST = ["Netis+NX10"]
RESULTS_XLSX = f"results_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx"
RESULTS_JSON = "results.json"
SCROLL_DEEP = 20
API_TIMEOUT = 10

# --- Логирование ---
logging.basicConfig(
    level=logging.INFO,
    format="%(message)s"
)

class OzonParser:
    def __init__(self):
        self.driver = self.init_webdriver()
        self.session = requests.Session()

    @staticmethod
    def init_webdriver():
        options = webdriver.ChromeOptions()
        options.add_argument("--headless=new")  # скрытый режим (новая версия headless)
        options.add_argument("--log-level=3")   # тихий режим — минимальные логи
        options.add_experimental_option('excludeSwitches', ['enable-logging'])
        options.add_argument("--disable-gpu")   # рекомендуется для headless
        options.add_argument("--window-size=1920,1080")  # чтобы страница грузилась в нормальной ширине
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
        self.session.headers.update(headers)
        self.session.cookies.update(cookies)

    def scrolldown(self, deep):
        for _ in range(deep):
            self.driver.execute_script('window.scrollBy(0, 500)')
            time.sleep(0.1)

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
        wb.save(RESULTS_XLSX)
        logging.info(f"[INFO] Результаты сохранены в {RESULTS_XLSX}")

    def get_product_info(self, product_url):
        try:
            api_url = f"https://www.ozon.ru/api/composer-api.bx/page/json/v2?url={product_url}"
            raw_data = self.session.get(api_url, timeout=API_TIMEOUT)
            if raw_data.status_code != 200:
                logging.warning(f"[WARN] API {product_url} вернул {raw_data.status_code}")
                return None
            json_data = raw_data.json()
            full_name = json_data.get("seo", {}).get("title")
            if json_data.get("layout", [{}])[0].get("component") == "userAdultModal":
                return {
                    "full_name": full_name,
                    "description": "Товар для лиц старше 18 лет"
                }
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
        except Exception as e:
            logging.error(f"Ошибка при получении информации о товаре {product_url}: {e}")
            return None

    def get_cards_from_soup(self, soup):
        def extract_short_name(link):
            selectors = [
                "span.tsBody500Medium",
                "span.tile-title",
                "h3",
                "h4",
                ".name",
                "[data-test-id='tile-name']"
            ]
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

        product_links = soup.select("a[href*='/product/']")
        cards = {}
        for link in product_links:
            try:
                card_url = link.get("href")
                if not card_url:
                    continue
                card_name = extract_short_name(link)
                product_info = self.get_product_info(card_url)
                if not product_info or not product_info.get("product_id"):
                    continue
                pid = product_info["product_id"]
                if pid in cards:
                    continue
                cards[pid] = {
                    "short_name": card_name,
                    "full_name": product_info.get("full_name"),
                    "description": product_info.get("description"),
                    "url": "https://ozon.ru" + card_url,
                    "rating": product_info.get("rating"),
                    "rating_counter": product_info.get("rating_counter"),
                    "price": product_info.get("price"),
                    "image_url": product_info.get("image_url")
                }
                logging.info(f"{pid} - DONE")
            except Exception as e:
                logging.error(f"Ошибка парсинга карточки: {e}")
        return cards

    def get_searchpage_cards(self, url):
        self.driver.get(url)
        time.sleep(2)
        self.scrolldown(SCROLL_DEEP)
        try:
            WebDriverWait(self.driver, 5).until(
                EC.presence_of_all_elements_located((By.CSS_SELECTOR, "a[href*='/product/']"))
            )
        except:
            pass
        soup = BeautifulSoup(self.driver.page_source, "html.parser")
        if not soup.select("a[href*='/product/']"):
            logging.error("Не найдено ни одной карточки в поиске")
            return {}
        return self.get_cards_from_soup(soup)

    def run(self):
        url_ozon = "https://www.ozon.ru"
        self.driver.get(url_ozon)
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
