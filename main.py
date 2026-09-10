import asyncio
import base64
import io
import logging
import random
import re
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox
from urllib.parse import quote_plus, urljoin, urlparse

import customtkinter as ctk
import pandas as pd
from PIL import Image
from playwright.async_api import BrowserContext, Page, async_playwright

# Проверка наличия библиотеки OCR
try:
    import pytesseract
    HAS_PYTESSERACT = True
except ImportError:
    HAS_PYTESSERACT = False

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

BASE_URL = "https://www.avito.ru"
CDP_URL = "http://127.0.0.1:9222"
CHROME_PROFILE_DIR = Path("avito_browser_profile")

CITY_SLUGS = {
    "москва": "moskva",
    "спб": "sankt-peterburg",
    "санкт-петербург": "sankt-peterburg",
    "питер": "sankt-peterburg",
    "нижний новгород": "nizhniy_novgorod",
    "ростов-на-дону": "rostov-na-donu",
    "набережные челны": "naberezhnye_chelny",
    "великий новгород": "velikiy_novgorod",
    "вся россия": "all",
    "россия": "all",
    "все": "all",
}

def slugify_city(city_raw: str | None) -> str:
    if not city_raw or not city_raw.strip():
        return "all"
    city = city_raw.strip().lower()
    if city in CITY_SLUGS:
        return CITY_SLUGS[city]
    
    translit_map = {
        'а': 'a', 'б': 'b', 'в': 'v', 'г': 'g', 'д': 'd', 'е': 'e', 'ё': 'e',
        'ж': 'zh', 'з': 'z', 'и': 'i', 'й': 'y', 'к': 'k', 'л': 'l', 'м': 'm',
        'н': 'n', 'о': 'o', 'п': 'p', 'р': 'r', 'с': 's', 'т': 't', 'у': 'u',
        'ф': 'f', 'х': 'h', 'ц': 'ts', 'ч': 'ch', 'ш': 'sh', 'щ': 'sch',
        'ъ': '', 'ы': 'y', 'ь': '', 'э': 'e', 'ю': 'yu', 'я': 'ya'
    }
    res = [translit_map.get(char, char) if char.isalnum() else '_' for char in city]
    slug = re.sub(r'_+', '_', "".join(res)).strip('_')
    return slug if slug else "all"

def canonicalize_url(url: str) -> str | None:
    if not url:
        return None
    full_url = urljoin(BASE_URL, url)
    parsed = urlparse(full_url)
    clean_path = parsed.path.split('#')[0]
    if "/vakansii/" in clean_path or "_" in clean_path:
        return f"{parsed.scheme}://{parsed.netloc}{clean_path}"
    return None

def ocr_from_base64(b64_data: str) -> str:
    """Декодирование и распознавание текста телефона из PNG Base64."""
    if not HAS_PYTESSERACT:
        return ""
    try:
        if "," in b64_data:
            b64_data = b64_data.split(",")[1]
        img_bytes = base64.b64decode(b64_data)
        img = Image.open(io.BytesIO(img_bytes))

        # Считываем текст с картинки
        text = pytesseract.image_to_string(img, config='--psm 6 -c psm=6')
        
        match = re.search(r'(?:\+7|8)[\s\(\)\-]*\d{3}[\s\(\)\-]*\d{3}[\s\(\)\-]*\d{2}[\s\(\)\-]*\d{2}', text)
        if match:
            return match.group(0).strip()

        digits = re.sub(r'\D', '', text)
        if len(digits) >= 10:
            return f"+7 {digits[-10:-7]} {digits[-7:-4]}-{digits[-4:-2]}-{digits[-2:]}"
    except Exception:
        pass
    return ""


class TextHandler(logging.Handler):
    def __init__(self, text_widget):
        super().__init__()
        self.text_widget = text_widget

    def emit(self, record):
        msg = self.format(record)
        def append():
            self.text_widget.configure(state="normal")
            self.text_widget.insert(tk.END, msg + "\n")
            self.text_widget.see(tk.END)
            self.text_widget.configure(state="disabled")
        self.text_widget.after(0, append)


class AvitoApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Парсер вакансий Avito v2.1")
        self.geometry("920x700")

        self.is_running = False
        self.pause_event = asyncio.Event()
        self.pause_event.set()

        self._build_ui()
        self._setup_logging()

    def _build_ui(self):
        params_frame = ctk.CTkFrame(self)
        params_frame.pack(fill="x", padx=15, pady=10)

        ctk.CTkLabel(params_frame, text="Запрос / Должность:").grid(row=0, column=0, padx=10, pady=8, sticky="w")
        self.query_entry = ctk.CTkEntry(params_frame, placeholder_text="например: Водитель", width=220)
        self.query_entry.grid(row=0, column=1, padx=10, pady=8)

        ctk.CTkLabel(params_frame, text="Город:").grid(row=0, column=2, padx=10, pady=8, sticky="w")
        self.city_entry = ctk.CTkEntry(params_frame, placeholder_text="Москва, Санкт-Петербург", width=200)
        self.city_entry.grid(row=0, column=3, padx=10, pady=8)

        ctk.CTkLabel(params_frame, text="Лимит объявлений:").grid(row=1, column=0, padx=10, pady=8, sticky="w")
        self.limit_entry = ctk.CTkEntry(params_frame, width=220)
        self.limit_entry.insert(0, "30")
        self.limit_entry.grid(row=1, column=1, padx=10, pady=8)

        ctrl_frame = ctk.CTkFrame(self)
        ctrl_frame.pack(fill="x", padx=15, pady=5)

        self.start_btn = ctk.CTkButton(ctrl_frame, text="▶ Начать сбор", command=self.start_parsing, fg_color="green", hover_color="darkgreen")
        self.start_btn.pack(side="left", padx=10, pady=10)

        self.resume_btn = ctk.CTkButton(ctrl_frame, text="⏸ Пропустить капчу / Продолжить", command=self.resume_parsing, state="disabled", fg_color="orange")
        self.resume_btn.pack(side="left", padx=10, pady=10)

        self.progress_bar = ctk.CTkProgressBar(ctrl_frame)
        self.progress_bar.pack(side="right", fill="x", expand=True, padx=15, pady=10)
        self.progress_bar.set(0)

        self.status_label = ctk.CTkLabel(self, text="Статус: Готов к работе", font=("Arial", 13, "bold"))
        self.status_label.pack(anchor="w", padx=20, pady=2)

        log_frame = ctk.CTkFrame(self)
        log_frame.pack(fill="both", expand=True, padx=15, pady=10)

        ctk.CTkLabel(log_frame, text="Логи работы:").pack(anchor="w", padx=10, pady=5)
        self.log_text = ctk.CTkTextbox(log_frame, state="disabled", font=("Consolas", 12))
        self.log_text.pack(fill="both", expand=True, padx=10, pady=5)

    def _setup_logging(self):
        self.logger = logging.getLogger("AvitoGUI")
        self.logger.setLevel(logging.INFO)
        handler = TextHandler(self.log_text)
        handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s", "%H:%M:%S"))
        self.logger.addHandler(handler)

    def start_parsing(self):
        query = self.query_entry.get().strip()
        if not query:
            messagebox.showwarning("Внимание", "Введите поисковый запрос!")
            return

        city = self.city_entry.get().strip()
        try:
            limit = int(self.limit_entry.get().strip())
        except ValueError:
            messagebox.showwarning("Внимание", "Лимит объявлений должен быть числом!")
            return

        self.start_btn.configure(state="disabled")
        self.is_running = True
        self.progress_bar.set(0)
        self.status_label.configure(text="Статус: Выполняется сбор...", text_color="cyan")

        threading.Thread(target=self._run_async_loop, args=(query, city, limit), daemon=True).start()

    def resume_parsing(self):
        self.logger.info("Возобновление работы...")
        self.resume_btn.configure(state="disabled")
        self.status_label.configure(text="Статус: Выполняется сбор...", text_color="cyan")
        self.pause_event.set()

    def request_manual_action(self, reason: str):
        self.pause_event.clear()
        self.status_label.configure(text=f"⚠️ ТРЕБУЕТСЯ ДЕЙСТВИЕ: {reason}", text_color="yellow")
        self.logger.warning("⚠️ ВНИМАНИЕ: %s! Нажмите 'Пропустить капчу / Продолжить' после решения.", reason)
        self.resume_btn.configure(state="normal")

    def _run_async_loop(self, query, city, limit):
        loop = asyncio.new_event_loop()
        asyncio.set_event_loop(loop)
        loop.run_until_complete(self._parse_process(query, city, limit))
        loop.close()

    def _get_chrome_path(self) -> str | None:
        if sys.platform == "darwin":
            paths = [
                "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
                str(Path.home() / "Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
            ]
        elif sys.platform.startswith("win"):
            local_app_data = Path.home() / "AppData" / "Local"
            program_files = Path("C:/Program Files")
            program_files_x86 = Path("C:/Program Files (x86)")
            paths = [
                str(program_files / "Google/Chrome/Application/chrome.exe"),
                str(program_files_x86 / "Google/Chrome/Application/chrome.exe"),
                str(local_app_data / "Google/Chrome/Application/chrome.exe"),
            ]
        else:
            paths = [
                "/usr/bin/google-chrome",
                "/usr/bin/google-chrome-stable",
                "/usr/bin/chromium",
                "/usr/bin/chromium-browser",
            ]

        for path in paths:
            if Path(path).exists():
                return path
        return None

    async def _connect_or_start_chrome(self, playwright):
        try:
            self.logger.info("Подключение к Chrome...")
            return await playwright.chromium.connect_over_cdp(CDP_URL)
        except Exception:
            pass

        chrome_path = self._get_chrome_path()
        if not chrome_path:
            raise RuntimeError("Google Chrome не найден. Установите Chrome и запустите программу снова.")

        CHROME_PROFILE_DIR.mkdir(exist_ok=True)
        self.logger.info("Chrome не был запущен. Запускаем браузер автоматически...")
        subprocess.Popen(
            [
                chrome_path,
                "--remote-debugging-port=9222",
                f"--user-data-dir={CHROME_PROFILE_DIR.resolve()}",
                "--no-first-run",
                "--no-default-browser-check",
            ],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )

        for _ in range(20):
            await asyncio.sleep(0.5)
            try:
                return await playwright.chromium.connect_over_cdp(CDP_URL)
            except Exception:
                continue

        raise RuntimeError("Chrome запустился, но подключиться к нему не удалось. Закройте Chrome и попробуйте снова.")

    async def _parse_process(self, query, city, limit):
        city_slug = slugify_city(city)
        output_file = Path("vacancies.xlsx")

        async with async_playwright() as p:
            try:
                browser = await self._connect_or_start_chrome(p)
            except Exception as e:
                self.logger.error(" Ошибка подключения к Chrome: %s", e)
                self.after(0, self._on_finish, False)
                return

            context = browser.contexts[0] if browser.contexts else await browser.new_context()
            page = context.pages[0] if context.pages else await context.new_page()

            links = await self._collect_links(page, query, city_slug, limit)
            self.logger.info("Собрано %d ссылок. Начинаем детальную обработку...", len(links))

            results = []
            total = len(links)

            for idx, link in enumerate(links, 1):
                if not self.pause_event.is_set():
                    await self.pause_event.wait()

                self.logger.info("[%d/%d] Чтение: %s", idx, total, link)
                data = await self._parse_single_vacancy(page, link, query, city)
                results.append(data)

                self.after(0, lambda progress=idx/total: self.progress_bar.set(progress))
                await asyncio.sleep(random.uniform(2.0, 3.5))

            if results:
                df = pd.DataFrame(results)
                with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                    df.to_excel(writer, index=False, sheet_name='Вакансии')
                    ws = writer.sheets['Вакансии']
                    for col in ws.columns:
                        max_len = max(len(str(cell.value or '')) for cell in col)
                        col_letter = col[0].column_letter
                        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 50)
                self.logger.info("Сохранено %d вакансий в файл: %s", len(results), output_file.resolve())
            
            self.after(0, self._on_finish, True)

    async def _check_captcha(self, page: Page):
        content = await page.content()
        if "Подтвердите, что вы не робот" in content or "firewall" in content.lower() or "captcha" in page.url.lower():
            self.request_manual_action("Пройдите капчу в Chrome")
            await self.pause_event.wait()

    async def _collect_links(self, page: Page, query: str, city_slug: str, limit: int) -> list[str]:
        links = []
        seen = set()
        current_page = 1

        while len(links) < limit:
            encoded_query = quote_plus(query)
            url = f"{BASE_URL}/{city_slug}/vakansii?q={encoded_query}" if current_page == 1 else f"{BASE_URL}/{city_slug}/vakansii?q={encoded_query}&p={current_page}"
            
            await page.goto(url, wait_until="domcontentloaded", timeout=30000)
            await self._check_captcha(page)

            for _ in range(3):
                await page.evaluate("window.scrollBy(0, 500)")
                await asyncio.sleep(0.3)

            items = await page.locator('a[data-marker="item-title"]').all()
            if not items:
                items = await page.locator('div[data-marker="item"] a[href*="/vakansii/"]').all()

            if not items:
                break

            added = 0
            for item in items:
                href = await item.get_attribute("href")
                clean = canonicalize_url(href)
                if clean and clean not in seen:
                    seen.add(clean)
                    links.append(clean)
                    added += 1
                    if len(links) >= limit:
                        break

            if added == 0:
                break

            current_page += 1
            await asyncio.sleep(1.5)

        return links

    async def _extract_phone(self, page: Page) -> str:
        """Извлечение номера телефона с поддержкой Base64-картинок (OCR)."""
        try:
            phone_btn = page.locator('button[data-marker="item-phone-button/sub-page"], button[data-marker="item-phone-button/card"], [data-marker="item-phone-button"]')
            
            if await phone_btn.count() == 0:
                return "Только чат"

            await phone_btn.first.click(force=True)
            await asyncio.sleep(2.5)

            # 1. Поиск Base64 картинки телефона внутри модального окна
            img_elem = page.locator('[data-marker="phone-popup/phone-image"]')
            if await img_elem.count() > 0:
                src = await img_elem.first.get_attribute("src") or ""
                if "data:image" in src:
                    phone_from_img = ocr_from_base64(src)
                    if phone_from_img:
                        return phone_from_img

            # 2. Поиск по тексту модального окна (если выведен текстом)
            modal_elem = page.locator('[data-marker="phone-popup"], div[class*="popup"], div[class*="modal"]')
            if await modal_elem.count() > 0:
                modal_text = await modal_elem.first.inner_text()
                match = re.search(r'(?:\+7|8)[\s\(\)\-]*\d{3}[\s\(\)\-]*\d{3}[\s\(\)\-]*\d{2}[\s\(\)\-]*\d{2}', modal_text)
                if match:
                    return match.group(0).strip()

            # 3. Ссылка tel:
            tel_link = page.locator('a[href^="tel:"]')
            if await tel_link.count() > 0:
                href = await tel_link.first.get_attribute("href") or ""
                phone = href.replace("tel:", "").strip()
                if phone:
                    return phone

        except Exception as e:
            self.logger.debug("Ошибка чтения телефона: %s", e)

        return "Не раскрыт (требуется OCR)"

    async def _parse_single_vacancy(self, page: Page, url: str, query: str, city: str) -> dict:
        data = {
            "Запрос": query,
            "Город": city if city.strip() else "Вся Россия",
            "Заголовок": "—",
            "Компания": "—",
            "Зарплата": "—",
            "Телефон": "—",
            "Дата публикации": "—",
            "Адрес": "—",
            "Ссылка": url
        }

        try:
            await page.goto(url, wait_until="domcontentloaded", timeout=25000)
            await self._check_captcha(page)

            # Заголовок
            title = page.locator('h1[data-marker="item-view/title-info"], h1')
            if await title.count() > 0:
                data["Заголовок"] = (await title.first.inner_text()).strip()

            # Зарплата
            salary = page.locator('[data-marker="item-view/item-price"], span[itemprop="price"]')
            if await salary.count() > 0:
                data["Зарплата"] = (await salary.first.inner_text()).replace('\xa0', ' ').strip()

            # Компания
            company = page.locator('[data-marker="seller-info/name"], [data-marker="item-view/seller-info"]')
            if await company.count() > 0:
                data["Компания"] = (await company.first.inner_text()).strip().split('\n')[0]

            # Дата
            date_elem = page.locator('[data-marker="item-view/item-date"]')
            if await date_elem.count() > 0:
                data["Дата публикации"] = (await date_elem.first.inner_text()).strip()

            # Телефон
            data["Телефон"] = await self._extract_phone(page)

        except Exception as e:
            self.logger.error("Ошибка парсинга %s: %s", url, e)

        return data

    def _on_finish(self, success: bool):
        self.is_running = False
        self.start_btn.configure(state="normal")
        if success:
            self.status_label.configure(text="Статус: Сбор успешно завершен!", text_color="lightgreen")
            messagebox.showinfo("Успех", "Сбор завершен!\nРезультат сохранен в vacancies.xlsx")
        else:
            self.status_label.configure(text="Статус: ❌ Ошибка выполнения", text_color="red")


if __name__ == "__main__":
    app = AvitoApp()
    app.mainloop()
