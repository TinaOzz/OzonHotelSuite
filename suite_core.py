"""
suite_core.py
Объединённое ядро для OzonHotelSuite:
- Точный поиск и многофакторная верификация из HotelMatcherOzon (Mail.ru + Ozon Travel + DuckDuckGo + Yahoo, dHash/aHash/кропы/RGB, карта, адрес, unit_conflict).
- Сверка готовых пар и загрузка до 45 фото (отображение по 15 за раз с кнопкой «Смена»).
- Поддержка Google Таблиц (ссылка + диапазон строк «от — до») с извлечением ссылки, MID и Slug.
"""

import io
import os
import re
import json
import threading
import urllib.parse
from concurrent.futures import ThreadPoolExecutor

import openpyxl
import requests

from booking_core import (
    _clean_booking_url,
    extract_booking_by_external_id,
    extract_booking_page_details,
    search_booking_via_mailru,
)
from trip_core import (
    _build_trip_detail_url,
    extract_trip_page_details,
    search_trip_via_mailru,
)
from hotel_matcher_ozon import (
    BrowserOzonSearcher,
    MatchEngineOzon,
    OstrovokExtractor,
    OzonBlockedError,
    OzonCache,
    _dedup_hotel_images,
    _is_safe_public_url,
    compare_addresses,
    compare_names,
    compare_photo_sets,
    extract_cell_url,
    extract_house_numbers,
    haversine_distance_meters,
    logger,
    normalize_text,
    transliterate,
)

DISPLAY_PHOTOS = 15
FETCH_PHOTOS_LIMIT = 45


def find_chrome_path():
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/usr/bin/google-chrome",
    ]
    for p in candidates:
        if p and os.path.exists(p):
            return p
    return None


def extract_mid_and_slug(ostr_url="", mid_val="", slug_val=""):
    u = str(ostr_url or "").strip()
    mid = re.sub(r"\D", "", str(mid_val or ""))
    if not mid and u:
        m = re.search(r"(?:mid|hotel_id=)(\d{4,12})", u, re.I)
        if m:
            mid = m.group(1)

    slug = str(slug_val or "").strip()
    if not slug and u and "ostrovok.ru" in u.lower():
        try:
            path = urllib.parse.urlparse(u).path.strip("/")
            parts = [p for p in path.split("/") if p]
            # Формат Ostrovok: hotel / russia / city / mid1234567 / <slug>
            for i, seg in enumerate(parts):
                if re.fullmatch(r"mid\d+", seg, re.I):
                    if i + 1 < len(parts):
                        slug = parts[i + 1]
                    elif i > 0:
                        slug = parts[i - 1]
                    break
            if not slug and len(parts) >= 5 and parts[0] == "hotel":
                slug = parts[4]
        except Exception:
            pass

    if u and not u.startswith(("http://", "https://")) and "ostrovok.ru" in u.lower():
        u = "https://" + u.lstrip("/")

    if not u and mid:
        if slug:
            u = f"https://ostrovok.ru/hotel/russia/city/mid{mid}/{slug}/"
        else:
            u = f"https://ostrovok.ru/hotel/russia/city/mid{mid}/"
    elif u and mid and re.search(r"/mid/?$", u, re.I):
        base_mid = u.rstrip("/")
        u = f"{base_mid}{mid}/{slug}/" if slug else f"{base_mid}{mid}/"
    elif u and mid and slug and f"mid{mid}/" in u and not u.rstrip("/").endswith(slug):
        # Если ссылка вида .../mid12345/ без слага — добавим слаг для надёжного 200 OK
        if re.search(rf"mid{re.escape(mid)}/?$", u):
            u = f"https://ostrovok.ru/hotel/russia/city/mid{mid}/{slug}/"

    return u, mid, slug


def fetch_google_sheet_xlsx(sheet_url):
    """Скачивает Google Таблицу в формате .xlsx (сохраняет и текст, и гиперссылки)."""
    u = (sheet_url or "").strip()
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", u)
    if not m:
        raise ValueError("Некорректная ссылка на Google Таблицу. Нужна ссылка вида https://docs.google.com/spreadsheets/d/...")
    sheet_id = m.group(1)

    gid = None
    mg = re.search(r"[#&?]gid=(\d+)", u)
    if mg:
        gid = mg.group(1)

    export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    if gid:
        export_url += f"&gid={gid}"

    sess = requests.Session()
    sess.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    })
    resp = sess.get(export_url, timeout=30, allow_redirects=True)
    if resp.status_code in (401, 403):
        raise ValueError("Нет доступа к Google Таблице (401/403). Включите доступ «Все, у кого есть ссылка» или скачайте .xlsx вручную.")
    if resp.status_code != 200:
        raise ValueError(f"Ошибка загрузки Google Таблицы (HTTP {resp.status_code}).")
    if not resp.content or resp.content[:2] != b"PK":
        raise ValueError("Google вернул страницу входа вместо таблицы. Откройте доступ к таблице «Все, у кого есть ссылка» или загрузите .xlsx файл.")
    return resp.content


def parse_xlsx_bytes(xlsx_bytes, row_from=None, row_to=None, aggregator="ozon"):
    """
    Разбирает .xlsx (из файла или Google Таблицы).
    Если есть скрытый лист _pair_meta — возвращает {"restored": True, ...}.
    Иначе извлекает строки (с фильтрацией по диапазону row_from..row_to),
    автоматически определяя Островок URL, MID, Slug, Ozon URL и Booking external_id.
    """
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)

    if "_pair_meta" in wb.sheetnames:
        ws_m = wb["_pair_meta"]
        chunks = [str(ws_m.cell(r, 1).value or "") for r in range(1, ws_m.max_row + 1)]
        meta_obj = json.loads("".join(chunks))
        return {
            "restored": True,
            "aggregator": meta_obj.get("aggregator") or "ozon",
            "items": meta_obj.get("items") or [],
            "orig_meta": {int(k): v for k, v in (meta_obj.get("orig_meta") or {}).items()},
            "orig_cols": int(meta_obj.get("orig_cols") or 5),
        }

    ws = wb.active
    max_r = ws.max_row or 1
    max_c = ws.max_column or 1
    ws_f = None

    # Определяем заголовки в 1-й строке (если есть)
    col_data = None
    col_user = None
    col_mid = None
    col_slug = None
    col_ostr = None
    col_ozon = None
    col_ext_id = None
    col_our_name = None
    col_city_en = None
    for c in range(1, max_c + 1):
        hv = str(ws.cell(1, c).value or "").strip().lower()
        if hv in ("data", "date", "дата"):
            col_data = c
        elif hv in ("user", "пользователь", "исполнитель"):
            col_user = c
        elif hv in ("master_id", "master id", "mid", "id"):
            col_mid = c
        elif hv in ("external_id", "external id", "external_code", "external code", "booking_id", "booking id"):
            col_ext_id = c
        elif hv in ("slug", "слаг", "otahotel_id", "ota_hotel_id"):
            col_slug = c
        elif any(k in hv for k in ("островок", "ostrovok", "url_ostrovok", "ссылка на ос")):
            col_ostr = c
        elif any(k in hv for k in ("url_ozon", "url ozon", "ozon_url", "ozon", "ссылка озон", "ссылка на озон")):
            col_ozon = c
        elif hv in ("our_hotel_name",):
            col_our_name = c
        elif hv in ("city_en",):
            col_city_en = c

    r_start = max(1, int(row_from)) if row_from else 1
    r_end = min(max_r, int(row_to)) if row_to else max_r
    if r_end < r_start:
        r_start, r_end = r_end, r_start

    rows = []
    orig_meta = {}
    for r in range(r_start, r_end + 1):
        row_cells = []
        o_u = ""
        z_u = ""
        bk_u = ""
        tr_u = ""
        mid_v = ""
        ext_v = ""
        slug_v = ""
        data_v = ""
        user_v = ""
        our_name_v = ""
        city_en_v = ""

        for c in range(1, max_c + 1):
            cell = ws.cell(r, c)
            hl = extract_cell_url(cell) or ""
            val = str(cell.value if cell.value is not None else "").strip()
            if not hl and val and "http" not in val.lower() and not val.isdigit():
                if ws_f is None:
                    wb_f = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
                    ws_f = wb_f[ws.title] if ws.title in wb_f.sheetnames else wb_f.active
                hl = extract_cell_url(ws_f.cell(r, c)) or ""
            row_cells.append({"val": val, "link": hl})
            cand = hl or val

            if c == col_data and val:
                data_v = val
            elif c == col_user and val:
                user_v = val
            elif c == col_our_name and val:
                our_name_v = val
            elif c == col_city_en and val:
                city_en_v = val
            elif c == col_mid and val:
                mid_v = val
            elif c == col_ext_id and val:
                ext_v = re.sub(r"\D", "", val)
            elif c == col_slug and val and "http" not in val.lower():
                slug_v = val
            elif c == col_ostr and cand and "ozon.ru" not in cand.lower():
                if "ostrovok.ru" in cand.lower():
                    o_u = cand
            elif c == col_ozon and cand and "ozon.ru" in cand.lower():
                z_u = cand

            if not o_u and "ostrovok.ru" in cand.lower():
                o_u = cand
            elif not z_u and "ozon.ru" in cand.lower():
                z_u = cand
            elif not bk_u and "booking.com/hotel" in cand.lower():
                bk_u = cand
            elif not tr_u and "trip.com/hotels" in cand.lower():
                tr_u = cand
            elif not mid_v and not (o_u and re.search(r"(?:mid|hotel_id=)\d+", o_u, re.I)) and val.isdigit() and 4 <= len(val) <= 10:
                mid_v = val
            elif aggregator == "booking" and not ext_v and val.isdigit() and 3 <= len(val) <= 12 and c != col_mid:
                ext_v = val

        # Пропускаем явную шапку таблицы
        joined_low = " ".join(x["val"].lower() for x in row_cells)
        if r == 1 and not o_u and ("master_id" in joined_low or "external_id" in joined_low or "external_code" in joined_low or "slug" in joined_low or "островок" in joined_low):
            continue

        o_u, mid_clean, slug_clean = extract_mid_and_slug(o_u, mid_v, slug_v)
        if not o_u and not mid_clean:
            continue

        # Если slug не найден в колонке и не было явной колонки, ищем текстовый слаг с дефисами
        if not slug_clean:
            for x in row_cells:
                v = x["val"]
                if v and " " not in v and "-" in v and "http" not in v.lower() and not v.isdigit() and len(v) >= 4:
                    slug_clean = v
                    break

        orig_meta[r] = row_cells
        rows.append({
            "row_num": r,
            "data": data_v,
            "user": user_v,
            "ostr_url": o_u,
            "mid": mid_clean,
            "ext_id": ext_v,
            "slug": slug_clean,
            "ozon_url": z_u,
            "booking_url": bk_u,
            "trip_url": tr_u,
            "our_hotel_name": our_name_v,
            "city_en": city_en_v,
        })

    return {
        "restored": False,
        "rows": rows,
        "orig_meta": orig_meta,
        "orig_cols": max_c,
    }


class SuiteEngine:
    def __init__(self):
        self.cache = OzonCache()
        self.ostr = OstrovokExtractor()
        self.browser = BrowserOzonSearcher(cache=self.cache)
        self.matcher = MatchEngineOzon(browser_searcher=self.browser)
        self._img_sess = requests.Session()
        self._img_sess.headers.update({"User-Agent": "Mozilla/5.0"})
        self._img_cache = {}
        self._img_lock = threading.Lock()
        # Playwright Sync API строго однопоточный: все вызовы браузера идут через один выделенный поток
        self._pw_pool = ThreadPoolExecutor(max_workers=1, thread_name_prefix="pw_browser")

    def run_in_browser_thread(self, fn, *args, **kwargs):
        return self._pw_pool.submit(fn, *args, **kwargs).result()

    def fetch_google_sheet_via_browser(self, sheet_url):
        return self.run_in_browser_thread(self._fetch_google_sheet_via_browser_impl, sheet_url)

    def _fetch_google_sheet_via_browser_impl(self, sheet_url):
        """Скачивает закрытую Google Таблицу через авторизованную сессию Chrome."""
        m = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", (sheet_url or "").strip())
        if not m:
            raise ValueError("Некорректная ссылка на Google Таблицу.")
        sheet_id = m.group(1)
        mg = re.search(r"[#&?]gid=(\d+)", sheet_url or "")
        gid = mg.group(1) if mg else None

        export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
        if gid:
            export_url += f"&gid={gid}"

        if not self.browser._ensure_alive():
            raise ValueError("Не удалось запустить Chrome для загрузки закрытой таблицы.")

        logger.info(f"Загрузка закрытой Google Таблицы через Chrome: {sheet_id} (gid={gid})")
        with self.browser._search_lock:
            for attempt in range(2):
                try:
                    if attempt > 0:
                        self.browser.close()
                        if not self.browser.start():
                            raise ValueError("Не удалось перезапустить Chrome для загрузки таблицы.")
                    page = self.browser.page
                    # Пробуем сразу через cookies контекста
                    try:
                        api_resp = self.browser.context.request.get(export_url, timeout=25000)
                        body = api_resp.body()
                        if api_resp.status == 200 and body[:2] == b"PK":
                            logger.info(f"Google Таблица скачана через cookies: {len(body)} байт")
                            return body
                    except Exception as e_req:
                        if "closed" in str(e_req).lower() and attempt == 0:
                            continue

                    # Если не авторизованы — открываем саму таблицу и показываем окно Chrome для входа в Google (1 раз)
                    edit_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/edit" + (f"#gid={gid}" if gid else "")
                    page.goto(edit_url, timeout=25000, wait_until="domcontentloaded")
                    page.wait_for_timeout(1200)

                    cur = (page.url or "").lower()
                    if "accounts.google.com" in cur or "servicelogin" in cur:
                        logger.info("Ожидание входа в Google-аккаунт в окне Chrome...")
                        self.browser._show_window()
                        for _ in range(90):
                            if page.is_closed():
                                break
                            page.wait_for_timeout(1000)
                            cur = (page.url or "").lower()
                            if "docs.google.com/spreadsheets/d/" in cur and "accounts.google.com" not in cur:
                                break
                        self.browser._hide_window()

                    api_resp = self.browser.context.request.get(export_url, timeout=30000)
                    body = api_resp.body()
                    if api_resp.status == 200 and body[:2] == b"PK":
                        logger.info(f"Google Таблица скачана после авторизации: {len(body)} байт")
                        return body
                    break
                except Exception as e:
                    logger.warning(f"Ошибка загрузки Google Таблицы (попытка {attempt+1}): {e}")
                    if attempt == 0 and any(k in str(e).lower() for k in ("closed", "target", "connection", "thread")):
                        continue
                    raise
            raise ValueError("Не удалось скачать закрытую Google Таблицу даже через Chrome. Вы можете скачать её через «Файл → Скачать → Excel (.xlsx)» и загрузить кнопкой «📂 Загрузить .xlsx».")

    def close(self):
        try:
            self._pw_pool.submit(self.browser.close).result(timeout=3)
        except Exception:
            try:
                if self.browser._chrome_proc:
                    self.browser._chrome_proc.terminate()
            except Exception:
                pass
        try:
            self.ostr.close()
        except Exception:
            pass
        try:
            self.matcher.close()
        except Exception:
            pass

    def _get_feat(self, url):
        with self._img_lock:
            if url in self._img_cache:
                return self._img_cache[url]
        feat = self.matcher._get_image_features(url)
        if feat:
            with self._img_lock:
                self._img_cache[url] = feat
        return feat

    def compare_pair_metrics(self, ostr_data, ozon_det):
        if not ostr_data or not ozon_det or ozon_det.get("is_404"):
            return {"photo_sim": 0, "dist_m": None, "addr_sim": 0, "name_sim": 0, "house_conflict": False, "unit_conflict": False}

        o_imgs = (ostr_data.get("images") or [])[:DISPLAY_PHOTOS]
        z_imgs = (ozon_det.get("images") or [])[:DISPLAY_PHOTOS]
        photo_sim = 0.0
        if o_imgs and z_imgs:
            with ThreadPoolExecutor(max_workers=6) as pool:
                f1 = [x for x in [fut.result() for fut in [pool.submit(self._get_feat, u) for u in o_imgs]] if x]
                f2 = [x for x in [fut.result() for fut in [pool.submit(self._get_feat, u) for u in z_imgs]] if x]
            if f1 and f2:
                photo_sim = compare_photo_sets(f1, f2)

        dist_m = haversine_distance_meters(
            ostr_data.get("latitude"), ostr_data.get("longitude"),
            ozon_det.get("latitude"), ozon_det.get("longitude"),
        )
        addr_sim = compare_addresses(ostr_data.get("address", ""), ozon_det.get("address", ""))
        name_sim = compare_names(ostr_data.get("name", ""), ozon_det.get("name", ""))
        h1 = extract_house_numbers(ostr_data.get("address", "") or ostr_data.get("name", ""))
        h2 = extract_house_numbers(ozon_det.get("address", "") or ozon_det.get("name", ""))
        house_conflict = bool(h1 and h2 and not (set(h1) & set(h2)))

        house_nums_all = set(h1) | set(h2)
        u1 = {n for n in re.findall(r"\b\d+\b", ostr_data.get("name", "")) if n not in house_nums_all}
        u2 = {n for n in re.findall(r"\b\d+\b", ozon_det.get("name", "")) if n not in house_nums_all}
        unit_conflict = bool(u1 and u2 and not (u1 & u2))

        return {
            "photo_sim": round(photo_sim * 100),
            "dist_m": round(dist_m) if dist_m is not None else None,
            "addr_sim": round(addr_sim * 100),
            "name_sim": round(name_sim * 100),
            "house_conflict": house_conflict,
            "unit_conflict": unit_conflict,
        }

    def check_url_format(self, url):
        if not url:
            return False
        return ("Dlts=2" in url) and ("cityOrRegionId=" in url) and ("hotelId=" in url)

    def _format_ostr(self, ostr_raw, ostr_url, mid=""):
        if not ostr_raw:
            return None
        return {
            "url": ostr_raw.get("canonical_url") or ostr_url,
            "name": ostr_raw.get("name", ""),
            "address": ostr_raw.get("address", ""),
            "city": ostr_raw.get("city", ""),
            "country": ostr_raw.get("country", ""),
            "latitude": ostr_raw.get("latitude"),
            "longitude": ostr_raw.get("longitude"),
            "images": _dedup_hotel_images(ostr_raw.get("images") or [], is_ozon=False)[:FETCH_PHOTOS_LIMIT],
            "mid": ostr_raw.get("mid") or mid,
        }

    def process_booking_row(self, row_item):
        ostr_url = (row_item.get("ostr_url") or "").strip()
        mid = (row_item.get("mid") or "").strip()
        slug = (row_item.get("slug") or "").strip()
        ext_id = (row_item.get("ext_id") or "").strip()
        booking_url = (row_item.get("booking_url") or "").strip()

        ostr_raw = self.ostr.fetch_hotel_data(ostr_url, mid=mid or None, slug=slug or None)
        ostr_data = self._format_ostr(ostr_raw, ostr_url, mid=mid)

        if not ostr_data or not ostr_data.get("name"):
            return {
                **row_item,
                "aggregator": "booking",
                "mode": "pair",
                "status": "error",
                "risk": 3,
                "alerts": ["Островок не загрузился или 404"],
                "ostr": ostr_data or {"url": ostr_url, "name": "Ошибка загрузки", "address": "", "images": []},
                "ozon": None,
                "candidates": [],
                "decision": "pending",
                "ostr_photo_offset": 0,
                "ozon_photo_offset": 0,
            }

        _, mid_f, slug_f = extract_mid_and_slug(ostr_data.get("url") or ostr_url, mid, slug)
        row_item["mid"] = mid_f or mid
        row_item["slug"] = slug_f or slug

        m_ostr_geo = re.search(r"/hotel/([^/]+)/([^/]+)/mid\d+", ostr_data.get("url") or "", re.I)
        ostr_country_en = m_ostr_geo.group(1).replace("_", " ").replace("-", " ").title() if m_ostr_geo else ""
        ostr_city_en = m_ostr_geo.group(2).replace("_", " ").replace("-", " ").title() if m_ostr_geo else ""
        if ostr_country_en and not row_item.get("country_en"):
            row_item["country_en"] = ostr_country_en
        if ostr_city_en and not row_item.get("city_en"):
            row_item["city_en"] = ostr_city_en

        def _eval_booking_det(det_obj, strict_fallback=False):
            metrics = self.compare_pair_metrics(ostr_data, det_obj)
            name_sim = compare_names(ostr_data.get("name", ""), det_obj.get("name", ""))
            addr_sim_f = metrics["addr_sim"] / 100.0
            photo_sim_f = metrics["photo_sim"] / 100.0
            dist_m = metrics["dist_m"]

            ostr_city = normalize_text(ostr_data.get("city", ""))
            cand_addr = normalize_text(det_obj.get("address", ""))
            city_ok = (not ostr_city) or (ostr_city in cand_addr) or (transliterate(ostr_city) in transliterate(cand_addr)) or (addr_sim_f >= 0.45)

            is_match = False
            if strict_fallback:
                # Строгий резервный поиск: тот же город (или <= 500 м), совпадение по названию + фото + адресу/карте (номер дома не блокирует)
                dist_ok = (dist_m <= 500) if (dist_m is not None) else city_ok
                if dist_ok and city_ok:
                    if photo_sim_f >= 0.72 and name_sim >= 0.55 and (addr_sim_f >= 0.35 or (dist_m is not None and dist_m <= 500)):
                        is_match = True
                    elif name_sim >= 0.72 and addr_sim_f >= 0.45 and photo_sim_f >= 0.55:
                        is_match = True
                    elif photo_sim_f >= 0.78 and addr_sim_f >= 0.45 and name_sim >= 0.40:
                        is_match = True
            else:
                if (dist_m is None or dist_m <= 500) and city_ok:
                    if photo_sim_f >= 0.72 and (name_sim >= 0.45 or (dist_m is not None and dist_m <= 250)):
                        is_match = True
                    elif name_sim >= 0.78 and (dist_m is not None and dist_m <= 200):
                        is_match = True
                    elif dist_m is not None and dist_m <= 120 and (name_sim >= 0.55 or photo_sim_f >= 0.62):
                        is_match = True

            geo_score = 1.0 if (dist_m is not None and dist_m <= 120) else (0.75 if (dist_m is not None and dist_m <= 500) else 0.0)
            score = round(max(photo_sim_f, 0.5 * name_sim + 0.5 * max(addr_sim_f, geo_score)) * 100)
            metrics["score"] = min(100, score)
            metrics["is_match"] = is_match
            det_obj["metrics"] = metrics
            return metrics

        if booking_url and "booking.com" in booking_url.lower():
            bk_det = self.run_in_browser_thread(
                extract_booking_page_details, self.browser, booking_url, external_id=ext_id, cache=self.cache
            )
        elif ext_id:
            bk_det = self.run_in_browser_thread(
                extract_booking_by_external_id, self.browser, ext_id, cache=self.cache
            )
        else:
            bk_det = None

        cands = []
        seen_urls = set()
        primary_matched = False
        if bk_det:
            seen_urls.add(bk_det.get("url", ""))
            m_prim = _eval_booking_det(bk_det, strict_fallback=False)
            cands.append(bk_det)
            primary_matched = bool(m_prim.get("is_match"))

        # ТОЛЬКО если по external_id не совпало — ищем строго подходящий вариант (название + фото + адрес <= 500м)
        searched_alt = False
        if not primary_matched:
            alt_raw = self.run_in_browser_thread(
                search_booking_via_mailru,
                self.browser,
                ostr_data.get("name", ""),
                city=ostr_data.get("city", ""),
                address=ostr_data.get("address", ""),
                seen=seen_urls,
            )
            for ac in (alt_raw or [])[:3]:
                au = ac.get("url", "")
                if not au or au in seen_urls:
                    continue
                seen_urls.add(au)
                alt_det = self.run_in_browser_thread(
                    extract_booking_page_details, self.browser, au, external_id="", cache=self.cache
                )
                if alt_det:
                    m_alt = _eval_booking_det(alt_det, strict_fallback=True)
                    d_m = m_alt.get("dist_m")
                    o_city = normalize_text(ostr_data.get("city", ""))
                    c_addr = normalize_text(alt_det.get("address", ""))
                    c_ok = (not o_city) or (o_city in c_addr) or (transliterate(o_city) in transliterate(c_addr)) or (m_alt.get("addr_sim", 0) >= 40)
                    # Оставляем кандидатов в том же городе и не дальше 500 м (чтобы не подмешивать чужие города)
                    if c_ok and (d_m is None or d_m <= 500):
                        alt_det["source"] = "booking_search_alt"
                        cands.append(alt_det)
                        searched_alt = True
                        if m_alt.get("is_match") and m_alt.get("score", 0) >= 80:
                            break

        cands.sort(
            key=lambda c: (
                1 if c["metrics"].get("is_match") else 0,
                c["metrics"].get("score", 0),
                c["metrics"].get("photo_sim", 0),
                -int(c["metrics"].get("house_conflict", False)) * 50,
            ),
            reverse=True,
        )

        best = cands[0] if cands else None
        logger.info(
            f"[Booking Row {row_item.get('row_num')}] {ostr_data.get('name')} ({ostr_data.get('city')}) | ext_id={ext_id} | cands={len(cands)} | matched={bool(best and best['metrics'].get('is_match'))} | url={best.get('url') if best else ''}"
        )
        alerts = []
        risk = 0
        if not best:
            alerts.append("Не найден по external_id и точному поиску (<= 500 м)" if ext_id else "Не указан external_id Booking")
            risk = 3
            status = "not_found"
        else:
            metrics = best["metrics"]
            is_match = bool(metrics.get("is_match"))
            dist_m = metrics.get("dist_m")
            if not primary_matched and best.get("source") == "booking_search_alt":
                alerts.append("По external_id не совпал — найден другой вариант")
                risk = max(risk, 1)
            elif not is_match:
                alerts.append("По external_id отель другой (замена не найдена)")
                risk = max(risk, 3)
            if metrics["house_conflict"]:
                alerts.append("Отличается номер дома")
                risk = max(risk, 1)
            if metrics["unit_conflict"]:
                alerts.append("Отличается номер квартиры/корпуса")
                risk = max(risk, 1)
            if dist_m is not None and dist_m > 500:
                alerts.append(f"Далеко по карте: {dist_m} м")
                risk = max(risk, 3)
            if best.get("images") and ostr_data.get("images") and metrics["photo_sim"] < 65:
                alerts.append(f"Низкое сходство фото: {metrics['photo_sim']}%")
                risk = max(risk, 2)
            if not is_match and risk < 2:
                alerts.append("Нужна проверка пары")
                risk = 2
            status = "matched" if (is_match and risk == 0) else "warn"

        return {
            **row_item,
            "aggregator": "booking",
            "mode": "pair",
            "status": status,
            "risk": risk,
            "alerts": alerts,
            "ostr": ostr_data,
            "ozon": best,
            "candidates": cands if len(cands) > 1 else [],
            "decision": "pending",
            "ostr_photo_offset": 0,
            "ozon_photo_offset": 0,
        }

    def process_trip_row(self, row_item):
        ostr_url = (row_item.get("ostr_url") or "").strip()
        trip_url = (row_item.get("trip_url") or "").strip()
        mid = (row_item.get("mid") or "").strip()
        slug = (row_item.get("slug") or "").strip()

        ostr_raw = self.ostr.fetch_hotel_data(ostr_url, mid=mid or None, slug=slug or None)
        ostr_data = self._format_ostr(ostr_raw, ostr_url, mid=mid)

        if not ostr_data or not ostr_data.get("name"):
            return {
                **row_item,
                "aggregator": "trip",
                "mode": "pair" if trip_url else "search",
                "status": "error",
                "risk": 3,
                "alerts": ["Островок не загрузился или 404"],
                "ostr": ostr_data or {"url": ostr_url, "name": "Ошибка загрузки", "address": "", "images": []},
                "ozon": None,
                "candidates": [],
                "decision": "pending",
                "ostr_photo_offset": 0,
                "ozon_photo_offset": 0,
            }

        _, mid_f, slug_f = extract_mid_and_slug(ostr_data.get("url") or ostr_url, mid, slug)
        row_item["mid"] = mid_f or mid
        row_item["slug"] = slug_f or slug

        m_ostr_geo = re.search(r"/hotel/([^/]+)/([^/]+)/mid\d+", ostr_data.get("url") or "", re.I)
        ostr_country_en = m_ostr_geo.group(1).replace("_", " ").replace("-", " ").title() if m_ostr_geo else ""
        ostr_city_en = m_ostr_geo.group(2).replace("_", " ").replace("-", " ").title() if m_ostr_geo else ""
        if ostr_country_en and not row_item.get("country_en"):
            row_item["country_en"] = ostr_country_en
        if ostr_city_en and not row_item.get("city_en"):
            row_item["city_en"] = ostr_city_en

        def _eval_trip_det(det_obj):
            metrics = self.compare_pair_metrics(ostr_data, det_obj)
            name_sim = compare_names(ostr_data.get("name", ""), det_obj.get("name", ""))
            addr_sim_f = metrics["addr_sim"] / 100.0
            photo_sim_f = metrics["photo_sim"] / 100.0
            dist_m = metrics["dist_m"]

            ostr_city = normalize_text(ostr_data.get("city", ""))
            cand_addr = normalize_text(det_obj.get("address", ""))
            city_ok = (not ostr_city) or (ostr_city in cand_addr) or (transliterate(ostr_city) in transliterate(cand_addr)) or (addr_sim_f >= 0.40)

            is_match = False
            if city_ok and (dist_m is None or dist_m <= 500):
                if photo_sim_f >= 0.72 and (name_sim >= 0.50 or addr_sim_f >= 0.40):
                    is_match = True
                elif name_sim >= 0.75 and (addr_sim_f >= 0.40 or photo_sim_f >= 0.55):
                    is_match = True
                elif dist_m is not None and dist_m <= 150 and (name_sim >= 0.55 or photo_sim_f >= 0.65):
                    is_match = True

            geo_score = 1.0 if (dist_m is not None and dist_m <= 150) else (0.75 if (dist_m is not None and dist_m <= 500) else 0.0)
            score = round(max(photo_sim_f, 0.5 * name_sim + 0.5 * max(addr_sim_f, geo_score)) * 100)
            metrics["score"] = min(100, score)
            metrics["is_match"] = is_match
            det_obj["metrics"] = metrics
            return metrics

        cands = []
        seen_urls = set()
        if trip_url and "trip.com" in trip_url.lower():
            tr_det = self.run_in_browser_thread(
                extract_trip_page_details, self.browser, trip_url, cache=self.cache
            )
            if tr_det:
                _eval_trip_det(tr_det)
                cands.append(tr_det)
        else:
            raw_cands = self.run_in_browser_thread(
                search_trip_via_mailru,
                self.browser,
                ostr_data.get("name", ""),
                city=ostr_data.get("city", ""),
                address=ostr_data.get("address", ""),
                seen=seen_urls,
            )
            for rc in (raw_cands or [])[:3]:
                cu = rc.get("url", "")
                if not cu or cu in seen_urls:
                    continue
                seen_urls.add(cu)
                det = self.run_in_browser_thread(
                    extract_trip_page_details, self.browser, cu, cache=self.cache
                )
                if det:
                    m = _eval_trip_det(det)
                    cands.append(det)
                    if m.get("is_match") and m.get("score", 0) >= 80:
                        break

        cands.sort(
            key=lambda c: (
                1 if c["metrics"].get("is_match") else 0,
                c["metrics"].get("score", 0),
                c["metrics"].get("photo_sim", 0),
            ),
            reverse=True,
        )

        best = cands[0] if cands else None
        logger.info(
            f"[Trip Row {row_item.get('row_num')}] {ostr_data.get('name')} ({ostr_data.get('city')}) | cands={len(cands)} | matched={bool(best and best['metrics'].get('is_match'))} | url={best.get('url') if best else ''}"
        )
        alerts = []
        risk = 0
        if not best:
            alerts.append("Нет на Trip.com (кандидаты не найдены)")
            risk = 1
            status = "not_found"
        else:
            metrics = best["metrics"]
            is_match = bool(metrics.get("is_match"))
            if not best.get("cityId") or not best.get("hotelId"):
                alerts.append("Нет cityId или hotelId в ссылке Trip.com")
                risk = max(risk, 2)
            if metrics.get("dist_m") is not None and metrics["dist_m"] > 500:
                alerts.append(f"Далеко по карте: {metrics['dist_m']} м")
                risk = max(risk, 2)
            if best.get("images") and ostr_data.get("images") and metrics["photo_sim"] < 65:
                alerts.append(f"Низкое сходство фото: {metrics['photo_sim']}%")
                risk = max(risk, 2)
            if not is_match and risk < 2:
                alerts.append(f"Кандидаты ({len(cands)}), нужна проверка")
                risk = 2
            status = "matched" if (is_match and risk == 0) else ("found_cand" if not is_match else "warn")

        return {
            **row_item,
            "aggregator": "trip",
            "mode": "pair" if trip_url else "search",
            "status": status,
            "risk": risk,
            "alerts": alerts,
            "ostr": ostr_data,
            "ozon": best,
            "candidates": cands,
            "decision": "pending",
            "ostr_photo_offset": 0,
            "ozon_photo_offset": 0,
        }

    def process_row(self, row_item):
        if row_item.get("aggregator") == "booking":
            return self.process_booking_row(row_item)
        if row_item.get("aggregator") == "trip":
            return self.process_trip_row(row_item)
        ostr_url = (row_item.get("ostr_url") or "").strip()
        ozon_url = (row_item.get("ozon_url") or "").strip()
        mid = (row_item.get("mid") or "").strip()
        slug = (row_item.get("slug") or "").strip()

        ostr_raw = self.ostr.fetch_hotel_data(ostr_url, mid=mid or None, slug=slug or None)
        ostr_data = self._format_ostr(ostr_raw, ostr_url, mid=mid)

        if not ostr_data or not ostr_data.get("name"):
            return {
                **row_item,
                "mode": "pair" if ozon_url else "search",
                "status": "error",
                "risk": 3,
                "alerts": ["Островок не загрузился или 404"],
                "ostr": ostr_data or {"url": ostr_url, "name": "Ошибка загрузки", "address": "", "images": []},
                "ozon": None,
                "candidates": [],
                "decision": "pending",
                "ostr_photo_offset": 0,
                "ozon_photo_offset": 0,
            }

        # Обновим mid/slug из финального canonical_url, если они пустые
        _, mid_f, slug_f = extract_mid_and_slug(ostr_data.get("url") or ostr_url, mid, slug)
        row_item["mid"] = mid_f or mid
        row_item["slug"] = slug_f or slug

        m_ostr_geo = re.search(r"/hotel/([^/]+)/([^/]+)/mid\d+", ostr_data.get("url") or "", re.I)
        ostr_country_en = m_ostr_geo.group(1).replace("_", " ").replace("-", " ").title() if m_ostr_geo else ""
        ostr_city_en = m_ostr_geo.group(2).replace("_", " ").replace("-", " ").title() if m_ostr_geo else ""
        if ostr_country_en and not row_item.get("country_en"):
            row_item["country_en"] = ostr_country_en
        if ostr_city_en and not row_item.get("city_en"):
            row_item["city_en"] = ostr_city_en

        # РЕЖИМ 1: Есть ссылка на Ozon -> сверка пары через MatchEngineOzon
        if ozon_url and "ozon.ru" in ozon_url.lower():
            clean_oz = self.browser._clean_ozon_url(ozon_url) or ozon_url
            is_match, score, oz_det, reason = self.run_in_browser_thread(
                self.matcher.evaluate_match,
                ostr_data,
                {"url": clean_oz, "name": "", "location": ""},
            )
            alerts = []
            risk = 0
            if not oz_det:
                alerts.append(reason or "Страница Ozon не загрузилась / 404")
                risk = 3
            else:
                oz_det["images"] = _dedup_hotel_images(oz_det.get("images") or [], is_ozon=True)[:FETCH_PHOTOS_LIMIT]
                metrics = self.compare_pair_metrics(ostr_data, oz_det)
                metrics["score"] = round(score * 100)
                metrics["is_match"] = is_match
                metrics["reason"] = reason
                if not self.check_url_format(oz_det.get("url", "")):
                    alerts.append("Нет параметров ?Dlts=2&cityOrRegionId/hotelId")
                    risk = max(risk, 2)
                if metrics["house_conflict"]:
                    alerts.append("Конфликт номера дома!")
                    risk = max(risk, 3)
                if metrics["unit_conflict"]:
                    alerts.append("Конфликт номера квартиры/корпуса!")
                    risk = max(risk, 3)
                if metrics["dist_m"] is not None and metrics["dist_m"] > 350:
                    alerts.append(f"Далеко по карте: {metrics['dist_m']} м")
                    risk = max(risk, 2)
                if oz_det.get("images") and ostr_data.get("images") and metrics["photo_sim"] < 65:
                    alerts.append(f"Низкое сходство фото: {metrics['photo_sim']}%")
                    risk = max(risk, 2)
                if not is_match and risk < 2:
                    alerts.append(reason or "Совпадение не подтверждено")
                    risk = 2
                oz_det["metrics"] = metrics

            return {
                **row_item,
                "mode": "pair",
                "status": "ok" if risk == 0 else "warn",
                "risk": risk,
                "alerts": alerts,
                "ostr": ostr_data,
                "ozon": oz_det,
                "candidates": [],
                "decision": "pending",
                "ostr_photo_offset": 0,
                "ozon_photo_offset": 0,
            }

        # РЕЖИМ 2: Быстрый поиск (сначала Mail.ru + мгновенная проверка; остальные поисковики только если не сматчилось)
        o_name = ostr_data.get("name", "")
        o_city = ostr_data.get("city", "")
        o_addr = ostr_data.get("address", "")

        def _cand_pre_score(c):
            s_name = compare_names(o_name, c.get("name", ""))
            cand_text = normalize_text(c.get("location", "") + " " + c.get("snippet", "") + " " + c.get("url", ""))
            s_loc = 0.2 if (o_city and normalize_text(o_city) in cand_text) else 0.0
            s_addr = 0.0
            if o_addr:
                addr_tokens = [w for w in normalize_text(o_addr).split() if len(w) >= 4 or w.isdigit()]
                if addr_tokens:
                    hits = sum(1 for w in addr_tokens if transliterate(w) in cand_text or w in cand_text)
                    s_addr = 0.6 * (hits / len(addr_tokens))
            return s_name + s_loc + s_addr

        cands = []
        seen_urls = set()
        has_match = False

        def _eval_list(cand_list):
            nonlocal has_match
            for rc in cand_list:
                cu = rc.get("url", "")
                if not cu or cu in seen_urls:
                    continue
                seen_urls.add(cu)
                try:
                    is_match, score, det, reason = self.run_in_browser_thread(self.matcher.evaluate_match, ostr_data, rc)
                except OzonBlockedError:
                    raise
                except Exception as e:
                    logger.debug(f"Candidate eval error {cu}: {e}")
                    continue
                if not det or det.get("is_404"):
                    continue
                det["images"] = _dedup_hotel_images(det.get("images") or [], is_ozon=True)[:FETCH_PHOTOS_LIMIT]
                metrics = self.compare_pair_metrics(ostr_data, det)
                metrics["score"] = round(score * 100)
                metrics["is_match"] = is_match
                metrics["reason"] = reason
                det["metrics"] = metrics
                det["source"] = rc.get("source", "Поиск")
                cands.append(det)
                if is_match:
                    has_match = True
                    if score >= 0.80:
                        break

        # Шаг 1: Быстрый поиск в Mail.ru (без DuckDuckGo и Yahoo), максимум 3 лучших кандидата
        mail_cands = self.run_in_browser_thread(self.browser.search_mailru, o_name, city=o_city, address=o_addr)
        raw_cands = list(mail_cands or [])
        if raw_cands:
            _eval_list(sorted(raw_cands, key=_cand_pre_score, reverse=True)[:3])

        # Шаг 2: Fallback — прямой поиск по полному названию на Ozon Travel (макс. 3 кандидата)
        if not has_match:
            oz_full_cands = self.run_in_browser_thread(
                self.browser.search_ozon_fullname, o_name, city=o_city, address=o_addr, seen=seen_urls
            )
            if oz_full_cands:
                _eval_list(oz_full_cands[:3])

        cands.sort(
            key=lambda c: (
                1 if c["metrics"].get("is_match") else 0,
                c["metrics"].get("score", 0),
                c["metrics"].get("photo_sim", 0),
                -int(c["metrics"].get("house_conflict", False)) * 50,
                c["metrics"].get("addr_sim", 0),
            ),
            reverse=True,
        )

        best = cands[0] if cands else None
        best_matched = bool(best and best["metrics"].get("is_match"))
        logger.info(
            f"[Row {row_item.get('row_num')}] {o_name} ({o_city}) | raw={len(raw_cands)} | cands={len(cands)} | matched={best_matched} | url={best.get('url') if best else ''}"
        )
        if best_matched:
            alerts = []
            risk = 0 if best["metrics"].get("score", 0) >= 78 else 1
            status = "matched"
        elif cands:
            alerts = [f"Кандидаты ({len(cands)}), нужна проверка"]
            risk = 2
            status = "found_cand"
        else:
            alerts = ["Нет на Ozon (кандидаты не найдены)"]
            risk = 1
            status = "not_found"

        return {
            **row_item,
            "mode": "search",
            "status": status,
            "risk": risk,
            "alerts": alerts,
            "ostr": ostr_data,
            "ozon": best,
            "candidates": cands,
            "decision": "pending",
            "ostr_photo_offset": 0,
            "ozon_photo_offset": 0,
        }
