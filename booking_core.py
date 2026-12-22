# -*- coding: utf-8 -*-
"""
Модуль поиска и извлечения данных отелей Booking.com по external_id (hotel_id) и URL.
Использует единый экземпляр Playwright-браузера из BrowserOzonSearcher.
"""
import json
import logging
import re
import urllib.parse
from bs4 import BeautifulSoup

logger = logging.getLogger("HotelMatcherOzon")


def _clean_booking_url(raw_url):
    u = (raw_url or "").strip()
    if not u or "booking.com" not in u.lower():
        return ""
    try:
        p = urllib.parse.urlparse(u)
        if "/hotel/" not in p.path:
            return ""
        return f"https://www.booking.com{p.path}"
    except Exception:
        return ""


def _dedup_booking_images(urls):
    """Оставляет уникальные фото Booking.com (по ID фото в URL, предпочитая max1024x768/max1280x900)."""
    by_id = {}
    order = []
    for u in urls or []:
        if not u or "bstatic.com/xdata/images/hotel/" not in u:
            continue
        m = re.search(r"/(\d+)\.(?:jpe?g|png|webp)", u, re.I)
        key = m.group(1) if m else u.split("?")[0]
        rank = 3 if ("max1280" in u or "max1024" in u) else (2 if "max500" in u else 1)
        if key not in by_id:
            by_id[key] = (rank, u)
            order.append(key)
        elif rank > by_id[key][0]:
            by_id[key] = (rank, u)
    return [by_id[k][1] for k in order]


def extract_booking_page_details(browser, booking_url, external_id="", cache=None):
    """Загружает страницу отеля Booking.com и извлекает название, адрес, координаты и фото."""
    clean_u = _clean_booking_url(booking_url)
    if not clean_u:
        return None

    cache_key = f"booking_url:{clean_u}"
    if cache is not None:
        cached = cache.get_ozon_page(cache_key)
        if cached and cached.get("name"):
            if external_id and not cached.get("external_id"):
                cached["external_id"] = str(external_id)
            return cached

    if not browser._ensure_alive():
        return None

    try:
        with browser._search_lock:
            browser._pace("booking", 0.6, 1.2)
            browser.page.goto(clean_u, timeout=16000, wait_until="domcontentloaded")
            for _ in range(8):
                html = browser.page.content()
                if "application/ld+json" in html and "bstatic.com/xdata/images/hotel" in html:
                    break
                browser.page.wait_for_timeout(350)
            final_url = _clean_booking_url(browser.page.url) or clean_u
            html = browser.page.content()
    except Exception as e:
        logger.debug(f"Booking page load error {clean_u}: {e}")
        return None

    soup = BeautifulSoup(html, "html.parser")
    name = ""
    address = ""
    lat, lon = None, None

    for s in soup.find_all("script", type="application/ld+json"):
        try:
            raw_json = json.loads(s.string or "")
            items = raw_json if isinstance(raw_json, list) else [raw_json]
            for d in items:
                if not isinstance(d, dict):
                    continue
                t = str(d.get("@type") or "")
                if any(k in t for k in ("Hotel", "LodgingBusiness", "Resort", "Hostel", "BedAndBreakfast", "Apartment", "Villa", "GuestHouse")):
                    name = name or str(d.get("name") or "").strip()
                    addr_obj = d.get("address")
                    if isinstance(addr_obj, dict):
                        address = address or str(addr_obj.get("streetAddress") or "").strip()
                        if not address:
                            parts = [addr_obj.get(k) for k in ("addressLocality", "addressRegion", "addressCountry") if addr_obj.get(k)]
                            address = ", ".join(str(x) for x in parts)
                    elif isinstance(addr_obj, str):
                        address = address or addr_obj.strip()
                    geo = d.get("geo")
                    if isinstance(geo, dict):
                        try:
                            if geo.get("latitude") is not None:
                                lat = float(geo["latitude"])
                            if geo.get("longitude") is not None:
                                lon = float(geo["longitude"])
                        except Exception:
                            pass
        except Exception:
            pass

    if not name:
        h2 = soup.find("h2", class_=re.compile("pp-header__title")) or soup.find("h1")
        if h2:
            name = h2.get_text(" ", strip=True)

    if not address:
        addr_el = soup.select_one('[data-node_tt_id="location_score_tooltip"], [data-testid="PropertyHeaderAddressDesktop-wrapper"], span.hp_address_subtitle')
        if addr_el:
            address = addr_el.get_text(" ", strip=True)

    if lat is None or lon is None:
        m_ll = re.search(r'data-atlas-latlng="([+-]?\d+(?:\.\d+)?),([+-]?\d+(?:\.\d+)?)"', html)
        if m_ll:
            try:
                lat = float(m_ll.group(1))
                lon = float(m_ll.group(2))
            except Exception:
                pass

    raw_imgs = []
    for img in soup.find_all("img"):
        src = img.get("src") or img.get("data-src") or ""
        if "bstatic.com/xdata/images/hotel/" in src:
            raw_imgs.append(src)
    if len(raw_imgs) < 15:
        for m in re.finditer(r'https://cf\.bstatic\.com/xdata/images/hotel/(?:max\d+x\d+|square\d+)/\d+\.(?:jpe?g|png|webp)[^"\'\s\\<>]*', html, re.I):
            raw_imgs.append(m.group(0))
            if len(raw_imgs) >= 80:
                break

    images = _dedup_booking_images(raw_imgs)[:45]
    if not name and not images:
        return None

    det = {
        "url": final_url,
        "name": name,
        "address": address,
        "latitude": lat,
        "longitude": lon,
        "images": images,
        "external_id": str(external_id or ""),
        "source": "booking_direct",
    }
    if cache is not None and name:
        cache.set_ozon_page(cache_key, det)
    return det


def extract_booking_by_external_id(browser, external_id, cache=None):
    """Находит страницу отеля Booking.com по числовому external_id и извлекает данные."""
    eid = re.sub(r"\D", "", str(external_id or ""))
    if not eid:
        return None

    id_cache_key = f"booking_eid:{eid}"
    if cache is not None:
        cached = cache.get_ozon_page(id_cache_key)
        if cached and cached.get("url") and cached.get("name"):
            return cached

    if not browser._ensure_alive():
        return None

    search_url = f"https://www.booking.com/searchresults.html?dest_id={eid}&dest_type=hotel"
    hotel_url = ""
    try:
        with browser._search_lock:
            browser._pace("booking", 0.6, 1.2)
            browser.page.goto(search_url, timeout=16000, wait_until="domcontentloaded")
            for _ in range(10):
                links = browser.page.evaluate(
                    """() => Array.from(document.querySelectorAll('a[href*="/hotel/"]'))
                        .map(a => a.href.split('?')[0])
                        .filter(u => /booking\\.com\\/hotel\\/[a-z]{2}\\//i.test(u))"""
                ) or []
                if links:
                    hotel_url = _clean_booking_url(links[0])
                    break
                browser.page.wait_for_timeout(350)
    except Exception as e:
        logger.debug(f"Booking search by external_id {eid} error: {e}")
        return None

    if not hotel_url:
        return None

    det = extract_booking_page_details(browser, hotel_url, external_id=eid, cache=cache)
    if det and cache is not None:
        cache.set_ozon_page(id_cache_key, det)
    return det
