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
from hotel_matcher_ozon import clean_accommodation_name

logger = logging.getLogger("HotelMatcherOzon")


def _clean_booking_url(raw_url):
    u = (raw_url or "").strip()
    if not u or "booking.com" not in u.lower():
        return ""
    try:
        p = urllib.parse.urlparse(u)
        if not re.search(r"^/hotel/[a-z]{2}/[^/]+", p.path, re.I):
            return ""
        q = p.query or ""
        if q:
            # Убираем временные challenge-параметры, сохраняя aid, label, sid, dest_id, checkin, ucfs и т.д.
            pairs = urllib.parse.parse_qsl(q, keep_blank_values=True)
            pairs = [(k, v) for (k, v) in pairs if k not in ("chal_t", "force_referer")]
            has_soh = any(k == "soh" for (k, _) in pairs)
            if not has_soh:
                pairs.append(("soh", "1"))
            return f"https://www.booking.com{p.path}?" + urllib.parse.urlencode(pairs)
        return f"https://www.booking.com{p.path}?soh=1"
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

    cache_key = f"booking_url_v3:{clean_u.split('?')[0]}"
    if cache is not None:
        cached = cache.get_ozon_page(cache_key)
        if cached and cached.get("name"):
            cached = dict(cached)
            cached["url"] = _clean_booking_url(cached.get("url") or clean_u) or clean_u
            if external_id and not cached.get("external_id"):
                cached["external_id"] = str(external_id)
            return cached

    if not browser._ensure_alive():
        return None

    try:
        with browser._search_lock:
            browser._pace("booking", 0.6, 1.2)
            if "mail.ru" in (browser.page.url or "").lower():
                try:
                    browser.page.goto("about:blank", timeout=3000)
                except Exception:
                    pass
            browser.page.goto(clean_u, timeout=16000, wait_until="domcontentloaded")
            if "booking.com" not in (browser.page.url or "").lower():
                browser.page.wait_for_timeout(400)
                browser.page.goto(clean_u, timeout=16000, wait_until="domcontentloaded")
            for _ in range(8):
                html = browser.page.content()
                if "application/ld+json" in html and "bstatic.com/xdata/images/hotel" in html:
                    break
                browser.page.wait_for_timeout(350)
            final_url = _clean_booking_url(browser.page.url) or clean_u
            if "searchresults" in (browser.page.url or "").lower():
                return None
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
    if "найдено" in name.lower() and "вариант" in name.lower():
        return None

    m_bid = re.search(r"b_hotel_id\s*[:=]\s*['\"]?(\d+)", html)
    page_hotel_id = m_bid.group(1) if m_bid else ""

    det = {
        "url": final_url,
        "name": name,
        "address": address,
        "latitude": lat,
        "longitude": lon,
        "images": images,
        "hotel_id": page_hotel_id,
        "external_id": str(external_id or page_hotel_id or ""),
        "source": "booking_direct",
    }
    if cache is not None and name:
        cache.set_ozon_page(cache_key, det)
    return det


def extract_booking_by_external_id(browser, external_id, cache=None):
    """Находит страницу отеля Booking.com строго по числовому external_id (проверяя b_hotel_id == external_id)."""
    eid = re.sub(r"\D", "", str(external_id or ""))
    if not eid:
        return None

    id_cache_key = f"booking_eid_v3:{eid}"
    if cache is not None:
        cached = cache.get_ozon_page(id_cache_key)
        if cached and cached.get("url") and cached.get("name") and str(cached.get("hotel_id") or "") == eid:
            cached = dict(cached)
            cached["url"] = _clean_booking_url(cached["url"]) or cached["url"]
            return cached

    if not browser._ensure_alive():
        return None

    search_url = f"https://www.booking.com/searchresults.html?dest_id={eid}&dest_type=hotel"
    card_urls = []
    try:
        with browser._search_lock:
            browser._pace("booking", 0.6, 1.2)
            if "mail.ru" in (browser.page.url or "").lower():
                try:
                    browser.page.goto("about:blank", timeout=3000)
                except Exception:
                    pass
            browser.page.goto(search_url, timeout=16000, wait_until="domcontentloaded")
            if "booking.com" not in (browser.page.url or "").lower():
                browser.page.wait_for_timeout(400)
                browser.page.goto(search_url, timeout=16000, wait_until="domcontentloaded")
            for _ in range(10):
                links = browser.page.evaluate(
                    """() => Array.from(document.querySelectorAll('[data-testid="property-card"] a[data-testid="title-link"], [data-testid="property-card"] a[href*="/hotel/"]'))
                        .map(a => a.href.split('#')[0])
                        .filter(u => /booking\\.com\\/hotel\\/[a-z]{2}\\//i.test(u))"""
                ) or []
                if links:
                    seen_paths = set()
                    for lu in links:
                        cu = _clean_booking_url(lu)
                        cpath = cu.split("?")[0] if cu else ""
                        if cu and cpath not in seen_paths:
                            seen_paths.add(cpath)
                            card_urls.append(cu)
                    break
                browser.page.wait_for_timeout(350)
    except Exception as e:
        logger.debug(f"Booking search by external_id {eid} error: {e}")
        return None

    for hu in card_urls[:2]:
        det = extract_booking_page_details(browser, hu, external_id=eid, cache=cache)
        if det and str(det.get("hotel_id") or "") == eid:
            if cache is not None:
                cache.set_ozon_page(id_cache_key, det)
            return det
    return None


def search_booking_via_mailru(browser, hotel_name, city="", address="", seen=None, max_queries=2):
    """Резервный поиск отеля Booking.com через Mail.ru, если по external_id пара не совпала."""
    if not browser._ensure_alive():
        return []
    seen = set(seen or set())
    candidates = []

    name_clean = clean_accommodation_name(hotel_name)
    short_words = [w for w in name_clean.split() if len(w) > 1][:4]
    short_name = " ".join(short_words) if short_words else name_clean

    addr_short = ""
    if address:
        a_tmp = re.sub(
            r'\b(улица|ул\.?|проспект|пр-т|пр\.?|переулок|пер\.?|проезд|шоссе|набережная|наб\.?|бульвар|б-р|д\.?|дом|корпус|корп\.?|строение|стр\.?|россия|russia)\b',
            ' ', address, flags=re.I
        )
        if city:
            a_tmp = re.sub(re.escape(city), ' ', a_tmp, flags=re.I)
        a_tmp = re.sub(r'\s+', ' ', a_tmp).strip(' ,')
        addr_words = a_tmp.split()[:3]
        if addr_words:
            addr_short = " ".join(addr_words)

    queries = []
    for q in [
        f"{short_name or hotel_name} {city} booking.com/hotel".strip(),
        f"{short_name or hotel_name} {addr_short} {city} booking.com/hotel".strip() if addr_short else "",
    ]:
        qs = re.sub(r'\s+', ' ', q).strip()
        if qs and len(qs) >= 15 and qs.lower() not in [x.lower() for x in queries]:
            queries.append(qs)

    for mq in queries[:max_queries]:
        try:
            with browser._search_lock:
                browser._pace("mailru", 0.35, 0.75, streak=min(1, browser._search_consecutive_blocks))
                url_m = f"https://go.mail.ru/search?q={urllib.parse.quote(mq)}"
                try:
                    browser.page.goto("about:blank", timeout=3000)
                except Exception:
                    pass
                resp = browser.page.goto(url_m, timeout=12000, wait_until="domcontentloaded")
                if resp and resp.status in (403, 429, 503):
                    browser._search_consecutive_blocks += 1
                    break
                for _w in range(12):
                    browser.page.wait_for_timeout(250)
                    found_early = False
                    for fr in browser.page.frames:
                        try:
                            if fr.locator('a[href*="booking.com/hotel/"]').count() > 0:
                                found_early = True
                                break
                        except Exception:
                            pass
                    if found_early:
                        browser.page.wait_for_timeout(250)
                        break
                raw_m = []
                for fr in browser.page.frames:
                    try:
                        fr_items = fr.evaluate(r"""() => {
                            const res = [];
                            document.querySelectorAll('a[href*="booking.com/hotel/"]').forEach(a => {
                                const card = a.closest('li, div.serp-item, div.result, div[class*="Result"], div[class*="Organic"]') || a.parentElement;
                                res.push({href: a.href, title: a.innerText || '', text: card ? card.innerText : ''});
                            });
                            return res;
                        }""")
                        if fr_items:
                            raw_m.extend(fr_items)
                    except Exception:
                        pass
                for item in raw_m:
                    clean_u = _clean_booking_url(item.get("href"))
                    if clean_u and clean_u not in seen and re.search(r"booking\.com/hotel/[a-z]{2}/", clean_u, re.I):
                        seen.add(clean_u)
                        candidates.append({
                            "url": clean_u,
                            "name": (item.get("title") or "").strip(),
                            "snippet": (item.get("text") or "").strip(),
                            "source": "booking_mailru",
                        })
                if len(candidates) >= 3:
                    break
        except Exception as e:
            logger.debug(f"Mail.ru Booking search error '{mq}': {e}")
    return candidates[:4]
