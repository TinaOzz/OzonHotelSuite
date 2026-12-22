# -*- coding: utf-8 -*-
"""
Модуль поиска и извлечения данных отелей Trip.com (ru.trip.com).
На выходе формирует прямую ссылку вида:
https://ru.trip.com/hotels/detail/?cityEnName=...&cityId=...&hotelId=...&locale=ru-RU
"""
import json
import logging
import re
import urllib.parse
from bs4 import BeautifulSoup
from hotel_matcher_ozon import clean_accommodation_name

logger = logging.getLogger("HotelMatcherOzon")


def _extract_trip_ids_from_url(raw_url):
    u = (raw_url or "").strip()
    city_id = ""
    hotel_id = ""
    city_en = ""
    if not u:
        return city_id, hotel_id, city_en
    try:
        p = urllib.parse.urlparse(u)
        qs = urllib.parse.parse_qs(p.query)
        city_id = re.sub(r"\D", "", str(qs.get("cityId", [""])[0]))
        hotel_id = re.sub(r"\D", "", str(qs.get("hotelId", [""])[0]))
        city_en = str(qs.get("cityEnName", [""])[0]).strip()
        if not hotel_id:
            m_h = re.search(r"hotel-detail-(\d+)", p.path, re.I)
            if m_h:
                hotel_id = m_h.group(1)
        if not city_id:
            m_c = re.search(r"/hotels/([a-z0-9-]+)-hotel-detail-\d+", p.path, re.I)
            if m_c and not city_en:
                city_en = m_c.group(1).replace("-", " ").title().replace(" ", "")
    except Exception:
        pass
    return city_id, hotel_id, city_en


def _build_trip_detail_url(raw_url="", city_id="", hotel_id="", city_en=""):
    c_in, h_in, en_in = _extract_trip_ids_from_url(raw_url)
    cid = re.sub(r"\D", "", str(city_id or c_in or ""))
    hid = re.sub(r"\D", "", str(hotel_id or h_in or ""))
    cen = (city_en or en_in or "").strip()
    if cid and hid:
        params = []
        if cen:
            params.append(("cityEnName", cen))
        params.append(("cityId", cid))
        params.append(("hotelId", hid))
        params.append(("locale", "ru-RU"))
        return "https://ru.trip.com/hotels/detail/?" + urllib.parse.urlencode(params)
    return raw_url.split("#")[0].strip()


def _normalize_trip_search_url(raw_url):
    u = (raw_url or "").strip()
    if not u or "trip.com" not in u.lower():
        return ""
    try:
        p = urllib.parse.urlparse(u)
        if "/hotels/" not in p.path.lower():
            return ""
        # Убираем подстраницы отзывов/фото
        path = re.sub(r"/(review|photos|map)\.html$", "/", p.path, flags=re.I)
        if re.search(r"hotel-detail-\d+", path, re.I):
            return f"https://ru.trip.com{path}"
        if "/hotels/detail" in path.lower():
            cid, hid, cen = _extract_trip_ids_from_url(u)
            if hid:
                return _build_trip_detail_url(u, cid, hid, cen)
        return ""
    except Exception:
        return ""


def _dedup_trip_images(urls):
    """Дедуплицирует фото tripcdn.com по базовому ID до суффикса _R_..., предпочитая более высокое разрешение."""
    by_key = {}
    order = []
    for u in urls or []:
        if not u or "tripcdn.com/images/" not in u:
            continue
        base = u.split("?")[0]
        m = re.search(r"/images/([^/_]+)", base)
        key = m.group(1) if m else base
        m_res = re.search(r"_R_(\d+)_(\d+)", base)
        score = int(m_res.group(1)) * int(m_res.group(2)) if m_res else 100000
        if key not in by_key:
            by_key[key] = (score, u)
            order.append(key)
        elif score > by_key[key][0]:
            by_key[key] = (score, u)
    return [by_key[k][1] for k in order]


def extract_trip_page_details(browser, trip_url, cache=None):
    """Загружает страницу отеля Trip.com и извлекает название, адрес, cityId, hotelId, фото."""
    cid_in, hid_in, cen_in = _extract_trip_ids_from_url(trip_url)
    cache_key = f"trip_hid:{hid_in}" if hid_in else f"trip_url:{trip_url.split('?')[0]}"
    if cache is not None:
        cached = cache.get_ozon_page(cache_key)
        if cached and cached.get("name") and cached.get("cityId") and cached.get("hotelId"):
            return cached

    if not browser._ensure_alive():
        return None

    target_url = (
        _build_trip_detail_url(trip_url, cid_in, hid_in, cen_in)
        if (cid_in and hid_in)
        else trip_url
    )

    try:
        with browser._search_lock:
            browser._pace("trip", 0.5, 1.1)
            if "mail.ru" in (browser.page.url or "").lower():
                try:
                    browser.page.goto("about:blank", timeout=3000)
                except Exception:
                    pass
            browser.page.goto(target_url, timeout=18000, wait_until="domcontentloaded")
            if "trip.com" not in (browser.page.url or "").lower():
                browser.page.wait_for_timeout(400)
                browser.page.goto(target_url, timeout=18000, wait_until="domcontentloaded")
            for _ in range(9):
                html = browser.page.content()
                if "application/ld+json" in html and "tripcdn.com/images/" in html:
                    break
                browser.page.wait_for_timeout(350)
            final_page_url = browser.page.url or target_url
            html = browser.page.content()
    except Exception as e:
        logger.debug(f"Trip.com page load error {target_url}: {e}")
        return None

    soup = BeautifulSoup(html, "html.parser")
    name = ""
    address = ""
    city_id = cid_in
    hotel_id = hid_in
    city_en = cen_in
    country_en = ""
    lat, lon = None, None

    for s in soup.find_all("script", type="application/ld+json"):
        try:
            raw_json = json.loads(s.string or "")
            items = raw_json if isinstance(raw_json, list) else [raw_json]
            for d in items:
                if not isinstance(d, dict):
                    continue
                t = str(d.get("@type") or "")
                if any(k in t for k in ("Hotel", "LodgingBusiness", "Resort", "Hostel", "BedAndBreakfast")):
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
                elif "BreadcrumbList" in t:
                    for el in (d.get("itemListElement") or []):
                        item_u = str((el or {}).get("item") or "")
                        m_bc = re.search(r"/hotels/([a-z0-9-]+)-hotels-list-(\d+)", item_u, re.I)
                        if m_bc:
                            if not city_en:
                                city_en = m_bc.group(1).replace("-", " ").title()
                            if not city_id:
                                city_id = m_bc.group(2)
                        m_co = re.search(r"/hotels/country-([a-z0-9-]+)", item_u, re.I)
                        if m_co and not country_en:
                            country_en = m_co.group(1).replace("-", " ").title()
        except Exception:
            pass

    if not name:
        h1 = soup.find("h1")
        if h1:
            name = h1.get_text(" ", strip=True)

    if not address:
        addr_el = soup.select_one('[class*="address"], [data-testid*="address"]')
        if addr_el:
            address = addr_el.get_text(" ", strip=True)

    # Фолбэк для cityId / hotelId / lat / lon из URL или HTML
    c_u, h_u, en_u = _extract_trip_ids_from_url(final_page_url)
    city_id = city_id or c_u
    hotel_id = hotel_id or h_u
    city_en = city_en or en_u

    if not hotel_id:
        m_hid = re.search(r'"hotel[Ii]d"\s*:\s*"?(\d+)', html)
        if m_hid:
            hotel_id = m_hid.group(1)
    if not city_id:
        m_cid = re.search(r'/hotels/([a-z0-9-]+)-hotels-list-(\d+)', html, re.I)
        if m_cid:
            city_en = city_en or m_cid.group(1).replace("-", " ").title().replace(" ", "")
            city_id = m_cid.group(2)
        else:
            m_cid2 = re.search(r'"city[Ii]d"\s*:\s*"?([1-9]\d+)', html)
            if m_cid2:
                city_id = m_cid2.group(1)

    if lat is None or lon is None:
        m_geo = re.search(r'"(?:lat|latitude)"\s*:\s*([+-]?\d+\.\d+)[^}]{0,100}"(?:lon|lng|longitude)"\s*:\s*([+-]?\d+\.\d+)', html)
        if m_geo:
            try:
                lat = float(m_geo.group(1))
                lon = float(m_geo.group(2))
            except Exception:
                pass

    def _is_valid_hotel_img(url, cls_str="", alt_str=""):
        if not url or "tripcdn.com/images/" not in url:
            return False
        low = f"{url} {cls_str} {alt_str}".lower()
        if any(bad in low for bad in ("logo", "avatar", "credit", "icon", "badge", "award", "staticmap", "reviewsource", "userlevel")):
            return False
        m_dim = re.search(r"_R_(\d+)_(\d+)", url)
        if not m_dim:
            return False
        w, h = int(m_dim.group(1)), int(m_dim.group(2))
        return w >= 200 and h >= 150

    raw_imgs = []
    for img in soup.find_all("img"):
        src = (img.get("src") or img.get("data-src") or "").strip()
        if src.startswith("//"):
            src = "https:" + src
        cls_str = " ".join(img.get("class") or [])
        alt_str = img.get("alt") or ""
        if _is_valid_hotel_img(src, cls_str, alt_str):
            raw_imgs.append(src)
    for m in re.finditer(r'https://[a-z0-9-]+\.tripcdn\.com/images/[^"\'\s\\<>]+?_R_(\d+)_(\d+)[^"\'\s\\<>]*\.(?:jpe?g|png|webp)', html, re.I):
        u = m.group(0)
        if _is_valid_hotel_img(u):
            raw_imgs.append(u)
            if len(raw_imgs) >= 120:
                break

    images = _dedup_trip_images(raw_imgs)[:45]
    if not name and not images:
        return None

    out_url = _build_trip_detail_url(final_page_url, city_id=city_id, hotel_id=hotel_id, city_en=city_en)
    det = {
        "url": out_url,
        "name": name,
        "address": address,
        "latitude": lat,
        "longitude": lon,
        "images": images,
        "cityId": str(city_id or ""),
        "hotelId": str(hotel_id or ""),
        "external_id": str(hotel_id or ""),
        "cityEnName": city_en,
        "countryEnName": country_en,
        "source": "trip_direct",
    }
    if cache is not None and name and city_id and hotel_id:
        cache.set_ozon_page(cache_key, det)
    return det


def search_trip_via_mailru(browser, hotel_name, city="", address="", seen=None, max_queries=3):
    """Поиск страниц отелей Trip.com через Mail.ru."""
    if not browser._ensure_alive():
        return []
    seen = set(seen or set())
    seen_hids = set()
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
        f"{short_name or hotel_name} {city} ru.trip.com/hotels".strip(),
        f"{short_name or hotel_name} {addr_short} {city} trip.com/hotels".strip() if addr_short else "",
        f"{hotel_name} {city} trip.com".strip(),
    ]:
        qs = re.sub(r'\s+', ' ', q).strip()
        if qs and len(qs) >= 12 and qs.lower() not in [x.lower() for x in queries]:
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
                            if fr.locator('a[href*="trip.com/hotels"]').count() > 0:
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
                            document.querySelectorAll('a[href*="trip.com/hotels"]').forEach(a => {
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
                    clean_u = _normalize_trip_search_url(item.get("href"))
                    if not clean_u or clean_u in seen:
                        continue
                    _, hid, _ = _extract_trip_ids_from_url(clean_u)
                    if hid and hid in seen_hids:
                        continue
                    seen.add(clean_u)
                    if hid:
                        seen_hids.add(hid)
                    candidates.append({
                        "url": clean_u,
                        "name": (item.get("title") or "").strip(),
                        "snippet": (item.get("text") or "").strip(),
                        "source": "trip_mailru",
                    })
                if len(candidates) >= 3:
                    break
        except Exception as e:
            logger.debug(f"Mail.ru Trip.com search error '{mq}': {e}")
    return candidates[:4]
