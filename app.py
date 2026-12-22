"""
app.py
Объединённое браузерное приложение OzonHotelSuite (HotelMatcherOzon + PairCheckerOzon).
Запускает локальный веб-сервер и автоматически открывает интерфейс в Google Chrome.
"""

import io
import json
import os
import re
import socket
import subprocess
import sys
import threading
import time
import urllib.parse
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from booking_core import _clean_booking_url, extract_booking_by_external_id
from trip_core import _build_trip_detail_url, extract_trip_page_details
from hotel_matcher_ozon import _is_safe_public_url, translate_city_en
import requests as _req_proxy
from suite_core import (
    DISPLAY_PHOTOS,
    SuiteEngine,
    extract_mid_and_slug,
    fetch_google_sheet_xlsx,
    find_chrome_path,
    logger,
    parse_xlsx_bytes,
)

UI_HTML = r"""<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="UTF-8">
<title>HotelMatcherSuite • Матчинг и Сверка пар</title>
<style>
  :root {
    --bg: #0f172a;
    --card: #1e293b;
    --card2: #0b1220;
    --border: #334155;
    --text: #f1f5f9;
    --muted: #94a3b8;
    --blue: #2563eb;
    --green: #16a34a;
    --red: #dc2626;
    --amber: #d97706;
    --purple: #7c3aed;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif;
    background: var(--bg);
    color: var(--text);
    font-size: 14px;
  }
  .topbar {
    position: sticky;
    top: 0;
    z-index: 50;
    background: rgba(15, 23, 42, 0.96);
    backdrop-filter: blur(8px);
    border-bottom: 1px solid var(--border);
    padding: 10px 20px;
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
    align-items: center;
    justify-content: space-between;
  }
  .brand { font-size: 17px; font-weight: 700; display: flex; align-items: center; gap: 10px; }
  .pill { background: #1d4ed8; color: #fff; font-size: 11px; padding: 2px 9px; border-radius: 999px; font-weight: 600; }
  .controls { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
  .btn {
    border: 1px solid var(--border);
    background: var(--card);
    color: var(--text);
    padding: 7px 12px;
    border-radius: 7px;
    cursor: pointer;
    font-weight: 600;
    font-size: 13px;
    text-decoration: none;
    display: inline-flex;
    align-items: center;
    gap: 6px;
  }
  .btn:hover { filter: brightness(1.15); }
  .btn:disabled { opacity: 0.45; cursor: not-allowed; }
  .btn-blue { background: var(--blue); border-color: var(--blue); }
  .btn-green { background: var(--green); border-color: var(--green); }
  .btn-red { background: var(--red); border-color: var(--red); }
  .btn-amber { background: var(--amber); border-color: var(--amber); }
  .btn-purple { background: var(--purple); border-color: var(--purple); }
  .btn-sm { padding: 4px 10px; font-size: 12px; }
  .container { max-width: 1480px; margin: 0 auto; padding: 16px 20px 60px; }
  .setup-box {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 16px 18px;
    margin-bottom: 16px;
  }
  .gsheet-row {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    align-items: center;
    margin-bottom: 12px;
    padding: 10px 12px;
    background: var(--card2);
    border: 1px solid var(--border);
    border-radius: 8px;
  }
  .inp {
    background: var(--bg);
    color: var(--text);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 7px 10px;
    font-size: 13px;
  }
  .inp-url { flex: 1; min-width: 280px; }
  .inp-num { width: 95px; }
  textarea {
    width: 100%;
    min-height: 115px;
    background: var(--card2);
    color: var(--text);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 10px 12px;
    font-family: Consolas, monospace;
    font-size: 12.5px;
    resize: vertical;
  }
  .progress-bar-wrap {
    background: var(--card2);
    border: 1px solid var(--border);
    border-radius: 8px;
    height: 12px;
    overflow: hidden;
    margin: 10px 0 6px;
  }
  .progress-bar {
    height: 100%;
    background: linear-gradient(90deg, #2563eb, #22c55e);
    width: 0%;
    transition: width 0.3s;
  }
  .stats-row { display: flex; flex-wrap: wrap; gap: 10px; margin: 12px 0; align-items: center; justify-content: space-between; }
  .stats-chips { display: flex; flex-wrap: wrap; gap: 8px; }
  .stat {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 7px 12px;
    font-size: 13px;
  }
  .pager { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin: 10px 0; }
  .pair-card {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    margin-bottom: 16px;
    overflow: hidden;
  }
  .pair-card.risk-3 { border-color: #ef4444; }
  .pair-card.risk-2 { border-color: #f59e0b; }
  .pair-card.dec-ok { border-color: #22c55e; opacity: 0.9; }
  .pair-card.dec-err { border-color: #ef4444; }
  .pair-head {
    background: #162032;
    padding: 10px 14px;
    border-bottom: 1px solid var(--border);
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
    align-items: center;
    justify-content: space-between;
  }
  .pair-head .badges { flex: 1; min-width: 240px; }
  .pair-head .controls { margin-left: auto; flex-shrink: 0; justify-content: flex-end; }
  .badges { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; }
  .badge {
    font-size: 11.5px;
    font-weight: 600;
    padding: 3px 8px;
    border-radius: 5px;
    background: #334155;
  }
  .b-ok { background: #14532d; color: #86efac; }
  .b-warn { background: #78350f; color: #fde68a; }
  .b-err { background: #7f1d1d; color: #fca5a5; }
  .b-info { background: #1e3a8a; color: #bfdbfe; }
  .b-meta { background: #312e81; color: #c7d2fe; font-family: Consolas, monospace; }
  .panels {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 1px;
    background: var(--border);
  }
  @media (max-width: 960px) { .panels { grid-template-columns: 1fr; } }
  .panel { background: var(--card); padding: 12px 14px; }
  .panel-title {
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 8px;
    margin-bottom: 6px;
  }
  .panel-actions { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; flex-shrink: 0; }
  .panel-name { font-weight: 700; font-size: 15px; }
  .panel-addr { color: var(--muted); font-size: 12.5px; margin-bottom: 10px; }
  .photos {
    display: grid;
    grid-template-columns: repeat(5, 1fr);
    gap: 6px;
  }
  @media (max-width: 1200px) { .photos { grid-template-columns: repeat(3, 1fr); } }
  .photos img {
    width: 100%;
    height: 88px;
    object-fit: cover;
    border-radius: 6px;
    border: 1px solid var(--border);
    cursor: zoom-in;
    background: #0b1220;
  }
  .cand-tabs { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 8px; }
  .cand-tab {
    padding: 4px 9px;
    border-radius: 6px;
    border: 1px solid var(--border);
    background: var(--card2);
    color: var(--text);
    cursor: pointer;
    font-size: 12px;
  }
  .cand-tab.active { background: var(--blue); border-color: var(--blue); }
  .manual-row {
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
    margin-top: 10px;
    padding-top: 10px;
    border-top: 1px dashed var(--border);
  }
  .manual-row input {
    flex: 1;
    min-width: 220px;
    background: var(--card2);
    color: var(--text);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 6px 10px;
    font-size: 12.5px;
  }
  .lightbox {
    display: none;
    position: fixed;
    inset: 0;
    z-index: 999;
    background: rgba(0, 0, 0, 0.88);
    align-items: center;
    justify-content: center;
    padding: 20px;
  }
  .lightbox.open { display: flex; }
  .lightbox img { max-width: 94vw; max-height: 92vh; border-radius: 8px; }
  .modal-bg {
    display: none;
    position: fixed;
    inset: 0;
    z-index: 900;
    background: rgba(0, 0, 0, 0.72);
    align-items: center;
    justify-content: center;
    padding: 20px;
  }
  .modal-bg.open { display: flex; }
  .modal-box {
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 18px 20px;
    width: 100%;
    max-width: 660px;
    max-height: 90vh;
    overflow-y: auto;
  }
  .chk-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(175px, 1fr));
    gap: 8px;
    margin: 12px 0;
  }
  .chk-item {
    display: flex;
    align-items: center;
    gap: 7px;
    background: var(--card2);
    padding: 7px 10px;
    border-radius: 6px;
    border: 1px solid var(--border);
    cursor: pointer;
    font-size: 13px;
  }
  .agg-bar {
    display: flex;
    gap: 10px;
    margin-bottom: 12px;
    flex-wrap: wrap;
    align-items: center;
  }
  .agg-label {
    font-size: 12.5px;
    font-weight: 600;
    color: var(--muted);
    margin-right: 4px;
  }
  .agg-card {
    display: inline-flex;
    align-items: center;
    gap: 10px;
    padding: 8px 14px;
    border-radius: 10px;
    border: 1.5px solid var(--border);
    background: var(--card2);
    color: var(--text);
    cursor: pointer;
    transition: all 0.15s ease;
    text-align: left;
  }
  .agg-card:hover { border-color: #64748b; }
  .agg-card.active-ozon {
    border-color: #005bff;
    background: rgba(0, 91, 255, 0.14);
    box-shadow: 0 0 0 1px rgba(0, 91, 255, 0.35);
  }
  .agg-card.active-booking {
    border-color: #006ce4;
    background: rgba(0, 53, 128, 0.32);
    box-shadow: 0 0 0 1px rgba(0, 108, 228, 0.4);
  }
  .agg-card.active-trip {
    border-color: #287dfa;
    background: rgba(40, 125, 250, 0.18);
    box-shadow: 0 0 0 1px rgba(40, 125, 250, 0.4);
  }
  .agg-title { font-size: 13.5px; font-weight: 700; line-height: 1.15; }
  .agg-sub { font-size: 11px; color: var(--muted); line-height: 1.2; }
</style>
</head>
<body>

<div class="topbar">
  <div class="brand">
    <span>HotelMatcherSuite</span>
    <span class="pill">Матчер + Сверщик • до 15 фото • Google Таблицы</span>
  </div>
  <div class="controls">
    <select id="filterMode" class="btn" onchange="PAGE=1; renderList()">
      <option value="todo">Неразмеченные (готовые скрываются)</option>
      <option value="risk">Требуют проверки (готовые скрываются)</option>
      <option value="all">Показать все (вкл. размеченные)</option>
      <option value="matched">Только ✅ Матч</option>
      <option value="addr">Только 📍 Адрес</option>
      <option value="name">Только 🏷 Название</option>
      <option value="rebrand">Только 🔄 Ребрендинг</option>
      <option value="err">Только ❌ CRM</option>
    </select>
    <button class="btn btn-blue" id="btnCopyBkIds" style="display:none" onclick="copyBookingIds()" title="Копирует 1 столбец актуальных external_id для Booking">📋 Копировать ID</button>
    <button class="btn btn-blue" onclick="copyForWorkSheet()" title="Копирует под рабочую таблицу с пропуском колонки комментария">📋 Копировать под таблицу</button>
    <button class="btn btn-blue" onclick="exportExcel()">📊 Скачать Excel отчёт</button>
    <button class="btn btn-red" onclick="shutdownApp()">⏻ Закрыть</button>
  </div>
</div>

<div class="container">
  <div class="setup-box" id="setupBox">
    <div class="agg-bar">
      <span class="agg-label">Агрегатор:</span>
      <button type="button" class="agg-card active-ozon" id="aggBtn_ozon" onclick="setAggregator('ozon')">
        <svg width="28" height="28" viewBox="0 0 32 32" fill="none" aria-hidden="true">
          <rect width="32" height="32" rx="8" fill="#005BFF"/>
          <circle cx="12" cy="16" r="5" stroke="#fff" stroke-width="2.6"/>
          <path d="M19.5 11.5H26L19.5 20.5H26" stroke="#fff" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"/>
        </svg>
        <div>
          <div class="agg-title">Ozon Travel</div>
          <div class="agg-sub">Островок ↔ Ozon (поиск и сверка)</div>
        </div>
      </button>
      <button type="button" class="agg-card" id="aggBtn_booking" onclick="setAggregator('booking')">
        <svg width="28" height="28" viewBox="0 0 32 32" fill="none" aria-hidden="true">
          <rect width="32" height="32" rx="8" fill="#003580"/>
          <text x="6.5" y="22.5" fill="#FFFFFF" font-family="Segoe UI, Arial, sans-serif" font-weight="800" font-size="18">B</text>
          <circle cx="23.5" cy="21" r="2.3" fill="#009FE3"/>
        </svg>
        <div>
          <div class="agg-title">Booking.com</div>
          <div class="agg-sub">master_id ↔ external_id (по кодам)</div>
        </div>
      </button>
      <button type="button" class="agg-card" id="aggBtn_trip" onclick="setAggregator('trip')">
        <svg width="28" height="28" viewBox="0 0 32 32" fill="none" aria-hidden="true">
          <rect width="32" height="32" rx="8" fill="#287DFA"/>
          <text x="6.5" y="22.5" fill="#FFFFFF" font-family="Segoe UI, Arial, sans-serif" font-weight="800" font-size="18">T</text>
          <circle cx="23" cy="21" r="2.5" fill="#FFB400"/>
        </svg>
        <div>
          <div class="agg-title">Trip.com</div>
          <div class="agg-sub">Островок ↔ Trip.com (поиск и сверка)</div>
        </div>
      </button>
    </div>

    <div class="gsheet-row">
      <b style="white-space:nowrap;">Google Таблица:</b>
      <input type="text" id="gsheetUrl" class="inp inp-url" placeholder="Вставьте ссылку на Google Таблицу (https://docs.google.com/spreadsheets/d/...)">
      <span style="color:var(--muted);font-size:12.5px;">Строки от:</span>
      <input type="number" id="rowFrom" class="inp inp-num" placeholder="235" min="1">
      <span style="color:var(--muted);font-size:12.5px;">до:</span>
      <input type="number" id="rowTo" class="inp inp-num" placeholder="435" min="1">
      <button class="btn btn-blue" id="btnLoadGsheet" onclick="loadGoogleSheet()">📥 Подтянуть (ссылка, MID, Slug)</button>
      <label class="btn" style="cursor:pointer;">
        📂 Загрузить .xlsx
        <input type="file" id="xlsxInput" accept=".xlsx" style="display:none" onchange="uploadXlsx(this)">
      </label>
    </div>

    <div id="pasteHint" style="font-size:12.5px;color:var(--muted);margin-bottom:6px;">
      Или вставьте строки через <b>Ctrl+V</b> из Excel / Google Таблиц (ссылка на Островок, MID, Slug, опционально ссылка на Ozon):
    </div>
    <textarea id="pasteInput" oninput="PENDING_ROWS=null" onpaste="handlePasteWithLinks(event)" placeholder="https://ostrovok.ru/hotel/.../mid10135097/&#9;10135097&#9;hotel-slug&#10;https://ostrovok.ru/hotel/.../mid13366593/&#9;Нет на Ozon"></textarea>

    <div style="display:flex;gap:10px;align-items:center;margin-top:10px;flex-wrap:wrap;">
      <button class="btn btn-blue" id="btnStartCheck" onclick="startCheck()">▶ Найти ссылки и сверить пары (до 15 фото)</button>
      <button class="btn btn-red" id="btnStop" style="display:none" onclick="stopCheck()">⏹ Остановить</button>
      <span id="statusText" style="color:var(--muted);font-size:13px;">Готов к работе (поддерживает 200+ строк)</span>
    </div>
    <div class="progress-bar-wrap" id="progWrap" style="display:none">
      <div class="progress-bar" id="progBar"></div>
    </div>
  </div>

  <div class="stats-row" id="statsRow" style="display:none">
    <div class="stats-chips" id="statsChips"></div>
    <div class="pager" id="pagerTop"></div>
  </div>

  <div id="cardsList"></div>
  <div class="pager" id="pagerBottom" style="justify-content:center;margin-top:14px;"></div>
</div>

<div class="lightbox" id="lightbox" onclick="this.classList.remove('open')">
  <img id="lightboxImg" src="">
</div>

<div class="modal-bg" id="doneModal" onclick="if(event.target===this) closeDoneModal()">
  <div class="modal-box" style="max-width:520px;border-color:#2563eb;box-shadow:0 12px 36px rgba(0,0,0,0.55);">
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:12px;">
      <div style="display:flex;align-items:center;gap:10px;">
        <span style="display:inline-flex;align-items:center;justify-content:center;width:32px;height:32px;border-radius:8px;background:rgba(37,99,235,0.2);color:#60a5fa;font-size:17px;">✓</span>
        <div>
          <div style="font-size:16px;font-weight:700;color:#f1f5f9;">Обработка завершена</div>
          <div style="font-size:12px;color:#94a3b8;" id="doneSub">Все строки проверены</div>
        </div>
      </div>
      <button class="btn btn-sm" onclick="closeDoneModal()">✕</button>
    </div>
    <div id="doneStatsGrid" style="display:grid;grid-template-columns:repeat(2,1fr);gap:8px;margin-bottom:14px;"></div>
    <div style="display:flex;gap:8px;flex-wrap:wrap;justify-content:flex-end;">
      <button class="btn btn-green" onclick="closeDoneModal()">Готово</button>
    </div>
  </div>
</div>

<div class="modal-bg" id="copyModal" onclick="if(event.target===this) closeCopyModal()">
  <div class="modal-box">
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">
      <b style="font-size:16px;">Копирование нужных полей (для Excel / Google Таблиц)</b>
      <button class="btn btn-sm" onclick="closeCopyModal()">✕</button>
    </div>
    <div style="font-size:12.5px;color:var(--muted);">Отметьте столбцы, которые нужно скопировать:</div>
    <div class="chk-grid" id="copyFieldsGrid">
      <label class="chk-item"><input type="checkbox" value="row_num"> № строки</label>
      <label class="chk-item"><input type="checkbox" value="ostr_url"> ссылка на Островок</label>
      <label class="chk-item"><input type="checkbox" value="mid"> master_id (MID)</label>
      <label class="chk-item"><input type="checkbox" value="slug"> otahotel_id (Slug)</label>
      <label class="chk-item"><input type="checkbox" value="ozon_url" checked> url ozon</label>
      <label class="chk-item"><input type="checkbox" value="comment_skip" checked> comment (пропуск)</label>
      <label class="chk-item"><input type="checkbox" value="ozon_name" checked> hotel name</label>
      <label class="chk-item"><input type="checkbox" value="ozon_addr" checked> FullAddress</label>
      <label class="chk-item"><input type="checkbox" value="ostr_name"> our_hotel_name</label>
      <label class="chk-item"><input type="checkbox" value="city_en"> city_en</label>
      <label class="chk-item"><input type="checkbox" value="status"> Статус сверки</label>
      <label class="chk-item"><input type="checkbox" value="photo_sim"> Фото %</label>
      <label class="chk-item"><input type="checkbox" value="dist_m"> Карта (м)</label>
    </div>
    <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:10px;">
      <label style="font-size:13px;">Какие строки:
        <select id="copyRowFilter" class="btn btn-sm" onchange="updateCopyPreview()">
          <option value="all">Все строки (по порядку)</option>
          <option value="ok">Только ✅ Верно / Автоматч</option>
          <option value="found">Только где есть Ozon URL</option>
        </select>
      </label>
      <label style="font-size:13px;display:flex;align-items:center;gap:5px;cursor:pointer;">
        <input type="checkbox" id="copyWithHeaders" onchange="updateCopyPreview()"> С заголовками
      </label>
    </div>
    <textarea id="copyPreview" readonly style="min-height:150px;"></textarea>
    <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:10px;">
      <button class="btn" onclick="updateCopyPreview()">🔄 Обновить предпросмотр</button>
      <button class="btn btn-green" onclick="doCopySelectedFields()">📋 Копировать в буфер</button>
    </div>
  </div>
</div>

<script>
const DISPLAY_PHOTOS = 15;
let CURRENT_AGGREGATOR = 'ozon';
let ITEMS = [];
let PENDING_ROWS = null;
let POLL = null;
let PAGE = 1;
let PAGE_SIZE = 50;
let LAST_CARD_KEYS = {};
let WAS_RUNNING = false;

function openDoneModal() {
  const total = ITEMS.length;
  const matched = ITEMS.filter(x => x.status === 'matched' || x.decision === 'ok').length;
  const warn = ITEMS.filter(x => (!x.decision || x.decision === 'pending') && ((x.risk || 0) >= 2 || x.status === 'not_found' || x.status === 'found_cand')).length;
  const notFound = ITEMS.filter(x => x.status === 'not_found' || x.decision === 'not_found').length;
  const sub = document.getElementById('doneSub');
  const aggTitle = CURRENT_AGGREGATOR === 'booking' ? 'Booking.com' : (CURRENT_AGGREGATOR === 'trip' ? 'Trip.com' : 'Ozon Travel');
  if (sub) sub.textContent = `Режим: ${aggTitle} • Обработано ${total} строк`;
  const grid = document.getElementById('doneStatsGrid');
  if (grid) {
    grid.innerHTML = `
      <div style="background:var(--card2);border:1px solid var(--border);border-radius:8px;padding:10px 12px;">
        <div style="font-size:11.5px;color:var(--muted);">Всего строк</div>
        <div style="font-size:20px;font-weight:700;color:#f1f5f9;">${total}</div>
      </div>
      <div style="background:var(--card2);border:1px solid rgba(22,163,74,0.4);border-radius:8px;padding:10px 12px;">
        <div style="font-size:11.5px;color:var(--muted);">✅ Совпало / Матч</div>
        <div style="font-size:20px;font-weight:700;color:#4ade80;">${matched}</div>
      </div>
      <div style="background:var(--card2);border:1px solid rgba(217,119,6,0.4);border-radius:8px;padding:10px 12px;">
        <div style="font-size:11.5px;color:var(--muted);">⚠️ Требуют проверки</div>
        <div style="font-size:20px;font-weight:700;color:#fbbf24;">${warn}</div>
      </div>
      <div style="background:var(--card2);border:1px solid rgba(220,38,38,0.4);border-radius:8px;padding:10px 12px;">
        <div style="font-size:11.5px;color:var(--muted);">🚫 Не найдено</div>
        <div style="font-size:20px;font-weight:700;color:#f87171;">${notFound}</div>
      </div>
    `;
  }
  const m = document.getElementById('doneModal');
  if (m) m.classList.add('open');
}

function closeDoneModal() {
  const m = document.getElementById('doneModal');
  if (m) m.classList.remove('open');
}

function setAggregator(agg) {
  CURRENT_AGGREGATOR = (agg === 'booking' || agg === 'trip') ? agg : 'ozon';
  const ozBtn = document.getElementById('aggBtn_ozon');
  const bkBtn = document.getElementById('aggBtn_booking');
  const trBtn = document.getElementById('aggBtn_trip');
  if (ozBtn) ozBtn.className = 'agg-card' + (CURRENT_AGGREGATOR === 'ozon' ? ' active-ozon' : '');
  if (bkBtn) bkBtn.className = 'agg-card' + (CURRENT_AGGREGATOR === 'booking' ? ' active-booking' : '');
  if (trBtn) trBtn.className = 'agg-card' + (CURRENT_AGGREGATOR === 'trip' ? ' active-trip' : '');
  const hint = document.getElementById('pasteHint');
  const inp = document.getElementById('pasteInput');
  const btn = document.getElementById('btnStartCheck');
  const gbtn = document.getElementById('btnLoadGsheet');
  const idbtn = document.getElementById('btnCopyBkIds');
  if (idbtn) idbtn.style.display = (CURRENT_AGGREGATOR === 'booking') ? 'inline-flex' : 'none';
  if (CURRENT_AGGREGATOR === 'booking') {
    if (hint) hint.innerHTML = 'Или вставьте строки через <b>Ctrl+V</b> из Excel / Google Таблиц (<b>master_id</b> Островка и <b>external_id</b> Booking — два столбика):';
    if (inp) inp.placeholder = 'master_id\texternal_id\n7547854\t26240\n7619094\t462680';
    if (btn) btn.textContent = '▶ Найти и сверить Островок ↔ Booking (до 15 фото)';
    if (gbtn) gbtn.textContent = '📥 Подтянуть (master_id, external_id)';
  } else if (CURRENT_AGGREGATOR === 'trip') {
    if (hint) hint.innerHTML = 'Или вставьте строки через <b>Ctrl+V</b> из Excel / Google Таблиц (ссылки на Островок или гиперссылки «Открыть отель», MID):';
    if (inp) inp.placeholder = 'https://ostrovok.ru/hotel/.../mid10135097/\n10135097';
    if (btn) btn.textContent = '▶ Найти ссылки и сверить Островок ↔ Trip.com (до 15 фото)';
    if (gbtn) gbtn.textContent = '📥 Подтянуть (ссылка, MID, Slug)';
  } else {
    if (hint) hint.innerHTML = 'Или вставьте строки через <b>Ctrl+V</b> из Excel / Google Таблиц (ссылка на Островок, MID, Slug, опционально ссылка на Ozon):';
    if (inp) inp.placeholder = 'https://ostrovok.ru/hotel/.../mid10135097/\t10135097\thotel-slug\nhttps://ostrovok.ru/hotel/.../mid13366593/\tНет на Ozon';
    if (btn) btn.textContent = '▶ Найти ссылки и сверить пары (до 15 фото)';
    if (gbtn) gbtn.textContent = '📥 Подтянуть (ссылка, MID, Slug)';
  }
  PENDING_ROWS = null;
}

function zoomImg(src) {
  document.getElementById('lightboxImg').src = src;
  document.getElementById('lightbox').classList.add('open');
}

function esc(s) {
  return String(s || '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

function handlePasteWithLinks(e) {
  const cd = e.clipboardData || window.clipboardData;
  if (!cd) return;
  const html = cd.getData('text/html');
  if (!html || !html.includes('<a ') || !html.includes('<tr')) return;
  try {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const trs = Array.from(doc.querySelectorAll('tr'));
    if (!trs.length) return;
    const outLines = [];
    let foundHref = false;
    trs.forEach(tr => {
      const cells = Array.from(tr.querySelectorAll('td, th'));
      if (!cells.length) return;
      const rowVals = cells.map(td => {
        const a = td.querySelector('a[href]');
        const href = a ? (a.getAttribute('href') || '').trim() : '';
        if (href && /^https?:\/\//i.test(href)) {
          foundHref = true;
          return href;
        }
        return (td.innerText || td.textContent || '').replace(/[\r\n\t]+/g, ' ').trim();
      });
      outLines.push(rowVals.join('\t'));
    });
    if (foundHref && outLines.length) {
      e.preventDefault();
      const ta = document.getElementById('pasteInput');
      const start = ta.selectionStart || 0;
      const end = ta.selectionEnd || 0;
      const insertTxt = outLines.join('\n');
      ta.value = ta.value.slice(0, start) + insertTxt + ta.value.slice(end);
      ta.selectionStart = ta.selectionEnd = start + insertTxt.length;
      PENDING_ROWS = null;
    }
  } catch {}
}

async function loadGoogleSheet() {
  const url = document.getElementById('gsheetUrl').value.trim();
  const row_from = document.getElementById('rowFrom').value.trim();
  const row_to = document.getElementById('rowTo').value.trim();
  if (!url) { alert('Вставьте ссылку на Google Таблицу'); return; }
  const btn = document.getElementById('btnLoadGsheet');
  btn.disabled = true;
  btn.textContent = '⏳ Загрузка...';
  document.getElementById('statusText').textContent = 'Загрузка Google Таблицы (если таблица закрыта — откроется окно Chrome)...';
  const ctrl = new AbortController();
  const tm = setTimeout(() => ctrl.abort(), 95000);
  try {
    const r = await fetch('/api/load_gsheet', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ url, row_from, row_to, aggregator: CURRENT_AGGREGATOR }),
      signal: ctrl.signal
    });
    const d = await r.json();
    if (d.error) {
      alert(d.error);
      document.getElementById('statusText').textContent = 'Ошибка загрузки таблицы';
      return;
    }
    PENDING_ROWS = d.rows || [];
    document.getElementById('pasteInput').value = d.text || '';
    document.getElementById('statusText').textContent = `Подтянуто ${PENDING_ROWS.length} строк из Google Таблицы (ссылка, MID, Slug). Нажмите «Найти ссылки и сверить пары».`;
  } catch (e) {
    alert(e.name === 'AbortError'
      ? 'Превышено время ожидания загрузки Google Таблицы (95с). Попробуйте скачать её через «Файл → Скачать → .xlsx» и загрузить кнопкой «Загрузить .xlsx».'
      : ('Ошибка сети при загрузке Google Таблицы: ' + e));
    document.getElementById('statusText').textContent = 'Ошибка загрузки таблицы';
  } finally {
    clearTimeout(tm);
    btn.disabled = false;
    btn.textContent = CURRENT_AGGREGATOR === 'booking'
      ? '📥 Подтянуть (master_id, external_id)'
      : '📥 Подтянуть (ссылка, MID, Slug)';
  }
}

async function uploadXlsx(inp) {
  if (!inp.files || !inp.files[0]) return;
  const fd = new FormData();
  fd.append('file', inp.files[0]);
  const rf = document.getElementById('rowFrom').value.trim();
  const rt = document.getElementById('rowTo').value.trim();
  const qsParts = [`aggregator=${encodeURIComponent(CURRENT_AGGREGATOR)}`];
  if (rf) qsParts.push(`row_from=${encodeURIComponent(rf)}`);
  if (rt) qsParts.push(`row_to=${encodeURIComponent(rt)}`);
  const qs = '?' + qsParts.join('&');
  const r = await fetch('/api/parse_xlsx' + qs, { method: 'POST', body: fd });
  const d = await r.json();
  if (d.restored) {
    if (d.aggregator) setAggregator(d.aggregator);
    ITEMS = d.items || [];
    PENDING_ROWS = null;
    PAGE = 1;
    LAST_CARD_KEYS = {};
    document.getElementById('progWrap').style.display = 'none';
    document.getElementById('statsRow').style.display = 'flex';
    document.getElementById('statusText').textContent = `Открыт отработанный отчёт: ${ITEMS.length} строк`;
    renderStats();
    renderList(true);
  } else if (d.rows) {
    PENDING_ROWS = d.rows;
    document.getElementById('pasteInput').value = d.text || '';
    document.getElementById('statusText').textContent = `Загружен Excel (${d.rows.length} строк). Нажмите «Найти ссылки и сверить пары».`;
  } else {
    alert(d.error || 'Не удалось прочитать Excel');
  }
  inp.value = '';
}

async function startCheck() {
  const raw = document.getElementById('pasteInput').value.trim();
  if (!raw && (!PENDING_ROWS || !PENDING_ROWS.length)) {
    alert('Вставьте строки, загрузите .xlsx или подтяните Google Таблицу');
    return;
  }
  if (CURRENT_AGGREGATOR === 'ozon' && raw && !raw.toLowerCase().includes('ozon.ru') && !raw.toLowerCase().includes('ostrovok.ru')) {
    const firstLines = raw.split(/\r?\n/).slice(0, 5).filter(Boolean);
    const looksLikeTwoIds = firstLines.some(ln => /^\s*\d{5,10}[\t\s,;]+\d{3,12}\s*$/.test(ln) || /external_id|external_code/i.test(ln));
    if (looksLikeTwoIds && confirm('Похоже, вы вставили пару кодов (master_id + external_id для Booking.com), а сверху выбран Ozon Travel. Переключиться на Booking.com?')) {
      setAggregator('booking');
      document.getElementById('pasteInput').value = raw;
    }
  }
  PAGE = 1;
  LAST_CARD_KEYS = {};
  document.getElementById('btnStop').style.display = 'inline-flex';
  document.getElementById('progWrap').style.display = 'block';
  document.getElementById('statsRow').style.display = 'flex';
  WAS_RUNNING = true;
  await fetch('/api/start', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ raw, rows: PENDING_ROWS, aggregator: CURRENT_AGGREGATOR })
  });
  if (POLL) clearInterval(POLL);
  POLL = setInterval(pollState, 1200);
  pollState();
}

async function stopCheck() {
  await fetch('/api/stop', { method: 'POST' });
}

async function pollState() {
  const r = await fetch('/api/state');
  const d = await r.json();
  if (d.aggregator && d.aggregator !== CURRENT_AGGREGATOR && !ITEMS.length) {
    setAggregator(d.aggregator);
  }
  ITEMS = d.items || [];
  const pct = d.total ? Math.round((d.done / d.total) * 100) : 0;
  document.getElementById('progBar').style.width = pct + '%';
  document.getElementById('statusText').textContent = d.running
    ? `Обработано ${d.done} из ${d.total}: ${d.current || ''}`
    : `Готово: обработано ${d.done} из ${d.total}`;
  if (d.running) WAS_RUNNING = true;
  if (!d.running) {
    document.getElementById('btnStop').style.display = 'none';
    if (POLL) { clearInterval(POLL); POLL = null; }
    if (WAS_RUNNING && ITEMS.length > 0) {
      WAS_RUNNING = false;
      openDoneModal();
    }
  }
  renderStats();
  renderList(false);
}

function renderStats() {
  const total = ITEMS.length;
  const warn = ITEMS.filter(x => (!x.decision || x.decision === 'pending') && ((x.risk || 0) >= 2 || x.status === 'not_found' || x.status === 'found_cand')).length;
  const matched = ITEMS.filter(x => x.status === 'matched' || x.decision === 'ok').length;
  const addrDec = ITEMS.filter(x => x.decision === 'addr' || (x.flags || []).includes('addr')).length;
  const nameDec = ITEMS.filter(x => x.decision === 'name' || (x.flags || []).includes('name')).length;
  const rebrandDec = ITEMS.filter(x => (x.flags || []).includes('rebrand')).length;
  const errDec = ITEMS.filter(x => x.decision === 'err').length;
  document.getElementById('statsChips').innerHTML = `
    <div class="stat">Всего: <b>${total}</b></div>
    <div class="stat">Требуют проверки: <b style="color:#fbbf24">${warn}</b></div>
    <div class="stat">✅ Матч: <b style="color:#4ade80">${matched}</b></div>
    <div class="stat">📍 Адрес: <b style="color:#60a5fa">${addrDec}</b></div>
    <div class="stat">🏷 Название: <b style="color:#c084fc">${nameDec}</b></div>
    <div class="stat">🔄 Ребрендинг: <b style="color:#38bdf8">${rebrandDec}</b></div>
    <div class="stat">❌ CRM: <b style="color:#f87171">${errDec}</b></div>
  `;
}

function getFilteredItems() {
  const mode = document.getElementById('filterMode').value;
  let arr = ITEMS.map((it, idx) => ({ it, idx }));
  if (mode === 'todo') {
    arr = arr.filter(x => !x.it.decision || x.it.decision === 'pending');
  } else if (mode === 'risk') {
    arr = arr.filter(x => !x.it.decision || x.it.decision === 'pending');
    arr.sort((a, b) => (b.it.risk || 0) - (a.it.risk || 0));
  } else if (mode === 'matched') {
    arr = arr.filter(x => x.it.decision === 'ok' || x.it.status === 'matched');
  } else if (mode === 'addr') {
    arr = arr.filter(x => x.it.decision === 'addr' || (x.it.flags || []).includes('addr'));
  } else if (mode === 'name') {
    arr = arr.filter(x => x.it.decision === 'name' || (x.it.flags || []).includes('name'));
  } else if (mode === 'rebrand') {
    arr = arr.filter(x => (x.it.flags || []).includes('rebrand'));
  } else if (mode === 'err') {
    arr = arr.filter(x => x.it.decision === 'err');
  }
  return arr;
}

function renderPagers(totalFiltered) {
  const size = PAGE_SIZE <= 0 ? Math.max(1, totalFiltered) : PAGE_SIZE;
  const totalPages = Math.max(1, Math.ceil(totalFiltered / size));
  if (PAGE > totalPages) PAGE = totalPages;
  const start = (PAGE - 1) * size + 1;
  const end = Math.min(totalFiltered, PAGE * size);
  const html = totalFiltered ? `
    <select class="btn btn-sm" onchange="PAGE_SIZE=Number(this.value); PAGE=1; renderList(true)">
      <option value="25" ${PAGE_SIZE===25?'selected':''}>По 25</option>
      <option value="50" ${PAGE_SIZE===50?'selected':''}>По 50</option>
      <option value="100" ${PAGE_SIZE===100?'selected':''}>По 100</option>
      <option value="0" ${PAGE_SIZE===0?'selected':''}>Все (${totalFiltered})</option>
    </select>
    <button class="btn btn-sm" ${PAGE<=1?'disabled':''} onclick="PAGE--; renderList(true); window.scrollTo(0,0)">← Назад</button>
    <span style="font-size:12.5px;color:var(--muted);">Стр. <b>${PAGE}</b> из <b>${totalPages}</b> (${start}–${end} из ${totalFiltered})</span>
    <button class="btn btn-sm" ${PAGE>=totalPages?'disabled':''} onclick="PAGE++; renderList(true); window.scrollTo(0,0)">Вперёд →</button>
  ` : '';
  document.getElementById('pagerTop').innerHTML = html;
  document.getElementById('pagerBottom').innerHTML = html;
}

function cardRenderKey(it) {
  const ostr = it.ostr || {};
  const oz = it.ozon || {};
  return JSON.stringify([
    it.status, it.risk, it.decision, it.ostr_photo_offset || 0, it.ozon_photo_offset || 0,
    (ostr.images || []).length, ostr.name, oz.url, (oz.images || []).length,
    (it.candidates || []).length, (it.alerts || []).length, it.flags || []
  ]);
}

function buildCardHtml(it, idx) {
  const ostr = it.ostr || {};
  const oz = it.ozon || null;
  const m = (oz && oz.metrics) ? oz.metrics : {};
  const riskCls = it.decision === 'ok' ? 'dec-ok' : (it.decision === 'err' ? 'dec-err' : `risk-${it.risk || 0}`);

  const allOImgs = ostr.images || [];
  const oOff = it.ostr_photo_offset || 0;
  const oImgs = allOImgs.slice(oOff, oOff + DISPLAY_PHOTOS);
  const oRangeTxt = allOImgs.length ? `${oOff + 1}–${Math.min(allOImgs.length, oOff + oImgs.length)} из ${allOImgs.length}` : '0 фото';

  const allZImgs = (oz && oz.images) ? oz.images : [];
  const zOff = it.ozon_photo_offset || 0;
  const zImgs = allZImgs.slice(zOff, zOff + DISPLAY_PHOTOS);
  const zRangeTxt = allZImgs.length ? `${zOff + 1}–${Math.min(allZImgs.length, zOff + zImgs.length)} из ${allZImgs.length}` : '0 фото';

  const badges = [];
  if (m.score !== undefined) {
    const cls = m.is_match ? 'b-ok' : 'b-warn';
    badges.push(`<span class="badge ${cls}">Матч: ${m.score}%</span>`);
  }
  if (m.photo_sim !== undefined) {
    const cls = m.photo_sim >= 75 ? 'b-ok' : (m.photo_sim >= 60 ? 'b-warn' : 'b-err');
    badges.push(`<span class="badge ${cls}">Фото: ${m.photo_sim}%</span>`);
  }
  if (m.dist_m !== undefined && m.dist_m !== null) {
    const cls = m.dist_m <= 250 ? 'b-ok' : 'b-warn';
    badges.push(`<span class="badge ${cls}">Карта: ${m.dist_m} м</span>`);
  }
  if (m.addr_sim !== undefined) badges.push(`<span class="badge">Адрес: ${m.addr_sim}%</span>`);
  (it.alerts || []).forEach(al => {
    const cls = al.includes('404') || al.includes('Конфликт') || al.includes('Дубль') ? 'b-err' : (al.includes('Автоматч') ? 'b-ok' : 'b-warn');
    badges.push(`<span class="badge ${cls}">${esc(al)}</span>`);
  });

  const candTabs = (it.candidates && it.candidates.length > 0)
    ? `<div class="cand-tabs">${it.candidates.map((c, ci) => `
        <button class="cand-tab ${oz && oz.url === c.url ? 'active' : ''}" onclick="pickCand(${idx}, ${ci})">
          Кандидат ${ci+1} (${c.metrics?.is_match ? '✅ ' : ''}Фото ${c.metrics?.photo_sim ?? 0}%)
        </button>`).join('')}</div>`
    : '';

  const aggCard = it.aggregator || CURRENT_AGGREGATOR;
  const isBk = aggCard === 'booking';
  const isTrip = aggCard === 'trip';
  const partnerLabel = isBk ? 'Booking.com' : (isTrip ? 'Trip.com' : 'Ozon Travel');
  const notFoundLabel = isBk ? 'Нет на Booking' : (isTrip ? 'Нет на Trip' : 'Нет на Озон');
  const qDomain = isBk ? 'booking.com' : (isTrip ? 'ru.trip.com/hotels' : 'ozon.ru/travel');
  const qName = encodeURIComponent((ostr.name || '') + ' ' + (ostr.city || '') + ' ' + qDomain);
  const qMail = `https://go.mail.ru/search?q=${qName}`;
  const qGoogle = `https://www.google.com/search?q=${qName}`;

  return `
  <div class="pair-card ${riskCls}" id="card_${idx}">
    <div class="pair-head">
      <div class="badges">
        <b>#${it.row_num}</b>
        ${badges.join('')}
      </div>
      <div class="controls">
        <button class="btn btn-sm ${it.decision==='ok'?'btn-green':''}" onclick="setDec(${idx}, 'ok')">✅ Матч</button>
        <button class="btn btn-sm ${((it.flags||[]).includes('addr')||it.decision==='addr')?'btn-blue':''}" onclick="toggleFlag(${idx}, 'addr')">📍 Адрес</button>
        <button class="btn btn-sm ${((it.flags||[]).includes('name')||it.decision==='name')?'btn-purple':''}" onclick="toggleFlag(${idx}, 'name')">🏷 Название</button>
        <button class="btn btn-sm ${(it.flags||[]).includes('rebrand')?'btn-blue':''}" onclick="toggleFlag(${idx}, 'rebrand')">🔄 Ребрендинг</button>
        <button class="btn btn-sm ${it.decision==='err'?'btn-red':''}" onclick="setDec(${idx}, 'err')">❌ CRM</button>
        <button class="btn btn-sm ${it.decision==='not_found'?'btn-amber':''}" onclick="setDec(${idx}, 'not_found')">🚫 ${notFoundLabel}</button>
      </div>
    </div>
    <div class="panels">
      <div class="panel">
        <div class="panel-title">
          <div>
            <div class="panel-name">${esc(ostr.name || 'Островок')}</div>
            <div class="panel-addr">${esc(ostr.address || '')} (${oRangeTxt})</div>
          </div>
          <div class="panel-actions">
            <button class="btn btn-sm btn-amber" onclick="swapPhotos(${idx}, 'ostr')" title="Показать следующие 15 фото или обновить">🔄 Смена</button>
            <a class="btn btn-sm" href="${esc(ostr.url || it.ostr_url)}" target="_blank" rel="noopener">Перейти на Островок ↗</a>
          </div>
        </div>
        <div class="photos">
          ${oImgs.map(u => `<img src="${esc(u)}" referrerpolicy="no-referrer" onerror="if(!this.dataset.fb){this.dataset.fb=1;this.src='/api/img?u='+encodeURIComponent('${esc(u)}')}" onclick="zoomImg(this.src)">`).join('') || '<span style="color:var(--muted)">Нет фото</span>'}
        </div>
      </div>
      <div class="panel">
        ${candTabs}
        <div class="panel-title">
          <div>
            <div class="panel-name">${esc(oz ? (oz.name || partnerLabel) : ('Объект на ' + partnerLabel + ' не выбран'))}</div>
            <div class="panel-addr">${esc(oz ? (oz.address || '') : '')} ${oz ? `(${zRangeTxt})` : ''}</div>
          </div>
          <div class="panel-actions">
            ${oz && oz.url ? `<button class="btn btn-sm btn-amber" onclick="swapPhotos(${idx}, 'ozon')" title="Показать следующие 15 фото или обновить">🔄 Смена</button>` : ''}
            ${oz && oz.url ? `<a class="btn btn-sm btn-blue" href="${esc(oz.url)}" target="_blank" rel="noopener">Перейти на ${isBk ? 'Booking' : (isTrip ? 'Trip.com' : 'Ozon')} ↗</a>` : ''}
          </div>
        </div>
        <div class="photos">
          ${zImgs.map(u => `<img src="${esc(u)}" referrerpolicy="no-referrer" onerror="if(!this.dataset.fb){this.dataset.fb=1;this.src='/api/img?u='+encodeURIComponent('${esc(u)}')}" onclick="zoomImg(this.src)">`).join('') || '<span style="color:var(--muted)">Нет фото или кандидат не выбран</span>'}
        </div>
        <div class="manual-row">
          <input type="text" id="man_${idx}" value="${esc(oz ? oz.url : '')}" placeholder="${isBk ? 'Вставьте ссылку Booking.com или external_id...' : (isTrip ? 'Вставьте ссылку Trip.com вручную...' : 'Вставьте ссылку Ozon Travel вручную...')}">
          <button class="btn btn-sm btn-blue" onclick="loadManual(${idx})">🔗 Привязать</button>
          <a class="btn btn-sm" href="${qMail}" target="_blank" rel="noopener">🔎 Mail.ru</a>
          <a class="btn btn-sm" href="${qGoogle}" target="_blank" rel="noopener">Google</a>
          ${(isBk || isTrip) ? '' : `<button class="btn btn-sm" onclick="openOzonCopy('${esc(ostr.name || '')}')">🏨 Ozon</button>`}
        </div>
      </div>
    </div>
  </div>`;
}

function renderList(forceFull = true) {
  const arr = getFilteredItems();
  renderPagers(arr.length);
  const size = PAGE_SIZE <= 0 ? Math.max(1, arr.length) : PAGE_SIZE;
  const pageSlice = arr.slice((PAGE - 1) * size, PAGE * size);
  const root = document.getElementById('cardsList');

  if (forceFull || root.children.length !== pageSlice.length) {
    LAST_CARD_KEYS = {};
    root.innerHTML = pageSlice.map(({ it, idx }) => {
      LAST_CARD_KEYS[idx] = cardRenderKey(it);
      return buildCardHtml(it, idx);
    }).join('');
    return;
  }

  // Инкрементальное обновление: перерисовываем только изменившиеся карточки на текущей странице
  pageSlice.forEach(({ it, idx }) => {
    const k = cardRenderKey(it);
    if (LAST_CARD_KEYS[idx] !== k) {
      LAST_CARD_KEYS[idx] = k;
      const el = document.getElementById('card_' + idx);
      if (el) {
        el.outerHTML = buildCardHtml(it, idx);
      } else {
        renderList(true);
      }
    }
  });
}

function updateSingleCard(idx) {
  const el = document.getElementById('card_' + idx);
  if (el && ITEMS[idx]) {
    LAST_CARD_KEYS[idx] = cardRenderKey(ITEMS[idx]);
    el.outerHTML = buildCardHtml(ITEMS[idx], idx);
  } else {
    renderList(true);
  }
}

async function swapPhotos(idx, side) {
  const r = await fetch('/api/swap_photos', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ idx, side })
  });
  const d = await r.json();
  if (d.item) {
    ITEMS[idx] = d.item;
    updateSingleCard(idx);
  }
}

async function setDec(idx, dec) {
  await fetch('/api/decision', {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ idx, decision: dec })
  });
  ITEMS[idx].decision = dec;
  renderStats();
  renderList(true);
}

async function toggleFlag(idx, flag) {
  const r = await fetch('/api/toggle_flag', {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ idx, flag })
  });
  const d = await r.json();
  if (d.flags !== undefined) {
    ITEMS[idx].flags = d.flags;
    renderStats();
    updateSingleCard(idx);
  }
}

async function pickCand(idx, ci) {
  await fetch('/api/pick_cand', {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ idx, cand_idx: ci })
  });
  ITEMS[idx].ozon = ITEMS[idx].candidates[ci];
  ITEMS[idx].ozon_photo_offset = 0;
  updateSingleCard(idx);
}

async function loadManual(idx) {
  const url = document.getElementById('man_' + idx).value.trim();
  if (!url) return;
  const r = await fetch('/api/manual_url', {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ idx, url })
  });
  const d = await r.json();
  if (d.item) {
    ITEMS[idx] = d.item;
    renderStats();
    updateSingleCard(idx);
    const btn = document.querySelector(`#card_${idx} .manual-row button.btn-blue`);
    if (btn) {
      btn.textContent = '✓ Привязано';
      setTimeout(() => { if (btn) btn.textContent = '🔗 Привязать'; }, 1500);
    }
  } else {
    alert(d.error || 'Не удалось загрузить ссылку Ozon');
  }
}

function openOzonCopy(name) {
  if (navigator.clipboard && name) navigator.clipboard.writeText(name).catch(() => {});
  window.open('https://www.ozon.ru/travel/hotels/', '_blank', 'noopener');
}

function copyLinksColumn() {
  const lines = ITEMS.map(it => {
    if (it.decision === 'not_found') return 'Нет на Ozon';
    return (it.ozon && it.ozon.url) ? it.ozon.url : (it.ozon_url || '');
  });
  navigator.clipboard.writeText(lines.join('\n')).then(() => {
    alert(`Скопировано ${lines.length} строк в буфер обмена!`);
  });
}

function copyBookingIds() {
  const lines = ITEMS.map(it => {
    const oz = it.ozon || {};
    const isNotFound = (it.decision === 'not_found') || (!oz.url && !(it.booking_url || ''));
    return String(isNotFound ? (it.ext_id || '') : (oz.hotel_id || oz.external_id || it.ext_id || '')).replace(/[\r\n\t]+/g, ' ');
  });
  navigator.clipboard.writeText(lines.join('\n')).then(() => {
    alert(`Скопировано ${lines.length} ID (столбец external_id). Вставляйте в столбец external_id!`);
  });
}

function copyForWorkSheet() {
  const isBk = CURRENT_AGGREGATOR === 'booking';
  const isTrip = CURRENT_AGGREGATOR === 'trip';
  const tsvLines = [];
  ITEMS.forEach(it => {
    const oz = it.ozon || {};
    const fallbackUrl = isBk ? (it.booking_url || '') : (isTrip ? (it.trip_url || '') : (it.ozon_url || ''));
    const isNotFound = (it.decision === 'not_found') || (!oz.url && !fallbackUrl);
    const isDirectUrl = (u) => {
      if (!u) return false;
      if (isBk) return /booking\.com\/hotel\/[a-z]{2}\//i.test(u);
      if (isTrip) return /trip\.com\/hotels\//i.test(u);
      return /ozon\.ru\/travel\/hotels\/product\//i.test(u);
    };
    const rawUrl = oz.url || fallbackUrl || '';
    const ozUrl = (isNotFound || !isDirectUrl(rawUrl)) ? '' : rawUrl;
    const hName = isNotFound ? '' : (oz.name || '');
    const hAddr = isNotFound ? '' : (oz.address || '');

    let cols;
    if (isTrip) {
      const trExt = isNotFound ? '' : (oz.hotelId || oz.external_id || '');
      const trCountry = isNotFound ? '' : (oz.countryEnName || it.country_en || '');
      const trCity = isNotFound ? '' : (oz.cityEnName || it.city_en || '');
      cols = [ozUrl, trExt, hName, hAddr, trCountry, trCity];
    } else {
      cols = [ozUrl, '', hName, hAddr];
    }
    tsvLines.push(cols.map(v => String(v).replace(/[\r\n\t]+/g, ' ')).join('\t'));
  });

  const tsvText = tsvLines.join('\n');
  const colLabel = isBk ? 'url booking' : (isTrip ? 'url_trip' : 'url ozon');
  const msg = isTrip
    ? `Скопировано ${tsvLines.length} строк (url_trip | external_id | name | address | country_en | city_en). Вставляйте в столбец url_trip!`
    : `Скопировано ${tsvLines.length} строк (${colLabel} | пропуск 1 колонки | hotel name | FullAddress). Вставляйте в колонку ${colLabel}!`;

  navigator.clipboard.writeText(tsvText).then(() => alert(msg));
}

function openCopyModal() {
  updateCopyPreview();
  document.getElementById('copyModal').classList.add('open');
}

function closeCopyModal() {
  document.getElementById('copyModal').classList.remove('open');
}

function updateCopyPreview() {
  const checks = Array.from(document.querySelectorAll('#copyFieldsGrid input[type=checkbox]:checked')).map(x => x.value);
  const rowFilter = document.getElementById('copyRowFilter').value;
  const withHeaders = document.getElementById('copyWithHeaders').checked;

  const headerMap = {
    row_num: 'Строка', ostr_url: 'ссылка на Островок', mid: 'master_id', slug: 'otahotel_id',
    ozon_url: 'url ozon', comment_skip: 'comment', ozon_name: 'hotel name', ozon_addr: 'FullAddress',
    ostr_name: 'our_hotel_name', city_en: 'city_en', status: 'Статус', photo_sim: 'Фото %', dist_m: 'Карта (м)'
  };

  let rows = ITEMS;
  if (rowFilter === 'ok') rows = rows.filter(x => x.decision === 'ok' || x.status === 'matched');
  else if (rowFilter === 'found') rows = rows.filter(x => x.ozon && x.ozon.url);

  const lines = [];
  if (withHeaders && checks.length) {
    lines.push(checks.map(c => headerMap[c] || c).join('\t'));
  }
  rows.forEach(it => {
    const ostr = it.ostr || {};
    const oz = it.ozon || {};
    const m = oz.metrics || {};
    const decMap = { ok: 'Матч', addr: 'Адрес', name: 'Название', err: 'CRM', other: 'Другое', not_found: 'Нет на Озон' };
    const fl = (it.flags || []).map(f => ({ addr: 'Адрес', name: 'Название', rebrand: 'Ребрендинг' }[f] || f));
    let st = decMap[it.decision] || (it.status === 'matched' ? 'Автоматч' : (oz.url ? 'Проверка' : 'Нет на Ozon'));
    if (it.decision === 'ok' && fl.length) st = `Матч (${fl.join(', ')})`;
    const isNotFound = (it.decision === 'not_found') || (!oz.url && !it.ozon_url);
    const ozUrl = isNotFound ? '' : (oz.url || it.ozon_url || '');
    const vals = {
      row_num: it.row_num || '',
      ostr_url: ostr.url || it.ostr_url || '',
      mid: it.mid || '',
      slug: it.slug || '',
      ozon_url: ozUrl,
      comment_skip: '',
      ozon_name: isNotFound ? '' : (oz.name || ''),
      ozon_addr: isNotFound ? '' : (oz.address || ''),
      ostr_name: ostr.name || '',
      city_en: ostr.city || '',
      status: st,
      photo_sim: m.photo_sim !== undefined ? m.photo_sim : '',
      dist_m: m.dist_m !== undefined && m.dist_m !== null ? m.dist_m : ''
    };
    lines.push(checks.map(c => String(vals[c] ?? '').replace(/[\r\n\t]+/g, ' ')).join('\t'));
  });
  document.getElementById('copyPreview').value = lines.join('\n');
}

function doCopySelectedFields() {
  updateCopyPreview();
  const txt = document.getElementById('copyPreview').value;
  navigator.clipboard.writeText(txt).then(() => {
    alert('Скопировано в буфер обмена! Можно вставлять (Ctrl+V) в Google Таблицы или Excel.');
    closeCopyModal();
  });
}

function exportExcel() {
  window.location.href = '/api/export_xlsx';
}

async function shutdownApp() {
  if (!confirm('Закрыть HotelMatcherSuite?')) return;
  try { await fetch('/api/shutdown', { method: 'POST' }); } catch {}
  document.body.innerHTML = '<div style="display:flex;align-items:center;justify-content:center;height:100vh;font-family:Segoe UI,sans-serif;font-size:18px;color:#e2e8f0;background:#0f172a;">✅ Программа закрыта. Эту вкладку можно закрыть крестиком.</div>';
  setTimeout(() => window.close(), 300);
}
</script>
</body>
</html>
"""


class ServerState:
    def __init__(self):
        self.engine = SuiteEngine()
        self.aggregator = "ozon"
        self.items = []
        self.orig_rows_meta = {}
        self.orig_col_count = 0
        self.running = False
        self.stop_flag = False
        self.done = 0
        self.total = 0
        self.current = ""
        self.lock = threading.Lock()

    def parse_raw_rows(self, raw_text, aggregator="ozon"):
        rows = []
        for idx, line in enumerate(raw_text.splitlines(), 1):
            line = line.strip("\r\n")
            if not line.strip():
                continue
            low_line = line.lower()
            if idx == 1 and any(h in low_line for h in ("master_id", "external_id", "external_code")) and "http" not in low_line:
                continue
            parts = line.split("\t") if "\t" in line else re.split(r"\s{2,}|;|,", line)
            ostr_u, ozon_u, bk_u, tr_u, mid_v, ext_v, slug_v = "", "", "", "", "", "", ""
            for p in parts:
                ps = p.strip()
                if not ostr_u and "ostrovok.ru" in ps.lower():
                    ostr_u = ps
                elif not ozon_u and "ozon.ru" in ps.lower():
                    ozon_u = ps
                elif not bk_u and "booking.com/hotel" in ps.lower():
                    bk_u = ps
                elif not tr_u and "trip.com/hotels" in ps.lower():
                    tr_u = ps
                elif not mid_v and not (ostr_u and re.search(r"(?:mid|hotel_id=)\d+", ostr_u, re.I)) and ps.isdigit() and 4 <= len(ps) <= 10:
                    mid_v = ps
                elif aggregator == "booking" and not ext_v and ps.isdigit() and 3 <= len(ps) <= 12:
                    ext_v = ps
                elif not slug_v and ps and " " not in ps and "-" in ps and "http" not in ps.lower():
                    slug_v = ps
            ostr_u, mid_c, slug_c = extract_mid_and_slug(ostr_u, mid_v, slug_v)
            if ostr_u or mid_c:
                if idx not in self.orig_rows_meta:
                    self.orig_rows_meta[idx] = [{"val": p.strip(), "link": ""} for p in parts]
                    self.orig_col_count = max(self.orig_col_count, len(parts))
                rows.append({
                    "row_num": idx,
                    "ostr_url": ostr_u,
                    "mid": mid_c,
                    "ext_id": ext_v,
                    "slug": slug_c,
                    "ozon_url": ozon_u,
                    "booking_url": bk_u,
                    "trip_url": tr_u,
                })
        return rows

    def start_batch(self, raw_text="", pre_rows=None, aggregator="ozon"):
        agg = aggregator if aggregator in ("booking", "trip") else "ozon"
        rows = pre_rows if (pre_rows and len(pre_rows) > 0) else self.parse_raw_rows(raw_text, aggregator=agg)
        with self.lock:
            self.aggregator = agg
            self.items = [
                {
                    **r,
                    "aggregator": agg,
                    "mode": "pair" if (agg == "booking" or (agg == "trip" and r.get("trip_url")) or (r.get("ozon_url") and "ozon.ru" in r.get("ozon_url", "").lower())) else "search",
                    "risk": 0,
                    "alerts": [],
                    "ostr": None,
                    "ozon": None,
                    "candidates": [],
                    "decision": "pending",
                    "ostr_photo_offset": 0,
                    "ozon_photo_offset": 0,
                }
                for r in rows
            ]
            self.total = len(rows)
            self.done = 0
            self.running = True
            self.stop_flag = False
            self.current = "Запуск..."
        threading.Thread(target=self._worker, args=(rows, agg), daemon=True).start()

    def _worker(self, rows, agg="ozon"):
        from concurrent.futures import ThreadPoolExecutor
        hotel_id_map = {}
        empty_streak = 0
        prefetch_pool = ThreadPoolExecutor(max_workers=3)
        for i, row in enumerate(rows):
            if self.stop_flag:
                break
            # Фоновая предзагрузка следующих 4 страниц Островка в кэш
            for pf_i in range(i + 1, min(len(rows), i + 5)):
                pf_r = rows[pf_i]
                prefetch_pool.submit(
                    self.engine.ostr.fetch_hotel_data,
                    pf_r.get("ostr_url"),
                    pf_r.get("mid") or None,
                    pf_r.get("slug") or None,
                )
            if i > 0 and i % 15 == 0:
                with self.lock:
                    self.current = "Передышка 5с (защита от лимитов)..."
                for _ in range(5):
                    if self.stop_flag:
                        break
                    time.sleep(1.0)
            with self.lock:
                self.current = row.get("ostr_url") or f"MID {row.get('mid', '')}"
            try:
                row_in = dict(row)
                row_in["aggregator"] = agg
                res = self.engine.process_row(row_in)
                if res.get("mode") == "search" and not res.get("candidates"):
                    empty_streak += 1
                    if empty_streak >= 3:
                        empty_streak = 0
                        with self.lock:
                            self.current = "Пауза 15с (поисковик просит передышку) и повтор..."
                        for _ in range(15):
                            if self.stop_flag:
                                break
                            time.sleep(1.0)
                        if not self.stop_flag:
                            res = self.engine.process_row(row_in)
                else:
                    empty_streak = 0
            except Exception as e:
                logger.error(f"Row {row.get('row_num')} error: {e}")
                res = {
                    **row,
                    "mode": "search",
                    "status": "error",
                    "risk": 3,
                    "alerts": [f"Ошибка обработки: {e}"],
                    "ostr": {"url": row.get("ostr_url", ""), "name": "Ошибка", "address": "", "images": []},
                    "ozon": None,
                    "candidates": [],
                    "decision": "pending",
                    "ostr_photo_offset": 0,
                    "ozon_photo_offset": 0,
                }

            oz = res.get("ozon")
            if oz and oz.get("hotelId"):
                hid = str(oz["hotelId"])
                if hid in hotel_id_map:
                    res["alerts"].append(f"Дубль hotelId со строкой #{hotel_id_map[hid]}")
                    res["risk"] = max(res.get("risk", 0), 3)
                else:
                    hotel_id_map[hid] = res["row_num"]
            with self.lock:
                self.items[i] = res
                self.done = i + 1
        with self.lock:
            self.running = False
            self.current = ""
        prefetch_pool.shutdown(wait=False)


STATE = ServerState()


class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        pass

    def _send_json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/":
            body = UI_HTML.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif parsed.path == "/api/img":
            qs = urllib.parse.parse_qs(parsed.query)
            img_u = (qs.get("u") or [""])[0]
            if not _is_safe_public_url(img_u, ("ostrovok.ru", "ozonusercontent.com", "bstatic.com", "tripcdn.com")):
                self.send_error(403)
                return
            try:
                r = _req_proxy.get(img_u, headers={"User-Agent": "Mozilla/5.0"}, timeout=10)
                if r.status_code == 200:
                    ct = r.headers.get("Content-Type", "image/jpeg")
                    self.send_response(200)
                    self.send_header("Content-Type", ct)
                    self.send_header("Cache-Control", "public, max-age=86400")
                    self.send_header("Content-Length", str(len(r.content)))
                    self.end_headers()
                    self.wfile.write(r.content)
                    return
            except Exception:
                pass
            self.send_error(502)
        elif parsed.path == "/api/state":
            with STATE.lock:
                self._send_json({
                    "aggregator": STATE.aggregator,
                    "running": STATE.running,
                    "done": STATE.done,
                    "total": STATE.total,
                    "current": STATE.current,
                    "items": STATE.items,
                })
        elif parsed.path == "/api/export_xlsx":
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Результаты"

            thin = Side(border_style="thin", color="CBD5E1")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)
            align = Alignment(vertical="center", wrap_text=False)
            head_fill = PatternFill("solid", fgColor="E2E8F0")
            head_font = Font(bold=True, color="0F172A")
            green_sep_fill = PatternFill("solid", fgColor="22C55E")
            link_font = Font(color="005BFF", underline="single")
            red_text = Font(color="DC2626")
            warn_fill = PatternFill("solid", fgColor="FEF3C7")
            err_fill = PatternFill("solid", fgColor="FEE2E2")
            ok_fill = PatternFill("solid", fgColor="DCFCE7")
            orange_fill = PatternFill("solid", fgColor="FED7AA")

            with STATE.lock:
                agg_snap = STATE.aggregator
                items_snap = list(STATE.items)
                orig_meta = dict(STATE.orig_rows_meta)
                orig_cols = max(STATE.orig_col_count, 5)

            main_headers = [
                "data", "user", "ссылка на Островок", "master_id", "external_id" if agg_snap == "booking" else "otahotel_id",
                "url booking" if agg_snap == "booking" else ("url trip" if agg_snap == "trip" else "url ozon"), "comment", "hotel name", "FullAddress", "our_hotel_name", "city_en",
            ]
            diag_headers = ["Статус сверки", "Фото %", "Карта (м)", "Причина / Замечания"]

            sep_col = len(main_headers) + 1
            for c_i, h_txt in enumerate(main_headers, 1):
                cell = ws.cell(1, c_i, h_txt)
                cell.fill = head_fill
                cell.font = head_font
                cell.alignment = align
                cell.border = border

            ws.cell(1, sep_col, "").fill = green_sep_fill

            for r_i, h_txt in enumerate(diag_headers, sep_col + 1):
                cell = ws.cell(1, r_i, h_txt)
                cell.fill = head_fill
                cell.font = head_font
                cell.alignment = align
                cell.border = border

            for row_offset, it in enumerate(items_snap, 2):
                r_num = it.get("row_num")
                ostr = it.get("ostr") or {}
                oz = it.get("ozon") or {}
                m = oz.get("metrics") or {}
                orig_cells = orig_meta.get(r_num) or []

                data_val = it.get("data") or (orig_cells[0].get("val", "") if len(orig_cells) > 0 and "http" not in orig_cells[0].get("val", "").lower() else "")
                user_val = it.get("user") or (orig_cells[1].get("val", "") if len(orig_cells) > 1 and not orig_cells[1].get("val", "").isdigit() else "")
                ostr_link = ostr.get("url") or it.get("ostr_url", "")
                raw_res_url = "" if it.get("decision") == "not_found" else (oz.get("url") or "")
                if agg_snap == "booking" and raw_res_url and not re.search(r"booking\.com/hotel/[a-z]{2}/", raw_res_url, re.I):
                    raw_res_url = ""
                elif agg_snap == "trip" and raw_res_url and "trip.com/hotels" not in raw_res_url.lower():
                    raw_res_url = ""
                elif agg_snap == "ozon" and raw_res_url and "/travel/hotels/product/" not in raw_res_url.lower():
                    raw_res_url = ""
                res_url = raw_res_url
                dec = it.get("decision", "pending")
                status_map = {"ok": "Матч", "addr": "Адрес", "name": "Название", "err": "CRM", "other": "Другое", "not_found": "Нет на Booking" if agg_snap == "booking" else ("Нет на Trip" if agg_snap == "trip" else "Нет на Озон")}
                status_txt = status_map.get(dec) or (
                    "Автоматч" if it.get("status") == "matched" else (
                        "Есть недочёты" if (it.get("risk", 0) >= 2) else ("Ок" if oz else "Нет на Ozon")
                    )
                )
                flags_list = [{"addr": "Адрес", "name": "Название", "rebrand": "Ребрендинг"}.get(f, f) for f in (it.get("flags") or [])]
                if dec == "ok" and flags_list:
                    status_txt = f"Матч ({', '.join(flags_list)})"
                alerts_txt = "; ".join(it.get("alerts") or [])
                is_nf = (dec == "not_found") or (not res_url)
                city_en_val = (oz.get("cityEnName") if (agg_snap == "trip" and oz) else "") or it.get("city_en") or translate_city_en(ostr.get("city", "")) or ostr.get("city", "")
                our_name_val = (oz.get("countryEnName") if (agg_snap == "trip" and oz) else "") or it.get("country_en") or it.get("our_hotel_name") or ostr.get("name", "") if agg_snap == "trip" else (it.get("our_hotel_name") or ostr.get("name", ""))

                is_broken_row = (it.get("status") in ("error", "not_found")) or any(k in alerts_txt.lower() for k in ("404", "не загрузил", "не открыл", "не найден"))
                row_tint = err_fill if (dec == "err" or it.get("risk", 0) >= 3 or is_broken_row) else (warn_fill if it.get("risk", 0) >= 2 else (ok_fill if (dec == "ok" or it.get("status") == "matched") else None))

                actual_bk_id = "" if is_nf else str(oz.get("hotel_id") or oz.get("external_id") or "")
                orig_bk_id = str(it.get("ext_id") or "").strip()
                id_changed = (agg_snap == "booking" and not is_nf and actual_bk_id and orig_bk_id and actual_bk_id != orig_bk_id)
                if id_changed:
                    alerts_txt = f"ID изменён ({orig_bk_id} -> {actual_bk_id})" + (f"; {alerts_txt}" if alerts_txt else "")
                col5_val = (actual_bk_id or orig_bk_id or it.get("slug", "")) if agg_snap == "booking" else ((str(oz.get("hotelId") or "") if (agg_snap == "trip" and oz and not is_nf) else "") or it.get("slug", ""))
                main_vals = [
                    data_val,
                    user_val,
                    ostr_link,
                    it.get("mid", ""),
                    col5_val,
                    res_url,
                    "",
                    "" if is_nf else oz.get("name", ""),
                    "" if is_nf else oz.get("address", ""),
                    our_name_val,
                    city_en_val,
                ]
                for c_i, mv in enumerate(main_vals, 1):
                    c_obj = ws.cell(row_offset, c_i, mv)
                    c_obj.alignment = align
                    c_obj.border = border
                    if c_i == 3 and ostr_link:
                        c_obj.hyperlink = ostr_link
                        c_obj.font = link_font
                    elif c_i == 6 and res_url:
                        c_obj.hyperlink = res_url
                        c_obj.font = link_font
                    if c_i == 5 and id_changed:
                        c_obj.fill = orange_fill
                    elif (c_i in (6, 8, 9) or is_broken_row) and row_tint:
                        c_obj.fill = row_tint

                ws.cell(row_offset, sep_col, "").fill = green_sep_fill

                diag_vals = [
                    status_txt,
                    m.get("photo_sim", ""),
                    m.get("dist_m", ""),
                    alerts_txt,
                ]
                for offset_c, dv in enumerate(diag_vals):
                    c_obj = ws.cell(row_offset, sep_col + 1 + offset_c, dv)
                    c_obj.alignment = align
                    c_obj.border = border
                    if row_tint:
                        c_obj.fill = row_tint

            main_widths = [12, 14, 24, 12, 24, 46, 12, 32, 40, 32, 16]
            for c_i, w in enumerate(main_widths, 1):
                ws.column_dimensions[get_column_letter(c_i)].width = w
            ws.column_dimensions[get_column_letter(sep_col)].width = 3.5
            for offset_c, w in enumerate([16, 10, 11, 34]):
                ws.column_dimensions[get_column_letter(sep_col + 1 + offset_c)].width = w

            ws_meta = wb.create_sheet("_pair_meta")
            ws_meta.sheet_state = "hidden"
            meta_payload = json.dumps({"aggregator": agg_snap, "items": items_snap, "orig_meta": orig_meta, "orig_cols": orig_cols}, ensure_ascii=False)
            for chunk_idx in range(0, len(meta_payload), 30000):
                ws_meta.cell((chunk_idx // 30000) + 1, 1, meta_payload[chunk_idx:chunk_idx + 30000])

            buf = io.BytesIO()
            wb.save(buf)
            data = buf.getvalue()
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", "attachment; filename=hotel_matcher_suite_result.xlsx")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
        else:
            self.send_error(404)

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        ln = int(self.headers.get("Content-Length", "0"))
        raw = self.rfile.read(ln) if ln > 0 else b""

        if parsed.path == "/api/parse_xlsx":
            try:
                qs = urllib.parse.parse_qs(parsed.query)
                rf = qs.get("row_from", [None])[0]
                rt = qs.get("row_to", [None])[0]
                agg = qs.get("aggregator", ["ozon"])[0]
                m = re.search(b"\r\n\r\n(.*)\r\n--", raw, re.S)
                xlsx_bytes = m.group(1) if m else raw
                res = parse_xlsx_bytes(xlsx_bytes, row_from=rf or None, row_to=rt or None, aggregator=agg)
                if res.get("restored"):
                    with STATE.lock:
                        STATE.aggregator = res.get("aggregator") or "ozon"
                        STATE.items = res["items"]
                        STATE.orig_rows_meta = res["orig_meta"]
                        STATE.orig_col_count = res["orig_cols"]
                        STATE.running = False
                        STATE.total = len(STATE.items)
                        STATE.done = STATE.total
                    self._send_json({"restored": True, "aggregator": STATE.aggregator, "items": STATE.items})
                else:
                    rows = res["rows"]
                    with STATE.lock:
                        STATE.orig_rows_meta = res["orig_meta"]
                        STATE.orig_col_count = res["orig_cols"]
                    if agg == "booking":
                        lines = [
                            (f"{r['ostr_url']}\t{r.get('ext_id', '')}" if r.get("ostr_url") else f"{r.get('mid', '')}\t{r.get('ext_id', '')}").strip("\t")
                            for r in rows
                        ]
                    else:
                        lines = [
                            (f"{r['ostr_url']}\t{r['mid']}\t{r['slug']}\t{r['ozon_url']}" if r.get("ozon_url") else f"{r['ostr_url']}\t{r['mid']}\t{r['slug']}").rstrip("\t")
                            for r in rows
                        ]
                    self._send_json({"rows": rows, "text": "\n".join(lines)})
            except Exception as e:
                self._send_json({"error": str(e)}, 400)
            return

        payload = json.loads(raw.decode("utf-8") or "{}")

        if parsed.path == "/api/load_gsheet":
            if STATE.running:
                self._send_json({"error": "Сейчас идёт обработка списка. Сначала нажмите «⏹ Остановить»."}, 400)
                return
            try:
                sheet_url = payload.get("url", "")
                try:
                    xlsx_bytes = fetch_google_sheet_xlsx(sheet_url)
                except ValueError:
                    xlsx_bytes = STATE.engine.fetch_google_sheet_via_browser(sheet_url)
                rf = payload.get("row_from") or None
                rt = payload.get("row_to") or None
                agg = payload.get("aggregator") or "ozon"
                res = parse_xlsx_bytes(xlsx_bytes, row_from=rf, row_to=rt, aggregator=agg)
                rows = res.get("rows") or []
                with STATE.lock:
                    STATE.orig_rows_meta = res.get("orig_meta") or {}
                    STATE.orig_col_count = res.get("orig_cols") or 5
                if agg == "booking":
                    lines = [
                        (f"{r['ostr_url']}\t{r.get('ext_id', '')}" if r.get("ostr_url") else f"{r.get('mid', '')}\t{r.get('ext_id', '')}").strip("\t")
                        for r in rows
                    ]
                else:
                    lines = [
                        (f"{r['ostr_url']}\t{r['mid']}\t{r['slug']}\t{r['ozon_url']}" if r.get("ozon_url") else f"{r['ostr_url']}\t{r['mid']}\t{r['slug']}").rstrip("\t")
                        for r in rows
                    ]
                self._send_json({"rows": rows, "text": "\n".join(lines)})
            except Exception as e:
                self._send_json({"error": str(e)}, 400)

        elif parsed.path == "/api/start":
            STATE.start_batch(raw_text=payload.get("raw", ""), pre_rows=payload.get("rows"), aggregator=payload.get("aggregator", "ozon"))
            self._send_json({"ok": True})

        elif parsed.path == "/api/stop":
            STATE.stop_flag = True
            self._send_json({"ok": True})

        elif parsed.path == "/api/shutdown":
            STATE.stop_flag = True
            self._send_json({"ok": True})
            def _bye():
                time.sleep(0.4)
                STATE.engine.close()
                os._exit(0)
            threading.Thread(target=_bye, daemon=True).start()

        elif parsed.path == "/api/decision":
            idx = int(payload["idx"])
            with STATE.lock:
                if 0 <= idx < len(STATE.items):
                    STATE.items[idx]["decision"] = payload["decision"]
            self._send_json({"ok": True})

        elif parsed.path == "/api/toggle_flag":
            idx = int(payload["idx"])
            flag = str(payload.get("flag") or "")
            with STATE.lock:
                if 0 <= idx < len(STATE.items) and flag in ("addr", "name", "rebrand"):
                    fl = list(STATE.items[idx].get("flags") or [])
                    if flag in fl:
                        fl.remove(flag)
                    else:
                        fl.append(flag)
                    STATE.items[idx]["flags"] = fl
                    res_flags = fl
                else:
                    res_flags = []
            self._send_json({"flags": res_flags})

        elif parsed.path == "/api/pick_cand":
            idx = int(payload["idx"])
            ci = int(payload["cand_idx"])
            with STATE.lock:
                if 0 <= idx < len(STATE.items):
                    cands = STATE.items[idx].get("candidates") or []
                    if 0 <= ci < len(cands):
                        STATE.items[idx]["ozon"] = cands[ci]
                        STATE.items[idx]["ozon_photo_offset"] = 0
            self._send_json({"ok": True})

        elif parsed.path == "/api/swap_photos":
            idx = int(payload["idx"])
            side = payload.get("side", "ostr")
            with STATE.lock:
                item = STATE.items[idx] if 0 <= idx < len(STATE.items) else None
            if not item:
                self._send_json({"error": "Строка не найдена"}, 404)
                return

            if side == "ostr":
                ostr = item.get("ostr") or {}
                imgs = ostr.get("images") or []
                off = item.get("ostr_photo_offset") or 0
                if len(imgs) > DISPLAY_PHOTOS:
                    new_off = off + DISPLAY_PHOTOS
                    if new_off >= len(imgs):
                        new_off = 0
                    with STATE.lock:
                        STATE.items[idx]["ostr_photo_offset"] = new_off
                        updated = STATE.items[idx]
                    self._send_json({"item": updated})
                    return
                elif len(imgs) > 1:
                    # Если фото <= 15, сдвигаем порядок, чтобы показать другие ракурсы в начале
                    rotated = imgs[3:] + imgs[:3] if len(imgs) > 3 else imgs[1:] + imgs[:1]
                    with STATE.lock:
                        STATE.items[idx]["ostr"]["images"] = rotated
                        STATE.items[idx]["ostr_photo_offset"] = 0
                        updated = STATE.items[idx]
                    self._send_json({"item": updated})
                    return
            else:
                oz = item.get("ozon")
                if oz:
                    imgs = oz.get("images") or []
                    off = item.get("ozon_photo_offset") or 0
                    if len(imgs) > DISPLAY_PHOTOS:
                        new_off = off + DISPLAY_PHOTOS
                        if new_off >= len(imgs):
                            new_off = 0
                        with STATE.lock:
                            STATE.items[idx]["ozon_photo_offset"] = new_off
                            updated = STATE.items[idx]
                        self._send_json({"item": updated})
                        return
                    elif len(imgs) > 1:
                        rotated = imgs[3:] + imgs[:3] if len(imgs) > 3 else imgs[1:] + imgs[:1]
                        with STATE.lock:
                            STATE.items[idx]["ozon"]["images"] = rotated
                            STATE.items[idx]["ozon_photo_offset"] = 0
                            updated = STATE.items[idx]
                        self._send_json({"item": updated})
                        return

            with STATE.lock:
                updated = STATE.items[idx]
            self._send_json({"item": updated})

        elif parsed.path == "/api/manual_url":
            idx = int(payload["idx"])
            url = (payload.get("url") or "").strip()
            with STATE.lock:
                item = STATE.items[idx] if 0 <= idx < len(STATE.items) else None
                agg = (item.get("aggregator") if item else None) or STATE.aggregator
            if not item:
                self._send_json({"error": "Строка не найдена"}, 404)
                return
            if agg == "booking":
                if url.isdigit():
                    det = STATE.engine.run_in_browser_thread(
                        extract_booking_by_external_id, STATE.engine.browser, url, cache=STATE.engine.cache
                    )
                    if not det:
                        self._send_json({"error": "Отель Booking не найден по этому external_id"}, 404)
                        return
                else:
                    clean_bk = _clean_booking_url(url) or url
                    cached = STATE.engine.cache.get_ozon_page(f"booking_url:{clean_bk}")
                    if cached:
                        det = dict(cached)
                    else:
                        prev_oz = item.get("ozon") or {}
                        det = {
                            "url": clean_bk,
                            "name": prev_oz.get("name", "") if prev_oz.get("url") == clean_bk else "",
                            "address": prev_oz.get("address", "") if prev_oz.get("url") == clean_bk else "",
                            "images": [],
                            "metrics": {},
                        }
            elif agg == "trip":
                clean_tr = _build_trip_detail_url(url) or url
                det = STATE.engine.run_in_browser_thread(
                    extract_trip_page_details, STATE.engine.browser, clean_tr, cache=STATE.engine.cache
                )
                if not det:
                    det = {"url": clean_tr, "name": "", "address": "", "images": [], "metrics": {}}
            else:
                clean_oz = STATE.engine.browser._clean_ozon_url(url) or url
                if not clean_oz:
                    self._send_json({"error": "Пустая ссылка"}, 400)
                    return
                cached = STATE.engine.cache.get_ozon_page(clean_oz.split("?")[0])
                if cached:
                    det = dict(cached)
                    det["url"] = clean_oz
                else:
                    prev_oz = item.get("ozon") or {}
                    det = {
                        "url": clean_oz,
                        "name": prev_oz.get("name", "") if prev_oz.get("url") == clean_oz else "",
                        "address": prev_oz.get("address", "") if prev_oz.get("url") == clean_oz else "",
                        "images": [],
                        "metrics": {},
                    }
            with STATE.lock:
                STATE.items[idx]["ozon"] = det
                STATE.items[idx]["ozon_photo_offset"] = 0
                STATE.items[idx]["decision"] = "pending"
                STATE.items[idx]["alerts"] = []
                STATE.items[idx]["risk"] = 0
                updated = STATE.items[idx]
            self._send_json({"item": updated})

        else:
            self.send_error(404)


def main():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        port = s.getsockname()[1]

    server = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    url = f"http://127.0.0.1:{port}/"
    logger.info(f"OzonHotelSuite started at {url}")
    print(f"OzonHotelSuite запущен: {url}")

    def _open_browser():
        time.sleep(0.7)
        chrome = find_chrome_path()
        if chrome:
            try:
                subprocess.Popen([chrome, url], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                return
            except Exception:
                pass
        webbrowser.open(url)

    threading.Thread(target=_open_browser, daemon=True).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        STATE.engine.close()
        server.server_close()


if __name__ == "__main__":
    main()
