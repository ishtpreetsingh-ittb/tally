/* Tally — iPhone Home Screen Ledger (Gemini 4 Hydrogen + IndexedDB + Sheets Sync) */
(() => {
  'use strict';

  const DB_NAME = 'tally_db_v1';
  const DB_VERSION = 1;
  const SETTINGS_KEY = 'tally_settings_v1';

  const GOAL_PRESETS = {
    rest:   { kcal: 2100, protein: 165, carbs: 210, fat: 68, fiber: 19 },
    lift:   { kcal: 2400, protein: 167, carbs: 266, fat: 76, fiber: 20 },
    tennis: { kcal: 2950, protein: 175, carbs: 391, fat: 79, fiber: 22 },
    cut:    { kcal: 2050, protein: 165, carbs: 175, fat: 70, fiber: 20 },
    recomp: { kcal: 2400, protein: 167, carbs: 266, fat: 76, fiber: 20 },
    maint:  { kcal: 2300, protein: 165, carbs: 240, fat: 75, fiber: 20 },
    bulk:   { kcal: 2950, protein: 175, carbs: 391, fat: 79, fiber: 22 }
  };

  const DEFAULT_FAVORITES = [
    { id: 'fav-prelift-honey', title: '6:00am Pre-Lift: Promix Debloat + 1.5 tbsp Raw Honey', mealType: 'Breakfast', calories: 120, protein: 0, carbs: 32, fat: 0, fiber: 4 },
    { id: 'fav-meal1-eggs', title: 'Meal 1 (7:45am): 8oz Whites + 3 Boiled Eggs + Berries + PB + Mix', mealType: 'Breakfast', calories: 550, protein: 48, carbs: 30, fat: 23.5, fiber: 5 },
    { id: 'fav-meal2-chicken', title: 'Meal 2 (12:15pm): 8oz GF Chicken + Rice + 1.5 tbsp EVOO + Coconut Water', mealType: 'Lunch', calories: 925, protein: 60, carbs: 110, fat: 29.5, fiber: 2 },
    { id: 'fav-meal3-chicken', title: 'Meal 3 (5:15pm): 8oz GF Chicken + Rice + 1 tbsp EVOO + Spinach', mealType: 'Dinner', calories: 800, protein: 59, carbs: 94, fat: 22.5, fiber: 3 },
    { id: 'fav-meal3-beef', title: 'Meal 3 Alt (<=1x/wk): 2 Grass-Fed Beef Patties + Rice + 1 tbsp EVOO', mealType: 'Dinner', calories: 980, protein: 52, carbs: 90, fat: 43.5, fiber: 2 },
    { id: 'fav-court16-fuel', title: 'Court 16 Add-On: 35g Dextrose + Extra 90s Jasmine Rice Pouch', mealType: 'Snack', calories: 550, protein: 8, carbs: 125, fat: 3.5, fiber: 2 },
    { id: 'fav-bp-collagen', title: 'Blueprint Collagen + 8oz Fortified Almond Milk (Ca Bonus)', mealType: 'Breakfast', calories: 105, protein: 21, carbs: 1, fat: 2.5, fiber: 1 },
    { id: 'fav-date-tequila', title: 'Blanco Tequila (Neat / Big Rock)', mealType: 'Dinner', calories: 105, protein: 0, carbs: 0, fat: 0, fiber: 0 }
  ];

  const APPS_SCRIPT_CODE = `// Tally <-> Google Sheets Auto-Sync Webhook (Extensions -> Apps Script)
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    var payload = JSON.parse(e.postData.contents || "{}");
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("Meal_Log") || ss.insertSheet("Meal_Log");
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["Logged ISO","Date","Time","Meal Slot","Dish Name","Calories","Protein (g)","Carbs (g)","Fat (g)","Fiber (g)","Portion x","Ingredients Summary","Notes","Model","Entry ID"]);
    }
    if (payload.action === "ping") {
      return out_({ ok: true, sheet: ss.getName(), rows: Math.max(0, sheet.getLastRow() - 1) });
    }
    if (payload.action === "delete" && payload.entryId) {
      var lr = sheet.getLastRow(), deleted = 0;
      if (lr >= 2) {
        var ids = sheet.getRange(2, 15, lr - 1, 1).getValues();
        for (var r = ids.length - 1; r >= 0; r--) {
          if (String(ids[r][0]) === String(payload.entryId)) { sheet.deleteRow(r + 2); deleted++; }
        }
      }
      return out_({ ok: true, deleted: deleted });
    }
    var items = payload.meals || (payload.meal ? [payload.meal] : []);
    for (var i = 0; i < items.length; i++) upsert_(sheet, items[i]);
    return out_({ ok: true, synced: items.length });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
function doGet() { return out_({ ok: true, service: "Tally Sync Active" }); }
function upsert_(sheet, m) {
  var row = [m.isoTimestamp || new Date().toISOString(), m.dateKey || "", m.timeLabel || "", m.mealType || "Meal", m.title || "Meal", Number(m.calories || 0), Number(m.protein || 0), Number(m.carbs || 0), Number(m.fat || 0), Number(m.fiber || 0), Number(m.multiplier || 1), m.ingredientsSummary || "", m.notes || "", m.model || "gemini-4-hydrogen", String(m.id || "")];
  var lr = sheet.getLastRow();
  if (lr >= 2 && m.id) {
    var ids = sheet.getRange(2, 15, lr - 1, 1).getValues();
    for (var r = 0; r < ids.length; r++) {
      if (String(ids[r][0]) === String(m.id)) { sheet.getRange(r + 2, 1, 1, row.length).setValues([row]); return; }
    }
  }
  sheet.appendRow(row);
}
function out_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }`;

  let db = null;
  let settings = loadSettings();
  let selectedDateKey = toLocalDateKey(new Date());
  let allMeals = [];
  let offlineQueue = [];
  let favorites = [];

  let captureDraft = {
    photos: [],
    mode: 'plate',
    mealType: guessMealSlot(),
    multiplier: 1,
    note: ''
  };
  let reviewDraft = null;

  function loadSettings() {
    try {
      const raw = JSON.parse(localStorage.getItem(SETTINGS_KEY) || '{}');
      return {
        apiKey: (raw.apiKey || '').trim(),
        model: raw.model || 'gemini-4-hydrogen',
        kcal: Number(raw.kcal) || 2400,
        protein: Number(raw.protein) || 167,
        carbs: Number(raw.carbs) || 266,
        fat: Number(raw.fat) || 76,
        fiber: Number(raw.fiber) || 20,
        theme: raw.theme || 'system',
        sheetWebhook: (raw.sheetWebhook || '').trim(),
        dismissedInstallTip: Boolean(raw.dismissedInstallTip)
      };
    } catch {
      return {
        apiKey: '',
        model: 'gemini-4-hydrogen',
        kcal: 2400,
        protein: 167,
        carbs: 266,
        fat: 76,
        fiber: 20,
        theme: 'system',
        sheetWebhook: '',
        dismissedInstallTip: false
      };
    }
  }

  function saveSettings() {
    localStorage.setItem(SETTINGS_KEY, JSON.stringify(settings));
    applyTheme();
    updateKeyBanner();
  }

  function applyTheme() {
    if (settings.theme === 'light' || settings.theme === 'dark') {
      document.documentElement.setAttribute('data-theme', settings.theme);
    } else {
      document.documentElement.removeAttribute('data-theme');
    }
  }

  // ---------- IndexedDB ----------
  function openDB() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = (e) => {
        const d = e.target.result;
        if (!d.objectStoreNames.contains('meals')) {
          const store = d.createObjectStore('meals', { keyPath: 'id' });
          store.createIndex('dateKey', 'dateKey', { unique: false });
        }
        if (!d.objectStoreNames.contains('offlineQueue')) {
          d.createObjectStore('offlineQueue', { keyPath: 'id' });
        }
        if (!d.objectStoreNames.contains('favorites')) {
          d.createObjectStore('favorites', { keyPath: 'id' });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  function idbGetAll(storeName) {
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, 'readonly');
      const req = tx.objectStore(storeName).getAll();
      req.onsuccess = () => resolve(req.result || []);
      req.onerror = () => reject(req.error);
    });
  }

  function idbPut(storeName, item) {
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, 'readwrite');
      tx.objectStore(storeName).put(item);
      tx.oncomplete = () => resolve(item);
      tx.onerror = () => reject(tx.error);
    });
  }

  function idbDelete(storeName, id) {
    return new Promise((resolve, reject) => {
      const tx = db.transaction(storeName, 'readwrite');
      tx.objectStore(storeName).delete(id);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  }

  // ---------- Date Helpers ----------
  function toLocalDateKey(d) {
    const yr = d.getFullYear();
    const mo = String(d.getMonth() + 1).padStart(2, '0');
    const da = String(d.getDate()).padStart(2, '0');
    return `${yr}-${mo}-${da}`;
  }

  function parseDateKey(key) {
    const [y, m, d] = key.split('-').map(Number);
    return new Date(y, m - 1, d, 12, 0, 0);
  }

  function shiftDateKey(key, deltaDays) {
    const dt = parseDateKey(key);
    dt.setDate(dt.getDate() + deltaDays);
    return toLocalDateKey(dt);
  }

  function formatDateHeading(key) {
    const todayKey = toLocalDateKey(new Date());
    const yestKey = shiftDateKey(todayKey, -1);
    const dt = parseDateKey(key);
    const shortStr = dt.toLocaleDateString(undefined, { month: 'short', day: 'numeric' });
    const fullStr = dt.toLocaleDateString(undefined, { weekday: 'long', month: 'short', day: 'numeric' });
    if (key === todayKey) return `Today, ${shortStr}`;
    if (key === yestKey) return `Yesterday, ${shortStr}`;
    return fullStr;
  }

  function formatTimeLabel(dateObj) {
    return dateObj.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', hour12: false });
  }

  function guessMealSlot(d = new Date()) {
    const h = d.getHours();
    if (h >= 5 && h < 11) return 'Breakfast';
    if (h >= 11 && h < 15) return 'Lunch';
    if (h >= 17 && h < 22) return 'Dinner';
    return 'Snack';
  }

  function round1(n) {
    return Math.round((Number(n) || 0) * 10) / 10;
  }

  function uid(prefix = 'm') {
    return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
  }

  function showToast(msg) {
    const el = document.getElementById('toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(showToast._t);
    showToast._t = setTimeout(() => el.classList.remove('show'), 2600);
  }

  // ---------- Image Compression ----------
  function compressImageFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('Could not read image'));
      reader.onload = () => {
        const img = new Image();
        img.onerror = () => reject(new Error('Unsupported format'));
        img.onload = () => {
          const apiCanvas = resizeToCanvas(img, 1280);
          const apiDataUrl = apiCanvas.toDataURL('image/jpeg', 0.82);
          const thumbCanvas = resizeToCanvas(img, 240);
          const thumbDataUrl = thumbCanvas.toDataURL('image/jpeg', 0.74);
          resolve({
            dataUrl: apiDataUrl,
            base64: apiDataUrl.split(',')[1],
            mimeType: 'image/jpeg',
            thumbDataUrl
          });
        };
        img.src = reader.result;
      };
      reader.readAsDataURL(file);
    });
  }

  function resizeToCanvas(img, maxEdge) {
    let { width, height } = img;
    if (width > maxEdge || height > maxEdge) {
      if (width >= height) {
        height = Math.round((height * maxEdge) / width);
        width = maxEdge;
      } else {
        width = Math.round((width * maxEdge) / height);
        height = maxEdge;
      }
    }
    const c = document.createElement('canvas');
    c.width = width;
    c.height = height;
    c.getContext('2d').drawImage(img, 0, 0, width, height);
    return c;
  }

  // ---------- Vision API Client (Gemini 4 Hydrogen -> 3.8 Flash -> 3.5 Flash-Lite) ----------
  const NUTRITION_SCHEMA = {
    type: 'OBJECT',
    properties: {
      dishTitle: { type: 'STRING', description: 'Clean, concise dish or drink name.' },
      mealTypeSuggestion: { type: 'STRING', description: 'Breakfast, Lunch, Dinner, or Snack.' },
      confidence: { type: 'STRING', description: 'High, Medium, or Low.' },
      confidenceReason: { type: 'STRING', description: 'Concise 1-sentence breakdown of estimated weights or label values.' },
      totalCalories: { type: 'NUMBER' },
      totalProteinG: { type: 'NUMBER' },
      totalCarbsG: { type: 'NUMBER' },
      totalFatG: { type: 'NUMBER' },
      totalFiberG: { type: 'NUMBER' },
      items: {
        type: 'ARRAY',
        items: {
          type: 'OBJECT',
          properties: {
            name: { type: 'STRING' },
            portion: { type: 'STRING' },
            calories: { type: 'NUMBER' },
            proteinG: { type: 'NUMBER' },
            carbsG: { type: 'NUMBER' },
            fatG: { type: 'NUMBER' },
            fiberG: { type: 'NUMBER' }
          },
          required: ['name', 'portion', 'calories', 'proteinG', 'carbsG', 'fatG', 'fiberG']
        }
      }
    },
    required: [
      'dishTitle', 'mealTypeSuggestion', 'confidence', 'confidenceReason',
      'totalCalories', 'totalProteinG', 'totalCarbsG', 'totalFatG', 'totalFiberG', 'items'
    ]
  };

  function getModelCascade(primary) {
    return [...new Set([primary, 'gemini-4-hydrogen', 'gemini-3.8-flash', 'gemini-3.5-flash-lite'])];
  }

  async function callGeminiNutrition({ photos = [], mode = 'plate', note = '', priorResult = null }) {
    if (!settings.apiKey) {
      throw new Error('Add your Google AI Studio key in Settings first.');
    }

    const modeInstruction = {
      plate: 'Analyze the food/drink photo(s), estimate realistic weights in grams/oz (accounting for typical restaurant/cooking oils and sauces unless noted otherwise), and compute calories and macros.',
      label: 'Read the Nutrition Facts label alongside any portion shown. Anchor strictly to printed label values per serving adjusted for portion.',
      menu: 'Cross-reference the menu text with the plated dish photo to compute realistic restaurant calories and macros.',
      text: 'Estimate accurate calories and macros from the text description using USDA / standard brand references.'
    }[mode] || '';

    let promptText = `You are a clinical nutritionist and visual portion analyst.\n${modeInstruction}\n`;
    if (priorResult) {
      promptText += `\nPrevious JSON:\n${JSON.stringify(priorResult)}\n\nApply this user adjustment and recalculate itemized and total calories, protein, carbs, fat, and fiber:\n"${note}"`;
    } else if (note) {
      promptText += `\nUser note: "${note}"`;
    }
    promptText += '\nEnsure totals equal the sum of items. Return valid JSON.';

    const parts = [];
    for (const p of photos) {
      if (p.base64) {
        parts.push({ inlineData: { mimeType: p.mimeType || 'image/jpeg', data: p.base64 } });
      }
    }
    parts.push({ text: promptText });

    let lastErr = null;
    for (const modelId of getModelCascade(settings.model)) {
      try {
        const genConfig = {
          responseMimeType: 'application/json',
          responseSchema: NUTRITION_SCHEMA
        };
        if (modelId.startsWith('gemini-4-') || modelId === 'gemini-3.8-flash') {
          genConfig.thinkingConfig = { thinkingLevel: 'MEDIUM' };
        }

        const res = await fetch(
          `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modelId)}:generateContent`,
          {
            method: 'POST',
            headers: {
              'Content-Type': 'application/json',
              'x-goog-api-key': settings.apiKey
            },
            body: JSON.stringify({
              contents: [{ role: 'user', parts }],
              generationConfig: genConfig
            })
          }
        );

        if (!res.ok) {
          const errBody = await res.json().catch(() => ({}));
          const msg = errBody?.error?.message || `HTTP ${res.status}`;
          if ([404, 429, 500, 503].includes(res.status)) {
            lastErr = new Error(`${modelId}: ${msg}`);
            continue;
          }
          throw new Error(msg);
        }

        const data = await res.json();
        const candidateParts = data?.candidates?.[0]?.content?.parts || [];
        const textPart = candidateParts.find((pt) => typeof pt.text === 'string' && !pt.thought) || candidateParts[0];
        if (!textPart?.text) throw new Error('Empty response');

        const parsed = JSON.parse(textPart.text);
        parsed._modelUsed = modelId;
        return parsed;
      } catch (err) {
        lastErr = err;
      }
    }
    throw lastErr || new Error('Connection failed');
  }

  // ---------- Google Sheets Sync ----------
  async function syncMealToSheet(meal) {
    if (!settings.sheetWebhook || !navigator.onLine) return false;
    try {
      const res = await fetch(settings.sheetWebhook, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action: 'upsert', meal: serializeMealForSheet(meal) })
      });
      const out = await res.json().catch(() => ({ ok: res.ok }));
      if (out && out.ok !== false) {
        meal.syncedToSheet = true;
        await idbPut('meals', meal);
        return true;
      }
    } catch {
      // Retry when online
    }
    return false;
  }

  async function deleteMealFromSheet(entryId) {
    if (!settings.sheetWebhook || !navigator.onLine) return;
    try {
      await fetch(settings.sheetWebhook, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action: 'delete', entryId })
      });
    } catch {}
  }

  function serializeMealForSheet(m) {
    const itemsText = (m.items || [])
      .filter((it) => it.checked !== false)
      .map((it) => `${it.name} (${it.portion}): ${Math.round(it.calories * (m.multiplier || 1))} kcal`)
      .join(' | ');
    return {
      id: m.id,
      isoTimestamp: m.isoTimestamp,
      dateKey: m.dateKey,
      timeLabel: m.timeLabel,
      mealType: m.mealType,
      title: m.title,
      calories: Math.round(m.calories),
      protein: round1(m.protein),
      carbs: round1(m.carbs),
      fat: round1(m.fat),
      fiber: round1(m.fiber || 0),
      multiplier: m.multiplier || 1,
      ingredientsSummary: itemsText,
      notes: m.notes || '',
      model: m.model || settings.model
    };
  }

  async function syncAllUnsyncedToSheet(manual = false) {
    if (!settings.sheetWebhook) {
      if (manual) showToast('Add your Sheet Web App URL first');
      return;
    }
    if (!navigator.onLine) {
      if (manual) showToast('Offline — will sync when online');
      return;
    }
    const unsynced = allMeals.filter((m) => !m.syncedToSheet);
    if (unsynced.length === 0) {
      if (manual) showToast('All entries synced');
      return;
    }
    try {
      const res = await fetch(settings.sheetWebhook, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({ action: 'batch_upsert', meals: unsynced.map(serializeMealForSheet) })
      });
      const out = await res.json().catch(() => ({ ok: res.ok }));
      if (out && out.ok !== false) {
        for (const m of unsynced) {
          m.syncedToSheet = true;
          await idbPut('meals', m);
        }
        renderToday();
        if (manual) showToast(`Synced ${unsynced.length} entries`);
      }
    } catch (e) {
      if (manual) showToast(`Sync error: ${e.message}`);
    }
  }

  // ---------- Rendering ----------
  function updateKeyBanner() {
    const keyBanner = document.getElementById('banner-api-key');
    keyBanner.classList.toggle('hidden', !navigator.onLine || Boolean(settings.apiKey));
  }

  function renderInstallBanner() {
    const isIOS = /iPad|iPhone|iPod/.test(navigator.userAgent) && !window.MSStream;
    const isStandalone = window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone === true;
    document.getElementById('banner-ios-install').classList.toggle(
      'hidden',
      !(isIOS && !isStandalone && !settings.dismissedInstallTip)
    );
  }

  function renderOfflineQueueBanner() {
    const banner = document.getElementById('banner-offline-queue');
    if (offlineQueue.length === 0) {
      banner.classList.add('hidden');
      return;
    }
    banner.classList.remove('hidden');
    document.getElementById('queue-banner-title').textContent =
      `${offlineQueue.length} ${offlineQueue.length === 1 ? 'entry' : 'entries'} queued offline`;
    document.getElementById('queue-banner-sub').textContent = navigator.onLine
      ? 'Connection available — tap Process to tally.'
      : 'Saved locally. Ready to process once connected.';
    document.getElementById('btn-process-queue').disabled = !navigator.onLine;
  }

  function renderToday() {
    document.getElementById('btn-today-jump').textContent = formatDateHeading(selectedDateKey);

    const dayMeals = allMeals
      .filter((m) => m.dateKey === selectedDateKey)
      .sort((a, b) => (b.timestampMs || 0) - (a.timestampMs || 0));

    const totals = dayMeals.reduce(
      (acc, m) => {
        acc.kcal += Number(m.calories) || 0;
        acc.p += Number(m.protein) || 0;
        acc.c += Number(m.carbs) || 0;
        acc.f += Number(m.fat) || 0;
        acc.fib += Number(m.fiber) || 0;
        return acc;
      },
      { kcal: 0, p: 0, c: 0, f: 0, fib: 0 }
    );

    const kcalRound = Math.round(totals.kcal);
    const rem = settings.kcal - kcalRound;
    document.getElementById('rem-calories-num').textContent = Math.abs(rem).toLocaleString();
    document.getElementById('rem-calories-lbl').textContent = rem >= 0 ? 'kcal remaining' : 'kcal over target';
    document.getElementById('tot-calories').textContent = kcalRound.toLocaleString();
    document.getElementById('goal-calories').textContent = settings.kcal.toLocaleString();

    const pct = Math.min(100, (totals.kcal / Math.max(1, settings.kcal)) * 100);
    const calBar = document.getElementById('cal-bar-fill');
    calBar.style.width = `${pct}%`;
    calBar.classList.toggle('over', rem < 0);

    document.getElementById('tot-protein').textContent = `${round1(totals.p)}g`;
    document.getElementById('goal-protein').textContent = `${settings.protein}`;
    document.getElementById('bar-protein').style.width = `${Math.min(100, (totals.p / Math.max(1, settings.protein)) * 100)}%`;

    document.getElementById('tot-carbs').textContent = `${round1(totals.c)}g`;
    document.getElementById('goal-carbs').textContent = `${settings.carbs}`;
    document.getElementById('bar-carbs').style.width = `${Math.min(100, (totals.c / Math.max(1, settings.carbs)) * 100)}%`;

    document.getElementById('tot-fat').textContent = `${round1(totals.f)}g`;
    document.getElementById('goal-fat').textContent = `${settings.fat}`;
    document.getElementById('bar-fat').style.width = `${Math.min(100, (totals.f / Math.max(1, settings.fat)) * 100)}%`;

    document.getElementById('tot-fiber').textContent = `${round1(totals.fib)}g`;
    document.getElementById('goal-fiber').textContent = `${settings.fiber}g`;
    document.getElementById('meal-count-label').textContent =
      `${dayMeals.length} ${dayMeals.length === 1 ? 'entry' : 'entries'}`;

    renderFavoritesStrip();
    renderOfflineQueueBanner();
    updateKeyBanner();

    const listEl = document.getElementById('meals-list');
    if (dayMeals.length === 0) {
      listEl.innerHTML = `
        <div class="empty-ledger">
          <div class="empty-serif">Nothing logged yet</div>
          <div class="empty-sub">Photograph a plate or nutrition label, or tap a staple above.</div>
        </div>`;
      return;
    }

    const rowsHtml = dayMeals
      .map((m) => {
        const monogram = (m.mealType || 'M').charAt(0).toUpperCase();
        const thumbHtml = m.thumbDataUrl
          ? `<img class="entry-thumb" src="${m.thumbDataUrl}" alt="${escapeHtml(m.title)}" />`
          : `<div class="entry-thumb">${escapeHtml(monogram)}</div>`;
        const multTag = m.multiplier && m.multiplier !== 1 ? ` · ${m.multiplier}×` : '';
        const syncMark = settings.sheetWebhook ? (m.syncedToSheet ? ' · Synced' : ' · Pending') : '';
        return `
          <article class="entry-row" data-meal-id="${m.id}">
            ${thumbHtml}
            <div class="entry-main">
              <div class="entry-title">${escapeHtml(m.title)}</div>
              <div class="entry-sub">${escapeHtml(m.timeLabel || '')} · ${escapeHtml(m.mealType || 'Meal')}${multTag}${syncMark}</div>
            </div>
            <div class="entry-right">
              <div class="entry-kcal">${Math.round(m.calories)}</div>
              <div class="entry-macros">${round1(m.protein)}P  ${round1(m.carbs)}C  ${round1(m.fat)}F</div>
            </div>
          </article>`;
      })
      .join('');

    listEl.innerHTML = `<div class="entries-sheet">${rowsHtml}</div>`;
  }

  function renderFavoritesStrip() {
    const strip = document.getElementById('favorites-strip');
    if (favorites.length === 0) {
      strip.innerHTML = `<div style="font-size:12px;color:var(--ink-muted)">No staples saved yet.</div>`;
      return;
    }
    strip.innerHTML = favorites
      .map(
        (f) => `
        <button type="button" class="staple-pill" data-fav-id="${f.id}">
          <div class="staple-name">${escapeHtml(f.title)}</div>
          <div class="staple-meta">${Math.round(f.calories)} kcal · ${round1(f.protein)}P · ${round1(f.carbs)}C · ${round1(f.fat)}F</div>
        </button>`
      )
      .join('');
  }

  function renderTrends() {
    const todayKey = toLocalDateKey(new Date());
    const days = [];
    for (let i = 6; i >= 0; i--) {
      const k = shiftDateKey(todayKey, -i);
      const dt = parseDateKey(k);
      const dayMeals = allMeals.filter((m) => m.dateKey === k);
      const kcal = dayMeals.reduce((s, m) => s + (Number(m.calories) || 0), 0);
      const p = dayMeals.reduce((s, m) => s + (Number(m.protein) || 0), 0);
      days.push({
        key: k,
        lbl: dt.toLocaleDateString(undefined, { weekday: 'narrow' }),
        kcal: Math.round(kcal),
        protein: Math.round(p),
        logged: dayMeals.length > 0
      });
    }

    const activeDays = days.filter((d) => d.logged);
    const avgKcal = activeDays.length
      ? Math.round(activeDays.reduce((s, d) => s + d.kcal, 0) / activeDays.length)
      : 0;
    const avgProt = activeDays.length
      ? Math.round(activeDays.reduce((s, d) => s + d.protein, 0) / activeDays.length)
      : 0;

    let streak = 0;
    let cursor = todayKey;
    if (!allMeals.some((m) => m.dateKey === cursor)) {
      cursor = shiftDateKey(todayKey, -1);
    }
    while (allMeals.some((m) => m.dateKey === cursor)) {
      streak++;
      cursor = shiftDateKey(cursor, -1);
    }

    document.getElementById('stat-avg-kcal').textContent = avgKcal.toLocaleString();
    document.getElementById('stat-avg-protein').textContent = `${avgProt}g`;
    document.getElementById('stat-streak').textContent = `${streak}d`;
    document.getElementById('chart-target-lbl').textContent = `Target ${settings.kcal.toLocaleString()}`;
    document.getElementById('chart-protein-lbl').textContent = `Target ${settings.protein}g`;

    const maxKcal = Math.max(settings.kcal * 1.15, ...days.map((d) => d.kcal), 1);
    document.getElementById('chart-7d-calories').innerHTML = days
      .map((d) => {
        const hPct = Math.min(100, Math.round((d.kcal / maxKcal) * 100));
        const over = d.kcal > settings.kcal * 1.05;
        return `
          <div class="bar-col">
            <div class="bar-num">${d.kcal ? d.kcal : '—'}</div>
            <div class="bar-well">
              <div class="bar-col-fill ${over ? 'over' : ''}" style="height:${hPct}%"></div>
            </div>
            <div class="bar-day">${d.lbl}</div>
          </div>`;
      })
      .join('');

    const maxProt = Math.max(settings.protein * 1.15, ...days.map((d) => d.protein), 1);
    document.getElementById('chart-7d-protein').innerHTML = days
      .map((d) => {
        const hPct = Math.min(100, Math.round((d.protein / maxProt) * 100));
        return `
          <div class="bar-col">
            <div class="bar-num">${d.protein ? d.protein + 'g' : '—'}</div>
            <div class="bar-well">
              <div class="bar-col-fill" style="height:${hPct}%;background:var(--protein)"></div>
            </div>
            <div class="bar-day">${d.lbl}</div>
          </div>`;
      })
      .join('');
  }

  function renderSettingsForm() {
    document.getElementById('cfg-api-key').value = settings.apiKey;
    document.getElementById('cfg-model').value = settings.model;
    document.getElementById('cfg-kcal').value = settings.kcal;
    document.getElementById('cfg-protein').value = settings.protein;
    document.getElementById('cfg-carbs').value = settings.carbs;
    document.getElementById('cfg-fat').value = settings.fat;
    document.getElementById('cfg-fiber').value = settings.fiber;
    document.getElementById('cfg-theme').value = settings.theme;
    document.getElementById('cfg-sheet-webhook').value = settings.sheetWebhook;

    const favList = document.getElementById('settings-favs-list');
    favList.innerHTML = favorites
      .map(
        (f) => `
        <div style="display:flex;align-items:center;justify-content:space-between;padding:8px 10px;background:var(--bg);border-radius:7px;border:1px solid var(--rule)">
          <div style="min-width:0">
            <div style="font-weight:500;font-size:13px">${escapeHtml(f.title)}</div>
            <div class="mono" style="font-size:11px;color:var(--ink-secondary)">${Math.round(f.calories)} kcal · ${round1(f.protein)}P · ${round1(f.carbs)}C · ${round1(f.fat)}F</div>
          </div>
          <button type="button" class="step-btn" data-del-fav="${f.id}" aria-label="Remove staple">✕</button>
        </div>`
      )
      .join('');
  }

  // ---------- Capture & Review ----------
  function openCaptureSheet({ mode = 'plate', reset = true } = {}) {
    if (reset) {
      captureDraft = {
        photos: [],
        mode,
        mealType: guessMealSlot(),
        multiplier: 1,
        note: ''
      };
      document.getElementById('capture-note').value = '';
      document.getElementById('capture-portion-init').value = '1';
      document.getElementById('capture-meal-slot').value = captureDraft.mealType;
    } else {
      captureDraft.mode = mode;
    }
    syncCaptureModeButtons();
    renderCapturePhotos();
    document.getElementById('analyze-btn-label').textContent = 'Estimate Macros';
    document.getElementById('sheet-capture-backdrop').classList.add('open');
  }

  function closeCaptureSheet() {
    document.getElementById('sheet-capture-backdrop').classList.remove('open');
  }

  function syncCaptureModeButtons() {
    document.querySelectorAll('#capture-mode-chips .seg-btn').forEach((b) => {
      b.classList.toggle('active', b.dataset.mode === captureDraft.mode);
    });
  }

  function renderCapturePhotos() {
    const row = document.getElementById('capture-photos-row');
    const tiles = captureDraft.photos
      .map(
        (p, idx) => `
        <div class="photo-tile">
          <img src="${p.dataUrl}" alt="Photo ${idx + 1}" />
          <button type="button" class="photo-rm" data-rm-photo="${idx}" aria-label="Remove">✕</button>
        </div>`
      )
      .join('');

    const camSvg = `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="M23 19a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h4l2-3h6l2 3h4a2 2 0 0 1 2 2z"/><circle cx="12" cy="13" r="4"/></svg>`;
    const libSvg = `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><path d="M21 15l-5-5L5 21"/></svg>`;

    const addButtons =
      captureDraft.photos.length < 3
        ? `
        <button type="button" class="photo-add" id="tile-add-cam">
          ${camSvg}
          <span>${captureDraft.photos.length === 0 ? 'Camera' : '+ Second'}</span>
        </button>
        <button type="button" class="photo-add" id="tile-add-lib">
          ${libSvg}
          <span>Library</span>
        </button>`
        : '';

    row.innerHTML = tiles + addButtons;

    document.getElementById('tile-add-cam')?.addEventListener('click', () => {
      document.getElementById('input-camera').click();
    });
    document.getElementById('tile-add-lib')?.addEventListener('click', () => {
      document.getElementById('input-library').click();
    });
    row.querySelectorAll('[data-rm-photo]').forEach((btn) => {
      btn.addEventListener('click', () => {
        captureDraft.photos.splice(Number(btn.dataset.rmPhoto), 1);
        renderCapturePhotos();
      });
    });
  }

  async function handleSelectedFiles(fileList, defaultMode = null) {
    if (!fileList || fileList.length === 0) return;
    const isSheetAlreadyOpen = document.getElementById('sheet-capture-backdrop').classList.contains('open');
    if (!isSheetAlreadyOpen) {
      openCaptureSheet({ mode: defaultMode || 'plate', reset: true });
    } else if (defaultMode) {
      captureDraft.mode = defaultMode;
      syncCaptureModeButtons();
    }

    for (const file of Array.from(fileList).slice(0, 3 - captureDraft.photos.length)) {
      try {
        const compressed = await compressImageFile(file);
        captureDraft.photos.push(compressed);
      } catch (err) {
        showToast(err.message || 'Image error');
      }
    }
    if (captureDraft.photos.length >= 2 && captureDraft.mode === 'plate') {
      captureDraft.mode = 'label';
      syncCaptureModeButtons();
    }
    renderCapturePhotos();
  }

  async function runAnalyzeFromCapture() {
    captureDraft.note = document.getElementById('capture-note').value.trim();
    captureDraft.mealType = document.getElementById('capture-meal-slot').value;
    captureDraft.multiplier = Number(document.getElementById('capture-portion-init').value) || 1;

    if (captureDraft.photos.length === 0 && !captureDraft.note) {
      showToast('Add a photo or note first');
      return;
    }

    if (!navigator.onLine) {
      await enqueueOfflineCapture();
      return;
    }

    if (!settings.apiKey) {
      closeCaptureSheet();
      switchTab('settings');
      document.getElementById('cfg-api-key').focus();
      showToast('Add your Google AI Studio key in Settings');
      return;
    }

    const btn = document.getElementById('btn-analyze-meal');
    const lbl = document.getElementById('analyze-btn-label');
    btn.disabled = true;
    lbl.innerHTML = `<span class="spinner" style="vertical-align:middle;margin-right:6px"></span> Reading plate…`;

    try {
      const ai = await callGeminiNutrition({
        photos: captureDraft.photos,
        mode: captureDraft.mode,
        note: captureDraft.note
      });
      closeCaptureSheet();
      const now = new Date();
      openReviewSheet({
        id: uid('meal'),
        isExisting: false,
        dateKey: selectedDateKey,
        timestampMs: now.getTime(),
        isoTimestamp: now.toISOString(),
        timeLabel: formatTimeLabel(now),
        mealType: captureDraft.mealType || ai.mealTypeSuggestion || guessMealSlot(),
        title: ai.dishTitle || 'Meal',
        confidence: ai.confidence || 'High',
        confidenceReason: ai.confidenceReason || '',
        model: ai._modelUsed || settings.model,
        multiplier: captureDraft.multiplier || 1,
        baseCalories: Number(ai.totalCalories) || 0,
        baseProtein: Number(ai.totalProteinG) || 0,
        baseCarbs: Number(ai.totalCarbsG) || 0,
        baseFat: Number(ai.totalFatG) || 0,
        baseFiber: Number(ai.totalFiberG) || 0,
        items: (ai.items || []).map((it) => ({ ...it, checked: true })),
        photos: captureDraft.photos,
        thumbDataUrl: captureDraft.photos[0]?.thumbDataUrl || '',
        notes: captureDraft.note
      });
    } catch (err) {
      showToast(err.message || 'Could not analyze — Queue Offline available');
    } finally {
      btn.disabled = false;
      lbl.textContent = 'Estimate Macros';
    }
  }

  async function enqueueOfflineCapture() {
    captureDraft.note = document.getElementById('capture-note').value.trim();
    captureDraft.mealType = document.getElementById('capture-meal-slot').value;
    captureDraft.multiplier = Number(document.getElementById('capture-portion-init').value) || 1;

    if (captureDraft.photos.length === 0 && !captureDraft.note) {
      showToast('Add a photo or note first');
      return;
    }
    const now = new Date();
    const queuedItem = {
      id: uid('q'),
      dateKey: selectedDateKey,
      timestampMs: now.getTime(),
      isoTimestamp: now.toISOString(),
      timeLabel: formatTimeLabel(now),
      mode: captureDraft.mode,
      mealType: captureDraft.mealType,
      multiplier: captureDraft.multiplier,
      note: captureDraft.note,
      photos: captureDraft.photos
    };
    await idbPut('offlineQueue', queuedItem);
    offlineQueue.push(queuedItem);
    closeCaptureSheet();
    renderToday();
    showToast('Saved to offline queue');
  }

  async function processOfflineQueue() {
    if (!navigator.onLine) {
      showToast('Still offline');
      return;
    }
    if (!settings.apiKey) {
      switchTab('settings');
      showToast('Add your API key first');
      return;
    }
    const btn = document.getElementById('btn-process-queue');
    btn.disabled = true;
    btn.textContent = 'Working…';
    let processed = 0;

    for (const q of [...offlineQueue]) {
      try {
        const ai = await callGeminiNutrition({
          photos: q.photos,
          mode: q.mode,
          note: q.note
        });
        const mult = q.multiplier || 1;
        const meal = {
          id: uid('meal'),
          dateKey: q.dateKey,
          timestampMs: q.timestampMs,
          isoTimestamp: q.isoTimestamp,
          timeLabel: q.timeLabel,
          mealType: q.mealType || ai.mealTypeSuggestion || 'Meal',
          title: ai.dishTitle || 'Meal',
          confidence: ai.confidence || 'High',
          confidenceReason: ai.confidenceReason || '',
          model: ai._modelUsed || settings.model,
          multiplier: mult,
          baseCalories: Number(ai.totalCalories) || 0,
          baseProtein: Number(ai.totalProteinG) || 0,
          baseCarbs: Number(ai.totalCarbsG) || 0,
          baseFat: Number(ai.totalFatG) || 0,
          baseFiber: Number(ai.totalFiberG) || 0,
          calories: Math.round((Number(ai.totalCalories) || 0) * mult),
          protein: round1((Number(ai.totalProteinG) || 0) * mult),
          carbs: round1((Number(ai.totalCarbsG) || 0) * mult),
          fat: round1((Number(ai.totalFatG) || 0) * mult),
          fiber: round1((Number(ai.totalFiberG) || 0) * mult),
          items: (ai.items || []).map((it) => ({ ...it, checked: true })),
          thumbDataUrl: q.photos[0]?.thumbDataUrl || '',
          notes: q.note || '',
          syncedToSheet: false
        };
        await idbPut('meals', meal);
        allMeals.push(meal);
        await idbDelete('offlineQueue', q.id);
        offlineQueue = offlineQueue.filter((item) => item.id !== q.id);
        syncMealToSheet(meal);
        processed++;
      } catch (err) {
        showToast(`Stopped: ${err.message}`);
        break;
      }
    }
    btn.disabled = false;
    btn.textContent = 'Process';
    renderToday();
    if (processed > 0) showToast(`Logged ${processed} queued ${processed === 1 ? 'entry' : 'entries'}`);
  }

  function openReviewSheet(draft) {
    reviewDraft = JSON.parse(JSON.stringify(draft));
    document.getElementById('rev-title').value = reviewDraft.title || '';
    document.getElementById('rev-meal-slot').value = reviewDraft.mealType || 'Lunch';
    document.getElementById('rev-refine-note').value = '';
    document.getElementById('rev-save-fav').checked = false;

    document.getElementById('rev-confidence-line').textContent = reviewDraft.confidenceReason || '';
    document.getElementById('btn-delete-meal').classList.toggle('hidden', !reviewDraft.isExisting);

    recomputeReviewTotals();
    renderReviewItems();
    syncMultiplierChips();
    document.getElementById('sheet-review-backdrop').classList.add('open');
  }

  function closeReviewSheet() {
    document.getElementById('sheet-review-backdrop').classList.remove('open');
    reviewDraft = null;
  }

  function syncMultiplierChips() {
    const m = Number(reviewDraft?.multiplier || 1);
    document.querySelectorAll('#rev-multiplier-row .seg-btn').forEach((btn) => {
      btn.classList.toggle('active', Number(btn.dataset.mult) === m);
    });
  }

  function recomputeReviewTotals() {
    if (!reviewDraft) return;
    const mult = Number(reviewDraft.multiplier) || 1;
    if (reviewDraft.items && reviewDraft.items.length > 0) {
      const checked = reviewDraft.items.filter((it) => it.checked !== false);
      reviewDraft.calories = Math.round(checked.reduce((s, i) => s + (Number(i.calories) || 0), 0) * mult);
      reviewDraft.protein = round1(checked.reduce((s, i) => s + (Number(i.proteinG) || 0), 0) * mult);
      reviewDraft.carbs = round1(checked.reduce((s, i) => s + (Number(i.carbsG) || 0), 0) * mult);
      reviewDraft.fat = round1(checked.reduce((s, i) => s + (Number(i.fatG) || 0), 0) * mult);
      reviewDraft.fiber = round1(checked.reduce((s, i) => s + (Number(i.fiberG) || 0), 0) * mult);
    } else {
      reviewDraft.calories = Math.round((Number(reviewDraft.baseCalories) || 0) * mult);
      reviewDraft.protein = round1((Number(reviewDraft.baseProtein) || 0) * mult);
      reviewDraft.carbs = round1((Number(reviewDraft.baseCarbs) || 0) * mult);
      reviewDraft.fat = round1((Number(reviewDraft.baseFat) || 0) * mult);
      reviewDraft.fiber = round1((Number(reviewDraft.baseFiber) || 0) * mult);
    }

    document.getElementById('rev-kcal').value = reviewDraft.calories;
    document.getElementById('rev-protein').value = reviewDraft.protein;
    document.getElementById('rev-carbs').value = reviewDraft.carbs;
    document.getElementById('rev-fat').value = reviewDraft.fat;
  }

  function renderReviewItems() {
    const wrap = document.getElementById('rev-items-wrap');
    const list = document.getElementById('rev-items-list');
    if (!reviewDraft?.items || reviewDraft.items.length === 0) {
      wrap.classList.add('hidden');
      return;
    }
    wrap.classList.remove('hidden');
    const mult = Number(reviewDraft.multiplier) || 1;
    list.innerHTML = reviewDraft.items
      .map(
        (it, idx) => `
        <label class="item-line ${it.checked === false ? 'off' : ''}">
          <input type="checkbox" data-item-idx="${idx}" ${it.checked === false ? '' : 'checked'} />
          <div style="flex:1;min-width:0">
            <div style="font-weight:500">${escapeHtml(it.name)} <span style="color:var(--ink-secondary);font-weight:400">(${escapeHtml(it.portion || '1x')})</span></div>
            <div class="item-meta">${Math.round((it.calories || 0) * mult)} kcal · ${round1((it.proteinG || 0) * mult)}P · ${round1((it.carbsG || 0) * mult)}C · ${round1((it.fatG || 0) * mult)}F</div>
          </div>
        </label>`
      )
      .join('');

    list.querySelectorAll('[data-item-idx]').forEach((cb) => {
      cb.addEventListener('change', () => {
        reviewDraft.items[Number(cb.dataset.itemIdx)].checked = cb.checked;
        recomputeReviewTotals();
        renderReviewItems();
      });
    });
  }

  async function handleReanalyze() {
    if (!reviewDraft) return;
    const tweak = document.getElementById('rev-refine-note').value.trim();
    if (!tweak) {
      showToast('Enter a note first');
      return;
    }
    const btn = document.getElementById('btn-reanalyze');
    btn.disabled = true;
    btn.textContent = '…';
    try {
      const ai = await callGeminiNutrition({
        photos: reviewDraft.photos || [],
        mode: 'plate',
        note: tweak,
        priorResult: {
          dishTitle: reviewDraft.title,
          items: reviewDraft.items,
          totalCalories: reviewDraft.calories,
          totalProteinG: reviewDraft.protein,
          totalCarbsG: reviewDraft.carbs,
          totalFatG: reviewDraft.fat,
          totalFiberG: reviewDraft.fiber
        }
      });
      reviewDraft.title = ai.dishTitle || reviewDraft.title;
      reviewDraft.confidenceReason = ai.confidenceReason || '';
      reviewDraft.multiplier = 1;
      reviewDraft.baseCalories = Number(ai.totalCalories) || 0;
      reviewDraft.baseProtein = Number(ai.totalProteinG) || 0;
      reviewDraft.baseCarbs = Number(ai.totalCarbsG) || 0;
      reviewDraft.baseFat = Number(ai.totalFatG) || 0;
      reviewDraft.baseFiber = Number(ai.totalFiberG) || 0;
      reviewDraft.items = (ai.items || []).map((it) => ({ ...it, checked: true }));
      reviewDraft.notes = [reviewDraft.notes, tweak].filter(Boolean).join(' · ');

      document.getElementById('rev-title').value = reviewDraft.title;
      document.getElementById('rev-refine-note').value = '';
      document.getElementById('rev-confidence-line').textContent = reviewDraft.confidenceReason;
      syncMultiplierChips();
      recomputeReviewTotals();
      renderReviewItems();
      showToast('Updated');
    } catch (err) {
      showToast(err.message || 'Update failed');
    } finally {
      btn.disabled = false;
      btn.textContent = 'Update';
    }
  }

  async function saveReviewedMeal() {
    if (!reviewDraft) return;
    const finalMeal = {
      id: reviewDraft.id,
      dateKey: reviewDraft.dateKey || selectedDateKey,
      timestampMs: reviewDraft.timestampMs || Date.now(),
      isoTimestamp: reviewDraft.isoTimestamp || new Date().toISOString(),
      timeLabel: reviewDraft.timeLabel || formatTimeLabel(new Date()),
      mealType: document.getElementById('rev-meal-slot').value,
      title: document.getElementById('rev-title').value.trim() || 'Meal',
      confidence: reviewDraft.confidence || 'High',
      confidenceReason: reviewDraft.confidenceReason || '',
      model: reviewDraft.model || settings.model,
      multiplier: Number(reviewDraft.multiplier) || 1,
      baseCalories: Number(reviewDraft.baseCalories) || Number(document.getElementById('rev-kcal').value) || 0,
      baseProtein: Number(reviewDraft.baseProtein) || Number(document.getElementById('rev-protein').value) || 0,
      baseCarbs: Number(reviewDraft.baseCarbs) || Number(document.getElementById('rev-carbs').value) || 0,
      baseFat: Number(reviewDraft.baseFat) || Number(document.getElementById('rev-fat').value) || 0,
      baseFiber: Number(reviewDraft.baseFiber) || 0,
      calories: Math.round(Number(document.getElementById('rev-kcal').value) || 0),
      protein: round1(Number(document.getElementById('rev-protein').value) || 0),
      carbs: round1(Number(document.getElementById('rev-carbs').value) || 0),
      fat: round1(Number(document.getElementById('rev-fat').value) || 0),
      fiber: round1(reviewDraft.fiber || 0),
      items: reviewDraft.items || [],
      thumbDataUrl: reviewDraft.thumbDataUrl || '',
      notes: reviewDraft.notes || '',
      syncedToSheet: false
    };

    await idbPut('meals', finalMeal);
    const idx = allMeals.findIndex((m) => m.id === finalMeal.id);
    if (idx >= 0) allMeals[idx] = finalMeal;
    else allMeals.push(finalMeal);

    if (document.getElementById('rev-save-fav').checked) {
      const fav = {
        id: uid('fav'),
        title: finalMeal.title,
        mealType: finalMeal.mealType,
        calories: finalMeal.calories,
        protein: finalMeal.protein,
        carbs: finalMeal.carbs,
        fat: finalMeal.fat,
        fiber: finalMeal.fiber
      };
      await idbPut('favorites', fav);
      favorites.unshift(fav);
    }

    closeReviewSheet();
    navigator.vibrate?.(10);
    renderToday();
    showToast(`Logged · ${finalMeal.calories} kcal`);
    syncMealToSheet(finalMeal).then((ok) => {
      if (ok) renderToday();
    });
  }

  async function logFavoriteOneTap(favId) {
    const fav = favorites.find((f) => f.id === favId);
    if (!fav) return;
    const now = new Date();
    const meal = {
      id: uid('meal'),
      dateKey: selectedDateKey,
      timestampMs: now.getTime(),
      isoTimestamp: now.toISOString(),
      timeLabel: formatTimeLabel(now),
      mealType: guessMealSlot(now),
      title: fav.title,
      confidence: 'Staple',
      confidenceReason: 'Logged from saved staples.',
      model: 'staple',
      multiplier: 1,
      baseCalories: fav.calories,
      baseProtein: fav.protein,
      baseCarbs: fav.carbs,
      baseFat: fav.fat,
      baseFiber: fav.fiber || 0,
      calories: Math.round(fav.calories),
      protein: round1(fav.protein),
      carbs: round1(fav.carbs),
      fat: round1(fav.fat),
      fiber: round1(fav.fiber || 0),
      items: [],
      thumbDataUrl: '',
      notes: 'Staple',
      syncedToSheet: false
    };
    await idbPut('meals', meal);
    allMeals.push(meal);
    navigator.vibrate?.(10);
    renderToday();
    showToast(`Added ${fav.title} · ${meal.calories} kcal`);
    syncMealToSheet(meal).then((ok) => {
      if (ok) renderToday();
    });
  }

  function switchTab(tab) {
    document.getElementById('view-today').classList.toggle('hidden', tab !== 'today');
    document.getElementById('view-trends').classList.toggle('hidden', tab !== 'trends');
    document.getElementById('view-settings').classList.toggle('hidden', tab !== 'settings');

    document.getElementById('tab-today').classList.toggle('active', tab === 'today');
    document.getElementById('tab-trends').classList.toggle('active', tab === 'trends');
    document.getElementById('tab-settings').classList.toggle('active', tab === 'settings');

    if (tab === 'today') renderToday();
    if (tab === 'trends') renderTrends();
    if (tab === 'settings') renderSettingsForm();
  }

  function exportCSV() {
    const headers = ['Date', 'Time', 'Meal Slot', 'Dish Name', 'Calories', 'Protein (g)', 'Carbs (g)', 'Fat (g)', 'Fiber (g)', 'Portion x', 'Notes'];
    const sorted = [...allMeals].sort((a, b) => (b.timestampMs || 0) - (a.timestampMs || 0));
    const rows = sorted.map((m) =>
      [m.dateKey, m.timeLabel, m.mealType, m.title, Math.round(m.calories), round1(m.protein), round1(m.carbs), round1(m.fat), round1(m.fiber || 0), m.multiplier || 1, m.notes || '']
        .map((v) => `"${String(v ?? '').replace(/"/g, '""')}"`)
        .join(',')
    );
    downloadBlob([headers.join(','), ...rows].join('\n'), `tally-${toLocalDateKey(new Date())}.csv`, 'text/csv;charset=utf-8');
  }

  function exportJSON() {
    const payload = {
      exportedAt: new Date().toISOString(),
      targets: { kcal: settings.kcal, protein: settings.protein, carbs: settings.carbs, fat: settings.fat, fiber: settings.fiber },
      favorites,
      meals: allMeals
    };
    downloadBlob(JSON.stringify(payload, null, 2), `tally-backup-${toLocalDateKey(new Date())}.json`, 'application/json');
  }

  function downloadBlob(content, filename, mime) {
    const blob = new Blob([content], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function bindEvents() {
    document.getElementById('tab-today').addEventListener('click', () => switchTab('today'));
    document.getElementById('tab-trends').addEventListener('click', () => switchTab('trends'));
    document.getElementById('tab-settings').addEventListener('click', () => switchTab('settings'));
    document.getElementById('btn-goto-key').addEventListener('click', () => {
      switchTab('settings');
      document.getElementById('cfg-api-key').focus();
    });

    document.getElementById('btn-center-shutter').addEventListener('click', () => {
      openCaptureSheet({ mode: 'plate', reset: true });
      document.getElementById('input-camera').click();
    });
    document.getElementById('btn-quick-camera').addEventListener('click', () => {
      openCaptureSheet({ mode: 'plate', reset: true });
      document.getElementById('input-camera').click();
    });
    document.getElementById('btn-quick-label').addEventListener('click', () => {
      openCaptureSheet({ mode: 'label', reset: true });
      document.getElementById('input-camera').click();
    });
    document.getElementById('btn-quick-library').addEventListener('click', () => {
      openCaptureSheet({ mode: 'plate', reset: true });
      document.getElementById('input-library').click();
    });
    document.getElementById('btn-text-entry').addEventListener('click', () => {
      openCaptureSheet({ mode: 'text', reset: true });
      setTimeout(() => document.getElementById('capture-note').focus(), 120);
    });

    document.getElementById('input-camera').addEventListener('change', async (e) => {
      await handleSelectedFiles(e.target.files);
      e.target.value = '';
    });
    document.getElementById('input-library').addEventListener('change', async (e) => {
      await handleSelectedFiles(e.target.files);
      e.target.value = '';
    });

    document.getElementById('btn-prev-day').addEventListener('click', () => {
      selectedDateKey = shiftDateKey(selectedDateKey, -1);
      renderToday();
    });
    document.getElementById('btn-next-day').addEventListener('click', () => {
      selectedDateKey = shiftDateKey(selectedDateKey, 1);
      renderToday();
    });
    document.getElementById('btn-today-jump').addEventListener('click', () => {
      selectedDateKey = toLocalDateKey(new Date());
      renderToday();
    });

    document.getElementById('btn-dismiss-install').addEventListener('click', () => {
      settings.dismissedInstallTip = true;
      saveSettings();
      renderInstallBanner();
    });

    document.getElementById('btn-process-queue').addEventListener('click', processOfflineQueue);

    document.getElementById('btn-close-capture').addEventListener('click', closeCaptureSheet);
    document.querySelectorAll('#capture-mode-chips .seg-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        captureDraft.mode = btn.dataset.mode;
        syncCaptureModeButtons();
      });
    });
    document.getElementById('btn-analyze-meal').addEventListener('click', runAnalyzeFromCapture);
    document.getElementById('btn-queue-offline').addEventListener('click', enqueueOfflineCapture);

    document.getElementById('btn-close-review').addEventListener('click', closeReviewSheet);
    document.querySelectorAll('#rev-multiplier-row .seg-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        if (!reviewDraft) return;
        reviewDraft.multiplier = Number(btn.dataset.mult) || 1;
        syncMultiplierChips();
        recomputeReviewTotals();
        renderReviewItems();
      });
    });
    document.getElementById('btn-reanalyze').addEventListener('click', handleReanalyze);
    document.getElementById('btn-save-meal').addEventListener('click', saveReviewedMeal);
    document.getElementById('btn-delete-meal').addEventListener('click', async () => {
      if (!reviewDraft) return;
      const id = reviewDraft.id;
      await idbDelete('meals', id);
      allMeals = allMeals.filter((m) => m.id !== id);
      deleteMealFromSheet(id);
      closeReviewSheet();
      renderToday();
      showToast('Deleted');
    });

    document.getElementById('meals-list').addEventListener('click', (e) => {
      const card = e.target.closest('[data-meal-id]');
      if (!card) return;
      const meal = allMeals.find((m) => m.id === card.dataset.mealId);
      if (meal) openReviewSheet({ ...meal, isExisting: true });
    });

    document.getElementById('favorites-strip').addEventListener('click', (e) => {
      const chip = e.target.closest('[data-fav-id]');
      if (chip) logFavoriteOneTap(chip.dataset.favId);
    });

    const openFavModal = () => {
      document.getElementById('fav-name').value = '';
      document.getElementById('fav-kcal').value = '';
      document.getElementById('fav-protein').value = '';
      document.getElementById('fav-carbs').value = '';
      document.getElementById('fav-fat').value = '';
      document.getElementById('sheet-fav-backdrop').classList.add('open');
    };
    document.getElementById('btn-manage-favs').addEventListener('click', openFavModal);
    document.getElementById('btn-settings-add-fav').addEventListener('click', openFavModal);
    document.getElementById('btn-close-fav').addEventListener('click', () => {
      document.getElementById('sheet-fav-backdrop').classList.remove('open');
    });
    document.getElementById('btn-create-fav').addEventListener('click', async () => {
      const title = document.getElementById('fav-name').value.trim();
      const calories = Number(document.getElementById('fav-kcal').value) || 0;
      if (!title || calories <= 0) {
        showToast('Enter name and calories');
        return;
      }
      const fav = {
        id: uid('fav'),
        title,
        mealType: guessMealSlot(),
        calories,
        protein: Number(document.getElementById('fav-protein').value) || 0,
        carbs: Number(document.getElementById('fav-carbs').value) || 0,
        fat: Number(document.getElementById('fav-fat').value) || 0,
        fiber: 0
      };
      await idbPut('favorites', fav);
      favorites.unshift(fav);
      document.getElementById('sheet-fav-backdrop').classList.remove('open');
      renderToday();
      renderSettingsForm();
      showToast('Staple saved');
    });

    document.getElementById('settings-favs-list').addEventListener('click', async (e) => {
      const btn = e.target.closest('[data-del-fav]');
      if (!btn) return;
      const id = btn.dataset.delFav;
      await idbDelete('favorites', id);
      favorites = favorites.filter((f) => f.id !== id);
      renderSettingsForm();
      renderFavoritesStrip();
    });

    document.getElementById('btn-save-key').addEventListener('click', () => {
      settings.apiKey = document.getElementById('cfg-api-key').value.trim();
      settings.model = document.getElementById('cfg-model').value;
      saveSettings();
      showToast('Key saved locally');
    });

    document.getElementById('btn-test-key').addEventListener('click', async () => {
      settings.apiKey = document.getElementById('cfg-api-key').value.trim();
      settings.model = document.getElementById('cfg-model').value;
      saveSettings();
      const outEl = document.getElementById('key-test-result');
      if (!settings.apiKey) {
        outEl.textContent = 'Paste a key first.';
        return;
      }
      outEl.textContent = 'Verifying…';
      const t0 = performance.now();
      try {
        const ai = await callGeminiNutrition({ photos: [], mode: 'text', note: '1 medium banana' });
        const ms = Math.round(performance.now() - t0);
        outEl.style.color = 'var(--protein)';
        outEl.textContent = `Connected (${ai._modelUsed}, ${ms}ms)`;
      } catch (err) {
        outEl.style.color = 'var(--over)';
        outEl.textContent = err.message;
      }
    });

    document.querySelectorAll('[data-preset]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const p = GOAL_PRESETS[btn.dataset.preset];
        if (!p) return;
        document.getElementById('cfg-kcal').value = p.kcal;
        document.getElementById('cfg-protein').value = p.protein;
        document.getElementById('cfg-carbs').value = p.carbs;
        document.getElementById('cfg-fat').value = p.fat;
        document.getElementById('cfg-fiber').value = p.fiber;
      });
    });

    document.getElementById('btn-save-targets').addEventListener('click', () => {
      settings.kcal = Math.max(800, Number(document.getElementById('cfg-kcal').value) || 2400);
      settings.protein = Math.max(20, Number(document.getElementById('cfg-protein').value) || 167);
      settings.carbs = Math.max(0, Number(document.getElementById('cfg-carbs').value) || 266);
      settings.fat = Math.max(10, Number(document.getElementById('cfg-fat').value) || 76);
      settings.fiber = Math.max(0, Number(document.getElementById('cfg-fiber').value) || 20);
      settings.theme = document.getElementById('cfg-theme').value;
      saveSettings();
      renderToday();
      showToast('Targets updated');
    });

    document.getElementById('btn-save-webhook').addEventListener('click', async () => {
      settings.sheetWebhook = document.getElementById('cfg-sheet-webhook').value.trim();
      saveSettings();
      const statusEl = document.getElementById('sheet-sync-status');
      if (!settings.sheetWebhook) {
        statusEl.textContent = 'Webhook cleared.';
        return;
      }
      statusEl.textContent = 'Checking…';
      try {
        const res = await fetch(settings.sheetWebhook, {
          method: 'POST',
          headers: { 'Content-Type': 'text/plain;charset=utf-8' },
          body: JSON.stringify({ action: 'ping' })
        });
        const data = await res.json();
        if (data.ok) {
          statusEl.style.color = 'var(--protein)';
          statusEl.textContent = `Connected to "${data.sheet}" (${data.rows} rows)`;
          syncAllUnsyncedToSheet(false);
        } else {
          throw new Error(data.error || 'Invalid response');
        }
      } catch (err) {
        statusEl.style.color = 'var(--over)';
        statusEl.textContent = `Error: ${err.message}`;
      }
    });

    document.getElementById('btn-sync-all-sheet').addEventListener('click', () => syncAllUnsyncedToSheet(true));
    document.getElementById('btn-copy-apps-script').addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(APPS_SCRIPT_CODE);
        showToast('Copied script');
      } catch {
        showToast('Copy from iPhone_Sync_Setup tab in Google Sheet');
      }
    });

    document.getElementById('btn-export-csv').addEventListener('click', exportCSV);
    document.getElementById('btn-export-json').addEventListener('click', exportJSON);
    document.getElementById('btn-import-json').addEventListener('click', () => {
      document.getElementById('input-import-json').click();
    });
    document.getElementById('input-import-json').addEventListener('change', async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      try {
        const parsed = JSON.parse(await file.text());
        if (Array.isArray(parsed.meals)) {
          for (const m of parsed.meals) {
            if (m.id) await idbPut('meals', m);
          }
          allMeals = await idbGetAll('meals');
          renderTrends();
          renderToday();
          showToast(`Restored ${parsed.meals.length} entries`);
        }
      } catch {
        showToast('Invalid JSON file');
      }
      e.target.value = '';
    });

    ['sheet-capture-backdrop', 'sheet-review-backdrop', 'sheet-fav-backdrop'].forEach((id) => {
      const bd = document.getElementById(id);
      bd.addEventListener('click', (e) => {
        if (e.target === bd) bd.classList.remove('open');
      });
    });

    window.addEventListener('online', () => {
      updateKeyBanner();
      renderOfflineQueueBanner();
      syncAllUnsyncedToSheet(false);
    });
    window.addEventListener('offline', () => {
      updateKeyBanner();
      renderOfflineQueueBanner();
    });
  }

  async function init() {
    applyTheme();
    if (navigator.storage && navigator.storage.persist) {
      navigator.storage.persist().catch(() => {});
    }
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('./sw.js').catch(() => {});
    }

    db = await openDB();
    allMeals = await idbGetAll('meals');
    offlineQueue = await idbGetAll('offlineQueue');
    favorites = await idbGetAll('favorites');

    if (!localStorage.getItem('tally_ish_dexa_v2')) {
      const legacyIds = new Set(['fav-shake', 'fav-espresso', 'fav-eggs', 'fav-yogurt', 'fav-prelift', 'fav-meal3-salmon']);
      for (const oldId of legacyIds) {
        await idbDelete('favorites', oldId);
      }
      for (const f of DEFAULT_FAVORITES) {
        await idbPut('favorites', f);
      }
      favorites = await idbGetAll('favorites');
      const orderMap = new Map(DEFAULT_FAVORITES.map((f, idx) => [f.id, idx]));
      favorites.sort((a, b) => (orderMap.has(a.id) ? orderMap.get(a.id) : 99) - (orderMap.has(b.id) ? orderMap.get(b.id) : 99));

      if (settings.kcal === 2535 || (settings.kcal === 2200 && settings.protein === 185)) {
        settings.kcal = 2400;
        settings.protein = 167;
        settings.carbs = 266;
        settings.fat = 76;
        settings.fiber = 20;
        saveSettings();
      }
      localStorage.setItem('tally_seeded_favs', '1');
      localStorage.setItem('tally_ish_bulk_v1', '1');
      localStorage.setItem('tally_ish_dexa_v2', '1');
    } else if (favorites.length === 0 && !localStorage.getItem('tally_seeded_favs')) {
      for (const f of DEFAULT_FAVORITES) {
        await idbPut('favorites', f);
      }
      favorites = [...DEFAULT_FAVORITES];
      localStorage.setItem('tally_seeded_favs', '1');
    } else {
      const orderMap = new Map(DEFAULT_FAVORITES.map((f, idx) => [f.id, idx]));
      favorites.sort((a, b) => (orderMap.has(a.id) ? orderMap.get(a.id) : 99) - (orderMap.has(b.id) ? orderMap.get(b.id) : 99));
    }

    bindEvents();
    renderInstallBanner();
    renderToday();
  }

  init();
})();
