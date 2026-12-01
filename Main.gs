const CONFIG = loadPortfolioConfig_();
const FEED_URL = CONFIG.FEED_URL;
const COMM_URL = CONFIG.COMM_URL;
const MAPPING_SHEET_ID = CONFIG.MAPPING_SHEET_ID;
const ALERT_EMAIL = CONFIG.ALERT_EMAIL;
const DATA_SHEET_NAME = CONFIG.DATA_SHEET_NAME;
const COLUMNS_TO_UPDATE = CONFIG.COLUMNS_TO_UPDATE;
const MIN_BUY_PRICE_UAH = CONFIG.MIN_BUY_PRICE_UAH;
const MAX_BUY_PRICE_UAH = CONFIG.MAX_BUY_PRICE_UAH;
const API_BASE = CONFIG.API_BASE;
const API_PAGE_LIMIT = CONFIG.API_PAGE_LIMIT;
const STOCK_BUFFER = CONFIG.STOCK_BUFFER;
const STOCK_MIN = CONFIG.STOCK_MIN;
const API_MIN_RATIO = CONFIG.API_MIN_RATIO;
const API_MIN_RECOGNIZED = CONFIG.API_MIN_RECOGNIZED;
const STOCK_MANY_VALUE = CONFIG.STOCK_MANY_VALUE;
const API_ID_KEYS = CONFIG.API_ID_KEYS;
const API_QTY_KEYS = CONFIG.API_QTY_KEYS;
const SUPPLIER_ONE_STOCK_FEED_URL = CONFIG.SUPPLIER_ONE_STOCK_FEED_URL;
const ALERT_COOLDOWN_MS = CONFIG.ALERT_COOLDOWN_MS;
const USD_RATE = CONFIG.USD_RATE;
const EXTRA_MARKUP_CHEAP = CONFIG.EXTRA_MARKUP_CHEAP;
const EXTRA_MARKUP_EXPENSIVE = CONFIG.EXTRA_MARKUP_EXPENSIVE;
const MIN_PROFIT_CHEAP_UAH = CONFIG.MIN_PROFIT_CHEAP_UAH;
const MIN_PROFIT_EXPENSIVE_UAH = CONFIG.MIN_PROFIT_EXPENSIVE_UAH;
const BLACKLIST = CONFIG.BLACKLIST;

function getApiKey_() {
  const key = PropertiesService.getScriptProperties().getProperty('SUPPLIER_ONE_API_KEY');
  if (!key) throw new Error('Налаштуйте SUPPLIER_ONE_API_KEY у Script Properties');
  return key;
}

function getDataSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(DATA_SHEET_NAME) || ss.getSheets()[0];
}

function applyStockRules(rawQty) {
  let qty = parseInt(rawQty, 10);
  if (isNaN(qty) || qty < 0) qty = 0;
  qty = Math.max(0, qty - STOCK_BUFFER);
  if (qty >= STOCK_MIN && qty > 0) return ["+", qty];
  return ["-", 0];
}

function cleanValue(val) {
  return val.replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, "$1")
    .replace(/&amp;/g, "&").replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">").replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'").trim();
}

function alertStock_(message) {
  console.error(message);
  try {
    const props = PropertiesService.getScriptProperties();
    const last = Number(props.getProperty('lastStockAlertAt') || 0);
    if (Date.now() - last < ALERT_COOLDOWN_MS) return;
    props.setProperty('lastStockAlertAt', String(Date.now()));
    if (!ALERT_EMAIL) return;
    MailApp.sendEmail({
      to: ALERT_EMAIL,
      subject: "[Постачальник 1] Остатки не обновлены",
      body: message + "\n\nЗащита: неподтверждённое наличие Постачальник 1 закрыто. Мастер также проверяет свежесть остатков и XML перед публикацией."
    });
  } catch (e) { console.error("Не удалось отправить письмо: " + e.message); }
}

function evaluateStockCoverage_(ids, api) {
  const stockMap = api.map;
  let matched = 0, recognized = 0;
  ids.forEach(id => {
    const key = String(id).replace(/^C/, '');
    if (Object.prototype.hasOwnProperty.call(stockMap, key)) {
      matched++;
      if (stockMap[key] !== null) recognized++;
    }
  });
  const info = 'активных ' + ids.length + ', совпало по ID ' + matched + ', остаток распознан ' + recognized +
    ', в API всего ' + Object.keys(stockMap).length +
    ', примеры ID таблицы: ' + ids.slice(0, 5).join(', ') +
    ', примеры ID API: ' + Object.keys(stockMap).slice(0, 5).join(', ') +
    (api.samples.length ? ', примеры нераспознанного: ' + api.samples.join(' | ') : '');
  let error = '';
  if (!ids.length) error = 'нет активных товаров для проверки';
  else if (matched < ids.length * API_MIN_RATIO) error = 'совпало меньше ' + (API_MIN_RATIO * 100) + '% (сбой API или другой формат ID)';
  else if (matched > 0 && recognized < matched * API_MIN_RECOGNIZED) error = 'формат остатка распознан меньше чем у ' + (API_MIN_RECOGNIZED * 100) + '%';
  return { error: error, info: info };
}

function validateStockCoverage_(rows, api, activeIds) {
  if (!api || !Object.keys(api.map).length) throw new Error('Supplier API incomplete; sheet not changed');
  const ids = [];
  rows.forEach(r => {
    const key = supplierOneStockKey_(r[0], r[25], api.vendorMap);
    if (key && activeIds['C' + key]) ids.push(key);
  });
  const res = evaluateStockCoverage_(ids, api);
  if (res.error) {
    throw new Error('Supplier API coverage/format check failed: ' + res.error + ' (' + res.info + '); sheet not changed');
  }
  console.log('Проверка покрытия OK: ' + res.info);
}

function updateFeed() {
  console.log("🚀 Запуск синхронизатора SupplierOne с блэклистом...");
  const sheet = getDataSheet_();

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    console.error("⛔ Другой процесс уже работает, выходим.");
    return;
  }

  try {
    setSupplierOneHealth_("updating");

    const mappingMap = {};
    try {
      const mappingSs = SpreadsheetApp.openById(MAPPING_SHEET_ID);
      const mappingRaw = mappingSs.getSheets()[0].getDataRange().getValues();
      for (let i = 1; i < mappingRaw.length; i++) {
        if (mappingRaw[i][0]) mappingMap[String(mappingRaw[i][0]).trim()] = mappingRaw[i][1];
      }
      console.log("Mapping loaded, count: " + Object.keys(mappingMap).length);
    } catch (e) {
      console.error("Error loading mapping: " + e.message);
    }

    const tariffList = [];
    const commSs = SpreadsheetApp.openByUrl(COMM_URL);
    const commRaw = commSs.getSheets()[0].getDataRange().getValues();
    const stopWords = ["для", "та", "набори", "комплекти", "аксесуари", "з", "в", "на", "під", "і"];

    for (let c = 1; c < commRaw.length; c++) {
      let originalName = String(commRaw[c][7] || "").trim();
      let cleanNameArray = originalName.toLowerCase()
        .replace(/[^a-zа-яіїєґ0-9\s]/g, ' ')
        .split(/\s+/)
        .filter(word => word.length > 2 && !stopWords.includes(word));

      let rawRate = commRaw[c][9];
      let rate = 0;
      if (rawRate !== "") {
        if (typeof rawRate === 'number') rate = rawRate > 1 ? rawRate / 100 : rawRate;
        else {
          let parsed = parseFloat(String(rawRate).replace(',', '.').replace('%', ''));
          rate = parsed > 1 ? parsed / 100 : parsed;
        }
      }
      if (cleanNameArray.length > 0 && !isNaN(rate) && rate > 0) {
        tariffList.push({ keywords: cleanNameArray, rate: rate });
      }
    }

    const existingData = sheet.getDataRange().getValues();
    const existingHeaders = existingData.length > 0 ? existingData.shift() : [];

    const response = UrlFetchApp.fetch(FEED_URL);
    const xml = response.getContentText("UTF-8");

    if (!xml || xml.indexOf("<offer") === -1) {
      throw new Error("Фид пустой или не содержит offer");
    }

    parseSupplierOneXmlAvailability_(xml);

    const feedVendorMap = parseSupplierOneVendorMap_(xml);
    const existingProductsMap = {};
    existingData.forEach(row => {
      const sourceId = supplierOneStockKey_(row[0], row[25], feedVendorMap) || supplierOneSourceId_(row[0], row[25]);
      const offerId = sourceId ? "C" + sourceId : "";
      if (offerId) existingProductsMap[offerId] = row;
    });
    const catRateMap = {};
    const catRegex = /<category id=["']([^"']+)["'][^>]*>([\s\S]*?)<\/category>/g;
    let catMatch;

    while ((catMatch = catRegex.exec(xml)) !== null) {
      let id = catMatch[1];
      let fullPath = cleanValue(catMatch[2]).toLowerCase();
      let parts = fullPath.split(/[\/>]/);
      let lastPart = parts.pop().trim();
      let xmlLeafWords = lastPart.replace(/[^a-zа-яіїєґ0-9\s]/g, ' ').split(/\s+/).filter(w => w.length > 2);
      let xmlPathWords = fullPath.replace(/[^a-zа-яіїєґ0-9\s]/g, ' ').split(/\s+/).filter(w => w.length > 2);

      let bestRate = 0.30;
      let maxScore = 0;

      for (let tariff of tariffList) {
        let score = 0, matchedWords = 0;
        for (let tWord of tariff.keywords) {
          if (xmlLeafWords.includes(tWord)) { score += 10; matchedWords++; }
          else if (xmlPathWords.includes(tWord)) { score += 3; matchedWords++; }
        }
        if (matchedWords > 0) {
          let coverage = matchedWords / tariff.keywords.length;
          let finalScore = score * coverage;
          if (finalScore > maxScore) { maxScore = finalScore; bestRate = tariff.rate; }
        }
      }
      catRateMap[id] = bestRate;
    }

    const offers = xml.split('</offer>');
    const finalRows = [];
    const seenIds = {};
    const drop_fee = 0.7 * USD_RATE;
    const threshold_10_usd = 10 * USD_RATE;

    const headers = ["Код_товару", "Назва_позиції", "Назва_позиції_укр", "Пошукові_запити", "Пошукові_запити_укр", "Опис", "Опис_укр", "Тип_товару", "Ціна", "Валюта", "Одиниця_виміру", "Мінімальний_обсяг_замовлення", "Оптова_ціна", "Мінімальне_замовлення_опт", "Посилання_зображення", "Наявність", "Кількість", "Номер_групи", "Назва_групи", "Посилання_підрозділу", "Можливість_поставки", "Термін_поставки", "Спосіб_пакування", "Спосіб_пакування_укр", "Унікальний_ідентифікатор", "Ідентифікатор_товару", "Ідентифікатор_підрозділу", "Ідентифікатор_групи", "Виробник", "Країна_виробник", "Знижка", "ID_групи_різновидів", "Особисті_нотатки", "Продукт_на_сайті", "Термін_дії_знижки_від", "Термін_дії_знижки_до", "Ціна_від", "Ярлик", "HTML_заголовок", "HTML_заголовок_укр", "HTML_опис", "HTML_опис_укр", "Код_маркування_(GTIN)", "Номер_пристрою_(MPN)", "Вага,кг", "Ширина,см", "Висота,см", "Довжина,см", "Де_знаходиться_товар"];
    for (let i = 0; i < 24; i++) headers.push("Назва_Характеристики", "Одиниця_виміру_Характеристики", "Значення_Характеристики");

    let skippedCount = 0;
    let skippedByPriceCount = 0;

    for (let i = 0; i < offers.length; i++) {
      let block = offers[i];
      let start = block.indexOf('<offer');
      if (start === -1) continue;
      let offer = block.substring(start);
      let idM = offer.match(/id=["']([^"']+)["']/);
      if (!idM) continue;

      const offerId = idM[1].toString().trim();
      const finalOfferId = "C" + offerId;

      if (BLACKLIST.ids.includes(offerId) || BLACKLIST.ids.includes(finalOfferId)) {
        skippedCount++;
        continue;
      }

      let vCode = offer.match(/<vendorCode>([\s\S]*?)<\/vendorCode>/);
      let vendorCodeVal = "";
      if (vCode) vendorCodeVal = cleanValue(vCode[1]);

      if (vendorCodeVal && BLACKLIST.vendorCodes.includes(vendorCodeVal)) {
        skippedCount++;
        continue;
      }

      let nameM = offer.match(/<name>([\s\S]*?)<\/name>/);
      let nameVal = nameM ? cleanValue(nameM[1]) : "";

      if (nameVal && BLACKLIST.keywords.length > 0) {
        let lowerName = nameVal.toLowerCase();
        let hasBlacklistKeyword = BLACKLIST.keywords.some(kw => lowerName.includes(kw.toLowerCase().trim()));
        if (hasBlacklistKeyword) {
          skippedCount++;
          continue;
        }
      }

      let pMatch = offer.match(/<price>([\s\S]*?)<\/price>/);
      const buyPrice = pMatch ? parseFloat(cleanValue(pMatch[1]).replace(",", ".")) : NaN;
      if (!Number.isFinite(buyPrice) || buyPrice < MIN_BUY_PRICE_UAH || buyPrice > MAX_BUY_PRICE_UAH) {
        skippedByPriceCount++;
        continue;
      }

      seenIds[finalOfferId] = true;

      const row = new Array(headers.length).fill("");
      row[25] = finalOfferId;
      row[0] = vendorCodeVal;
      row[1] = row[2] = nameVal;

      if (vendorCodeVal && mappingMap[vendorCodeVal]) {
        row[24] = mappingMap[vendorCodeVal];
      }

      let descM = offer.match(/<description>([\s\S]*?)<\/description>/);
      if (descM) row[5] = cleanValue(descM[1]);
      let vendorM = offer.match(/<vendor>([\s\S]*?)<\/vendor>/);
      if (vendorM) row[28] = cleanValue(vendorM[1]);

      let catIdM = offer.match(/<categoryId>([\s\S]*?)<\/categoryId>/);

      const pics = [];
      const picRegex = /<picture>([\s\S]*?)<\/picture>/g;
      let picM;
      while ((picM = picRegex.exec(offer)) !== null) pics.push(cleanValue(picM[1]));
      if (pics.length > 0) row[14] = pics.join(", ");

      const paramRegex = /<param[^>]*name=["']([^"']+)["'][^>]*>([\s\S]*?)<\/param>/g;
      let paramM; let pIndex = 0;
      while ((paramM = paramRegex.exec(offer)) !== null && pIndex < 24) {
        row[49 + (pIndex * 3)] = cleanValue(paramM[1]);
        row[51 + (pIndex * 3)] = cleanValue(paramM[2]);
        pIndex++;
      }

      row[9] = "UAH"; row[10] = "шт.";

      if (!isNaN(buyPrice)) {
        let isCheap = (buyPrice <= threshold_10_usd);
        let fee = isCheap ? drop_fee : 0;
        let extraMarkup = isCheap ? EXTRA_MARKUP_CHEAP : EXTRA_MARKUP_EXPENSIVE;
        let minProfit = isCheap ? MIN_PROFIT_CHEAP_UAH : MIN_PROFIT_EXPENSIVE_UAH;

        let commission = 0.30;
        if (catIdM && catRateMap[catIdM[1]]) commission = catRateMap[catIdM[1]];

        let targetSellingPrice = (buyPrice + fee) / (1 - commission) * (1 + extraMarkup);

        let profit = targetSellingPrice * (1 - commission) - buyPrice - fee;
        if (profit < minProfit) {
          targetSellingPrice = (buyPrice + fee + minProfit) / (1 - commission);
        }

        let actual_price = Math.ceil((targetSellingPrice + 10) / 10) * 10 - 1;
        let basePrice = actual_price / 0.7;
        let old_price = Math.ceil(basePrice / 10) * 10 - 1;

        row[8] = old_price;
        row[30] = old_price - actual_price;
      }

      let stock = offer.match(/<stock_quantity>([\s\S]*?)<\/stock_quantity>/);
      let avail = offer.match(/available=["']([^"']*)["']/);
      let isAvailable = avail ? (avail[1] === "true") : false;
      let rawQty;
      if (stock) {
        rawQty = cleanValue(stock[1]);
      } else {
        rawQty = isAvailable ? 1 + STOCK_BUFFER + STOCK_MIN : 0;
      }
      if (!isAvailable) rawQty = 0;
      const stockResult = applyStockRules(rawQty);
      row[15] = stockResult[0];
      row[16] = stockResult[1];

      if (finalOfferId && existingProductsMap[finalOfferId]) {
        const existingRow = existingProductsMap[finalOfferId];
        const mergedRow = [...existingRow];
        COLUMNS_TO_UPDATE.forEach(colIndex => {
          if (row[colIndex] !== "") mergedRow[colIndex] = row[colIndex];
        });
        for (let j = 0; j < row.length; j++) {
          if (j !== 17 && (mergedRow[j] === undefined || mergedRow[j] === "")) mergedRow[j] = row[j];
        }
        updateSupplierOneMarginLabel_(mergedRow, buyPrice);
        finalRows.push(mergedRow);
      } else {
        updateSupplierOneMarginLabel_(row, buyPrice);
        finalRows.push(row);
      }
    }

    let markedOutCount = 0;
    Object.keys(existingProductsMap).forEach(id => {
      if (!seenIds[id]) {
        const goneRow = [...existingProductsMap[id]];
        goneRow[15] = "-";
        goneRow[16] = 0;
        finalRows.push(goneRow);
        markedOutCount++;
      }
    });

    const verifiedApi = fetchAllStockFromApi(getApiKey_());
    validateStockCoverage_(finalRows, verifiedApi, seenIds);
    finalRows.forEach(row => {
      const key = supplierOneStockKey_(row[0], row[25], verifiedApi.vendorMap);
      const id = 'C' + key;
      const q = key && Object.prototype.hasOwnProperty.call(verifiedApi.map, key) ? verifiedApi.map[key] : null;
      const result = seenIds[id] && q !== null ? applyStockRules(q) : ['-', 0];
      row[15] = result[0]; row[16] = result[1];
      if (row[11] === '' || row[11] === null || row[11] === undefined) row[11] = 1;
    });
    sheet.clear();
    SpreadsheetApp.flush();

    const finalHeaders = [...headers];
    if (existingHeaders.length > headers.length) {
      for (let i = headers.length; i < existingHeaders.length; i++) {
        finalHeaders.push(existingHeaders[i]);
      }
    }

    sheet.getRange(1, 1, 1, finalHeaders.length).setValues([finalHeaders]).setFontWeight("bold");
    if (finalRows.length > 0) {
      const CHUNK = 2000;
      const maxCols = Math.max(finalHeaders.length, ...finalRows.map(r => r.length));
      const normalizedRows = finalRows.map(r => {
        const newRow = new Array(maxCols).fill("");
        for (let i = 0; i < r.length; i++) newRow[i] = r[i];
        return newRow;
      });
      for (let k = 0; k < normalizedRows.length; k += CHUNK) {
        let chunk = normalizedRows.slice(k, k + CHUNK);
        sheet.getRange(k + 2, 1, chunk.length, maxCols).setValues(chunk);
        SpreadsheetApp.flush();
      }
    }
    PropertiesService.getScriptProperties().setProperty('lastFeedUpdate', new Date().toISOString());
    setSupplierOneHealth_('ok');
    console.log(`✅ Синхронизация завершена. Загружено из фида: ${Object.keys(seenIds).length}, Помечено "нет в наличии": ${markedOutCount}, Отфильтровано блэклистом: ${skippedCount}, Отфильтровано по цене (вне ${MIN_BUY_PRICE_UAH}–${MAX_BUY_PRICE_UAH} грн или цена отсутствует): ${skippedByPriceCount}`);

  } catch (e) {
    closeSupplierOneStock_(sheet, e.message);
    alertStock_("updateFeed не выполнен: " + e.message);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

function syncStock() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    console.error("⛔ Другой процесс (updateFeed/syncStock) уже работает, выходим.");
    return;
  }
  try {
    setSupplierOneHealth_("updating");
    syncStockInner(getDataSheet_());
  } catch (e) {
    closeSupplierOneStock_(getDataSheet_(), e.message);
    alertStock_("syncStock не выполнен: " + e.message);
    throw e;
  } finally {
    lock.releaseLock();
  }
}

function syncStockInner(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    console.log("Таблица пустая, нечего обновлять.");
    return;
  }

  const api = fetchAllStockFromApi(getApiKey_());
  if (api === null) {
    throw new Error("Не удалось получить полные данные API или XML");
  }
  const stockMap = api.map;

  const idRange = sheet.getRange(2, 26, lastRow - 1, 1).getValues();
  const sourceSkus = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const stockRange = sheet.getRange(2, 16, lastRow - 1, 2).getValues();

  const allIds = [], activeIds = [];
  idRange.forEach((r, idx) => {
    const id = supplierOneStockKey_(sourceSkus[idx][0], r[0], api.vendorMap);
    if (!id) return;
    allIds.push(id);
    if (String(stockRange[idx][0]).trim() === "+") activeIds.push(id);
  });
  const checkIds = activeIds.length ? activeIds : allIds;
  const res = evaluateStockCoverage_(checkIds, api);
  console.log("Проверка покрытия: " + res.info);
  if (res.error) {
    throw new Error(res.error + ". " + res.info);
  }
  if (api.samples.length > 0) {
    console.log("ℹ️ Нераспознанные значения остатка (такие товары ставятся в '-'): " + api.samples.join(" | "));
  }

  let changed = 0, setOut = 0, setIn = 0, unknown = 0;
  const newStock = stockRange.map((cur, idx) => {
    const id = supplierOneStockKey_(sourceSkus[idx][0], idRange[idx][0], api.vendorMap);
    if (!id) return ["-", 0];

    let result;
    if (Object.prototype.hasOwnProperty.call(stockMap, id)) {
      const q = stockMap[id];
      if (q === null) { unknown++; result = ["-", 0]; }
      else result = applyStockRules(q);
    } else {
      result = ["-", 0];
    }

    if (String(cur[0]) !== String(result[0]) || String(cur[1]) !== String(result[1])) {
      changed++;
      if (result[0] === "-") setOut++; else setIn++;
    }
    return result;
  });

  sheet.getRange(2, 16, newStock.length, 2).setValues(newStock);
  SpreadsheetApp.flush();
  PropertiesService.getScriptProperties().setProperty('lastStockSync', new Date().toISOString());
  setSupplierOneHealth_('ok');
  console.log(`✅ syncStock готов. Изменено строк: ${changed} (стало "-": ${setOut}, стало "+": ${setIn}), непонятный остаток поставлен в "-": ${unknown}`);
}

function fetchAllStockFromApi(apiKey) {
  const stockMap = {};
  const samples = [];
  let afterId = null;
  let page = 0;
  const MAX_PAGES = 200;

  while (page < MAX_PAGES) {
    let url = API_BASE + "products?apikey=" + encodeURIComponent(apiKey) + "&limit=" + API_PAGE_LIMIT + "&noresize=0";
    if (afterId !== null) url += "&after_id=" + encodeURIComponent(afterId);

    let resp;
    try {
      resp = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    } catch (e) {
      console.error("Supplier API network request failed");
      return null;
    }
    if (resp.getResponseCode() !== 200) {
      console.error("Supplier API HTTP " + resp.getResponseCode());
      return null;
    }

    let data;
    try {
      data = JSON.parse(resp.getContentText("UTF-8"));
    } catch (e) {
      console.error("Supplier API returned invalid JSON");
      return null;
    }

    if (!data || data.success !== true || !Array.isArray(data.products)) {
      console.error("Supplier API: неожиданный формат ответа (страница " + page + ")");
      return null;
    }
    const items = data.products;
    if (!items || items.length === 0) break;

    if (page === 0) {
      console.log("Ключи первого товара из API: " + Object.keys(items[0]).join(", "));
    }

    let lastId = null;
    let invalidItems = false;
    items.forEach(item => {
      const id = pickFirst(item, API_ID_KEYS);
      if (id === null || id === undefined || id === "") { invalidItems = true; return; }
      const idStr = String(id).trim();
      const rawQty = pickFirst(item, API_QTY_KEYS);
      const q = parseQty(rawQty);
      if (Object.prototype.hasOwnProperty.call(stockMap, idStr)) { invalidItems = true; return; }
      stockMap[idStr] = q;
      if (q === null && samples.length < 10) {
        const s = String(rawQty);
        if (samples.indexOf(s) === -1) samples.push(s);
      }
      lastId = idStr;
    });

    if (invalidItems || lastId === null) {
      console.error("Supplier API: товар без ID или дубль ID (страница " + page + ")");
      return null;
    }
    if (items.length < API_PAGE_LIMIT) break;
    if (afterId === lastId) {
      console.error("Supplier API: пагинация не двигается");
      return null;
    }
    afterId = lastId;
    page++;
  }

  if (page >= MAX_PAGES) {
    console.error("Supplier API: превышен лимит страниц");
    return null;
  }

  let vendorMap;
  try { vendorMap = verifySupplierOneXmlStock_(stockMap); } catch (e) { console.error("Supplier XML availability verification failed: " + e.message); return null; }
  return { map: stockMap, samples: samples, vendorMap: vendorMap };
}

function pickFirst(obj, keys) {
  for (let i = 0; i < keys.length; i++) {
    if (Object.prototype.hasOwnProperty.call(obj, keys[i]) && obj[keys[i]] !== null && obj[keys[i]] !== undefined && obj[keys[i]] !== "") {
      return obj[keys[i]];
    }
  }
  return null;
}

function parseQty(v) {
  if (v === null || v === undefined) return null;
  if (typeof v === "number") return v;
  const s = String(v).trim().toLowerCase();
  if (s === "") return null;

  if (/^\++$/.test(s)) {
    if (s.length === 1) return 0;
    return STOCK_BUFFER + STOCK_MIN;
  }
  if (s === "-" || s === "0") return 0;

  if (/очікуєм|ожидаем|очікуван|ожидает|немає|нет в|нету|відсутн|отсутств|під замовлення|під замовленням|под заказ/.test(s)) return 0;

  const num = s.replace(",", ".").match(/^[>≥]?\s*(\d+(?:\.\d+)?)\s*\+?$/);
  if (num) return Math.floor(parseFloat(num[1]));

  if (/багато|много/.test(s)) return STOCK_MANY_VALUE;
  if (/в наявност|в наличи|є в наявн/.test(s)) return STOCK_BUFFER + STOCK_MIN;

  return null;
}

function parseSupplierOneXmlAvailability_(xml) {
  if (!xml || !/<\/offers>/.test(xml) || !/<\/yml_catalog>\s*$/.test(xml)) throw new Error('Incomplete supplier availability XML');
  const flags = {}; let match, count = 0;
  const offers = /<offer\b([^>]*)>/g;
  while ((match = offers.exec(xml)) !== null) {
    const attrs = {}; let attr;
    const pattern = /([\w:-]+)\s*=\s*(["'])(.*?)\2/g;
    while ((attr = pattern.exec(match[1])) !== null) attrs[attr[1]] = attr[3];
    const id = String(attrs.id || '').trim();
    if (!/^\d+$/.test(id) || Object.prototype.hasOwnProperty.call(flags, id)) throw new Error('Invalid supplier offer identity');
    flags[id] = String(attrs.available || '').trim().toLowerCase() === 'true'; count++;
  }
  if (!count) throw new Error('No supplier availability offers');
  return flags;
}

function applySupplierOneXmlVeto_(map, flags) {
  let vetoed = 0;
  Object.keys(map).forEach(id => {
    if (flags[id] !== true) { if (map[id] > 0) vetoed++; map[id] = 0; }
  });
  return vetoed;
}

function verifySupplierOneXmlStock_(map) {
  const response = UrlFetchApp.fetch(SUPPLIER_ONE_STOCK_FEED_URL, { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) throw new Error('Supplier availability XML HTTP ' + response.getResponseCode());
  const xml = response.getContentText('UTF-8');
  const flags = parseSupplierOneXmlAvailability_(xml);
  const vetoed = applySupplierOneXmlVeto_(map, flags);
  console.log('Supplier XML availability verified; API positives vetoed: ' + vetoed);
  return parseSupplierOneVendorMap_(xml);
}

function parseSupplierOneVendorMap_(xml) {
  const map = {};
  xml.split('</offer>').forEach(block => {
    const start = block.indexOf('<offer');
    if (start === -1) return;
    const offer = block.substring(start);
    const idM = offer.match(/^<offer\b[^>]*?\bid=["']([^"']+)["']/);
    const vM = offer.match(/<vendorCode>([\s\S]*?)<\/vendorCode>/);
    if (!idM || !vM) return;
    const vc = cleanValue(vM[1]);
    if (!vc) return;
    map[vc] = Object.prototype.hasOwnProperty.call(map, vc) ? null : idM[1].trim();
  });
  return map;
}

function updateSupplierOneMarginLabel_(row, supplierRrp) {
  const price = Number(String(row[8]).trim().replace(',', '.'));
  const discountText = String(row[30] || '').trim().replace(',', '.');
  const discount = discountText.endsWith('%')
    ? price * Number(discountText.slice(0, -1)) / 100
    : Number(discountText);
  if (!Number.isFinite(price) || price <= 0 || !Number.isFinite(discount) ||
      !Number.isFinite(supplierRrp) || supplierRrp <= 0) return;

  const amount = Number((price - discount - supplierRrp).toFixed(2));
  const labels = String(row[32] ?? '').split(',').map(label => label.trim())
    .filter(label => label && !/^-?\d+(?:\.\d+)?(?: uah supplierOne)$/i.test(label));
  labels.push(amount + ' uah supplierOne');
  row[32] = labels.join(', ');
}

const DIAG_PRODUCT_ID = CONFIG.DIAG_PRODUCT_ID;

function diagStock() {
  let productId = DIAG_PRODUCT_ID;
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    const r = sh.getActiveRange().getRow();
    if (r >= 2) {
      const v = supplierOneSourceId_(sh.getRange(r, 1).getValue(), sh.getRange(r, 26).getValue());
      if (v) productId = v;
    }
  } catch (e) {}
  console.log("Диагностика товара id: " + productId);

  const apiUrl = API_BASE + "product?apikey=" + encodeURIComponent(getApiKey_()) + "&id=" + encodeURIComponent(productId);
  const apiResp = UrlFetchApp.fetch(apiUrl, { muteHttpExceptions: true });
  console.log("API код ответа: " + apiResp.getResponseCode());
  try {
    const parsed = JSON.parse(apiResp.getContentText("UTF-8"));
    const p = parsed.product || parsed;
    console.log("API: id=" + p.id + " | model=" + p.model + " | count=" + p.count + " | price=" + p.price + " " + p.currency + " | name=" + String(p.name).substring(0, 80));
  } catch (e) {
    console.log("API ответ (сырой): " + apiResp.getContentText("UTF-8").substring(0, 1000));
  }

  const xml = UrlFetchApp.fetch(FEED_URL).getContentText("UTF-8");
  const offers = xml.split("</offer>");
  let found = false;
  for (let i = 0; i < offers.length; i++) {
    const idM = offers[i].match(/<offer[^>]*id=["']([^"']+)["']/);
    if (idM && idM[1] === productId) {
      found = true;
      const st = offers[i].indexOf("<offer");
      console.log("ФИД блок: " + offers[i].substring(st, st + 600));
      break;
    }
  }
  if (!found) console.log("В ФИДЕ товара с id " + productId + " НЕТ");

  const total = (xml.match(/<offer\s/g) || []).length;
  const noStockTag = offers.filter(o => o.indexOf("<offer") !== -1 && o.indexOf("<stock_quantity>") === -1).length;
  console.log("Всего offer в фиде: " + total + ", без stock_quantity: " + noStockTag);
}

function diagIds() {
  const url = API_BASE + "products?apikey=" + encodeURIComponent(getApiKey_()) + "&limit=5";
  const data = JSON.parse(UrlFetchApp.fetch(url, { muteHttpExceptions: true }).getContentText("UTF-8"));
  const items = data.products || [];
  console.log("Ключи товара в API: " + (items[0] ? Object.keys(items[0]).join(", ") : "пусто"));
  items.forEach(it => console.log("API: id=" + it.id + " | model=" + it.model + " | code=" + it.code + " | count=" + it.count));

  const sh = getDataSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const a = sh.getRange(2, 1, n, 1).getValues();
  const p = sh.getRange(2, 16, n, 1).getValues();
  const z = sh.getRange(2, 26, n, 1).getValues();
  console.log("Грузим весь API и XML для сверки...");
  const api = fetchAllStockFromApi(getApiKey_());
  if (!api) { console.log("API/XML не отдали данные, см. ошибки выше"); return; }
  let shown = 0, withKey = 0, inApi = 0;
  for (let i = 0; i < n; i++) {
    const key = supplierOneStockKey_(a[i][0], z[i][0], api.vendorMap);
    if (key) withKey++;
    if (key && Object.prototype.hasOwnProperty.call(api.map, key)) inApi++;
    if (shown < 5 && String(p[i][0]).trim() === "+") {
      console.log("Таблица: A=" + a[i][0] + " | id оффера из XML=" + (key || "НЕ НАЙДЕН") +
        " | в API=" + (key && Object.prototype.hasOwnProperty.call(api.map, key) ? "да, остаток " + api.map[key] : "нет") +
        " | прямой поиск A в API=" + (Object.prototype.hasOwnProperty.call(api.map, String(a[i][0]).trim()) ? "есть" : "нет"));
      shown++;
    }
  }
  console.log("Итого строк " + n + ", найден id оффера: " + withKey + ", из них есть в API: " + inApi + ", vendorCode в XML: " + Object.keys(api.vendorMap).length);
}

function diagCoverage() {
  const api = fetchAllStockFromApi(getApiKey_());
  if (!api) { console.log("API/XML не отдали данные, см. ошибки выше"); return; }
  const sheet = getDataSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return;
  const sourceSkus = sheet.getRange(2, 1, last - 1, 1).getValues();
  const ids = sheet.getRange(2, 26, last - 1, 1).getValues().map((r, i) => supplierOneStockKey_(sourceSkus[i][0], r[0], api.vendorMap)).filter(Boolean);
  console.log("Все строки таблицы: " + JSON.stringify(evaluateStockCoverage_(ids, api)));
  const p = sheet.getRange(2, 16, last - 1, 1).getValues();
  const idsAll = sheet.getRange(2, 26, last - 1, 1).getValues();
  const active = [];
  idsAll.forEach((r, i) => { const id = supplierOneStockKey_(sourceSkus[i][0], r[0], api.vendorMap); if (id && String(p[i][0]).trim() === "+") active.push(id); });
  console.log("Только активные (+): " + JSON.stringify(evaluateStockCoverage_(active, api)));
}

function stockHealth() {
  const p = PropertiesService.getScriptProperties();
  console.log(JSON.stringify({
    lastStockSync: p.getProperty('lastStockSync'),
    lastFeedUpdate: p.getProperty('lastFeedUpdate'),
    apiKeySet: !!p.getProperty('SUPPLIER_ONE_API_KEY'),
    triggers: ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction())
  }));
}

function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === "syncStock" || fn === "updateFeed") ScriptApp.deleteTrigger(t);
  });

  ScriptApp.newTrigger("syncStock").timeBased().everyHours(1).create();

  ScriptApp.newTrigger("updateFeed").timeBased().atHour(3).everyDays(1).create();
  console.log("✅ Триггеры созданы: syncStock — каждый час, updateFeed — 03:00");
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🔄 SupplierOne Фид")
    .addItem("Обновить всё (фид)", "updateFeed")
    .addItem("Обновить только остатки (API)", "syncStock")
    .addItem("Диагностика товара (выбранная строка)", "diagStock")
    .addItem("Диагностика покрытия остатков", "diagCoverage")
    .addItem("Диагностика ID (таблица vs API)", "diagIds")
    .addItem("Установить триггеры", "setupTriggers")
    .addToUi();
}

function supplierOneSourceId_(rawSku, externalId) {
  const ext = String(externalId ?? '').trim().match(/^C?(\d+)$/);
  if (ext) return ext[1];
  const sku = String(rawSku ?? '').trim();
  return /^\d+$/.test(sku) ? sku : '';
}

function supplierOneStockKey_(rawSku, externalId, vendorMap) {
  const ext = String(externalId ?? '').trim().match(/^C?(\d+)$/);
  if (ext) return ext[1];
  const sku = String(rawSku ?? '').trim();
  if (vendorMap && Object.prototype.hasOwnProperty.call(vendorMap, sku)) return vendorMap[sku] || '';
  return '';
}

function setSupplierOneHealth_(status, reason) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const value = JSON.stringify({ status: status, at: new Date().toISOString(), reason: String(reason || '').slice(0, 500) });
  const entries = ss.getDeveloperMetadata().filter(m => m.getKey() === 'SUPPLIER_ONE_STOCK_HEALTH_V1');
  if (entries.length) entries.forEach(m => m.setValue(value));
  else ss.addDeveloperMetadata('SUPPLIER_ONE_STOCK_HEALTH_V1', value);
}

function closeSupplierOneStock_(sheet, reason) {
  setSupplierOneHealth_('error', reason);
  const n = sheet.getLastRow() - 1;
  if (n > 0) sheet.getRange(2, 16, n, 2).setValues(Array.from({ length: n }, () => ['-', 0]));
  SpreadsheetApp.flush();
}
