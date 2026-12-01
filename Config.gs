function loadPortfolioConfig_() {
  const raw = PropertiesService.getScriptProperties().getProperty('PORTFOLIO_CONFIG_JSON');
  if (!raw) throw new Error('Налаштуйте PORTFOLIO_CONFIG_JSON');
  const config = JSON.parse(raw);
  for (const key of ['FEED_URL', 'COMM_URL', 'MAPPING_SHEET_ID', 'API_BASE', 'SUPPLIER_ONE_STOCK_FEED_URL', 'DATA_SHEET_NAME']) {
    if (!config[key] || typeof config[key] !== 'string') throw new Error('Налаштуйте ' + key);
  }
  for (const key of ['MIN_BUY_PRICE_UAH', 'MAX_BUY_PRICE_UAH', 'USD_RATE', 'EXTRA_MARKUP_CHEAP', 'EXTRA_MARKUP_EXPENSIVE', 'MIN_PROFIT_CHEAP_UAH', 'MIN_PROFIT_EXPENSIVE_UAH']) {
    if (!Number.isFinite(config[key])) throw new Error('Налаштуйте ' + key);
  }
  if (!config.BLACKLIST || !['ids', 'vendorCodes', 'keywords'].every(key => Array.isArray(config.BLACKLIST[key])))
    throw new Error('Налаштуйте BLACKLIST');
  return config;
}
