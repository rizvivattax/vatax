const SHEET_TABS = {
  settings: 'Settings',
  services: 'Services',
  products: 'Products',
  resources: 'Resources',
  faq: 'FAQ'
};

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('vaTax | Tax, VAT & Compliance Advisory')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSiteData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureTabs_(ss);

  return {
    settings: readSettings_(ss.getSheetByName(SHEET_TABS.settings)),
    services: readRows_(ss.getSheetByName(SHEET_TABS.services)),
    products: readRows_(ss.getSheetByName(SHEET_TABS.products)),
    resources: readRows_(ss.getSheetByName(SHEET_TABS.resources)),
    faqs: readRows_(ss.getSheetByName(SHEET_TABS.faq))
  };
}

function ensureTabs_(ss) {
  const defaults = {
    [SHEET_TABS.settings]: [['Key', 'Value']],
    [SHEET_TABS.services]: [['Title_BN', 'Title_EN', 'Checklist_BN', 'Checklist_EN']],
    [SHEET_TABS.products]: [['Title', 'Price_BDT', 'Desc_BN', 'Desc_EN']],
    [SHEET_TABS.resources]: [['Title', 'Desc_BN', 'Desc_EN']],
    [SHEET_TABS.faq]: [['Q_BN', 'Q_EN', 'A_BN', 'A_EN']]
  };

  Object.keys(defaults).forEach((name) => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.getRange(1, 1, 1, defaults[name][0].length).setValues(defaults[name]);
    }
  });
}

function readSettings_(sheet) {
  if (!sheet) return {};
  const values = sheet.getDataRange().getValues();
  const out = {};
  for (let i = 1; i < values.length; i++) {
    const key = String(values[i][0] || '').trim();
    if (!key) continue;
    out[key] = values[i][1];
  }
  return out;
}

function readRows_(sheet) {
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map((h) => String(h || '').trim());
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    if (row.every((cell) => String(cell || '').trim() === '')) continue;
    const obj = {};
    headers.forEach((h, idx) => {
      if (h) obj[h] = row[idx];
    });
    rows.push(obj);
  }
  return rows;
}
