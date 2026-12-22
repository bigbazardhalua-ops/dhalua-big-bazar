/**
 * =========================================================================
 * DHALUA BIG BAZAR — 3-LEVEL DRIVE-DIRECT BACKEND (V5.2 FINAL)
 * Folder Tree: DBB_Store -> Department -> Category -> SubCategory -> SKU
 * =========================================================================
 * V5.2 Upgrades & Fixes:
 * 1. Existing SKU updates PRESERVE previous Drive images (never wiped blank)
 * 2. LockService + Monotonic OrderID prevents duplicates & stock race bugs
 * 3. True MIME & extension detection (Safari/iPhone PNG/JPEG/WebP safe)
 * 4. Mobile Admin Product Management: getAdminProducts, quickUpdateProduct, deleteProduct
 */

const SHEET_PRODUCTS    = 'Products';
const SHEET_ORDERS      = 'Orders';
const SHEET_COUPONS     = 'Coupons';
const SHEET_SETTINGS    = 'Settings';
const DRIVE_ROOT_NAME   = 'DBB_Store';
const CACHE_KEY_CATALOG = 'DBB_LIVE_CATALOG_V52';
const DEFAULT_PIN_HASH_ = '9984854526fa805f9c2176a23813f414e29ed916272ae29b11531156f882a727';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🛍️ DHALUA BIG BAZAR')
    .addItem('⚙️ ১. Drive ফোল্ডার তৈরি ও পাবলিক করুন', 'setupDriveFolders')
    .addItem('🔄 ২. Drive স্ক্যান করে লাইভ সাইট আপডেট করুন', 'scanDriveAndRefreshUI')
    .addSeparator()
    .addItem('⏰ ৩. প্রতি ১৫ মিনিট অটো-আপডেট চালু করুন', 'enableAutoScanTrigger')
    .addItem('🛑 ৪. অটো-আপডেট বন্ধ করুন', 'disableAutoScanTrigger')
    .addToUi();
}

function getProp_(key, fallback) {
  return PropertiesService.getScriptProperties().getProperty(key) || fallback || '';
}

function sha256Hex_(str) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2)).join('');
}

function checkPin_(pin) {
  const entered = String(pin || '').trim();
  if (!entered) return false;
  const customPin = getProp_('ADMIN_PIN', '');
  if (customPin) return entered === String(customPin).trim();
  return sha256Hex_(entered + '::DBB_ATELIER_2026') === DEFAULT_PIN_HASH_;
}

function sanitizeFolderName_(name, fallback) {
  const cleaned = String(name || '').replace(/[\\/:*?"<>|]/g, ' ').replace(/\s+/g, ' ').trim();
  return cleaned || fallback;
}

function getOrCreateFolder_(parent, childName) {
  const safe = sanitizeFolderName_(childName, 'General');
  const iter = parent.getFoldersByName(safe);
  return iter.hasNext() ? iter.next() : parent.createFolder(safe);
}

function getRootDriveFolder_() {
  const props = PropertiesService.getScriptProperties();
  const folderId = props.getProperty('DRIVE_FOLDER_ID');
  if (folderId) {
    try { return DriveApp.getFolderById(folderId); } catch (e) {}
  }
  const existing = DriveApp.getFoldersByName(DRIVE_ROOT_NAME);
  const folder = existing.hasNext() ? existing.next() : DriveApp.createFolder(DRIVE_ROOT_NAME);
  props.setProperty('DRIVE_FOLDER_ID', folder.getId());
  return folder;
}

function getOrCreateProductFolder_(department, category, subCategory, sku) {
  const root = getRootDriveFolder_();
  try { root.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  const deptF = getOrCreateFolder_(root, department || 'Men');
  const catF  = getOrCreateFolder_(deptF, category || 'Shirt');
  const subF  = getOrCreateFolder_(catF, subCategory || 'General');
  const skuF  = getOrCreateFolder_(subF, String(sku || 'ITEM').trim().toUpperCase());
  const fullPath = DRIVE_ROOT_NAME + '/' + deptF.getName() + '/' + catF.getName() + '/' + subF.getName() + '/' + skuF.getName();
  return { folder: skuF, path: fullPath };
}

function findFolderByPath_(drivePath) {
  if (!drivePath) return null;
  const parts = String(drivePath).split('/').map(s => s.trim()).filter(Boolean);
  if (!parts.length) return null;
  let cur = getRootDriveFolder_();
  const startIdx = (parts[0].toLowerCase() === DRIVE_ROOT_NAME.toLowerCase()) ? 1 : 0;
  for (let i = startIdx; i < parts.length; i++) {
    const it = cur.getFoldersByName(parts[i]);
    if (!it.hasNext()) return null;
    cur = it.next();
  }
  return cur;
}

function setupDriveFolders() {
  const root = getRootDriveFolder_();
  root.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const starterTree = [
    ['Men', 'Shirt', 'Formal'],
    ['Men', 'Shirt', 'Casual'],
    ['Men', 'Pant', 'Chino'],
    ['Men', 'Panjabi', 'Cotton'],
    ['Women', 'Three-Piece', 'Embroidered'],
    ['Women', 'Saree', 'Festive'],
    ['Kids', 'Boys Wear', 'Casual'],
    ['Accessories', 'Sunglass', 'Polarized'],
    ['Accessories', 'Cosmetics', 'Perfume']
  ];
  starterTree.forEach(p => {
    const d = getOrCreateFolder_(root, p[0]);
    const c = getOrCreateFolder_(d, p[1]);
    getOrCreateFolder_(c, p[2]);
  });

  ensureV51Columns_();
  clearCatalogCache_();
  const msg = '✅ সফল! Google Drive-এ ৩-ধাপের ফোল্ডার স্ট্রাকচার তৈরি ও পাবলিক করা হয়েছে:\n' +
    'DBB_Store → Department → Category → SubCategory → SKU\n\nDrive Link: ' + root.getUrl();
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
  return { ok: true, folderId: root.getId(), url: root.getUrl() };
}

function ensureV51Columns_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  if (!sh) return {};
  const col = getColMap_(sh);
  ['Department', 'SubCategory', 'DrivePath'].forEach(colName => {
    if (col[colName] === undefined) {
      const nextCol = sh.getLastColumn() + 1;
      sh.getRange(1, nextCol).setValue(colName);
      col[colName] = nextCol - 1;
    }
  });
  return col;
}

function getColMap_(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const map = {};
  headers.forEach((h, i) => { map[String(h || '').trim()] = i; });
  return map;
}

function driveImgUrl_(fileId, width) {
  return 'https://lh3.googleusercontent.com/d/' + fileId + '=w' + (width || 950);
}

/**
 * BUG FIX #5: True MIME & Extension detection (iPhone/Safari PNG/JPEG/WebP safe)
 */
function parseImageDataUrl_(dataUrl) {
  const str = String(dataUrl || '').trim();
  const m = str.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,([\s\S]+)$/);
  if (m) {
    const mime = m[1].toLowerCase();
    let ext = '.webp';
    if (mime.indexOf('png') !== -1) ext = '.png';
    else if (mime.indexOf('jpeg') !== -1 || mime.indexOf('jpg') !== -1) ext = '.jpg';
    else if (mime.indexOf('gif') !== -1) ext = '.gif';
    return { mime: mime, ext: ext, b64: m[2] };
  }
  return { mime: 'image/webp', ext: '.webp', b64: str };
}

function trashOldSlotFiles_(folder, slot) {
  ['.webp', '.png', '.jpg', '.jpeg'].forEach(ext => {
    const old = folder.getFilesByName(slot + ext);
    while (old.hasNext()) old.next().setTrashed(true);
  });
}

function scanDriveAndRefreshUI() {
  const res = scanDriveToSheet_();
  const msg = '✅ ৩-ধাপের Drive স্ক্যান সম্পন্ন!\n• নতুন SKU যোগ হয়েছে: ' + res.addedCount + ' টি\n• ছবি আপডেট হয়েছে: ' + res.updatedCount + ' টি পণ্যে\n\nএখন ওয়েবসাইট রিফ্রেশ করলেই লাইভ দেখতে পাবেন!';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
  return res;
}

function scanDriveToSheet_() {
  const root = getRootDriveFolder_();
  try { root.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_PRODUCTS);
  const col = ensureV51Columns_();
  const data = sh.getDataRange().getValues();
  const skuMap = {};
  for (let i = 1; i < data.length; i++) {
    const sku = String(data[i][0] || '').trim().toUpperCase();
    if (sku) skuMap[sku] = i + 1;
  }

  const foundProducts = [];
  function walk_(folder, pathParts) {
    if (pathParts.length > 4) return;
    const urls = extractFolderImageUrls_(folder);
    if (urls.hasAny && pathParts.length >= 1) {
      const sku = pathParts[pathParts.length - 1].toUpperCase();
      let dept = '', cat = '', subCat = '';
      if (pathParts.length >= 4) {
        dept = pathParts[0]; cat = pathParts[1]; subCat = pathParts[2];
      } else if (pathParts.length === 3) {
        cat = pathParts[0]; subCat = pathParts[1];
      } else if (pathParts.length === 2) {
        cat = pathParts[0];
      }
      foundProducts.push({
        sku: sku, department: dept, category: cat, subCategory: subCat,
        drivePath: DRIVE_ROOT_NAME + '/' + pathParts.join('/'), urls: urls
      });
      return;
    }
    const subs = folder.getFolders();
    while (subs.hasNext()) {
      const child = subs.next();
      const name = child.getName().trim();
      if (name.toLowerCase() === 'brand_assets' || name.startsWith('_')) continue;
      walk_(child, pathParts.concat([name]));
    }
  }
  walk_(root, []);

  let addedCount = 0, updatedCount = 0;
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');

  foundProducts.forEach(item => {
    const sku = item.sku, urls = item.urls;
    const guess = guessCategoryFromSku_(sku);
    const dept   = item.department || guess.department;
    const cat    = item.category || guess.category;
    const subCat = item.subCategory || guess.subCategory;
    const zone   = isShelfCategory_(dept, cat) ? 'shelf' : 'hanger';

    if (!skuMap[sku]) {
      const rowLen = sh.getLastColumn();
      const newRow = new Array(rowLen).fill('');
      const set = (name, val) => { if (col[name] !== undefined) newRow[col[name]] = val; };
      set('SKU', sku);
      set('Name', (subCat && subCat !== 'General' ? subCat + ' ' : '') + cat + ' ' + sku);
      set('Department', dept);
      set('Category', cat);
      set('SubCategory', subCat);
      set('DisplayZone', zone);
      set('Price', 1500);
      set('OldPrice', 0);
      set('Sizes', guess.sizes);
      set('Fabric', guess.fabric);
      set('Colors', 'Classic:#2B2528');
      set('Stock', 10);
      set('Runway', urls.runway ? 'TRUE' : 'FALSE');
      set('Featured', 'TRUE');
      set('Status', 'Active');
      set('MainImg', urls.main || urls.fallback || '');
      set('BackImg', urls.back || '');
      set('FoldedImg', urls.folded || '');
      set('RunwayImg', urls.runway || urls.main || urls.fallback || '');
      set('RunwayBackImg', urls.runwayBack || '');
      set('RunwayVideo', '');
      set('Description', 'Premium collection from DHALUA BIG BAZAR.');
      set('DrivePath', item.drivePath);
      set('LastSynced', nowStr);
      sh.appendRow(newRow);
      skuMap[sku] = sh.getLastRow();
      addedCount++;
    } else {
      const r = skuMap[sku];
      const upd = (name, val) => { if (col[name] !== undefined && val) sh.getRange(r, col[name] + 1).setValue(val); };
      if (item.department)  upd('Department', item.department);
      if (item.category)    upd('Category', item.category);
      if (item.subCategory) upd('SubCategory', item.subCategory);
      upd('MainImg', urls.main || urls.fallback);
      upd('BackImg', urls.back);
      upd('FoldedImg', urls.folded);
      upd('RunwayImg', urls.runway || urls.main || urls.fallback);
      upd('RunwayBackImg', urls.runwayBack);
      upd('DrivePath', item.drivePath);
      upd('LastSynced', nowStr);
      updatedCount++;
    }
  });

  clearCatalogCache_();
  return { ok: true, addedCount: addedCount, updatedCount: updatedCount, syncedAt: nowStr };
}

function isShelfCategory_(dept, cat) {
  const d = String(dept || '').toLowerCase();
  const c = String(cat || '').toLowerCase();
  return d === 'accessories' || ['sunglass', 'cosmetics', 'perfume', 'watch', 'shoes', 'bag'].indexOf(c) !== -1;
}

function extractFolderImageUrls_(folder) {
  const urls = { main: '', back: '', folded: '', runway: '', runwayBack: '', fallback: '', hasAny: false };
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    const fn = f.getName().toLowerCase();
    if (!/\.(png|jpg|jpeg|webp)$/i.test(fn)) continue;
    const id = f.getId();
    const cdn = driveImgUrl_(id, 950);
    urls.hasAny = true;
    if (!urls.fallback) urls.fallback = cdn;

    if (fn.indexOf('sheet') !== -1 || fn.indexOf('grid') !== -1 || fn.indexOf('4in1') !== -1 || fn.indexOf('all') !== -1) {
      const hi = driveImgUrl_(id, 1400);
      if (!urls.main)       urls.main       = hi + '#q=tl';
      if (!urls.folded)     urls.folded     = hi + '#q=tr';
      if (!urls.runway)     urls.runway     = hi + '#q=bl';
      if (!urls.runwayBack) urls.runwayBack = hi + '#q=br';
    } else if ((fn.indexOf('runway') !== -1 || fn.indexOf('model') !== -1) && fn.indexOf('back') !== -1) {
      urls.runwayBack = cdn;
    } else if (fn.indexOf('runway') !== -1 || fn.indexOf('model') !== -1) {
      urls.runway = cdn;
    } else if (fn.indexOf('back') !== -1) {
      urls.back = cdn;
    } else if (fn.indexOf('fold') !== -1 || fn.indexOf('pack') !== -1) {
      urls.folded = cdn;
    } else if (fn.indexOf('main') !== -1 || fn.indexOf('hanger') !== -1 || fn.indexOf('front') !== -1) {
      urls.main = cdn;
    }
  }
  return urls;
}

function guessCategoryFromSku_(sku) {
  if (sku.indexOf('-PT-') !== -1) return { department: 'Men', category: 'Pant', subCategory: 'Chino', sizes: '30,32,34,36', fabric: 'Stretch Cotton Twill' };
  if (sku.indexOf('-TP-') !== -1) return { department: 'Women', category: 'Three-Piece', subCategory: 'Embroidered', sizes: 'Free Size,M,L,XL', fabric: 'Premium Lawn & Embroidery' };
  if (sku.indexOf('-SR-') !== -1) return { department: 'Women', category: 'Saree', subCategory: 'Festive', sizes: 'Free Size', fabric: 'Silk Blend' };
  if (sku.indexOf('-PJ-') !== -1) return { department: 'Men', category: 'Panjabi', subCategory: 'Cotton', sizes: '40,42,44', fabric: '100% Cotton' };
  if (sku.indexOf('-KD-') !== -1) return { department: 'Kids', category: 'Boys Wear', subCategory: 'Casual', sizes: '2-3Y,4-5Y,6-7Y', fabric: 'Soft Cotton' };
  if (sku.indexOf('-SG-') !== -1) return { department: 'Accessories', category: 'Sunglass', subCategory: 'Polarized', sizes: 'Free Size', fabric: 'UV400 Polarized' };
  if (sku.indexOf('-CS-') !== -1) return { department: 'Accessories', category: 'Cosmetics', subCategory: 'Perfume', sizes: 'Standard', fabric: 'Original Import' };
  if (sku.indexOf('-WT-') !== -1) return { department: 'Accessories', category: 'Watch', subCategory: 'Classic', sizes: 'Free Size', fabric: 'Stainless Steel' };
  if (sku.indexOf('-SO-') !== -1) return { department: 'Accessories', category: 'Shoes', subCategory: 'Loafer', sizes: '40,41,42,43', fabric: 'Genuine Leather' };
  return { department: 'Men', category: 'Shirt', subCategory: 'Formal', sizes: 'M,L,XL,XXL', fabric: '100% Cotton' };
}

function parseColors_(str) {
  if (!str) return [];
  return String(str).split(',').map(part => {
    const segs = part.split(':');
    const name = String(segs[0] || '').trim();
    const hex = String(segs[1] || '#4A1221').trim();
    return name ? { name: name, hex: hex } : null;
  }).filter(Boolean);
}

function normalizeImgUrl_(val) {
  const s = String(val || '').trim();
  if (!s) return '';
  if (s.indexOf('drive.google.com') !== -1) {
    const m = s.match(/\/d\/([a-zA-Z0-9_-]+)/) || s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
    if (m && m[1]) return driveImgUrl_(m[1], 950);
  }
  return s;
}

function clearCatalogCache_() {
  try { CacheService.getScriptCache().remove(CACHE_KEY_CATALOG); } catch (e) {}
}

function getCatalogCached_(forceFresh) {
  const cache = CacheService.getScriptCache();
  if (!forceFresh) {
    const cached = cache.get(CACHE_KEY_CATALOG);
    if (cached) return JSON.parse(cached);
  }
  const fresh = buildProductsJsonFromSheet_(false);
  try {
    const str = JSON.stringify(fresh);
    if (str.length < 95000) cache.put(CACHE_KEY_CATALOG, str, 300);
  } catch (e) {}
  return fresh;
}

function readSettingsMap_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  const out = {};
  if (!sh) return out;
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    const k = String(rows[i][0] || '').trim();
    if (k) out[k] = rows[i][1];
  }
  return out;
}

function readCouponsList_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_COUPONS);
  if (!sh) return [];
  const rows = sh.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    const code = String(rows[i][0] || '').trim().toUpperCase();
    const active = String(rows[i][4] || 'FALSE').toUpperCase() === 'TRUE';
    if (!code || !active) continue;
    list.push({
      code: code, type: String(rows[i][1] || 'PERCENT').toUpperCase(),
      value: Number(rows[i][2]) || 0, minOrder: Number(rows[i][3]) || 0,
      description: String(rows[i][5] || '').trim()
    });
  }
  return list;
}

function inferDeptFromCat_(cat) {
  const c = String(cat || '').toLowerCase();
  if (['three-piece', 'saree', 'kurti', 'borka', 'lehenga'].indexOf(c) !== -1) return 'Women';
  if (['boys wear', 'girls wear', 'baby set', 'kids'].indexOf(c) !== -1) return 'Kids';
  if (['sunglass', 'cosmetics', 'perfume', 'watch', 'shoes', 'bag'].indexOf(c) !== -1) return 'Accessories';
  return 'Men';
}

function buildProductsJsonFromSheet_(includeDrafts) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  const col = getColMap_(sh);
  const rows = sh.getDataRange().getValues();
  const products = [];
  const get = (r, name, def) => (col[name] !== undefined && r[col[name]] !== '') ? r[col[name]] : def;

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const sku = String(get(r, 'SKU', '')).trim();
    const status = String(get(r, 'Status', 'Active')).trim();
    if (!sku) continue;
    if (!includeDrafts && status === 'Draft') continue;

    const category = String(get(r, 'Category', 'Shirt')).trim();
    const department = String(get(r, 'Department', '')).trim() || inferDeptFromCat_(category);
    const subCategory = String(get(r, 'SubCategory', '')).trim();
    const sizes = String(get(r, 'Sizes', 'Free Size')).split(',').map(s => s.trim()).filter(Boolean);
    const cleanUrl = (u) => (u && u.indexOf('http') === 0) ? u : '';
    const rawColors = String(get(r, 'Colors', '')).trim();

    products.push({
      sku: sku,
      name: String(get(r, 'Name', sku)).trim(),
      department: department,
      category: category,
      subCategory: subCategory,
      displayZone: String(get(r, 'DisplayZone', isShelfCategory_(department, category) ? 'shelf' : 'hanger')).trim().toLowerCase(),
      price: Number(get(r, 'Price', 0)) || 0,
      oldPrice: Number(get(r, 'OldPrice', 0)) || 0,
      sizes: sizes.length ? sizes : ['Free Size'],
      fabric: String(get(r, 'Fabric', '')).trim(),
      colors: parseColors_(rawColors),
      colorsRaw: rawColors,
      stock: Number(get(r, 'Stock', 0)) || 0,
      runway: String(get(r, 'Runway', 'FALSE')).toUpperCase() === 'TRUE',
      featured: String(get(r, 'Featured', 'FALSE')).toUpperCase() === 'TRUE',
      status: status,
      images: {
        main: cleanUrl(normalizeImgUrl_(get(r, 'MainImg', ''))),
        back: cleanUrl(normalizeImgUrl_(get(r, 'BackImg', ''))),
        folded: cleanUrl(normalizeImgUrl_(get(r, 'FoldedImg', ''))),
        runway: cleanUrl(normalizeImgUrl_(get(r, 'RunwayImg', ''))),
        runwayBack: cleanUrl(normalizeImgUrl_(get(r, 'RunwayBackImg', ''))),
        runwayVideo: ''
      },
      description: String(get(r, 'Description', '')).trim(),
      drivePath: String(get(r, 'DrivePath', '')).trim()
    });
  }

  const settings = readSettingsMap_();
  return {
    updatedAt: new Date().toISOString(),
    store: {
      name: String(settings.STORE_NAME || 'DHALUA BIG BAZAR'),
      tagline: String(settings.TAGLINE || 'Shopping Your Dream'),
      freeDeliveryMin: Number(settings.FREE_DELIVERY_MIN) || 3000,
      deliveryInside: Number(settings.DELIVERY_INSIDE_CUMILLA) || 60,
      deliveryOutside: Number(settings.DELIVERY_OUTSIDE_CUMILLA) || 120,
      exchangeDays: Number(settings.EXCHANGE_DAYS) || 7
    },
    coupons: readCouponsList_(),
    products: products
  };
}

function enableAutoScanTrigger() {
  disableAutoScanTrigger(true);
  ScriptApp.newTrigger('scanDriveToSheet_').timeBased().everyMinutes(15).create();
  try { SpreadsheetApp.getUi().alert('⏰ অটো-আপডেট চালু! প্রতি ১৫ মিনিটে Google Drive স্ক্যান হয়ে লাইভ সাইট আপডেট হবে।'); } catch (e) {}
}

function disableAutoScanTrigger(silent) {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'scanDriveToSheet_') ScriptApp.deleteTrigger(t);
  });
  if (!silent) { try { SpreadsheetApp.getUi().alert('🛑 অটো-আপডেট বন্ধ করা হয়েছে।'); } catch (e) {} }
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'ping';
  if (action === 'ping') {
    return jsonOut_({
      ok: true, mode: 'drive-direct-3level', store: 'DHALUA BIG BAZAR', version: 'v5.2',
      time: new Date().toISOString(),
      driveUrl: getRootDriveFolder_().getUrl(),
      sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl()
    });
  }
  if (action === 'getProducts' || action === 'getCatalog') {
    const force = e && e.parameter && e.parameter.fresh === '1';
    return jsonOut_({ ok: true, data: getCatalogCached_(force) });
  }
  if (action === 'getAdminProducts') {
    if (!checkPin_(e.parameter.pin)) return jsonOut_({ ok: false, error: 'ভুল অ্যাডমিন PIN!' });
    return jsonOut_({ ok: true, products: buildProductsJsonFromSheet_(true).products });
  }
  if (action === 'trackOrder') {
    return jsonOut_(trackOrderPublic_(e.parameter.query || ''));
  }
  if (action === 'getOrders') {
    if (!checkPin_(e.parameter.pin)) return jsonOut_({ ok: false, error: 'ভুল অ্যাডমিন PIN!' });
    return jsonOut_({ ok: true, orders: readOrdersList_() });
  }
  return jsonOut_({ ok: false, error: 'Unknown action' });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const action = body.action || '';
    if (action === 'verifyPin') return jsonOut_({ ok: checkPin_(body.pin) });
    if (action === 'createOrder') return jsonOut_(handleCreateOrder_(body));
    if (!checkPin_(body.pin)) return jsonOut_({ ok: false, error: 'ভুল অ্যাডমিন PIN!' });
    if (action === 'syncDrive') return jsonOut_(scanDriveToSheet_());
    if (action === 'updateOrderStatus') return jsonOut_(handleUpdateOrderStatus_(body.orderId, body.status));
    if (action === 'quickUpdateProduct') return jsonOut_(handleQuickUpdateProduct_(body));
    if (action === 'deleteProduct') return jsonOut_(handleDeleteProduct_(body.sku, body.trashDrive !== false));
    if (action === 'addProduct' || action === 'batchPublish') {
      const items = action === 'batchPublish' ? (body.items || []) : [body.item];
      return jsonOut_(handleSaveProductsToDrive_(items));
    }
    return jsonOut_({ ok: false, error: 'Unsupported action' });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err.message || err) });
  }
}

/**
 * BUG FIX #1 & #5 + LockService:
 * Preserves existing Drive images when editing an existing SKU without re-uploading images,
 * and parses true MIME type/extension for Safari/iPhone compatibility.
 */
function handleSaveProductsToDrive_(items) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
    const col = ensureV51Columns_();
    const rows = sh.getDataRange().getValues();
    const skuToRow = {};
    for (let i = 1; i < rows.length; i++) {
      const s = String(rows[i][0] || '').trim().toUpperCase();
      if (s) skuToRow[s] = i + 1;
    }

    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const savedPaths = [];
    const slotToCol = {
      main: 'MainImg', back: 'BackImg', folded: 'FoldedImg',
      runway: 'RunwayImg', runway_back: 'RunwayBackImg'
    };

    items.forEach(item => {
      const sku = String(item.sku || '').trim().toUpperCase();
      if (!sku) return;

      const existingRowNum = skuToRow[sku] || 0;
      const existingRow = existingRowNum ? rows[existingRowNum - 1] : null;
      const getEx = (name) => (existingRow && col[name] !== undefined) ? existingRow[col[name]] : '';

      const dept   = sanitizeFolderName_(item.department || getEx('Department') || inferDeptFromCat_(item.category), 'Men');
      const cat    = sanitizeFolderName_(item.category || getEx('Category') || 'Shirt', 'Shirt');
      const subCat = sanitizeFolderName_(item.subCategory || getEx('SubCategory') || 'General', 'General');

      const imgs = item.imagesBase64 || {};
      const clearImgs = item.clearImages || {};
      const hasNewUpload = ['main', 'back', 'folded', 'runway', 'runway_back'].some(s => imgs[s] && String(imgs[s]).indexOf('data:image/') === 0);

      // Start from existing image URLs so editing price/stock/name NEVER erases photos!
      const imgUrls = {
        main:        clearImgs.main        ? '' : String(getEx('MainImg') || ''),
        back:        clearImgs.back        ? '' : String(getEx('BackImg') || ''),
        folded:      clearImgs.folded      ? '' : String(getEx('FoldedImg') || ''),
        runway:      clearImgs.runway      ? '' : String(getEx('RunwayImg') || ''),
        runway_back: clearImgs.runway_back ? '' : String(getEx('RunwayBackImg') || '')
      };

      let finalDrivePath = String(getEx('DrivePath') || '');
      if (!existingRow || hasNewUpload) {
        const target = getOrCreateProductFolder_(dept, cat, subCat, sku);
        const skuFolder = target.folder;
        finalDrivePath = target.path;

        ['main', 'back', 'folded', 'runway', 'runway_back'].forEach(slot => {
          if (imgs[slot] && String(imgs[slot]).indexOf('data:image/') === 0) {
            const parsed = parseImageDataUrl_(imgs[slot]);
            trashOldSlotFiles_(skuFolder, slot);
            const fname = slot + parsed.ext;
            const created = skuFolder.createFile(Utilities.newBlob(Utilities.base64Decode(parsed.b64), parsed.mime, fname));
            imgUrls[slot] = driveImgUrl_(created.getId(), 950);
          }
        });
      }
      savedPaths.push(finalDrivePath || (DRIVE_ROOT_NAME + '/' + dept + '/' + cat + '/' + subCat + '/' + sku));

      const rowData = existingRow ? existingRow.slice() : new Array(sh.getLastColumn()).fill('');
      while (rowData.length < sh.getLastColumn()) rowData.push('');
      const set = (name, val) => { if (col[name] !== undefined) rowData[col[name]] = val; };

      const stockNum = (item.stock !== undefined && item.stock !== '') ? Number(item.stock) : (Number(getEx('Stock')) || 0);
      let statusVal = item.status || String(getEx('Status') || 'Active');
      if (stockNum <= 0 && statusVal === 'Active') statusVal = 'Out of Stock';

      set('SKU', sku);
      set('Name', item.name || getEx('Name') || sku);
      set('Department', dept);
      set('Category', cat);
      set('SubCategory', subCat);
      set('DisplayZone', item.displayZone || getEx('DisplayZone') || (isShelfCategory_(dept, cat) ? 'shelf' : 'hanger'));
      set('Price', Number(item.price) || 0);
      set('OldPrice', Number(item.oldPrice) || 0);
      set('Sizes', Array.isArray(item.sizes) ? item.sizes.join(',') : (item.sizes || getEx('Sizes') || 'M,L,XL'));
      set('Fabric', item.fabric !== undefined ? item.fabric : (getEx('Fabric') || ''));
      set('Colors', item.colors !== undefined ? item.colors : (getEx('Colors') || ''));
      set('Stock', Math.max(0, stockNum));
      set('Runway', item.runway ? 'TRUE' : 'FALSE');
      set('Featured', item.featured !== undefined ? (item.featured ? 'TRUE' : 'FALSE') : (getEx('Featured') || 'TRUE'));
      set('Status', statusVal);
      set('MainImg', imgUrls.main);
      set('BackImg', imgUrls.back);
      set('FoldedImg', imgUrls.folded);
      set('RunwayImg', imgUrls.runway || imgUrls.main);
      set('RunwayBackImg', imgUrls.runway_back);
      set('Description', item.description !== undefined ? item.description : (getEx('Description') || ''));
      set('DrivePath', finalDrivePath);
      set('LastSynced', nowStr);

      if (existingRowNum) {
        sh.getRange(existingRowNum, 1, 1, rowData.length).setValues([rowData]);
        rows[existingRowNum - 1] = rowData;
      } else {
        sh.appendRow(rowData);
        skuToRow[sku] = sh.getLastRow();
        rows.push(rowData);
      }
    });

    clearCatalogCache_();
    return { ok: true, totalSaved: items.length, paths: savedPaths, syncedAt: nowStr };
  } finally {
    lock.releaseLock();
  }
}

function handleQuickUpdateProduct_(data) {
  const sku = String(data.sku || '').trim().toUpperCase();
  if (!sku) return { ok: false, error: 'SKU পাওয়া যায়নি' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
    const col = ensureV51Columns_();
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim().toUpperCase() === sku) {
        const r = i + 1;
        const upd = (name, val) => { if (col[name] !== undefined && val !== undefined) sh.getRange(r, col[name] + 1).setValue(val); };
        if (data.price !== undefined) upd('Price', Math.max(0, Number(data.price) || 0));
        if (data.oldPrice !== undefined) upd('OldPrice', Math.max(0, Number(data.oldPrice) || 0));
        if (data.stock !== undefined) upd('Stock', Math.max(0, Number(data.stock) || 0));
        if (data.status !== undefined) upd('Status', String(data.status));
        if (data.runway !== undefined) upd('Runway', data.runway ? 'TRUE' : 'FALSE');
        if (data.featured !== undefined) upd('Featured', data.featured ? 'TRUE' : 'FALSE');
        upd('LastSynced', Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'));
        clearCatalogCache_();
        return { ok: true, sku: sku };
      }
    }
    return { ok: false, error: 'প্রোডাক্ট পাওয়া যায়নি: ' + sku };
  } finally {
    lock.releaseLock();
  }
}

function handleDeleteProduct_(rawSku, trashDrive) {
  const sku = String(rawSku || '').trim().toUpperCase();
  if (!sku) return { ok: false, error: 'SKU দিন' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
    const col = getColMap_(sh);
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim().toUpperCase() === sku) {
        const drivePath = col['DrivePath'] !== undefined ? String(rows[i][col['DrivePath']] || '') : '';
        sh.deleteRow(i + 1);
        let trashedFolder = false;
        if (trashDrive && drivePath) {
          try {
            const f = findFolderByPath_(drivePath);
            if (f) { f.setTrashed(true); trashedFolder = true; }
          } catch (e) {}
        }
        clearCatalogCache_();
        return { ok: true, sku: sku, trashedFolder: trashedFolder };
      }
    }
    return { ok: false, error: 'প্রোডাক্ট পাওয়া যায়নি: ' + sku };
  } finally {
    lock.releaseLock();
  }
}

function trackOrderPublic_(rawQuery) {
  const q = String(rawQuery || '').replace(/[\s\-]/g, '').toLowerCase();
  if (q.length < 5) return { ok: false, error: 'অর্ডার নম্বর বা সঠিক মোবাইল নম্বর দিন' };
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDERS);
  const col = getColMap_(sh);
  const rows = sh.getDataRange().getValues();
  const matches = [];
  for (let i = rows.length - 1; i >= 1; i--) {
    const r = rows[i];
    const oid = String(r[col['OrderID']] || '').trim();
    const phone = String(r[col['Phone']] || '').replace(/[\s\-]/g, '');
    if (oid.toLowerCase() === q || (phone && phone.endsWith(q.slice(-10)))) {
      matches.push({
        orderId: oid, date: String(r[col['Date']] || ''), summary: String(r[col['ItemsSummary']] || ''),
        total: Number(r[col['Total']]) || 0, paymentMethod: String(r[col['PaymentMethod']] || ''),
        status: String(r[col['Status']] || 'Pending')
      });
      if (matches.length >= 5) break;
    }
  }
  return matches.length ? { ok: true, orders: matches } : { ok: false, error: 'এই নম্বরে কোনো অর্ডার পাওয়া যায়নি' };
}

/**
 * BUG FIX #2: LockService + Monotonic Daily Sequence OrderID (Zero Collisions)
 */
function handleCreateOrder_(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const shOrd = ss.getSheetByName(SHEET_ORDERS);
    const shProd = ss.getSheetByName(SHEET_PRODUCTS);
    const ordCol = getColMap_(shOrd);
    const prodCol = getColMap_(shProd);

    const now = new Date();
    const ymd = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMdd');
    const prefix = 'DBB-' + ymd + '-';
    const ordRows = shOrd.getDataRange().getValues();
    let maxSeq = 0;
    for (let i = 1; i < ordRows.length; i++) {
      const oid = String(ordRows[i][0] || '').trim();
      if (oid.indexOf(prefix) === 0) {
        const n = parseInt(oid.slice(prefix.length), 10);
        if (!isNaN(n) && n > maxSeq) maxSeq = n;
      }
    }
    const props = PropertiesService.getScriptProperties();
    const seqKey = 'ORD_SEQ_' + ymd;
    const savedSeq = parseInt(props.getProperty(seqKey) || '0', 10) || 0;
    const nextSeq = Math.max(maxSeq, savedSeq) + 1;
    props.setProperty(seqKey, String(nextSeq));

    const orderId = prefix + String(nextSeq).padStart(3, '0');
    const dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const items = data.items || [];
    const skuList = items.map(it => it.sku + '(' + (it.size || 'Free') + (it.color ? '/' + it.color : '') + ')x' + (it.qty || 1)).join(', ');
    const summary = items.map(it => it.name + ' (' + (it.size || 'Free') + (it.color ? ', ' + it.color : '') + ') x' + (it.qty || 1)).join(' + ');
    const subtotal = Number(data.subtotal) || 0, deliveryFee = Number(data.deliveryFee) || 0, discount = Number(data.discount) || 0;
    const couponCode = String(data.couponCode || '').trim().toUpperCase();
    const nextRow = shOrd.getLastRow() + 1;

    if (ordCol['Discount'] !== undefined) {
      shOrd.appendRow([
        orderId, dateStr, String(data.customerName || '').trim(), String(data.phone || '').trim(),
        String(data.address || '').trim(), skuList, summary, subtotal, deliveryFee,
        discount, couponCode, '=H' + nextRow + '+I' + nextRow + '-J' + nextRow,
        String(data.paymentMethod || 'Cash on Delivery'), 'Pending', String(data.notes || '')
      ]);
    } else {
      shOrd.appendRow([
        orderId, dateStr, String(data.customerName || '').trim(), String(data.phone || '').trim(),
        String(data.address || '').trim(), skuList, summary, subtotal, deliveryFee,
        '=H' + nextRow + '+I' + nextRow, String(data.paymentMethod || 'Cash on Delivery'), 'Pending', String(data.notes || '')
      ]);
    }

    const pRows = shProd.getDataRange().getValues();
    const stockIdx = prodCol['Stock'] !== undefined ? prodCol['Stock'] : 11;
    const statusIdx = prodCol['Status'] !== undefined ? prodCol['Status'] : 14;
    items.forEach(it => {
      for (let i = 1; i < pRows.length; i++) {
        if (String(pRows[i][0]).trim().toUpperCase() === String(it.sku).trim().toUpperCase()) {
          const curStock = Math.max(0, (Number(pRows[i][stockIdx]) || 0) - (Number(it.qty) || 1));
          shProd.getRange(i + 1, stockIdx + 1).setValue(curStock);
          pRows[i][stockIdx] = curStock;
          if (curStock === 0) shProd.getRange(i + 1, statusIdx + 1).setValue('Out of Stock');
          break;
        }
      }
    });
    clearCatalogCache_();
    return { ok: true, orderId: orderId, date: dateStr, total: Math.max(0, subtotal + deliveryFee - discount) };
  } finally {
    lock.releaseLock();
  }
}

function readOrdersList_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDERS);
  const col = getColMap_(sh);
  const rows = sh.getDataRange().getValues();
  const list = [];
  for (let i = rows.length - 1; i >= 1; i--) {
    const r = rows[i]; if (!r[0]) continue;
    list.push({
      orderId: String(r[col['OrderID']] || ''), date: String(r[col['Date']] || ''),
      customerName: String(r[col['CustomerName']] || ''), phone: String(r[col['Phone']] || ''),
      address: String(r[col['Address']] || ''), itemsSku: String(r[col['Items_SKU']] || ''),
      summary: String(r[col['ItemsSummary']] || ''), subtotal: Number(r[col['Subtotal']]) || 0,
      deliveryFee: Number(r[col['DeliveryFee']]) || 0,
      discount: col['Discount'] !== undefined ? (Number(r[col['Discount']]) || 0) : 0,
      couponCode: col['CouponCode'] !== undefined ? String(r[col['CouponCode']] || '') : '',
      total: Number(r[col['Total']]) || 0, paymentMethod: String(r[col['PaymentMethod']] || ''),
      status: String(r[col['Status']] || 'Pending')
    });
    if (list.length >= 80) break;
  }
  return list;
}

function handleUpdateOrderStatus_(orderId, newStatus) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDERS);
  const col = getColMap_(sh);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(orderId).trim()) {
      sh.getRange(i + 1, col['Status'] + 1).setValue(newStatus);
      return { ok: true, orderId: orderId, status: newStatus };
    }
  }
  return { ok: false, error: 'Order not found' };
}
