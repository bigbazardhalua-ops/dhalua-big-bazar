/**
 * =========================================================================
 * DHALUA BIG BAZAR — V6.2 FINAL — FULL HYBRID STORE + VIRTUAL TRY-ON BACKEND (ZERO GITHUB LIMIT)
 * Folder Tree: DBB_Store -> Department -> Category -> SubCategory -> SKU
 * =========================================================================
 * V6.0 Upgrades:
 * 1. PIN Rate Limiting (5 wrong attempts -> 15-min auto lockout)
 * 2. Weekly Google Sheet Auto-Backup to DBB_Store/_Backups (keeps latest 4)
 * 3. Master ON/OFF Control Panel via Google Sheet Settings (0 GitHub cost)
 * 4. Full Look ("In This Look") LookItems linking + Live Coupon Manager
 * 5. Private BuyPrice column (pre-wired for Phase 2 Profit Dashboard, never public)
 */

const SHEET_PRODUCTS    = 'Products';
const SHEET_ORDERS      = 'Orders';
const SHEET_COUPONS     = 'Coupons';
const SHEET_SETTINGS    = 'Settings';
const DRIVE_ROOT_NAME   = 'DBB_Store';
const BACKUP_DIR_NAME   = '_Backups';
const SHEET_REVIEWS     = 'Reviews';
const REVIEWS_DIR_NAME  = '_Reviews';
const CACHE_KEY_CATALOG = 'DBB_LIVE_CATALOG_V62';
const CACHE_KEY_PIN_ERR = 'DBB_PIN_FAILS_V60';
const CACHE_KEY_PIN_LCK = 'DBB_PIN_LOCK_UNTIL_V60';
const MAX_PIN_ATTEMPTS  = 5;
const PIN_LOCK_SECONDS  = 900; // 15 minutes
const DEFAULT_PIN_HASH_ = '9984854526fa805f9c2176a23813f414e29ed916272ae29b11531156f882a727';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🛍️ DHALUA BIG BAZAR')
    .addItem('⚙️ ১. Drive ফোল্ডার তৈরি ও পাবলিক করুন', 'setupDriveFolders')
    .addItem('🔄 ২. Drive স্ক্যান করে লাইভ সাইট আপডেট করুন', 'scanDriveAndRefreshUI')
    .addSeparator()
    .addItem('💾 ৩. এখনই Sheet ব্যাকআপ নিন (_Backups)', 'backupSheetUI')
    .addItem('⏰ ৪. সাপ্তাহিক অটো-ব্যাকআপ চালু করুন', 'enableWeeklyBackupTrigger')
    .addItem('🛑 ৫. সাপ্তাহিক অটো-ব্যাকআপ বন্ধ করুন', 'disableWeeklyBackupTrigger')
    .addSeparator()
    .addItem('⏰ ৬. প্রতি ১৫ মিনিট Drive অটো-স্ক্যান চালু করুন', 'enableAutoScanTrigger')
    .addItem('🛑 ৭. Drive অটো-স্ক্যান বন্ধ করুন', 'disableAutoScanTrigger')
    .addToUi();
}

function getProp_(key, fallback) {
  return PropertiesService.getScriptProperties().getProperty(key) || fallback || '';
}

function sha256Hex_(str) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + (b < 0 ? b + 256 : b).toString(16)).slice(-2)).join('');
}

/**
 * V6.0 Security: 5-Attempt 15-Minute Rate Limited PIN Verification
 */
function verifyPinSecure_(pin, recordFailure) {
  const cache = CacheService.getScriptCache();
  const nowMs = Date.now();
  const lockUntilStr = cache.get(CACHE_KEY_PIN_LCK);
  if (lockUntilStr) {
    const lockUntil = Number(lockUntilStr) || 0;
    if (lockUntil > nowMs) {
      const waitMin = Math.max(1, Math.ceil((lockUntil - nowMs) / 60000));
      return {
        ok: false, locked: true, waitMin: waitMin,
        error: 'অনেকবার ভুল PIN দেওয়া হয়েছে! ' + waitMin + ' মিনিট পর আবার চেষ্টা করুন।'
      };
    }
  }

  const entered = String(pin || '').trim();
  let matched = false;
  if (entered) {
    const customPin = getProp_('ADMIN_PIN', '');
    if (customPin) matched = (entered === String(customPin).trim());
    else matched = (sha256Hex_(entered + '::DBB_ATELIER_2026') === DEFAULT_PIN_HASH_);
  }

  if (matched) {
    cache.remove(CACHE_KEY_PIN_ERR);
    cache.remove(CACHE_KEY_PIN_LCK);
    return { ok: true };
  }

  if (recordFailure) {
    const fails = (Number(cache.get(CACHE_KEY_PIN_ERR)) || 0) + 1;
    if (fails >= MAX_PIN_ATTEMPTS) {
      const until = nowMs + (PIN_LOCK_SECONDS * 1000);
      cache.put(CACHE_KEY_PIN_LCK, String(until), PIN_LOCK_SECONDS);
      cache.remove(CACHE_KEY_PIN_ERR);
      return {
        ok: false, locked: true, waitMin: 15,
        error: '৫ বার ভুল PIN! নিরাপত্তার জন্য ১৫ মিনিট লক করা হয়েছে।'
      };
    }
    cache.put(CACHE_KEY_PIN_ERR, String(fails), PIN_LOCK_SECONDS);
    const left = MAX_PIN_ATTEMPTS - fails;
    return {
      ok: false, locked: false, attemptsLeft: left,
      error: 'ভুল অ্যাডমিন PIN! আর ' + left + ' বার চেষ্টা বাকি আছে।'
    };
  }
  return { ok: false, error: 'ভুল অ্যাডমিন PIN!' };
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

  ensureV60Columns_();
  clearCatalogCache_();
  const msg = '✅ সফল! Google Drive-এ ৩-ধাপের ফোল্ডার স্ট্রাকচার তৈরি ও পাবলিক করা হয়েছে:\n' +
    'DBB_Store → Department → Category → SubCategory → SKU\n\nDrive Link: ' + root.getUrl();
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
  return { ok: true, folderId: root.getId(), url: root.getUrl() };
}

function ensureV60Columns_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  if (!sh) return {};
  const col = getColMap_(sh);
  ['Department', 'SubCategory', 'DrivePath', 'LookItems', 'BuyPrice'].forEach(colName => {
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

/**
 * V6.0 Weekly Auto-Backup to DBB_Store / _Backups (Keeps latest 4 copies)
 */
function backupSheetToDrive_() {
  const root = getRootDriveFolder_();
  const backupFolder = getOrCreateFolder_(root, BACKUP_DIR_NAME);
  try { backupFolder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE); } catch (e) {}

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ssFile = DriveApp.getFileById(ss.getId());
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmm');
  const backupName = 'DBB_Backup_' + stamp;
  const copied = ssFile.makeCopy(backupName, backupFolder);

  // Keep only latest 4 backups to protect Drive storage
  const all = [];
  const iter = backupFolder.getFiles();
  while (iter.hasNext()) {
    const f = iter.next();
    all.push({ file: f, ts: f.getDateCreated().getTime() });
  }
  all.sort((a, b) => b.ts - a.ts);
  let pruned = 0;
  for (let i = 4; i < all.length; i++) {
    all[i].file.setTrashed(true);
    pruned++;
  }

  return {
    ok: true,
    backupName: backupName,
    backupUrl: copied.getUrl(),
    folderUrl: backupFolder.getUrl(),
    totalKept: Math.min(4, all.length),
    pruned: pruned,
    time: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
  };
}

function backupSheetUI() {
  const res = backupSheetToDrive_();
  const msg = '💾 ব্যাকআপ সফল!\n• ফাইল: ' + res.backupName + '\n• ফোল্ডার: DBB_Store/_Backups (সর্বশেষ ' + res.totalKept + ' কপি সংরক্ষিত)';
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
  return res;
}

function isWeeklyBackupEnabled_() {
  return ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'backupSheetToDrive_');
}

function enableWeeklyBackupTrigger(silent) {
  disableWeeklyBackupTrigger(true);
  ScriptApp.newTrigger('backupSheetToDrive_')
    .timeBased()
    .everyWeeks(1)
    .onWeekDay(ScriptApp.WeekDay.FRIDAY)
    .atHour(3)
    .create();
  if (!silent) {
    try { SpreadsheetApp.getUi().alert('⏰ সাপ্তাহিক অটো-ব্যাকআপ চালু হয়েছে! প্রতি শুক্রবার রাত ৩টায় DBB_Store/_Backups-এ শেষ ৪ কপি সেভ হবে।'); } catch (e) {}
  }
  return { ok: true, enabled: true };
}

function disableWeeklyBackupTrigger(silent) {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'backupSheetToDrive_') ScriptApp.deleteTrigger(t);
  });
  if (!silent) {
    try { SpreadsheetApp.getUi().alert('🛑 সাপ্তাহিক অটো-ব্যাকআপ বন্ধ করা হয়েছে।'); } catch (e) {}
  }
  return { ok: true, enabled: false };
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
  const col = ensureV60Columns_();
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

function boolSetting_(settings, key, defVal) {
  if (settings[key] === undefined || settings[key] === '') return defVal;
  const s = String(settings[key]).trim().toUpperCase();
  if (s === 'TRUE' || s === '1' || s === 'ON' || s === 'YES') return true;
  if (s === 'FALSE' || s === '0' || s === 'OFF' || s === 'NO') return false;
  return defVal;
}

function readMasterControls_(settings) {
  return {
    enableFlashSale:      boolSetting_(settings, 'ENABLE_FLASH_SALE', false),
    flashSaleTitle:       String(settings.FLASH_SALE_TITLE || 'উইকেন্ড ফ্ল্যাশ সেল — সীমিত সময়ের ছাড়!'),
    flashSaleSub:         String(settings.FLASH_SALE_SUB || 'সব কালেকশনে বিশেষ মূল্যছাড়'),
    flashSaleEnd:         String(settings.FLASH_SALE_END || ''),
    enableCoupons:        boolSetting_(settings, 'ENABLE_COUPONS', true),
    enableComboOffer:     boolSetting_(settings, 'ENABLE_COMBO_OFFER', false),
    comboMinQty:          Number(settings.COMBO_MIN_QTY) || 2,
    comboDiscount:        Number(settings.COMBO_DISCOUNT) || 200,
    enableLangToggle:     boolSetting_(settings, 'ENABLE_LANG_TOGGLE', true),
    defaultLang:          String(settings.DEFAULT_LANG || 'bn').toLowerCase() === 'en' ? 'en' : 'bn',
    enableFullLook:       boolSetting_(settings, 'ENABLE_FULL_LOOK', true),
    enableWebOrder:       boolSetting_(settings, 'ENABLE_WEB_ORDER', true),
    enableWaOrder:        boolSetting_(settings, 'ENABLE_WA_ORDER', true),
    enableSizeCalc:       boolSetting_(settings, 'ENABLE_SIZE_CALC', true),
    enableReviews:        boolSetting_(settings, 'ENABLE_REVIEWS', true),
    enableRecentReminder: boolSetting_(settings, 'ENABLE_RECENT_REMINDER', true),
    enableTryon2D:        boolSetting_(settings, 'ENABLE_TRYON_2D', true),
    enableTryonAI:        boolSetting_(settings, 'ENABLE_TRYON_AI', false),
    tryonAiSpace:         String(settings.TRYON_AI_SPACE || 'yisol/IDM-VTON').trim()
  };
}

function handleSaveStoreSettings_(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_SETTINGS);
    if (!sh) {
      sh = ss.insertSheet(SHEET_SETTINGS);
      sh.appendRow(['Setting Key', 'Value', 'Description']);
    }
    const rows = sh.getDataRange().getValues();
    const keyRow = {};
    for (let i = 1; i < rows.length; i++) {
      const k = String(rows[i][0] || '').trim();
      if (k) keyRow[k] = i + 1;
    }

    const kv = payload.settings || {};
    Object.keys(kv).forEach(k => {
      const val = kv[k];
      if (keyRow[k]) {
        sh.getRange(keyRow[k], 2).setValue(val);
      } else {
        sh.appendRow([k, val, 'Admin Dashboard V6.0']);
        keyRow[k] = sh.getLastRow();
      }
    });
    clearCatalogCache_();
    return { ok: true, savedKeys: Object.keys(kv).length };
  } finally {
    lock.releaseLock();
  }
}

function readCouponsList_(includeInactive) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_COUPONS);
  if (!sh) return [];
  const rows = sh.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < rows.length; i++) {
    const code = String(rows[i][0] || '').trim().toUpperCase();
    const active = String(rows[i][4] || 'FALSE').toUpperCase() === 'TRUE';
    if (!code) continue;
    if (!includeInactive && !active) continue;
    list.push({
      code: code,
      type: String(rows[i][1] || 'PERCENT').toUpperCase(),
      value: Number(rows[i][2]) || 0,
      minOrder: Number(rows[i][3]) || 0,
      active: active,
      description: String(rows[i][5] || '').trim()
    });
  }
  return list;
}

function handleSaveCoupon_(cp) {
  const code = String(cp.code || '').trim().toUpperCase();
  if (!code) return { ok: false, error: 'কুপন কোড দিন' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName(SHEET_COUPONS);
    if (!sh) {
      sh = ss.insertSheet(SHEET_COUPONS);
      sh.appendRow(['Code', 'Type', 'Value', 'MinOrder', 'Active', 'Description']);
    }
    const rows = sh.getDataRange().getValues();
    const rowVals = [
      code,
      String(cp.type || 'PERCENT').toUpperCase(),
      Math.max(0, Number(cp.value) || 0),
      Math.max(0, Number(cp.minOrder) || 0),
      cp.active ? 'TRUE' : 'FALSE',
      String(cp.description || '').trim()
    ];
    let found = 0;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim().toUpperCase() === code) {
        found = i + 1; break;
      }
    }
    if (found) sh.getRange(found, 1, 1, 6).setValues([rowVals]);
    else sh.appendRow(rowVals);
    clearCatalogCache_();
    return { ok: true, code: code };
  } finally {
    lock.releaseLock();
  }
}

function handleDeleteCoupon_(rawCode) {
  const code = String(rawCode || '').trim().toUpperCase();
  if (!code) return { ok: false, error: 'কোড পাওয়া যায়নি' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_COUPONS);
    if (!sh) return { ok: false, error: 'Coupons sheet missing' };
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim().toUpperCase() === code) {
        sh.deleteRow(i + 1);
        clearCatalogCache_();
        return { ok: true, code: code };
      }
    }
    return { ok: false, error: 'কুপন পাওয়া যায়নি' };
  } finally {
    lock.releaseLock();
  }
}

function inferDeptFromCat_(cat) {
  const c = String(cat || '').toLowerCase();
  if (['three-piece', 'saree', 'kurti', 'borka', 'lehenga'].indexOf(c) !== -1) return 'Women';
  if (['boys wear', 'girls wear', 'baby set', 'kids'].indexOf(c) !== -1) return 'Kids';
  if (['sunglass', 'cosmetics', 'perfume', 'watch', 'shoes', 'bag'].indexOf(c) !== -1) return 'Accessories';
  return 'Men';
}

function buildProductsJsonFromSheet_(includeAdminFields) {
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
    if (!includeAdminFields && status === 'Draft') continue;

    const category = String(get(r, 'Category', 'Shirt')).trim();
    const department = String(get(r, 'Department', '')).trim() || inferDeptFromCat_(category);
    const subCategory = String(get(r, 'SubCategory', '')).trim();
    const sizes = String(get(r, 'Sizes', 'Free Size')).split(',').map(s => s.trim()).filter(Boolean);
    const lookItems = String(get(r, 'LookItems', '')).split(',').map(s => s.trim().toUpperCase()).filter(Boolean);
    const cleanUrl = (u) => (u && u.indexOf('http') === 0) ? u : '';
    const rawColors = String(get(r, 'Colors', '')).trim();

    const prodObj = {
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
      lookItems: lookItems,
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
    };
    // BuyPrice is strictly admin-only — NEVER exposed to public catalog!
    if (includeAdminFields) {
      prodObj.buyPrice = Number(get(r, 'BuyPrice', 0)) || 0;
    }
    products.push(prodObj);
  }

  const settings = readSettingsMap_();
  const controls = readMasterControls_(settings);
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
    controls: controls,
    coupons: controls.enableCoupons ? readCouponsList_(false) : [],
    reviews: controls.enableReviews ? readReviewsList_(false, 120) : [],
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
      ok: true, mode: 'drive-direct-v6', store: 'DHALUA BIG BAZAR', version: 'v6.2',
      time: new Date().toISOString(),
      driveUrl: getRootDriveFolder_().getUrl(),
      sheetUrl: SpreadsheetApp.getActiveSpreadsheet().getUrl(),
      weeklyBackupEnabled: isWeeklyBackupEnabled_()
    });
  }
  if (action === 'getProducts' || action === 'getCatalog') {
    const force = e && e.parameter && e.parameter.fresh === '1';
    return jsonOut_({ ok: true, data: getCatalogCached_(force) });
  }
  if (action === 'trackOrder') {
    return jsonOut_(trackOrderPublic_(e.parameter.query || ''));
  }
  if (action === 'getAdminProducts') {
    const auth = verifyPinSecure_(e.parameter.pin, false);
    if (!auth.ok) return jsonOut_(auth);
    return jsonOut_({ ok: true, products: buildProductsJsonFromSheet_(true).products });
  }
  if (action === 'getAdminSettings') {
    const auth = verifyPinSecure_(e.parameter.pin, false);
    if (!auth.ok) return jsonOut_(auth);
    const settings = readSettingsMap_();
    return jsonOut_({
      ok: true,
      controls: readMasterControls_(settings),
      store: {
        freeDeliveryMin: Number(settings.FREE_DELIVERY_MIN) || 3000,
        deliveryInside: Number(settings.DELIVERY_INSIDE_CUMILLA) || 60,
        deliveryOutside: Number(settings.DELIVERY_OUTSIDE_CUMILLA) || 120,
        exchangeDays: Number(settings.EXCHANGE_DAYS) || 7
      },
      coupons: readCouponsList_(true),
      weeklyBackupEnabled: isWeeklyBackupEnabled_()
    });
  }
  if (action === 'getTryonGarment') {
    const settings = readSettingsMap_();
    const controls = readMasterControls_(settings);
    if (!controls.enableTryon2D && !controls.enableTryonAI) {
      return jsonOut_({ ok: false, error: 'Virtual Try-On বন্ধ আছে' });
    }
    return jsonOut_(getPublicTryonGarment_(e.parameter.sku || '', e.parameter.slot || 'main'));
  }
  if (action === 'getReviews') {
    const sku = String(e.parameter.sku || '').trim().toUpperCase();
    const list = readReviewsList_(false, 150);
    return jsonOut_({ ok: true, reviews: sku ? list.filter(r => r.sku === sku) : list });
  }
  if (action === 'getOrders') {
    const auth = verifyPinSecure_(e.parameter.pin, false);
    if (!auth.ok) return jsonOut_(auth);
    return jsonOut_({ ok: true, orders: readOrdersList_(), flaggedPhones: readFlaggedPhones_() });
  }
  if (action === 'getAdminReviews') {
    const auth = verifyPinSecure_(e.parameter.pin, false);
    if (!auth.ok) return jsonOut_(auth);
    return jsonOut_({ ok: true, reviews: readReviewsList_(true, 200) });
  }
  if (action === 'getProfitSummary') {
    const auth = verifyPinSecure_(e.parameter.pin, false);
    if (!auth.ok) return jsonOut_(auth);
    return jsonOut_(buildProfitSummary_());
  }
  if (action === 'getProductImageData') {
    const auth = verifyPinSecure_(e.parameter.pin, false);
    if (!auth.ok) return jsonOut_(auth);
    return jsonOut_(getProductImageDataUrl_(e.parameter.sku || '', e.parameter.slot || 'main'));
  }
  return jsonOut_({ ok: false, error: 'Unknown action' });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const action = body.action || '';
    if (action === 'verifyPin') return jsonOut_(verifyPinSecure_(body.pin, true));
    if (action === 'createOrder') return jsonOut_(handleCreateOrder_(body));
    if (action === 'submitReview') return jsonOut_(handleSubmitReview_(body));

    const auth = verifyPinSecure_(body.pin, false);
    if (!auth.ok) return jsonOut_(auth);

    if (action === 'syncDrive') return jsonOut_(scanDriveToSheet_());
    if (action === 'updateOrderStatus') return jsonOut_(handleUpdateOrderStatus_(body.orderId, body.status));
    if (action === 'quickUpdateProduct') return jsonOut_(handleQuickUpdateProduct_(body));
    if (action === 'toggleFlagPhone') return jsonOut_(handleToggleFlagPhone_(body));
    if (action === 'updateReviewStatus') return jsonOut_(handleUpdateReviewStatus_(body.reviewId, body.status));
    if (action === 'deleteReview') return jsonOut_(handleDeleteReview_(body.reviewId));
    if (action === 'deleteProduct') return jsonOut_(handleDeleteProduct_(body.sku, body.trashDrive !== false));
    if (action === 'saveStoreSettings') return jsonOut_(handleSaveStoreSettings_(body));
    if (action === 'saveCoupon') return jsonOut_(handleSaveCoupon_(body.coupon || {}));
    if (action === 'deleteCoupon') return jsonOut_(handleDeleteCoupon_(body.code));
    if (action === 'backupNow') return jsonOut_(backupSheetToDrive_());
    if (action === 'toggleWeeklyBackup') {
      return jsonOut_(body.enable ? enableWeeklyBackupTrigger(true) : disableWeeklyBackupTrigger(true));
    }
    if (action === 'addProduct' || action === 'batchPublish') {
      const items = action === 'batchPublish' ? (body.items || []) : [body.item];
      return jsonOut_(handleSaveProductsToDrive_(items));
    }
    return jsonOut_({ ok: false, error: 'Unsupported action' });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err.message || err) });
  }
}

function handleSaveProductsToDrive_(items) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
    const col = ensureV60Columns_();
    const rows = sh.getDataRange().getValues();
    const skuToRow = {};
    for (let i = 1; i < rows.length; i++) {
      const s = String(rows[i][0] || '').trim().toUpperCase();
      if (s) skuToRow[s] = i + 1;
    }

    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    const savedPaths = [];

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

      const lookItemsStr = Array.isArray(item.lookItems)
        ? item.lookItems.map(s => String(s).trim().toUpperCase()).filter(Boolean).join(',')
        : (item.lookItems !== undefined ? String(item.lookItems).trim().toUpperCase() : String(getEx('LookItems') || ''));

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
      set('LookItems', lookItemsStr);
      if (item.buyPrice !== undefined) set('BuyPrice', Math.max(0, Number(item.buyPrice) || 0));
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
    const col = ensureV60Columns_();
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
        if (data.buyPrice !== undefined) upd('BuyPrice', Math.max(0, Number(data.buyPrice) || 0));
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

function handleCreateOrder_(data) {
  const settings = readSettingsMap_();
  const controls = readMasterControls_(settings);
  if (!controls.enableWebOrder) {
    return { ok: false, error: 'ওয়েব অর্ডার সাময়িকভাবে বন্ধ আছে। অনুগ্রহ করে WhatsApp-এ অর্ডার করুন।' };
  }
  const normPhone = normalizePhone_(data.phone || '');
  const flaggedMap = readFlaggedPhones_();
  const flagInfo = normPhone ? flaggedMap[normPhone] : null;
  if (flagInfo && flagInfo.mode === 'block') {
    return { ok: false, error: 'এই নম্বর থেকে অনলাইন অর্ডার সাময়িকভাবে সীমাবদ্ধ। সরাসরি শোরুমে কল করুন: 01713-607313' };
  }
  let orderNotes = orderNotes.trim();
  if (flagInfo) {
    orderNotes = '[⚠️ FLAGGED: ' + (flagInfo.reason || 'Suspicious') + '] ' + orderNotes;
  }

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
        String(data.paymentMethod || 'Cash on Delivery'), 'Pending', orderNotes
      ]);
    } else {
      shOrd.appendRow([
        orderId, dateStr, String(data.customerName || '').trim(), String(data.phone || '').trim(),
        String(data.address || '').trim(), skuList, summary, subtotal, deliveryFee,
        '=H' + nextRow + '+I' + nextRow, String(data.paymentMethod || 'Cash on Delivery'), 'Pending', orderNotes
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

function normalizePhone_(raw) {
  let d = String(raw || '').replace(/[^0-9]/g, '');
  if (d.indexOf('880') === 0 && d.length >= 13) d = '0' + d.slice(3);
  else if (d.indexOf('88') === 0 && d.length >= 12) d = d.slice(2);
  if (d.length === 10 && d.charAt(0) === '1') d = '0' + d;
  return d;
}

function readFlaggedPhones_() {
  const settings = readSettingsMap_();
  const raw = settings.FLAGGED_PHONES;
  if (!raw) return {};
  try {
    const obj = JSON.parse(String(raw));
    return (obj && typeof obj === 'object') ? obj : {};
  } catch (e) {
    return {};
  }
}

function handleToggleFlagPhone_(body) {
  const phone = normalizePhone_(body.phone || '');
  if (phone.length < 10) return { ok: false, error: 'সঠিক মোবাইল নম্বর দিন' };
  const map = readFlaggedPhones_();
  const actionType = String(body.mode || 'flag').toLowerCase(); // 'flag', 'block', or 'clear'
  if (actionType === 'clear') {
    delete map[phone];
  } else {
    map[phone] = {
      mode: actionType === 'block' ? 'block' : 'flag',
      reason: String(body.reason || (actionType === 'block' ? 'ফেক/রিটার্ন ব্লক' : 'সতর্কতা ফ্ল্যাগ')).trim(),
      date: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')
    };
  }
  handleSaveStoreSettings_({ settings: { FLAGGED_PHONES: JSON.stringify(map) } });
  return { ok: true, phone: phone, flaggedPhones: map };
}

function readOrdersList_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDERS);
  const col = getColMap_(sh);
  const rows = sh.getDataRange().getValues();
  const flaggedMap = readFlaggedPhones_();

  // Pass 1: Build complete per-phone CRM history across all orders
  const crmMap = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    const pNorm = normalizePhone_(r[col['Phone']] || '');
    if (!pNorm) continue;
    if (!crmMap[pNorm]) {
      crmMap[pNorm] = { totalOrders: 0, delivered: 0, cancelled: 0, totalSpent: 0 };
    }
    const st = String(r[col['Status']] || 'Pending').trim();
    const tot = Number(r[col['Total']]) || 0;
    crmMap[pNorm].totalOrders++;
    if (st === 'Delivered') crmMap[pNorm].delivered++;
    if (st === 'Cancelled') crmMap[pNorm].cancelled++;
    else crmMap[pNorm].totalSpent += tot;
  }

  // Pass 2: Return latest 100 orders enriched with CRM & fake-order risk flags
  const list = [];
  for (let i = rows.length - 1; i >= 1; i--) {
    const r = rows[i]; if (!r[0]) continue;
    const rawPhone = String(r[col['Phone']] || '');
    const pNorm = normalizePhone_(rawPhone);
    const stats = crmMap[pNorm] || { totalOrders: 1, delivered: 0, cancelled: 0, totalSpent: 0 };
    const fl = flaggedMap[pNorm] || null;
    list.push({
      orderId: String(r[col['OrderID']] || ''), date: String(r[col['Date']] || ''),
      customerName: String(r[col['CustomerName']] || ''), phone: rawPhone, phoneNorm: pNorm,
      address: String(r[col['Address']] || ''), itemsSku: String(r[col['Items_SKU']] || ''),
      summary: String(r[col['ItemsSummary']] || ''), subtotal: Number(r[col['Subtotal']]) || 0,
      deliveryFee: Number(r[col['DeliveryFee']]) || 0,
      discount: col['Discount'] !== undefined ? (Number(r[col['Discount']]) || 0) : 0,
      couponCode: col['CouponCode'] !== undefined ? String(r[col['CouponCode']] || '') : '',
      total: Number(r[col['Total']]) || 0, paymentMethod: String(r[col['PaymentMethod']] || ''),
      status: String(r[col['Status']] || 'Pending'),
      notes: col['Notes'] !== undefined ? String(r[col['Notes']] || '') : '',
      crm: {
        totalOrders: stats.totalOrders,
        delivered: stats.delivered,
        cancelled: stats.cancelled,
        totalSpent: stats.totalSpent,
        flagged: !!fl,
        flagMode: fl ? fl.mode : '',
        flagReason: fl ? fl.reason : ''
      }
    });
    if (list.length >= 100) break;
  }
  return list;
}

/* =========================================================================
   V6.1 VERIFIED CUSTOMER REVIEWS & PHOTO GALLERY (ADMIN-MODERATED)
   ========================================================================= */
function getReviewsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_REVIEWS);
  if (!sh) {
    sh = ss.insertSheet(SHEET_REVIEWS);
    sh.appendRow(['ReviewID', 'Date', 'SKU', 'CustomerName', 'Phone', 'Rating', 'Comment', 'PhotoUrl', 'Status']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function readReviewsList_(includeAll, limit) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_REVIEWS);
  if (!sh) return [];
  const rows = sh.getDataRange().getValues();
  const list = [];
  const maxN = limit || 120;
  for (let i = rows.length - 1; i >= 1; i--) {
    const r = rows[i];
    const id = String(r[0] || '').trim();
    const st = String(r[8] || 'Pending').trim();
    if (!id) continue;
    if (!includeAll && st !== 'Approved') continue;
    const item = {
      reviewId: id,
      date: String(r[1] || ''),
      sku: String(r[2] || '').trim().toUpperCase(),
      customerName: String(r[3] || 'Verified Customer').trim(),
      rating: Math.max(1, Math.min(5, Number(r[5]) || 5)),
      comment: String(r[6] || '').trim(),
      photoUrl: String(r[7] || '').trim(),
      status: st
    };
    if (includeAll) item.phone = String(r[4] || '').trim();
    list.push(item);
    if (list.length >= maxN) break;
  }
  return list;
}

function handleSubmitReview_(data) {
  const settings = readSettingsMap_();
  const controls = readMasterControls_(settings);
  if (!controls.enableReviews) {
    return { ok: false, error: 'রিভিউ সাবমিট বর্তমানে বন্ধ আছে।' };
  }
  const sku = String(data.sku || '').trim().toUpperCase();
  const name = String(data.customerName || '').trim();
  const comment = String(data.comment || '').trim();
  const rating = Math.max(1, Math.min(5, Number(data.rating) || 5));
  if (!sku || !name || comment.length < 3) {
    return { ok: false, error: 'নাম ও রিভিউ কমেন্ট সঠিকভাবে লিখুন।' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = getReviewsSheet_();
    const now = new Date();
    const revId = 'REV-' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMddHHmmss') + '-' + Math.floor(10 + Math.random() * 89);
    const dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    let photoUrl = '';

    if (data.photoBase64 && String(data.photoBase64).indexOf('data:image/') === 0) {
      const root = getRootDriveFolder_();
      const revFolder = getOrCreateFolder_(root, REVIEWS_DIR_NAME);
      try { revFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      const parsed = parseImageDataUrl_(data.photoBase64);
      const created = revFolder.createFile(Utilities.newBlob(Utilities.base64Decode(parsed.b64), parsed.mime, revId + parsed.ext));
      photoUrl = driveImgUrl_(created.getId(), 700);
    }

    sh.appendRow([
      revId, dateStr, sku, name.slice(0, 60), String(data.phone || '').trim().slice(0, 20),
      rating, comment.slice(0, 450), photoUrl, 'Pending'
    ]);
    return { ok: true, reviewId: revId, status: 'Pending' };
  } finally {
    lock.releaseLock();
  }
}

function handleUpdateReviewStatus_(reviewId, newStatus) {
  const sh = getReviewsSheet_();
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === String(reviewId || '').trim()) {
      sh.getRange(i + 1, 9).setValue(String(newStatus || 'Approved'));
      clearCatalogCache_();
      return { ok: true, reviewId: reviewId, status: newStatus };
    }
  }
  return { ok: false, error: 'Review not found' };
}

function handleDeleteReview_(reviewId) {
  const sh = getReviewsSheet_();
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === String(reviewId || '').trim()) {
      sh.deleteRow(i + 1);
      clearCatalogCache_();
      return { ok: true, reviewId: reviewId };
    }
  }
  return { ok: false, error: 'Review not found' };
}

/* =========================================================================
   V6.1 SECRET PROFIT & LOSS ANALYTICS (STRICTLY ADMIN-ONLY)
   ========================================================================= */
function buildProfitSummary_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shProd = ss.getSheetByName(SHEET_PRODUCTS);
  const shOrd  = ss.getSheetByName(SHEET_ORDERS);
  const pCol = ensureV60Columns_();
  const oCol = getColMap_(shOrd);

  const pRows = shProd.getDataRange().getValues();
  const prodMap = {};
  let invRetailVal = 0, invCostVal = 0, totalUnits = 0, missingBuyCount = 0;
  const lowStock = [];
  const missingBuyList = [];

  for (let i = 1; i < pRows.length; i++) {
    const r = pRows[i];
    const sku = String(r[0] || '').trim().toUpperCase();
    if (!sku) continue;
    const price = Number(r[pCol['Price']]) || 0;
    const buyPrice = pCol['BuyPrice'] !== undefined ? (Number(r[pCol['BuyPrice']]) || 0) : 0;
    const stock = Number(r[pCol['Stock']]) || 0;
    const status = String(r[pCol['Status']] || 'Active').trim();
    const name = String(r[pCol['Name']] || sku).trim();

    prodMap[sku] = { sku: sku, name: name, price: price, buyPrice: buyPrice, stock: stock, status: status };
    if (status !== 'Draft') {
      totalUnits += Math.max(0, stock);
      invRetailVal += price * Math.max(0, stock);
      invCostVal += buyPrice * Math.max(0, stock);
      if (stock <= 5) lowStock.push({ sku: sku, name: name, stock: stock, price: price, status: status });
      if (buyPrice <= 0) {
        missingBuyCount++;
        missingBuyList.push({ sku: sku, name: name, price: price, stock: stock });
      }
    }
  }

  const now = new Date();
  const tz = Session.getScriptTimeZone();
  const todayPrefix = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const monthPrefix = Utilities.formatDate(now, tz, 'yyyy-MM');

  const oRows = shOrd.getDataRange().getValues();
  let todaySales = 0, todayOrders = 0, todayProfit = 0;
  let monthSales = 0, monthOrders = 0, monthProfit = 0, monthCost = 0;
  let allTimeSales = 0, allTimeOrders = 0, pendingCount = 0, cancelledCount = 0;
  const skuSold = {};

  for (let i = 1; i < oRows.length; i++) {
    const r = oRows[i];
    if (!r[0]) continue;
    const st = String(r[oCol['Status']] || 'Pending').trim();
    if (st === 'Pending') pendingCount++;
    if (st === 'Cancelled') { cancelledCount++; continue; }

    const dateVal = String(r[oCol['Date']] || '');
    const subtotal = Number(r[oCol['Subtotal']]) || 0;
    const discount = oCol['Discount'] !== undefined ? (Number(r[oCol['Discount']]) || 0) : 0;
    const total = Number(r[oCol['Total']]) || 0;
    const itemsSku = String(r[oCol['Items_SKU']] || '');

    // Parse SKU(Size)xQty entries to compute exact COGS & top-selling SKUs
    let orderCost = 0;
    const regex = /([A-Z0-9-]+)\([^)]*\)x(\d+)/gi;
    let m;
    while ((m = regex.exec(itemsSku)) !== null) {
      const sKey = m[1].toUpperCase();
      const qty = parseInt(m[2], 10) || 1;
      const pm = prodMap[sKey];
      if (pm) {
        orderCost += (pm.buyPrice > 0 ? pm.buyPrice : Math.round(pm.price * 0.65)) * qty;
      }
      if (!skuSold[sKey]) skuSold[sKey] = { sku: sKey, name: pm ? pm.name : sKey, qty: 0, rev: 0 };
      skuSold[sKey].qty += qty;
      skuSold[sKey].rev += (pm ? pm.price : 0) * qty;
    }

    const netMerchSales = Math.max(0, subtotal - discount);
    const estProfit = orderCost > 0 ? (netMerchSales - orderCost) : Math.round(netMerchSales * 0.30);

    allTimeSales += total;
    allTimeOrders++;

    if (dateVal.indexOf(monthPrefix) === 0) {
      monthSales += total;
      monthOrders++;
      monthCost += orderCost;
      monthProfit += estProfit;
    }
    if (dateVal.indexOf(todayPrefix) === 0) {
      todaySales += total;
      todayOrders++;
      todayProfit += estProfit;
    }
  }

  const topSelling = Object.keys(skuSold).map(k => skuSold[k])
    .sort((a, b) => b.qty - a.qty).slice(0, 6);

  return {
    ok: true,
    today: { sales: todaySales, orders: todayOrders, profit: todayProfit },
    month: { label: monthPrefix, sales: monthSales, orders: monthOrders, cost: monthCost, profit: monthProfit },
    allTime: { sales: allTimeSales, orders: allTimeOrders, pending: pendingCount, cancelled: cancelledCount },
    inventory: { totalUnits: totalUnits, retailValue: invRetailVal, costValue: invCostVal, missingBuyCount: missingBuyCount },
    lowStock: lowStock.slice(0, 12),
    missingBuyList: missingBuyList.slice(0, 10),
    topSelling: topSelling
  };
}

/* =========================================================================
   V6.1 CORS-SAFE PRODUCT IMAGE BASE64 FOR 1-CLICK POSTER GENERATOR
   ========================================================================= */
function getProductImageDataUrl_(rawSku, slot) {
  const sku = String(rawSku || '').trim().toUpperCase();
  if (!sku) return { ok: false, error: 'SKU দিন' };
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  const col = getColMap_(sh);
  const rows = sh.getDataRange().getValues();
  const slotColMap = {
    main: 'MainImg', runway: 'RunwayImg', folded: 'FoldedImg', back: 'BackImg', runwayBack: 'RunwayBackImg'
  };
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toUpperCase() === sku) {
      const colName = slotColMap[slot] || 'MainImg';
      let url = (col[colName] !== undefined) ? String(rows[i][col[colName]] || '') : '';
      if (!url && col['MainImg'] !== undefined) url = String(rows[i][col['MainImg']] || '');
      if (!url && col['RunwayImg'] !== undefined) url = String(rows[i][col['RunwayImg']] || '');
      const m = url.match(/\/d\/([a-zA-Z0-9_-]+)/);
      if (!m || !m[1]) return { ok: false, error: 'Drive image ID not found' };
      try {
        const blob = DriveApp.getFileById(m[1]).getBlob();
        const mime = blob.getContentType() || 'image/webp';
        const b64 = Utilities.base64Encode(blob.getBytes());
        return { ok: true, dataUrl: 'data:' + mime + ';base64,' + b64 };
      } catch (e) {
        return { ok: false, error: String(e.message || e) };
      }
    }
  }
  return { ok: false, error: 'Product not found' };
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
/* =========================================================================
   V6.2 PUBLIC CORS-SAFE GARMENT DATAURL FOR HYBRID VIRTUAL TRY-ON
   Only serves Active products (never Drafts), detects #q= quadrant tags!
   ========================================================================= */
function getPublicTryonGarment_(rawSku, slot) {
  const sku = String(rawSku || '').trim().toUpperCase();
  if (!sku) return { ok: false, error: 'SKU দিন' };
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  const col = getColMap_(sh);
  const rows = sh.getDataRange().getValues();
  const slotColMap = {
    main: 'MainImg', runway: 'RunwayImg', folded: 'FoldedImg', back: 'BackImg'
  };
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim().toUpperCase() === sku) {
      const status = col['Status'] !== undefined ? String(rows[i][col['Status']] || 'Active').trim() : 'Active';
      if (status === 'Draft') return { ok: false, error: 'Product unavailable' };
      const colName = slotColMap[slot] || 'MainImg';
      let url = (col[colName] !== undefined) ? String(rows[i][col[colName]] || '') : '';
      if (!url && col['MainImg'] !== undefined) url = String(rows[i][col['MainImg']] || '');
      if (!url && col['RunwayImg'] !== undefined) url = String(rows[i][col['RunwayImg']] || '');
      const qMatch = url.match(/#q=(tl|tr|bl|br)$/i);
      const quad = qMatch ? qMatch[1].toLowerCase() : '';
      const m = url.match(/\/d\/([a-zA-Z0-9_-]+)/);
      if (!m || !m[1]) return { ok: false, error: 'Garment image not found on Drive' };
      try {
        const blob = DriveApp.getFileById(m[1]).getBlob();
        const mime = blob.getContentType() || 'image/webp';
        const b64 = Utilities.base64Encode(blob.getBytes());
        return { ok: true, dataUrl: 'data:' + mime + ';base64,' + b64, quad: quad };
      } catch (e) {
        return { ok: false, error: String(e.message || e) };
      }
    }
  }
  return { ok: false, error: 'Product not found' };
}
