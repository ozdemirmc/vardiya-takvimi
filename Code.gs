/**
 * Vardiya Takvimi - Google Apps Script Arka Plan Kodu (Code.gs)
 *
 * KURULUM:
 * 1. Google Drive'da yeni bir Google E-Tablo açın (veya mevcut vardiya e-tablonuzu açın).
 * 2. Üst menüden "Uzantılar > Apps Script"e tıklayın.
 * 3. Code.gs içine bu dosyanın tamamını yapıştırın.
 * 4. Sol menüdeki "+" butonundan "HTML" seçip adını "Index" (Index.html) yapın
 *    ve Index.html dosyasının içeriğini yapıştırın.
 * 5. Sağ üstten "Dağıt > Yeni dağıtım" -> Tür: "Web uygulaması" ->
 *    "Uygulamayı çalıştıran: Ben" / "Erişimi olanlar: Herkes" seçip dağıtın.
 *
 * NOT: Uygulama, ekip listesini, manuel nöbet değişikliklerini ve gün notlarını
 * e-tabloda otomatik olarak oluşturulan "VardiyaApp_Veri" sekmesinde saklar.
 */

var STATE_SHEET_NAME = 'VardiyaApp_Veri';

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'state') {
    var state = getAppState();
    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', state: state }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  var htmlOutput;
  try {
    htmlOutput = HtmlService.createHtmlOutputFromFile('Index');
  } catch (err) {
    htmlOutput = HtmlService.createHtmlOutputFromFile('index');
  }

  return htmlOutput
    .setTitle('Vardiya Takvimi')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    var res = saveAppState(payload);
    return ContentService.createTextOutput(JSON.stringify(res))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Veri saklama sekmesini getirir; yoksa otomatik oluşturur.
 */
function getOrCreateStateSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(STATE_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(STATE_SHEET_NAME);
    sheet.getRange('A1:C1').setValues([['Anahtar', 'Deger_JSON', 'Guncelleme']]);
    sheet.getRange('A1:C1').setFontWeight('bold');
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 600);
    sheet.setColumnWidth(3, 180);
  }
  return sheet;
}

/**
 * Kayıtlı tüm uygulama durumunu (ekipler, manuel değişiklikler, notlar) okur.
 */
function getAppState() {
  var sheet = getOrCreateStateSheet_();
  var values = sheet.getDataRange().getValues();
  var state = {
    config: null,
    overrides: null,
    notes: null,
    updatedAt: null
  };

  for (var i = 1; i < values.length; i++) {
    var key = String(values[i][0] || '').trim();
    var raw = values[i][1];
    if (!key || !raw) continue;
    try {
      if (key === 'config' || key === 'overrides' || key === 'notes') {
        state[key] = JSON.parse(raw);
      } else if (key === 'updatedAt') {
        state.updatedAt = String(raw);
      }
    } catch (e) {
      // Bozuk JSON varsa yoksay
    }
  }

  return state;
}

/**
 * Uygulama durumunu (config, overrides, notes) e-tabloya kaydeder.
 */
function saveAppState(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('Geçersiz veri paketi.');
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = getOrCreateStateSheet_();
    var nowIso = new Date().toISOString();
    var rows = [
      ['Anahtar', 'Deger_JSON', 'Guncelleme'],
      ['config', JSON.stringify(payload.config || null), nowIso],
      ['overrides', JSON.stringify(payload.overrides || {}), nowIso],
      ['notes', JSON.stringify(payload.notes || {}), nowIso],
      ['updatedAt', nowIso, nowIso]
    ];

    sheet.clearContents();
    sheet.getRange(1, 1, rows.length, 3).setValues(rows);
    sheet.getRange('A1:C1').setFontWeight('bold');

    return { status: 'ok', updatedAt: nowIso };
  } finally {
    lock.releaseLock();
  }
}
