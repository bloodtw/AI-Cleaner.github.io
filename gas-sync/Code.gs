/**
 * AI Clean - 生活大管家 -> Google 日曆自動同步後端 (Google Apps Script)
 * (相容 ES5 / V8 執行階段)
 *
 * 部署步驟：
 * 1. 前往 https://script.google.com/ 建立新專案，將本檔案內容貼上並儲存。
 * 2. (選用) 在上方函式下拉選單選擇 `seedInitial110Ids` 並按「執行」，將已擷取的 110 筆工單標記為已同步。
 * 3. 點擊右上角「部署」->「新增部署作業」-> 類型選「網頁應用程式」：
 *    - 執行身分：我
 *    - 誰可以存取：任何人
 * 4. 複製產生的「網頁應用程式網址 (Web App URL)」，貼到 setup.html 產生手機書籤小工具。
 */

var PROP_KEY = 'SYNCED_TASK_IDS';

// 指定要寫入的日曆名稱（優先使用名稱比對）；若留空則改用 TARGET_CALENDAR_ID 或預設日曆
var TARGET_CALENDAR_NAME = '02 專案管理';
var TARGET_CALENDAR_ID = '';

function getTargetCalendar_() {
  if (TARGET_CALENDAR_ID) {
    var calById = CalendarApp.getCalendarById(TARGET_CALENDAR_ID);
    if (!calById) throw new Error('找不到日曆 ID：' + TARGET_CALENDAR_ID);
    return calById;
  }
  if (TARGET_CALENDAR_NAME) {
    var cals = CalendarApp.getCalendarsByName(TARGET_CALENDAR_NAME);
    if (cals && cals.length > 0) return cals[0];
    throw new Error('找不到名稱為「' + TARGET_CALENDAR_NAME + '」的日曆，請確認日曆名稱完全一致。');
  }
  return CalendarApp.getDefaultCalendar();
}

function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', message: 'AI Clean Sync Ready' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var payload = JSON.parse(raw);
    var orders = (payload.orders && payload.orders.length) ? payload.orders : [];

    var cal = getTargetCalendar_();

    var props = PropertiesService.getScriptProperties();
    var syncedMap = loadSyncedMap_(props);

    var created = 0;
    var skipped = 0;

    for (var i = 0; i < orders.length; i++) {
      var order = orders[i];
      var taskId = String(order.taskId || '').replace(/^\s+|\s+$/g, '');
      if (!taskId) continue;

      // 1. 檢查 ScriptProperties 防重複
      if (syncedMap[taskId]) {
        skipped++;
        continue;
      }

      var start = parseDateTime_(order.serviceDate, order.serviceStartTime);
      var end = parseDateTime_(order.serviceDate, order.serviceEndTime);
      if (!start || !end) {
        skipped++;
        continue;
      }

      // 2. 二次檢查 Google 日曆當天是否已有相同工單編號
      if (isAlreadyInCalendar_(cal, start, taskId)) {
        syncedMap[taskId] = true;
        skipped++;
        continue;
      }

      var title = buildTitle_(order);
      var description = buildDescription_(order);
      var location = String(order.address || '').replace(/^\s+|\s+$/g, '');

      cal.createEvent(title, start, end, {
        location: location,
        description: description
      });

      syncedMap[taskId] = true;
      created++;
    }

    saveSyncedMap_(props, syncedMap);

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', created: created, skipped: skipped }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function buildTitle_(order) {
  var address = String(order.address || '');
  var region = extractRegion_(address);
  var serviceType = simplifyServiceType_(order.serviceName, order.serviceSubName);
  var customerName = String(order.customerName || '').replace(/^\s+|\s+$/g, '');
  var phone = String(order.phoneNumber || '').replace(/^\s+|\s+$/g, '');
  return '【大管家】' + region + ' | ' + serviceType + ' | ' + customerName + ' | ' + phone;
}

function buildDescription_(order) {
  var taskId = String(order.taskId || '').replace(/^\s+|\s+$/g, '');
  var phone = String(order.phoneNumber || '').replace(/^\s+|\s+$/g, '');
  var address = String(order.address || '').replace(/^\s+|\s+$/g, '');
  var csNote = cleanNote_(order.csNote);
  var custNote = cleanNote_(order.custNote);

  var lines = [];
  if (phone) lines.push('電話：' + phone);
  lines.push('備註：');
  if (address) lines.push(address);
  if (taskId) lines.push('工單編號：' + taskId);
  if (csNote) lines.push('客服：' + csNote);
  if (custNote) lines.push('客人：' + custNote);
  return lines.join('\n');
}

function cleanNote_(text) {
  if (!text) return '';
  var s = String(text).replace(/^\s+|\s+$/g, '');
  if (!s || s === '暫無備註') return '';
  s = s.replace(/※?服務前一天，務必電聯或簡訊提醒客戶。?/g, '');
  s = s.replace(/若臨時無法服務，請盡速告知客服。?/g, '');
  return s.replace(/^\s+|\s+$/g, '');
}

function extractRegion_(address) {
  var m = address.match(/(?:縣|市)([^\d縣市]{1,4}[區鄉鎮市])/);
  if (m && m[1]) return m[1];
  var m2 = address.match(/([^\d]{1,4}[區鄉鎮市])/);
  return (m2 && m2[1]) ? m2[1] : '';
}

function simplifyServiceType_(name, subName) {
  var s = String(name || '居家清潔').replace(/^\s+|\s+$/g, '');
  if (s.indexOf('定期清潔') !== -1) return '定期清潔';
  if (s.indexOf('辦公室清潔估價') !== -1) return '辦公室清潔估價';
  if (s.indexOf('駐點辦公室清潔') !== -1) return '駐點辦公室清潔';
  if (s.indexOf('單次辦公室清潔') !== -1) return '單次辦公室清潔';
  if (s.indexOf('辦公室清潔') !== -1) return '辦公室清潔';
  if (s.indexOf('居家清潔') !== -1 || s.indexOf('居家清掃') !== -1) return '居家清潔';
  return s || '居家清潔';
}

function parseDateTime_(dateStr, timeStr) {
  if (!dateStr || !timeStr) return null;
  var d = String(dateStr).replace(/-/g, '/').split('/');
  var t = String(timeStr).split(':');
  if (d.length !== 3 || t.length < 2) return null;
  return new Date(
    parseInt(d[0], 10),
    parseInt(d[1], 10) - 1,
    parseInt(d[2], 10),
    parseInt(t[0], 10),
    parseInt(t[1], 10),
    0
  );
}

function isAlreadyInCalendar_(cal, dateObj, taskId) {
  var dayStart = new Date(dateObj.getFullYear(), dateObj.getMonth(), dateObj.getDate(), 0, 0, 0);
  var dayEnd = new Date(dateObj.getFullYear(), dateObj.getMonth(), dateObj.getDate(), 23, 59, 59);
  var events = cal.getEvents(dayStart, dayEnd, { search: taskId });
  return events.length > 0;
}

function loadSyncedMap_(props) {
  var map = {};
  var raw = props.getProperty(PROP_KEY);
  if (!raw) return map;
  try {
    var arr = JSON.parse(raw);
    if (arr && arr.length) {
      for (var i = 0; i < arr.length; i++) {
        map[arr[i]] = true;
      }
    }
  } catch (e) {}
  return map;
}

function saveSyncedMap_(props, map) {
  var arr = [];
  for (var k in map) {
    if (map.hasOwnProperty(k) && map[k]) {
      arr.push(k);
    }
  }
  props.setProperty(PROP_KEY, JSON.stringify(arr));
}

/**
 * 執行一次即可：預先匯入已擷取的 110 筆工單編號，避免重複建立
 */
function seedInitial110Ids() {
  var initialIds = [
    "XC202402200002W12","XC202606290010W23","OC202610160001W04","MP202611230002W08","HC202611260007W01",
    "XG202612020001W01","XC202609240002W05","HC202611290033W01","HC202611270004W01","HC202611290019W01",
    "TT202611190009W03","XC202606290010W25","OC202607210005W11","OC202609040005W09","OC202606120003W11",
    "TT202611060003W02","XC202606200001W06","OC202607230001W05","XC202603220003W10","XC202606290010W27",
    "OC202610160001W05","OC202609040005W10","XC202609240002W06","XC202611090004W01","XC202606180003W06",
    "XC202606290010W29","OC202609040005W11","OC202606120003W12","TT202611060003W03","XC202606290010W31",
    "OC202610160001W06","OC202609040005W12","XC202609240002W07","OC202607230001W06","XC202606290010W33",
    "OC202609040005W01","OC202611130001W01","OC202611060003W01","XC202609300007W02","XC202606290010W35",
    "OC202610160001W07","OC202609040005W02","OC202607210005W12","XC202609240002W08","XC202606290010W37",
    "OC202609040005W03","OC202611130001W02","OC202611060003W02","HC202611270012W01","XC202611090004W05",
    "OC202607230001W07","XC202610050002W01","XC202609300016W12","XC202606290010W39","OC202610160001W08",
    "XC202606290010W47","OC202609040005W04","XC202609240002W09","XC202606290010W41","XC202606290010W43",
    "OC202610160001W09","OC202609040005W05","OC202611130001W03","OC202611060003W03","XC202609240002W10",
    "OC202607230001W08","XC202606290010W45","OC202609040005W08","XC202610050002W02","OC202611130001W04",
    "OC202611060003W04","XC202609240002W11","OC202607230001W09","XC202606290010W01","OC202610160001W11",
    "OC202611130001W05","OC202611060003W05","XC202609240002W12","XC202606290010W03","OC202610160001W12",
    "OC202611130001W06","OC202611060003W06","XC202609240002W13","OC202607230001W10","XC202606290010W05",
    "OC202611130001W07","OC202611060003W07","XC202609240002W14","OC202607230001W11","OC202611130001W08",
    "OC202611060003W08","XC202609240002W15","OC202611130001W09","OC202611060003W09","XC202609240002W16",
    "OC202607230001W12","OC202611130001W10","OC202611060003W10","XC202609240002W17","XC202609240002W18",
    "OC202611130001W11","OC202611060003W11","XC202609240002W19","OC202611130001W12","OC202611060003W12",
    "XC202609240002W20","XC202609240002W21","XC202609240002W22","XC202609240002W23","XC202609240002W24"
  ];
  var props = PropertiesService.getScriptProperties();
  var map = loadSyncedMap_(props);
  for (var i = 0; i < initialIds.length; i++) {
    map[initialIds[i]] = true;
  }
  saveSyncedMap_(props, map);
  Logger.log('已標記工單數：' + initialIds.length);
}
