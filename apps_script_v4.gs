function doGet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();

  var categoriesData = {};
  var calendarEvents = [];
  var allVideoQueue = [];

  var excludedSheets = [
    "目錄", "留言板", "達康演出行事曆",
    "1.5人物圖鑑", "1.5角色圖鑑", "2.5話題分類",
    "12.延伸推薦", "13其他"
  ];

  sheets.forEach(function(sheet) {
    var sheetName = sheet.getName();
    var rows = sheet.getDataRange().getValues();
    if (rows.length < 2) return;

    // 獨立處理「達康演出行事曆」
    if (sheetName === "達康演出行事曆") {
      var calHeaders = rows[0].map(function(h) { return String(h).trim().toLowerCase(); });
      var deleteIdx = calHeaders.indexOf("delete");
      var updateIdx = calHeaders.indexOf("update");
      var calTitleIdx = calHeaders.indexOf("title");
      var startIdx = calHeaders.indexOf("start");
      var startTimeIdx = calHeaders.indexOf("start time");
      var descIdx = calHeaders.indexOf("description");
      var locIdx = calHeaders.indexOf("location");

      for (var i = 1; i < rows.length; i++) {
        if (rows[i].join("").trim() === "") continue;

        if (isChecked(deleteIdx !== -1 ? rows[i][deleteIdx] : false)) continue;
        if (isChecked(updateIdx !== -1 ? rows[i][updateIdx] : false)) continue;

        var eventTitle = calTitleIdx !== -1 && rows[i][calTitleIdx] ? String(rows[i][calTitleIdx]).trim() : "";
        if (!eventTitle || eventTitle === "未命名事件") continue;

        var eventDate = startIdx !== -1 && rows[i][startIdx] ? parseSheetDate(rows[i][startIdx]) : "未定";
        var eventTime = startTimeIdx !== -1 && rows[i][startTimeIdx] ? formatSheetTime(rows[i][startTimeIdx]) : "";
        var fullDate = eventTime ? (eventDate + " " + eventTime).trim() : eventDate;

        var eventLocation = locIdx !== -1 && rows[i][locIdx] ? String(rows[i][locIdx]).trim() : "";
        var eventDesc = descIdx !== -1 && rows[i][descIdx] ? String(rows[i][descIdx]).trim() : "";
        var ticketUrl = extractTicketUrlFromDesc(eventDesc);
        var ticketStatus = checkTicketStatus(ticketUrl, eventTitle + " " + eventDesc);

        calendarEvents.push({
          "日期": fullDate,
          "公告事件": eventTitle,
          "演出地點": eventLocation,
          "購票連結": ticketUrl,
          "售票狀態": ticketStatus
        });
      }
      return;
    }

    if (excludedSheets.indexOf(sheetName) !== -1) return;

    // 動態掃描影片分類標頭列
    var headerRowIndex = 0;
    for (var r = 0; r < Math.min(rows.length, 15); r++) {
      var rowStr = rows[r].join(" ");
      if (rowStr.includes("標題") || rowStr.includes("網址") || rowStr.includes("連結") || rowStr.includes("URL")) {
        headerRowIndex = r;
        break;
      }
    }
    var startRowIndex = headerRowIndex + 1;
    if (rows.length <= headerRowIndex) return;

    var headers = rows[headerRowIndex].map(function(h) { return String(h).trim(); });
    var titleIdx = headers.indexOf("標題");
    var dateIdx = headers.indexOf("日期");
    var urlIdx = headers.findIndex(function(h) { return h.includes("網址") || h.includes("URL") || h.includes("連結"); });
    var kwIdx = headers.findIndex(function(h) { return h.includes("關鍵字") || h.includes("Tag") || h.includes("備註"); });
    var memberIdx = headers.findIndex(function(h) { return h.includes("會員"); });

    if (titleIdx === -1) titleIdx = headers.findIndex(function(h) { return h.toLowerCase().includes("title") || h.includes("名稱"); });
    if (dateIdx === -1) dateIdx = headers.findIndex(function(h) { return h.toLowerCase().includes("date") || h.includes("時間"); });

    if (urlIdx === -1 && rows[startRowIndex]) {
      for (var k = 0; k < rows[startRowIndex].length; k++) {
        var cellVal = String(rows[startRowIndex][k]);
        if (cellVal.includes("youtube.com") || cellVal.includes("youtu.be")) { urlIdx = k; break; }
      }
    }

    for (var i = startRowIndex; i < rows.length; i++) {
      var row = rows[i];
      if (row.join("").trim() === "") continue;

      var detectedUrl = urlIdx !== -1 && row[urlIdx] ? String(row[urlIdx]).trim() : "";
      if (!detectedUrl.includes("http")) {
        for (var c = 0; c < row.length; c++) {
          var cellString = String(row[c]);
          if (cellString.includes("youtube.com") || cellString.includes("youtu.be")) { detectedUrl = cellString.trim(); break; }
        }
      }

      var cleanTitle = titleIdx !== -1 && row[titleIdx] ? String(row[titleIdx]).trim() : "未命名影片";
      var cleanDate = dateIdx !== -1 && row[dateIdx] ? parseSheetDate(row[dateIdx]) : "未知日期";
      var cleanKw = kwIdx !== -1 && row[kwIdx] ? String(row[kwIdx]).trim() : "";

      var isMember = false;
      if (memberIdx !== -1 && row[memberIdx]) {
        var mText = String(row[memberIdx]).toLowerCase();
        if (mText.includes("是") || mText.includes("y") || mText.includes("★")) { isMember = true; }
      }

      var ytId = getYoutubeId(detectedUrl);
      var allTextIndex = row.map(function(cell) { return String(cell).trim(); }).join(" ").toLowerCase();

      allVideoQueue.push({
        category: sheetName,
        title: cleanTitle,
        url: detectedUrl,
        ytId: ytId,
        sheetDate: cleanDate,
        kw: cleanKw,
        isMember: isMember ? "是" : "否",
        allText: allTextIndex
      });
    }
  });

  allVideoQueue.forEach(function(v) {
    if (!categoriesData[v.category]) categoriesData[v.category] = [];
    categoriesData[v.category].push({
      "影片標題": v.title,
      "網址": v.url,
      "關鍵字": v.kw,
      "影片日期": v.sheetDate,
      "是否會員限定": v.isMember,
      "searchIndex": v.allText + " " + v.title.toLowerCase() + " " + v.kw.toLowerCase()
    });
  });

  // 讀取敲碗統計 A1
  var bowlCount = 0;
  var bowlSheet = ss.getSheetByName("敲碗統計");
  if (bowlSheet) {
    bowlCount = Number(bowlSheet.getRange("A1").getValue()) || 0;
  }

  return ContentService.createTextOutput(JSON.stringify({
    categories: categoriesData,
    calendar: calendarEvents,
    bowlCount: bowlCount
  })).setMimeType(ContentService.MimeType.JSON);
}

// 敲碗計數：每次 POST 將「敲碗統計」A1 加 1
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("敲碗統計");
    var nextVal = 1;
    if (sheet) {
      var cur = Number(sheet.getRange("A1").getValue()) || 0;
      nextVal = cur + 1;
      sheet.getRange("A1").setValue(nextVal);
    }
    return ContentService.createTextOutput(JSON.stringify({ bowlCount: nextVal }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function isChecked(val) {
  if (val === true) return true;
  var s = String(val || "").trim().toLowerCase();
  return s === "true" || s === "是" || s === "v" || s === "✓";
}

function formatSheetTime(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "HH:mm");
  }
  return String(val || "").trim();
}

function extractTicketUrlFromDesc(desc) {
  var urls = [];
  var hrefRe = /href=["'](https://www.google.com/search?q=%5B%5E%22%27%5D%2B)["']/gi;
  var m;
  while ((m = hrefRe.exec(desc)) !== null) {
    urls.push(unwrapGoogleUrl(m[1]));
  }
  var plainRe = /https?:\/\/[^\s"'<>]+/gi;
  while ((m = plainRe.exec(desc)) !== null) {
    urls.push(unwrapGoogleUrl(m[0]));
  }
  if (urls.length === 0) return "";
  for (var i = 0; i < urls.length; i++) {
    if (/opentix\.life/i.test(urls[i])) return urls[i];
  }
  return urls[0];
}

function unwrapGoogleUrl(u) {
  var m = String(u || "").match(/[?\&](https://www.google.com/search?q=%3F:q%7Curl)=([^&]+)/i);
  if (u.indexOf("google.com/url") !== -1 && m) {
    try { return decodeURIComponent(m[1]); } catch (e) {}
  }
  return u;
}

function checkTicketStatus(url, fallbackText) {
  if (/未完售|熱賣|開賣|售票中/.test(fallbackText)) return "未完售";
  if (/完售|售罄|已滿|額滿/.test(fallbackText)) return "完售";
  if (!url) return "";

  var cache = CacheService.getScriptCache();
  var cacheKey = "tix_" + Utilities.base64EncodeWebSafe(url).slice(0, 60);
  var cached = cache.get(cacheKey);
  if (cached) return cached;

  var status = "未完售";
  try {
    var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
    if (res.getResponseCode() === 200) {
      var html = res.getContentText();
      if (/無可售場次/.test(html)) {
        status = "完售";
      } else if (/完售/.test(html) && !/剩：\s*[1-9]\d*/.test(html)) {
        status = "完售";
      }
    }
  } catch (e) {}

  cache.put(cacheKey, status, 600);
  return status;
}

function getYoutubeId(url) {
  if (!url) return null;
  var regExp = /^.*(youtu.be\/|v\/|u\/\w\/|embed\/|watch\s*?\?v=|&v=|shorts\/)([^#&?]*).*/;
  var match = url.match(regExp);
  return (match && match[2].length == 11) ? match[2] : null;
}

function parseSheetDate(dateVal) {
  if (dateVal instanceof Date) {
    return Utilities.formatDate(dateVal, Session.getScriptTimeZone(), "yyyy/MM/dd");
  }
  var dStr = String(dateVal).trim();
  if (dStr.length === 8 && !isNaN(dStr)) {
    return dStr.substring(0, 4) + "/" + dStr.substring(4, 6) + "/" + dStr.substring(6, 8);
  }
  return dStr;
}
