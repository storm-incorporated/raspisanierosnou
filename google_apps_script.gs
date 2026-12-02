// ============================================================
// GOOGLE APPS SCRIPT: Автообновление расписания 417-1 / 417-2
// Работает на серверах Google бесплатно, обновляется каждые 6 часов
// ============================================================

const EXCEL_URL = "https://rosnou-my.sharepoint.com/personal/atanasovgv_stud_rosnou_ru/_layouts/15/download.aspx?UniqueId=98EB85A4-059F-477C-8092-C0933D51B6C7";

const MONTHS = {
  "СЕНТЯБР": 9, "ОКТЯБР": 10, "НОЯБР": 11, "ДЕКАБР": 12,
  "ЯНВАР": 1, "ФЕВРАЛ": 2, "МАРТ": 3, "АПРЕЛ": 4, "МАЙ": 5, "ИЮН": 6
};
const DAYS = ["ПОНЕДЕЛЬНИК", "ВТОРНИК", "СРЕДА", "ЧЕТВЕРГ", "ПЯТНИЦА", "СУББОТА"];

// 1. Запускается триггером каждые 6 часов (или вручную кнопкой "Выполнить")
function syncSchedule() {
  const resp = UrlFetchApp.fetch(EXCEL_URL, { muteHttpExceptions: true });
  const blob = resp.getBlob().setName("schedule_417.xlsx");

  // Конвертируем .xlsx во временную Google Таблицу (нужно включить сервис Drive API в меню "Сервисы")
  const file = Drive.Files.create(
    { name: "TEMP_SCHEDULE_417", mimeType: MimeType.GOOGLE_SHEETS },
    blob
  );

  try {
    const ss = SpreadsheetApp.openById(file.id);
    const sheet = ss.getSheets()[0];
    const data = parseSheet_(sheet);
    PropertiesService.getScriptProperties().setProperty("SCHEDULE_JSON", JSON.stringify(data));
    Logger.log("Обновлено! Пар: " + data.events.length + ", зачётов: " + data.zachety.length);
  } finally {
    // Удаляем временную таблицу в корзину, чтобы не засорять Диск
    DriveApp.getFileById(file.id).setTrashed(true);
  }
}

// 2. Отдаёт JSON для Google Sites и Telegram-бота
function doGet() {
  let raw = PropertiesService.getScriptProperties().getProperty("SCHEDULE_JSON");
  if (!raw) {
    syncSchedule();
    raw = PropertiesService.getScriptProperties().getProperty("SCHEDULE_JSON") || '{"events":[],"zachety":[],"updated_at":"нет данных"}';
  }
  return ContentService.createTextOutput(raw).setMimeType(ContentService.MimeType.JSON);
}

// Вспомогательный парсер календарной сетки РосНОУ
function parseSheet_(sheet) {
  const values = sheet.getDataRange().getDisplayValues();
  let monthRow = -1;
  const colMonth = {};

  for (let r = 0; r < Math.min(20, values.length); r++) {
    for (let c = 2; c < values[r].length; c++) {
      const v = values[r][c].toUpperCase();
      for (const [k, num] of Object.entries(MONTHS)) {
        if (v.includes(k)) {
          monthRow = r;
          colMonth[c] = num;
        }
      }
    }
    if (monthRow !== -1) break;
  }

  // Протягиваем месяц вправо для объединённых ячеек
  let lastM = 9;
  for (let c = 2; c < (values[0] ? values[0].length : 0); c++) {
    if (colMonth[c]) lastM = colMonth[c];
    else colMonth[c] = lastM;
  }

  let currentDay = "";
  let colDates = {};
  let lastTime = "";
  let lastSubj = "";
  const events = [];

  for (let r = monthRow + 1; r < values.length; r++) {
    const colA = values[r][0].trim();
    const colB = values[r][1].trim();
    const colBUp = colB.toUpperCase();

    if (DAYS.includes(colBUp)) {
      currentDay = colBUp.charAt(0) + colBUp.slice(1).toLowerCase();
      colDates = {};
      for (let c = 2; c < values[r].length; c++) {
        const d = values[r][c].trim();
        if (/^\d{1,2}$/.test(d)) {
          const dayNum = parseInt(d, 10);
          let mNum = colMonth[c] || 9;
          if (mNum === 9 && dayNum > 25 && c <= 3) mNum = 8;
          const year = mNum >= 8 ? 2026 : 2027;
          colDates[c] = String(dayNum).padStart(2, "0") + "." + String(mNum).padStart(2, "0") + "." + year;
        }
      }
      continue;
    }

    if (!currentDay) continue;
    if (colA) lastTime = colA.replace(/\n/g, " ");
    if (colB) lastSubj = colB.replace(/\n/g, " ");
    if (!lastSubj) continue;

    for (const [cStr, dateStr] of Object.entries(colDates)) {
      const c = parseInt(cStr, 10);
      const cell = (values[r][c] || "").replace(/\s+/g, " ").trim();
      if (!cell) continue;
      const low = cell.toLowerCase();

      let group = "all";
      if (/(?:с|пз|зач|экз)\s*1\b/.test(low)) group = "417-1";
      else if (/(?:с|пз|зач|экз)\s*2\b/.test(low)) group = "417-2";

      const isZachet = low.includes("зач") || low.includes("экз") || low.includes("диф");
      events.push({
        date: dateStr,
        weekday: currentDay,
        time: lastTime,
        subject: lastSubj,
        type: cell,
        group: group,
        is_zachet: isZachet
      });
    }
  }

  events.sort((a, b) => {
    const [da, ma, ya] = a.date.split(".").map(Number);
    const [db, mb, yb] = b.date.split(".").map(Number);
    return new Date(ya, ma - 1, da) - new Date(yb, mb - 1, db);
  });

  const now = Utilities.formatDate(new Date(), "Europe/Moscow", "dd.MM.yyyy HH:mm");
  return {
    updated_at: now,
    zachety: events.filter(e => e.is_zachet),
    events: events
  };
}
