/**
 * ארוחות ליולדות — מחולל גיליון Google Sheets אוטומטי
 * יוצר גיליון חדש, נקי ומסודר מימין לשמאל (RTL) ללא תלות במבנה של גיליון ישן.
 * תומך גם בבקשות POST מ-Netlify (פותר את בעיית ריבוי חשבונות Google בטלפון)
 * וגם במצב יולדת (?mode=mother) שבו היולדת לא מקבלת גישה לקישור הגיליון.
 */

// === הגדרות אופציונליות ===
// השאירו ריק ("") כדי לשמור כל גיליון חדש באותה תיקייה ב-Drive שבה נמצא הקובץ המארח.
const TARGET_FOLDER_ID = "";

// כתובות אימייל של מנהלות לקבלת התראה כשהיולדת ממלאת שאלון (מופרדות בפסיק).
// אם משאירים ריק ("") — ההתראה תישלח אוטומטית למייל של בעל/ת הסקריפט.
const NOTIFY_EMAILS = "";

// ברירת מחדל לשם וטלפון של אחראית הרשימה (אפשר להשאיר ריק ולמלא בטופס)
const DEFAULT_COORDINATOR_NAME = "";
const DEFAULT_COORDINATOR_PHONE = "";

// האם לפתוח אוטומטית כל גיליון חדש לעריכה לכל מי שיש לו את הקישור
const MAKE_PUBLIC_EDITABLE = true;

const WEEKDAY_NAMES_HE = [
  "יום ראשון",
  "יום שני",
  "יום שלישי",
  "יום רביעי",
  "יום חמישי",
  "יום שישי",
  "שבת",
];

function doGet(e) {
  const tpl = HtmlService.createTemplateFromFile("Index");
  tpl.initialMode =
    e && e.parameter && e.parameter.mode === "mother" ? "mother" : "coordinator";

  return tpl
    .evaluate()
    .setTitle("פתיחת טבלת ארוחות ליולדת")
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * נקודת קצה לבקשות חיצוניות (למשל מהאתר הסטטי ב-Netlify).
 */
function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const payload = JSON.parse(raw);
    const result = createMealSheet(payload);
    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(
      ContentService.MimeType.JSON
    );
  } catch (err) {
    const errPayload = {
      ok: false,
      error: err && err.message ? err.message : "אירעה שגיאה ביצירת הגיליון.",
    };
    return ContentService.createTextOutput(JSON.stringify(errPayload)).setMimeType(
      ContentService.MimeType.JSON
    );
  }
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("ארוחות ליולדות")
    .addItem("הוראות שימוש", "showInstructions_")
    .addToUi();
}

function showInstructions_() {
  SpreadsheetApp.getUi().alert(
    "כדי לפתוח את הטופס למנהלות:\n" +
      "הרחבות -> Apps Script -> פריסה -> ניהול פריסות -> העתיקו את כתובת אפליקציית האינטרנט (Web App URL)."
  );
}

function getInitialConfig() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  return {
    templateName: active ? active.getName() : "ארוחות ליולדות",
    defaultCoordinatorName: DEFAULT_COORDINATOR_NAME,
    defaultCoordinatorPhone: DEFAULT_COORDINATOR_PHONE,
  };
}

/**
 * יוצר גיליון Google Sheets חדש ונקי מימין לשמאל (RTL),
 * ממלא את פרטי המשפחה וטבלת התאריכים/שבתות,
 * פותח הרשאת עריכה, ובמצב יולדת מסתיר את הקישור ושולח התראה למנהלת במייל.
 */
function createMealSheet(payload) {
  if (!payload || !String(payload.parentsNames || "").trim()) {
    throw new Error("נא להזין את שמות ההורים.");
  }

  const dates = Array.isArray(payload.selectedDates)
    ? Array.from(new Set(payload.selectedDates.map(String))).sort()
    : [];

  if (dates.length === 0) {
    throw new Error("נא לבחור לפחות תאריך אחד בלוח.");
  }

  const parentsNames = String(payload.parentsNames).trim();
  const babyText = String(payload.babyText || "הבן").trim();
  const shabbatMode = payload.shabbatMode === "extended" ? "extended" : "standard";
  const fillerRole = payload.fillerRole === "mother" ? "mother" : "coordinator";

  const fileName = "ארוחות ליולדת - " + parentsNames;
  const newSs = SpreadsheetApp.create(fileName);
  const newFile = DriveApp.getFileById(newSs.getId());

  // העברה לתיקיית היעד (או לאותה תיקייה של הגיליון המארח)
  try {
    let targetFolder = null;
    if (TARGET_FOLDER_ID) {
      targetFolder = DriveApp.getFolderById(TARGET_FOLDER_ID);
    } else {
      const hostSs = SpreadsheetApp.getActiveSpreadsheet();
      if (hostSs) {
        const hostFile = DriveApp.getFileById(hostSs.getId());
        const parents = hostFile.getParents();
        if (parents.hasNext()) {
          targetFolder = parents.next();
        }
      }
    }
    if (targetFolder) {
      newFile.moveTo(targetFolder);
    }
  } catch (e) {
    // ממשיכים גם אם הגיליון נשאר בתיקייה הראשית ב-Drive
  }

  if (MAKE_PUBLIC_EDITABLE) {
    newFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
  }

  const sheet = newSs.getSheets()[0];
  sheet.setName("רשימת ארוחות");
  sheet.setRightToLeft(true);

  const hebcalMap = fetchHebcalMeta_(dates[0], dates[dates.length - 1]);
  const headerEndRow = buildHeaderBlock_(sheet, payload, parentsNames, babyText);
  const tableStartRow = headerEndRow + 2;
  const rowCount = buildScheduleTable_(sheet, tableStartRow, dates, hebcalMap, shabbatMode);

  // קיצוץ עמודות ושורות עודפות כדי שייפתח נקי במובייל
  const totalCols = sheet.getMaxColumns();
  if (totalCols > 6) {
    sheet.deleteColumns(7, totalCols - 6);
  }
  const lastContentRow = tableStartRow + rowCount;
  const totalRows = sheet.getMaxRows();
  if (totalRows > lastContentRow + 3) {
    sheet.deleteRows(lastContentRow + 4, totalRows - (lastContentRow + 3));
  }

  sheet.setFrozenRows(tableStartRow);
  SpreadsheetApp.flush();

  const url = newSs.getUrl();
  const openSummary = buildOpenDatesSummary_(dates, hebcalMap);

  const whatsappGroupText =
    "מזל טוב ל" +
    parentsNames +
    (babyText ? " להולדת " + babyText : "") +
    "!\n" +
    "נשמח למבשלים ומבשלות שיפנקו את המשפחה בארוחות חמות.\n\n" +
    "הימים שנפתחו:\n" +
    openSummary +
    "\n\n" +
    "לשיבוץ בטבלה:\n" +
    url;

  const coordName = String(payload.coordinatorName || "").trim();
  const coordinatorEmail = String(payload.coordinatorEmail || "").trim();

  if (coordinatorEmail && coordinatorEmail.indexOf("@") !== -1) {
    try {
      newFile.addEditor(coordinatorEmail);
    } catch (e) {
      // ממשיכים גם אם לא ניתן להוסיף עורך (למשל כתובת לא-Google)
    }
  }

  // במצב יולדת: שולחים התראה לאחראית עם הקישור, ולא מחזירים את הקישור ליולדת
  if (fillerRole === "mother") {
    notifyCoordinatorsByEmail_(
      parentsNames,
      babyText,
      url,
      openSummary,
      whatsappGroupText,
      coordinatorEmail
    );

    const whatsappCoordinatorText =
      "היי" +
      (coordName ? " " + coordName : "") +
      ", מילאתי את השאלון לארוחות עבור " +
      parentsNames +
      (coordinatorEmail && coordinatorEmail.indexOf("@") !== -1
        ? "! הקישור לגיליון החדש נשלח אלייך למייל."
        : "! הגיליון החדש כבר מוכן ב-Drive.");

    return {
      ok: true,
      fillerRole: "mother",
      fileName: fileName,
      rowCount: rowCount,
      whatsappCoordinatorText: whatsappCoordinatorText,
    };
  }

  return {
    ok: true,
    fillerRole: "coordinator",
    url: url,
    fileName: fileName,
    rowCount: rowCount,
    whatsappGroupText: whatsappGroupText,
  };
}

function notifyCoordinatorsByEmail_(
  parentsNames,
  babyText,
  sheetUrl,
  openSummary,
  whatsappGroupText,
  coordinatorEmail
) {
  try {
    const rawList = [];
    if (coordinatorEmail && coordinatorEmail.indexOf("@") !== -1) {
      rawList.push(coordinatorEmail);
    }
    if (String(NOTIFY_EMAILS || "").trim()) {
      String(NOTIFY_EMAILS)
        .split(",")
        .forEach(function (item) {
          const clean = item.trim();
          if (clean && clean.indexOf("@") !== -1) rawList.push(clean);
        });
    }

    const unique = Array.from(new Set(rawList));
    let recipients = unique.join(",");
    if (!recipients) {
      recipients = Session.getEffectiveUser().getEmail();
    }
    if (!recipients) return;

    const subject = "טבלת ארוחות חדשה נוצרה: " + parentsNames;
    const body =
      "שלום,\n\n" +
      "היולדת מילאה את השאלון עבור " +
      parentsNames +
      (babyText ? " (" + babyText + ")" : "") +
      ".\n\n" +
      "קישור ישיר לגיליון לבדיקה ושיתוף:\n" +
      sheetUrl +
      "\n\n" +
      "ימים שנפתחו:\n" +
      openSummary +
      "\n\n" +
      "---\n" +
      "הודעה מוכנה להעתקה לקבוצת הוואטסאפ:\n\n" +
      whatsappGroupText;

    MailApp.sendEmail(recipients, subject, body);
  } catch (e) {
    // לא מכשילים את יצירת הגיליון אם שליחת המייל נכשלה
  }
}

function buildHeaderBlock_(sheet, payload, parentsNames, babyText) {
  const colWidths = [195, 150, 130, 105, 220, 175];
  for (let c = 0; c < colWidths.length; c++) {
    sheet.setColumnWidth(c + 1, colWidths[c]);
  }

  sheet.setRowHeight(1, 10);

  const headerRows = [];

  headerRows.push({
    text: "מזל טוב ל" + parentsNames + " להולדת " + babyText + "!",
    bg: "#FDF3E7",
    color: "#7C3A1F",
    size: 15,
    bold: true,
    italic: false,
    height: 38,
  });

  const householdInfo = String(payload.householdInfo || "").trim();
  if (householdInfo) {
    headerRows.push({
      text: householdInfo,
      bg: "#FAF7F2",
      color: "#2E2621",
      size: 11,
      bold: false,
      italic: false,
      height: 26,
    });
  }

  const address = String(payload.address || "").trim();
  const addressNote = String(payload.addressNote || "").trim();
  if (address || addressNote) {
    const fullAddress =
      (address ? "כתובת: " + address : "") +
      (addressNote ? (address ? " (" + addressNote + ")" : addressNote) : "");
    headerRows.push({
      text: fullAddress,
      bg: "#FAF7F2",
      color: "#2E2621",
      size: 11,
      bold: true,
      italic: false,
      height: 26,
    });
  }

  const kashrutTags = Array.isArray(payload.kashrutTags) ? payload.kashrutTags : [];
  const kashrutNotes = String(payload.kashrutNotes || "").trim();
  const kashrutLine = kashrutTags.concat(kashrutNotes ? [kashrutNotes] : []).join(", ");
  if (kashrutLine) {
    headerRows.push({
      text: "כשרות: " + kashrutLine,
      bg: "#ECF5EE",
      color: "#28593A",
      size: 11,
      bold: true,
      italic: false,
      height: 28,
    });
  }

  const foodLikes = String(payload.foodLikes || "").trim();
  const foodDislikes = String(payload.foodDislikes || "").trim();
  if (foodLikes || foodDislikes) {
    const parts = [];
    if (foodLikes) parts.push("אוהבים: " + foodLikes);
    if (foodDislikes) parts.push("ללא: " + foodDislikes);
    headerRows.push({
      text: parts.join("   |   "),
      bg: foodDislikes ? "#FDF0ED" : "#FAF7F2",
      color: foodDislikes ? "#7A271A" : "#2E2621",
      size: 11,
      bold: false,
      italic: false,
      height: 28,
    });
  }

  const mealPreference = String(payload.mealPreference || "צהריים").trim();
  const preferredHours = String(payload.preferredHours || "").trim();
  headerRows.push({
    text:
      "ישמחו לארוחות " +
      mealPreference +
      (preferredHours ? " (" + preferredHours + ")" : "") +
      ".",
    bg: "#FAF7F2",
    color: "#2E2621",
    size: 11,
    bold: false,
    italic: false,
    height: 26,
  });

  const motherLine = [payload.motherName, payload.motherPhone]
    .map(function (v) { return String(v || "").trim(); })
    .filter(Boolean)
    .join(" ");
  const partnerLine = [payload.partnerName, payload.partnerPhone]
    .map(function (v) { return String(v || "").trim(); })
    .filter(Boolean)
    .join(" ");
  const coordParts = [payload.coordinatorName, payload.coordinatorPhone]
    .map(function (v) { return String(v || "").trim(); })
    .filter(Boolean);
  const coordLine = coordParts.length > 0 ? "אחראית רשימה: " + coordParts.join(" ") : "";

  const contacts = [motherLine, partnerLine, coordLine].filter(Boolean);
  if (contacts.length > 0) {
    headerRows.push({
      text: contacts.join("   ·   "),
      bg: "#F4EFE8",
      color: "#2E2621",
      size: 10,
      bold: true,
      italic: false,
      height: 26,
    });
  }

  headerRows.push({
    text: "אנא כתבו מה אתן מכינות וזכרו להכניס תזכורת ליומן! תודה רבה לכולן",
    bg: "#FFFFFF",
    color: "#6B5E53",
    size: 10,
    bold: false,
    italic: true,
    height: 24,
  });

  for (let i = 0; i < headerRows.length; i++) {
    const r = i + 2;
    const cfg = headerRows[i];
    const range = sheet.getRange(r, 1, 1, 6);
    range.merge();
    range.setValue(cfg.text);
    range.setBackground(cfg.bg);
    range.setFontColor(cfg.color);
    range.setFontFamily("Heebo");
    range.setFontSize(cfg.size);
    range.setFontWeight(cfg.bold ? "bold" : "normal");
    range.setFontStyle(cfg.italic ? "italic" : "normal");
    range.setHorizontalAlignment("center");
    range.setVerticalAlignment("middle");
    range.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    sheet.setRowHeight(r, cfg.height);
  }

  const endRow = headerRows.length + 1;
  sheet
    .getRange(2, 1, headerRows.length, 6)
    .setBorder(true, true, true, true, false, true, "#E2DAD0", SpreadsheetApp.BorderStyle.SOLID);

  sheet.setRowHeight(endRow + 1, 12);
  return endRow;
}

function buildScheduleTable_(sheet, headerRow, dates, hebcalMap, shabbatMode) {
  const headers = [
    "תאריך ויום",
    "שם המבשל.ת",
    "טלפון המבשל.ת",
    "צהריים / ערב",
    "מה מתבשל?",
    "הערות / שבת",
  ];

  const headerRange = sheet.getRange(headerRow, 1, 1, 6);
  headerRange.setValues([headers]);
  headerRange.setBackground("#3D312A");
  headerRange.setFontColor("#FAF7F2");
  headerRange.setFontFamily("Heebo");
  headerRange.setFontSize(11);
  headerRange.setFontWeight("bold");
  headerRange.setHorizontalAlignment("center");
  headerRange.setVerticalAlignment("middle");
  sheet.setRowHeight(headerRow, 32);

  const rows = [];
  const backgrounds = [];
  const fontWeights = [];

  for (let i = 0; i < dates.length; i++) {
    const dateStr = dates[i];
    const parts = dateStr.split("-").map(Number);
    const dt = new Date(parts[0], parts[1] - 1, parts[2]);
    const dow = dt.getDay();
    const shortDate = parts[2] + "." + parts[1];
    const meta = hebcalMap[dateStr] || { parasha: "", holiday: "" };

    if (dow !== 6) {
      const dayLabel =
        WEEKDAY_NAMES_HE[dow] +
        " " +
        shortDate +
        (meta.holiday ? " · " + meta.holiday : "");
      rows.push([dayLabel, "", "", "", "", ""]);
      backgrounds.push(["#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF", "#FFFFFF"]);
      fontWeights.push(["bold", "normal", "normal", "normal", "normal", "normal"]);
    } else {
      const shabbatLabels =
        shabbatMode === "extended"
          ? [
              "ליל שבת",
              "ליל שבת",
              "יום שבת",
              "יום שבת",
              "חלות, עוגות ופינוקים",
              "חלות, עוגות ופינוקים",
              "עוד משהו לשבת...",
            ]
          : [
              "ליל שבת",
              "יום שבת",
              "חלות, עוגות ופינוקים",
              "חלות, עוגות ופינוקים",
            ];

      const shabbatTitle =
        "שבת " + shortDate + (meta.parasha ? " · " + meta.parasha : "");

      for (let j = 0; j < shabbatLabels.length; j++) {
        let colA = "";
        if (j === 0) colA = shabbatTitle;
        else if (j === 1 && meta.holiday) colA = meta.holiday;

        rows.push([colA, "", "", "", "", shabbatLabels[j]]);
        backgrounds.push(["#FDF3E7", "#FDF3E7", "#FDF3E7", "#FDF3E7", "#FDF3E7", "#FDF3E7"]);
        fontWeights.push([
          j === 0 ? "bold" : "normal",
          "normal",
          "normal",
          "normal",
          "normal",
          "bold",
        ]);
      }
    }
  }

  if (rows.length === 0) return 0;

  const dataStart = headerRow + 1;
  const dataRange = sheet.getRange(dataStart, 1, rows.length, 6);
  dataRange.setValues(rows);
  dataRange.setBackgrounds(backgrounds);
  dataRange.setFontWeights(fontWeights);
  dataRange.setFontFamily("Heebo");
  dataRange.setFontSize(11);
  dataRange.setFontColor("#2E2621");
  dataRange.setHorizontalAlignment("right");
  dataRange.setVerticalAlignment("middle");
  dataRange.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  dataRange.setBorder(
    true,
    true,
    true,
    true,
    true,
    true,
    "#D8D1C9",
    SpreadsheetApp.BorderStyle.SOLID
  );

  const phoneCol = sheet.getRange(dataStart, 3, rows.length, 1);
  phoneCol.setNumberFormat("@");
  phoneCol.setHorizontalAlignment("center");

  sheet.setRowHeights(dataStart, rows.length, 30);

  return rows.length;
}

function fetchHebcalMeta_(startDate, endDate) {
  const map = {};
  try {
    const url =
      "https://www.hebcal.com/hebcal?v=1&cfg=json&i=on&maj=on&min=on&mod=on&nx=on&s=on&lg=he-x-NoNikud" +
      "&start=" +
      encodeURIComponent(startDate) +
      "&end=" +
      encodeURIComponent(endDate);

    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return map;

    const data = JSON.parse(res.getContentText());
    const items = Array.isArray(data.items) ? data.items : [];

    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      const dateStr = String(item.date || "").slice(0, 10);
      if (!dateStr) continue;
      if (!map[dateStr]) {
        map[dateStr] = { parasha: "", holiday: "" };
      }

      if (item.category === "parashat") {
        map[dateStr].parasha = String(item.title || "").trim();
      } else if (
        item.category === "holiday" ||
        item.category === "roshchodesh"
      ) {
        if (!map[dateStr].holiday || item.category === "holiday") {
          map[dateStr].holiday = String(item.title || "").trim();
        }
      }
    }
  } catch (e) {
    // ממשיכים ביצירת הגיליון גם אם Hebcal לא זמין זמנית
  }
  return map;
}

function buildOpenDatesSummary_(dates, hebcalMap) {
  const lines = dates.slice(0, 10).map(function (dateStr) {
    const parts = dateStr.split("-").map(Number);
    const dt = new Date(parts[0], parts[1] - 1, parts[2]);
    const dow = dt.getDay();
    const shortDate = parts[2] + "." + parts[1];
    const meta = hebcalMap[dateStr] || { parasha: "", holiday: "" };
    if (dow === 6) {
      return (
        "• שבת " +
        shortDate +
        (meta.parasha ? " (" + meta.parasha + ")" : "")
      );
    }
    return "• " + WEEKDAY_NAMES_HE[dow] + " " + shortDate;
  });

  if (dates.length > 10) {
    lines.push("• ועוד " + (dates.length - 10) + " תאריכים בטבלה...");
  }
  return lines.join("\n");
}
