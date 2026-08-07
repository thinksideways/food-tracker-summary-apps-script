/**
 * Returns an instance of the Firestore database using credentials stored in Script Properties.
 * Required Script Properties:
 *   - FIREBASE_CLIENT_EMAIL
 *   - FIREBASE_PRIVATE_KEY
 *   - FIREBASE_PROJECT_ID
 */
function getFirestoreInstance() {
  const props = PropertiesService.getScriptProperties();
  const email = props.getProperty('FIREBASE_CLIENT_EMAIL');
  const key = props.getProperty('FIREBASE_PRIVATE_KEY');
  const projectId = props.getProperty('FIREBASE_PROJECT_ID');

  if (!email || !key || !projectId) {
    throw new Error("Missing Firebase credentials in Script Properties (FIREBASE_CLIENT_EMAIL, FIREBASE_PRIVATE_KEY, FIREBASE_PROJECT_ID).");
  }

  // Handle escaped newlines in private keys
  const formattedKey = key.replace(/\\n/g, '\n');

  return FirestoreApp.getFirestore(email, formattedKey, projectId);
}

/**
 * Main function to read food tracking data from Google Sheets (READ ONLY) 
 * and sync missing or updated records to Firestore.
 *
 * Smart Propagation Logic:
 * - Checks existing document dates in Firestore.
 * - Detects and backfills any dates present in Google Sheets that are missing in Firestore.
 * - Always updates the latest date (today's data) to capture newly added items.
 * - NEVER writes to Google Sheets (Sheets is 100% read-only).
 */
function propogateFirestore() {
  const scriptProperties = PropertiesService.getScriptProperties();
  const spreadsheetId = scriptProperties.getProperty('SPREADSHEET_ID');
  
  if (!spreadsheetId) {
    Logger.log("Error: SPREADSHEET_ID script property is missing.");
    return;
  }

  let firestore, ss, timeZone;
  try {
    firestore = getFirestoreInstance();
    ss = SpreadsheetApp.openById(spreadsheetId);
    timeZone = ss.getSpreadsheetTimeZone() || "UTC";
  } catch (e) {
    Logger.log("Error initializing Spreadsheet or Firestore instance: " + e.toString());
    return;
  }

  Logger.log("Starting smart Firestore propagation from Spreadsheet ID: " + spreadsheetId);

  // 1. Sync missing & latest days from "Daily Meals" sheet -> "meals" collection
  try {
    syncDailyMeals(ss, firestore, timeZone);
  } catch (e) {
    Logger.log("Error during syncDailyMeals: " + e.toString());
  }

  // 2. Sync missing & latest days from "Daily Summary" sheet -> "summaries" collection
  try {
    syncDailySummary(ss, firestore, timeZone);
  } catch (e) {
    Logger.log("Error during syncDailySummary: " + e.toString());
  }

  // 3. Sync missing & latest days from "Weigh In" sheet -> "weigh-ins" collection
  try {
    syncWeighIns(ss, firestore, timeZone);
  } catch (e) {
    Logger.log("Error during syncWeighIns: " + e.toString());
  }

  // 4. Sync "Rolling Metrics" sheet -> "rolling-metrics" collection (single document)
  try {
    syncRollingMetrics(ss, firestore);
  } catch (e) {
    Logger.log("Error during syncRollingMetrics: " + e.toString());
  }

  Logger.log("Smart Firestore propagation completed successfully.");
}

/**
 * Helper to fetch existing document dates from a Firestore collection.
 */
function getFirestoreExistingDates(firestore, collectionName, isMealCollection) {
  const existingDates = new Set();
  try {
    const docs = firestore.getDocuments(collectionName) || [];
    docs.forEach(doc => {
      let docId = doc.name ? doc.name.split('/').pop() : "";
      if (!docId) return;

      if (isMealCollection) {
        // Meals document ID format: YYYY-MM-DD_1
        const parts = docId.split('_');
        if (parts[0]) existingDates.add(parts[0]);
      } else {
        // Summaries / Weigh-ins document ID format: YYYY-MM-DD
        existingDates.add(docId);
      }
    });
  } catch (e) {
    Logger.log(`Warning: Failed to fetch existing Firestore dates for ${collectionName}: ${e.toString()}`);
  }
  return existingDates;
}

/**
 * Reads "Daily Meals" sheet (READ ONLY), compares dates with Firestore,
 * and deposits all missing dates + the latest date into "meals".
 */
function syncDailyMeals(ss, firestore, timeZone) {
  const mealsSheet = ss.getSheetByName('Daily Meals');
  if (!mealsSheet) {
    Logger.log("Warning: 'Daily Meals' sheet not found. Skipping meals sync.");
    return;
  }

  const data = mealsSheet.getDataRange().getValues();
  if (!data || data.length <= 1) {
    Logger.log("No data found in 'Daily Meals' sheet. Aborting meals sync.");
    return;
  }

  const rowsByDate = {};
  let latestDateStr = null;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateParsed = parseSheetDate(row[0], timeZone);
    if (!dateParsed) continue;

    const description = String(row[1] || "").trim();
    if (!description) continue;

    const dateStr = dateParsed.dateStr;
    if (!rowsByDate[dateStr]) {
      rowsByDate[dateStr] = {
        dateObj: dateParsed.dateObj,
        dateStr: dateStr,
        meals: []
      };
    }

    rowsByDate[dateStr].meals.push({
      description: description,
      calories: parseDouble(row[2]),
      protein: parseDouble(row[3]),
      carbs: parseDouble(row[4]),
      fat: parseDouble(row[5]),
      fiber: parseDouble(row[6])
    });

    if (!latestDateStr || dateStr > latestDateStr) {
      latestDateStr = dateStr;
    }
  }

  if (!latestDateStr) {
    Logger.log("No valid dates found in 'Daily Meals' sheet.");
    return;
  }

  const existingDates = getFirestoreExistingDates(firestore, 'meals', true);
  const targetDates = Object.keys(rowsByDate).filter(d => !existingDates.has(d) || d === latestDateStr).sort();

  Logger.log(`'Daily Meals' sync target dates (${targetDates.length}): [${targetDates.join(', ')}]`);

  for (const dateStr of targetDates) {
    const dateData = rowsByDate[dateStr];
    for (let idx = 0; idx < dateData.meals.length; idx++) {
      const meal = dateData.meals[idx];
      const docId = dateStr + "_" + (idx + 1);

      const mealDoc = {
        date: dateData.dateObj,
        dateString: dateStr,
        mealDescription: meal.description,
        calories: meal.calories,
        protein: meal.protein,
        carbs: meal.carbs,
        fat: meal.fat,
        fiber: meal.fiber
      };

      firestore.createDocument("meals/" + docId, mealDoc);
    }
    Logger.log(`Deposited ${dateData.meals.length} meal(s) for ${dateStr} into 'meals'.`);
  }
}

/**
 * Reads "Daily Summary" sheet (READ ONLY), compares dates with Firestore,
 * and deposits all missing dates + the latest date into "summaries".
 */
function syncDailySummary(ss, firestore, timeZone) {
  const summarySheet = ss.getSheetByName("Daily Summary");
  if (!summarySheet) {
    Logger.log("Warning: 'Daily Summary' sheet not found. Skipping summary sync.");
    return;
  }

  const data = summarySheet.getDataRange().getValues();
  if (!data || data.length <= 1) {
    Logger.log("No data found in 'Daily Summary' sheet. Aborting summary sync.");
    return;
  }

  const rowsByDate = {};
  let latestDateStr = null;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateParsed = parseSheetDate(row[0], timeZone);
    if (!dateParsed) continue;

    const dateStr = dateParsed.dateStr;
    rowsByDate[dateStr] = {
      dateObj: dateParsed.dateObj,
      dateStr: dateStr,
      jsonSummary: String(row[1] || "").trim(),
      calories: parseDouble(row[2]),
      protein: parseDouble(row[3]),
      carbs: parseDouble(row[4]),
      fat: parseDouble(row[5]),
      fiber: parseDouble(row[6])
    };

    if (!latestDateStr || dateStr > latestDateStr) {
      latestDateStr = dateStr;
    }
  }

  if (!latestDateStr) {
    Logger.log("No valid dates found in 'Daily Summary' sheet.");
    return;
  }

  const existingDates = getFirestoreExistingDates(firestore, 'summaries', false);
  const targetDates = Object.keys(rowsByDate).filter(d => !existingDates.has(d) || d === latestDateStr).sort();

  Logger.log(`'Daily Summary' sync target dates (${targetDates.length}): [${targetDates.join(', ')}]`);

  for (const dateStr of targetDates) {
    const summaryRow = rowsByDate[dateStr];
    const summaryDoc = {
      date: summaryRow.dateObj,
      dateString: summaryRow.dateStr,
      jsonFoodSummary: summaryRow.jsonSummary,
      calories: summaryRow.calories,
      protein: summaryRow.protein,
      carbs: summaryRow.carbs,
      fat: summaryRow.fat,
      fiber: summaryRow.fiber
    };

    firestore.createDocument("summaries/" + dateStr, summaryDoc);
    Logger.log(`Deposited summary for ${dateStr} into 'summaries'.`);
  }
}

/**
 * Reads "Weigh In" sheet (READ ONLY), compares dates with Firestore,
 * and deposits all missing dates + the latest date into "weigh-ins".
 */
function syncWeighIns(ss, firestore, timeZone) {
  const weighInSheet = ss.getSheetByName("Weigh In") || ss.getSheetByName("Weigh Ins");
  if (!weighInSheet) {
    Logger.log("Warning: 'Weigh In' sheet not found. Skipping weigh-in sync.");
    return;
  }

  const data = weighInSheet.getDataRange().getValues();
  if (!data || data.length <= 1) {
    Logger.log("No data found in 'Weigh In' sheet. Aborting weigh-in sync.");
    return;
  }

  const rowsByDate = {};
  let latestDateStr = null;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateParsed = parseSheetDate(row[0], timeZone);
    if (!dateParsed) continue;

    const dateStr = dateParsed.dateStr;
    rowsByDate[dateStr] = {
      dateObj: dateParsed.dateObj,
      dateStr: dateStr,
      weight: parseDouble(row[1]),
      isOfficialWeekly: parseBoolean(row[2])
    };

    if (!latestDateStr || dateStr > latestDateStr) {
      latestDateStr = dateStr;
    }
  }

  if (!latestDateStr) {
    Logger.log("No valid dates found in 'Weigh In' sheet.");
    return;
  }

  const existingDates = getFirestoreExistingDates(firestore, 'weigh-ins', false);
  const targetDates = Object.keys(rowsByDate).filter(d => !existingDates.has(d) || d === latestDateStr).sort();

  Logger.log(`'Weigh In' sync target dates (${targetDates.length}): [${targetDates.join(', ')}]`);

  for (const dateStr of targetDates) {
    const weighInRow = rowsByDate[dateStr];
    const weighInDoc = {
      date: weighInRow.dateObj,
      dateString: weighInRow.dateStr,
      weight: weighInRow.weight,
      isOfficialWeekly: weighInRow.isOfficialWeekly
    };

    firestore.createDocument("weigh-ins/" + dateStr, weighInDoc);
    Logger.log(`Deposited weigh-in for ${dateStr} into 'weigh-ins'.`);
  }
}

/**
 * Reads "Rolling Metrics" sheet and updates the single document in "rolling-metrics".
 */
function syncRollingMetrics(ss, firestore) {
  const rollingMetricsSheet = ss.getSheetByName("Rolling Metrics");
  if (!rollingMetricsSheet) {
    Logger.log("Warning: 'Rolling Metrics' sheet not found.");
    return;
  }

  const data = rollingMetricsSheet.getDataRange().getValues();
  if (!data || data.length <= 1) {
    Logger.log("No data found in 'Rolling Metrics' sheet.");
    return;
  }

  const metricsList = [];
  const metricsMap = {};

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row || !row[0]) continue;

    const label = String(row[0]).trim();
    if (!label) continue;

    const calories = parseDouble(row[1]);
    const protein = parseDouble(row[2]);
    const carbs = parseDouble(row[3]);

    const metricObj = {
      period: label,
      calories: calories,
      protein: protein,
      carbs: carbs
    };

    metricsList.push(metricObj);

    const key = label.toLowerCase().replace(/\s+/g, '_');
    metricsMap[key] = metricObj;
  }

  const rollingDoc = {
    lastUpdated: new Date(),
    metrics: metricsList,
    averages: metricsMap
  };

  firestore.createDocument("rolling-metrics/latest", rollingDoc);
  Logger.log("Updated single 'rolling-metrics' document ('rolling-metrics/latest').");
}

/**
 * Helper to parse a date cell into a midnight Date object and YYYY-MM-DD string.
 */
function parseSheetDate(dateVal, timeZone) {
  if (!dateVal) return null;

  let d = null;

  if (dateVal instanceof Date) {
    d = dateVal;
  } else {
    const str = String(dateVal).trim();
    if (!str) return null;

    const mmddyyyy = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (mmddyyyy) {
      const month = parseInt(mmddyyyy[1], 10) - 1;
      const day = parseInt(mmddyyyy[2], 10);
      const year = parseInt(mmddyyyy[3], 10);
      d = new Date(year, month, day, 0, 0, 0, 0);
    } else {
      d = new Date(str);
    }
  }

  if (!d || isNaN(d.getTime())) return null;

  const formattedDateStr = Utilities.formatDate(d, timeZone || "UTC", "yyyy-MM-dd");
  const parts = formattedDateStr.split('-');
  const midnightDate = new Date(Date.UTC(
    parseInt(parts[0], 10),
    parseInt(parts[1], 10) - 1,
    parseInt(parts[2], 10),
    0, 0, 0, 0
  ));

  return {
    dateObj: midnightDate,
    dateStr: formattedDateStr
  };
}

/**
 * Helper to convert cell values to Double numbers safely.
 */
function parseDouble(val) {
  if (val === null || val === undefined || val === '') return 0.0;
  const num = Number(val);
  return isNaN(num) ? 0.0 : num;
}

/**
 * Helper to convert cell values to Boolean safely.
 */
function parseBoolean(val) {
  if (typeof val === 'boolean') return val;
  if (typeof val === 'number') return val !== 0;
  if (typeof val === 'string') {
    const clean = val.trim().toUpperCase();
    return clean === 'TRUE' || clean === 'YES' || clean === '1';
  }
  return false;
}

/**
 * Standalone diagnostic function to compare dates in Google Sheets vs Firestore.
 * Logs any discrepancies where dates exist in Sheets but are missing in Firestore (or vice-versa).
 * Does NOT modify Firestore or Spreadsheet data.
 */
function auditSyncStatus() {
  const scriptProperties = PropertiesService.getScriptProperties();
  const spreadsheetId = scriptProperties.getProperty('SPREADSHEET_ID');

  if (!spreadsheetId) {
    Logger.log("Error: SPREADSHEET_ID script property is missing.");
    return;
  }

  let firestore, ss, timeZone;
  try {
    firestore = getFirestoreInstance();
    ss = SpreadsheetApp.openById(spreadsheetId);
    timeZone = ss.getSpreadsheetTimeZone() || "UTC";
  } catch (e) {
    Logger.log("Error initializing Spreadsheet or Firestore instance for audit: " + e.toString());
    return;
  }

  Logger.log("==========================================");
  Logger.log("STARTING FIRESTORE VS SHEETS SYNC AUDIT");
  Logger.log("==========================================");

  auditCollection(ss, firestore, timeZone, {
    sheetName: 'Daily Meals',
    collectionName: 'meals',
    isMealCollection: true
  });

  auditCollection(ss, firestore, timeZone, {
    sheetName: 'Daily Summary',
    collectionName: 'summaries',
    isMealCollection: false
  });

  auditCollection(ss, firestore, timeZone, {
    sheetName: 'Weigh In',
    collectionName: 'weigh-ins',
    isMealCollection: false,
    altSheetName: 'Weigh Ins'
  });

  Logger.log("==========================================");
  Logger.log("AUDIT COMPLETE");
  Logger.log("==========================================");
}

/**
 * Helper to audit a single sheet vs collection.
 */
function auditCollection(ss, firestore, timeZone, config) {
  const sheetName = config.sheetName;
  const collectionName = config.collectionName;

  let sheet = ss.getSheetByName(sheetName);
  if (!sheet && config.altSheetName) {
    sheet = ss.getSheetByName(config.altSheetName);
  }

  if (!sheet) {
    Logger.log(`[AUDIT] Sheet '${sheetName}' not found. Skipping.`);
    return;
  }

  // 1. Get dates from Sheet
  const data = sheet.getDataRange().getValues();
  const sheetDatesSet = new Set();

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateParsed = parseSheetDate(row[0], timeZone);
    if (!dateParsed) continue;
    sheetDatesSet.add(dateParsed.dateStr);
  }

  const sheetDates = Array.from(sheetDatesSet).sort();
  const latestSheetDate = sheetDates.length > 0 ? sheetDates[sheetDates.length - 1] : "N/A";

  // 2. Get dates from Firestore
  const firestoreDatesSet = new Set();
  try {
    const docs = firestore.getDocuments(collectionName) || [];
    docs.forEach(doc => {
      let docId = doc.name ? doc.name.split('/').pop() : "";
      if (!docId) return;

      if (config.isMealCollection) {
        // Doc ID format for meals: YYYY-MM-DD_1
        const parts = docId.split('_');
        if (parts[0]) firestoreDatesSet.add(parts[0]);
      } else {
        // Doc ID format for summaries / weigh-ins: YYYY-MM-DD
        firestoreDatesSet.add(docId);
      }
    });
  } catch (e) {
    Logger.log(`[AUDIT] Error fetching Firestore collection '${collectionName}': ${e.toString()}`);
  }

  const firestoreDates = Array.from(firestoreDatesSet).sort();
  const latestFirestoreDate = firestoreDates.length > 0 ? firestoreDates[firestoreDates.length - 1] : "N/A";

  // 3. Compare sets
  const missingInFirestore = sheetDates.filter(d => !firestoreDatesSet.has(d));
  const missingInSheet = firestoreDates.filter(d => !sheetDatesSet.has(d));

  Logger.log(`\n--- [${sheetName} -> ${collectionName}] ---`);
  Logger.log(`Sheet: ${sheetDates.length} unique date(s) | Latest date: ${latestSheetDate}`);
  Logger.log(`Firestore: ${firestoreDates.length} unique date(s) | Latest date: ${latestFirestoreDate}`);

  if (missingInFirestore.length > 0) {
    Logger.log(`⚠️ DISCREPANCY: ${missingInFirestore.length} date(s) in Sheet missing from Firestore:`);
    Logger.log(`   Missing dates: [${missingInFirestore.join(', ')}]`);
  } else {
    Logger.log(`✅ All ${sheetDates.length} sheet date(s) exist in Firestore.`);
  }

  if (missingInSheet.length > 0) {
    Logger.log(`ℹ️ NOTE: ${missingInSheet.length} date(s) in Firestore not in Sheet: [${missingInSheet.join(', ')}]`);
  }
}

