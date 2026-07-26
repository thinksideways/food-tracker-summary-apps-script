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
 * and update Firestore with ONLY the most recent day's data.
 *
 * Guardrails:
 * - Operates strictly on the single most recent date present in each sheet.
 * - Leaves all historical Firestore data untouched.
 * - Aborts safely if sheets are empty or corrupted.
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

  Logger.log("Starting latest-day Firestore sync from Spreadsheet ID: " + spreadsheetId);

  // 1. Sync latest day from "Daily Meals" sheet -> "meals" collection
  try {
    syncLatestDailyMeals(ss, firestore, timeZone);
  } catch (e) {
    Logger.log("Error during syncLatestDailyMeals: " + e.toString());
  }

  // 2. Sync latest day from "Daily Summary" sheet -> "summaries" collection
  try {
    syncLatestDailySummary(ss, firestore, timeZone);
  } catch (e) {
    Logger.log("Error during syncLatestDailySummary: " + e.toString());
  }

  // 3. Sync latest day from "Weigh In" sheet -> "weigh-ins" collection
  try {
    syncLatestWeighIns(ss, firestore, timeZone);
  } catch (e) {
    Logger.log("Error during syncLatestWeighIns: " + e.toString());
  }

  // 4. Sync "Rolling Metrics" sheet -> "rolling-metrics" collection (single document)
  try {
    syncRollingMetrics(ss, firestore);
  } catch (e) {
    Logger.log("Error during syncRollingMetrics: " + e.toString());
  }

  Logger.log("Latest-day Firestore sync completed successfully.");
}

/**
 * Reads "Daily Meals" sheet, identifies the most recent date, 
 * and deposits ONLY that date's meal records into "meals".
 */
function syncLatestDailyMeals(ss, firestore, timeZone) {
  const mealsSheet = ss.getSheetByName('Daily Meals');
  if (!mealsSheet) {
    Logger.log("Warning: 'Daily Meals' sheet not found. Skipping meals sync.");
    return;
  }

  const data = mealsSheet.getDataRange().getValues();
  if (!data || data.length <= 1) {
    Logger.log("No data found in 'Daily Meals' sheet. Aborting meals sync to protect Firestore.");
    return;
  }

  // Parse rows and find the latest date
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

  if (!latestDateStr || !rowsByDate[latestDateStr]) {
    Logger.log("No valid dates found in 'Daily Meals' sheet.");
    return;
  }

  const latestData = rowsByDate[latestDateStr];
  Logger.log("Most recent date in 'Daily Meals': " + latestDateStr + " (" + latestData.meals.length + " meal(s)).");

  for (let idx = 0; idx < latestData.meals.length; idx++) {
    const meal = latestData.meals[idx];
    const docId = latestDateStr + "_" + (idx + 1);

    const mealDoc = {
      date: latestData.dateObj,
      dateString: latestDateStr,
      mealDescription: meal.description,
      calories: meal.calories,
      protein: meal.protein,
      carbs: meal.carbs,
      fat: meal.fat,
      fiber: meal.fiber
    };

    firestore.createDocument("meals/" + docId, mealDoc);
  }

  Logger.log("Deposited " + latestData.meals.length + " meal(s) for " + latestDateStr + " into 'meals'.");
}

/**
 * Reads "Daily Summary" sheet, identifies the most recent date, 
 * and deposits ONLY that date's summary record into "summaries".
 */
function syncLatestDailySummary(ss, firestore, timeZone) {
  const summarySheet = ss.getSheetByName("Daily Summary");
  if (!summarySheet) {
    Logger.log("Warning: 'Daily Summary' sheet not found. Skipping summary sync.");
    return;
  }

  const data = summarySheet.getDataRange().getValues();
  if (!data || data.length <= 1) {
    Logger.log("No data found in 'Daily Summary' sheet. Aborting summary sync to protect Firestore.");
    return;
  }

  let latestDateStr = null;
  let latestSummaryRow = null;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateParsed = parseSheetDate(row[0], timeZone);
    if (!dateParsed) continue;

    const dateStr = dateParsed.dateStr;
    if (!latestDateStr || dateStr > latestDateStr) {
      latestDateStr = dateStr;
      latestSummaryRow = {
        dateObj: dateParsed.dateObj,
        dateStr: dateStr,
        jsonSummary: String(row[1] || "").trim(),
        calories: parseDouble(row[2]),
        protein: parseDouble(row[3]),
        carbs: parseDouble(row[4]),
        fat: parseDouble(row[5]),
        fiber: parseDouble(row[6])
      };
    }
  }

  if (!latestDateStr || !latestSummaryRow) {
    Logger.log("No valid dates found in 'Daily Summary' sheet.");
    return;
  }

  Logger.log("Most recent date in 'Daily Summary': " + latestDateStr);

  const summaryDoc = {
    date: latestSummaryRow.dateObj,
    dateString: latestSummaryRow.dateStr,
    jsonFoodSummary: latestSummaryRow.jsonSummary,
    calories: latestSummaryRow.calories,
    protein: latestSummaryRow.protein,
    carbs: latestSummaryRow.carbs,
    fat: latestSummaryRow.fat,
    fiber: latestSummaryRow.fiber
  };

  firestore.createDocument("summaries/" + latestSummaryRow.dateStr, summaryDoc);
  Logger.log("Deposited daily summary for " + latestSummaryRow.dateStr + " into 'summaries'.");
}

/**
 * Reads "Weigh In" sheet, identifies the most recent date, 
 * and deposits ONLY that date's weigh-in record into "weigh-ins".
 */
function syncLatestWeighIns(ss, firestore, timeZone) {
  const weighInSheet = ss.getSheetByName("Weigh In") || ss.getSheetByName("Weigh Ins");
  if (!weighInSheet) {
    Logger.log("Warning: 'Weigh In' sheet not found. Skipping weigh-in sync.");
    return;
  }

  const data = weighInSheet.getDataRange().getValues();
  if (!data || data.length <= 1) {
    Logger.log("No data found in 'Weigh In' sheet. Aborting weigh-in sync to protect Firestore.");
    return;
  }

  let latestDateStr = null;
  let latestWeighInRow = null;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateParsed = parseSheetDate(row[0], timeZone);
    if (!dateParsed) continue;

    const dateStr = dateParsed.dateStr;
    if (!latestDateStr || dateStr > latestDateStr) {
      latestDateStr = dateStr;
      latestWeighInRow = {
        dateObj: dateParsed.dateObj,
        dateStr: dateStr,
        weight: parseDouble(row[1]),
        isOfficialWeekly: parseBoolean(row[2])
      };
    }
  }

  if (!latestDateStr || !latestWeighInRow) {
    Logger.log("No valid dates found in 'Weigh In' sheet.");
    return;
  }

  Logger.log("Most recent date in 'Weigh In': " + latestDateStr);

  const weighInDoc = {
    date: latestWeighInRow.dateObj,
    dateString: latestWeighInRow.dateStr,
    weight: latestWeighInRow.weight,
    isOfficialWeekly: latestWeighInRow.isOfficialWeekly
  };

  firestore.createDocument("weigh-ins/" + latestWeighInRow.dateStr, weighInDoc);
  Logger.log("Deposited weigh-in for " + latestWeighInRow.dateStr + " into 'weigh-ins'.");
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
