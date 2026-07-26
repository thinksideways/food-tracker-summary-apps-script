/**
 * For every day in the Daily Summary sheet of the food tracker we need to ensure we already have 
 * the day's meals included as notes on the day so we can look back at a day on the Calendar app 
 * and see the food.
 */
function updateGoogleCalendar() {
  const scriptProperties = PropertiesService.getScriptProperties();
  const spreadsheetId = scriptProperties.getProperty('SPREADSHEET_ID');
  const ss = SpreadsheetApp.openById(spreadsheetId);

  const summarySheet = ss.getSheetByName("Daily Summary");
  if (!summarySheet) {
    Logger.log("Warning: 'Daily Summary' sheet not found.");
    return;
  }

  const dailyMealsSummaryData = summarySheet.getDataRange().getValues();
  const myCalendar = CalendarApp.getCalendarById(scriptProperties.getProperty('GMAIL_EMAIL_ADDRESS'));

  for (let dailyMealSummaries of dailyMealsSummaryData) {
    try {
      // Skip header row
      if (dailyMealSummaries[0] === "Date" || !dailyMealSummaries[0]) continue; 

      const targetDate = new Date(dailyMealSummaries[0]);
      if (isNaN(targetDate.getTime())) continue;

      let meals = [];
      const rawJson = String(dailyMealSummaries[1] || "").trim();

      if (rawJson) {
        try {
          meals = JSON.parse(rawJson);
        } catch (jsonErr) {
          // Fix malformed JSON values (e.g., "c":, -> "c": 0,)
          const sanitizedJson = rawJson.replace(/:\s*,/g, ': 0,').replace(/:\s*}/g, ': 0}');
          try {
            meals = JSON.parse(sanitizedJson);
          } catch (retryErr) {
            Logger.log("Warning: Could not parse JSON for date " + dailyMealSummaries[0] + ": " + jsonErr.message);
            meals = [];
          }
        }
      }

      if (!Array.isArray(meals)) {
        meals = [];
      }

      // Builds event description with calories, protein, and meal items
      let mealEventDescription = "";

      mealEventDescription += "Calories: " + (dailyMealSummaries[2] || 0) + "kcal\n";
      mealEventDescription += "Protein: " + (dailyMealSummaries[3] || 0) + "g\n";
      mealEventDescription += "Meals: \n\n";
      
      for (let meal of meals) {
        if (meal && meal.item) {
          mealEventDescription += "*" + meal.item + " \n";
        }
      }

      const startOfDay = new Date(targetDate.setHours(0, 0, 0, 0));
      const endOfDay = new Date(targetDate.setHours(23, 59, 59, 999));
      
      const existingEvents = myCalendar.getEvents(startOfDay, endOfDay, {search: 'Meals'});
      let mealEvent = existingEvents.find(e => e.getTitle() === 'Meals');
      
      const today = new Date();
      const isToday = targetDate.getDate() === today.getDate() &&
                      targetDate.getMonth() === today.getMonth() &&
                      targetDate.getFullYear() === today.getFullYear();
      
      if (!mealEvent) {
        let newMealEvent = myCalendar.createAllDayEvent('Meals', startOfDay, {
          description: mealEventDescription
        });
        newMealEvent.setColor(CalendarApp.EventColor.GRAY);
      } else if (isToday) {
        mealEvent.setDescription(mealEventDescription);
        Logger.log("Updated today's existing Meals event with latest tracking data.");
      }
    } catch (rowErr) {
      Logger.log("Error processing calendar row for date " + dailyMealSummaries[0] + ": " + rowErr.toString());
    }
  }
}