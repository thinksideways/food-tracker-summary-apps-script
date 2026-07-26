/**
 * Main nightly runner function.
 * Sequentially executes Firestore sync and Google Calendar updates.
 */
function main() {
  try {
    propogateFirestore();
  } catch (e) {
    Logger.log("Error in propogateFirestore: " + e.toString());
  }

  try {
    updateGoogleCalendar();
  } catch (e) {
    Logger.log("Error in updateGoogleCalendar: " + e.toString());
  }
}