// Function to refresh the "Conversation View" sheet by sorting data from the main log sheet.
// UPDATED: Now sorts threads chronologically based on their original start timestamp.

function refreshConversationView(mainLogSheetName, conversationViewSheetName) {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var mainLogSheet = spreadsheet.getSheetByName(mainLogSheetName);
  var conversationSheet = spreadsheet.getSheetByName(conversationViewSheetName);

  if (!mainLogSheet) {
    Logger.log('ERROR: Main log sheet "' + mainLogSheetName + '" not found. Skipping this view.');
    return; 
  }
  if (!conversationSheet) {
    Logger.log('ERROR: Conversation view sheet "' + conversationViewSheetName + '" not found. Skipping this view.');
    return; 
  }

  Logger.log('Refreshing "' + conversationViewSheetName + '" from "' + mainLogSheetName + '".');

  var dataRange = mainLogSheet.getDataRange();
  var values = dataRange.getValues();

  if (values.length <= 1) { // Only headers or no data
    Logger.log('No data found in "' + mainLogSheetName + '" to sort. Clearing view sheet.');
    conversationSheet.getRange(2, 1, conversationSheet.getMaxRows() - 1, conversationSheet.getMaxColumns()).clearContent();
    return;
  }

  var headers = values[0];
  var data = values.slice(1); // All rows except the header

  // --- Step 1: Create a map of Thread ID to Thread Start Timestamp ---
  var threadStartTimestamps = {}; // Map: Thread ID -> Date object of its start time
  // Iterate once to populate this map
  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var timestamp = new Date(row[0]); // Timestamp (Column A, index 0)
    var commentId = row[6];          // Comment ID (Column G, index 6)
    var threadId = row[9];           // Thread ID (Column J, index 9)

    // The Thread ID is the comment ID of the *top-level* comment.
    // So, when we encounter a row whose Comment ID is also its Thread ID, that's the start of the thread.
    // Or, if the Thread ID is not yet in our map, its timestamp is the earliest we've seen for that thread.
    if (commentId === threadId && (!threadStartTimestamps[threadId] || timestamp < threadStartTimestamps[threadId])) {
        threadStartTimestamps[threadId] = timestamp;
    }
  }

  // --- Step 2: Sort the data in memory using the new "Thread Start Timestamp" ---
  // Column indices (0-based) for the main log sheet (A:J)
  // Timestamp: 0 (A)
  // File Name: 1 (B)
  // Parent Comment ID: 7 (H)
  // Thread ID: 9 (J)
  
  data.sort(function(row1, row2) {
    var fileName1 = row1[1] || ''; 
    var fileName2 = row2[1] || '';
    var threadId1 = row1[9] || ''; 
    var threadId2 = row2[9] || '';
    var parentId1 = row1[7] || ''; 
    var parentId2 = row2[7] || '';
    var timestamp1 = new Date(row1[0]); // Current row's timestamp
    var timestamp2 = new Date(row2[0]);

    // Lookup the Thread Start Timestamp for each row's thread
    var threadStartTime1 = threadStartTimestamps[threadId1] || new Date(0); // Default to epoch if not found (shouldn't happen)
    var threadStartTime2 = threadStartTimestamps[threadId2] || new Date(0);

    // Primary sort: By File Name
    if (fileName1 < fileName2) return -1;
    if (fileName1 > fileName2) return 1;

    // Secondary sort: By Thread Start Timestamp (THIS IS THE KEY CHANGE)
    // This groups threads chronologically based on when they began.
    if (threadStartTime1 < threadStartTime2) return -1;
    if (threadStartTime1 > threadStartTime2) return 1;

    // Tertiary sort: By Parent Comment ID
    // This places the top-level comment (Parent ID empty) before its replies within the thread.
    if (parentId1 === '' && parentId2 !== '') return -1; 
    if (parentId1 !== '' && parentId2 === '') return 1;
    if (parentId1 < parentId2) return -1; 
    if (parentId1 > parentId2) return 1;

    // Final sort: By Timestamp (chronologically within each parent/thread group)
    if (timestamp1 < timestamp2) return -1;
    if (timestamp1 > timestamp2) return 1;

    return 0; 
  });

  // --- Prepare sorted data for pasting to conversation sheet ---
  // Clear existing data in conversation sheet (keep headers)
  conversationSheet.getRange(2, 1, conversationSheet.getMaxRows() - 1, conversationSheet.getMaxColumns()).clearContent();

  // Write sorted data (including headers). Headers are taken from source so they are always current.
  var sortedDataWithHeaders = [headers].concat(data);

  var targetRange = conversationSheet.getRange(1, 1, sortedDataWithHeaders.length, sortedDataWithHeaders[0].length);
  targetRange.setValues(sortedDataWithHeaders);

  Logger.log('Successfully refreshed "' + conversationViewSheetName + '".');
}


// --- Main Function to Refresh ALL Conversation Views ---
// This function is called from the custom menu item in the spreadsheet.
// No changes needed here, as it calls refreshConversationView().
function refreshAllConversationViews() {
  var ui = SpreadsheetApp.getUi();
  var totalViewsRefreshed = 0;
  var errorsEncountered = 0;

  // IMPORTANT: CONFIGURE YOUR SHEET PAIRS HERE
  var sheetPairs = [
    ['10083', '10083 Conversation View'], 
    ['10084', '10084 Conversation View'], 
    ['10085', '10085 Conversation View'],
  ];

  for (var i = 0; i < sheetPairs.length; i++) {
    var mainLogSheet = sheetPairs[i][0];
    var conversationViewSheet = sheetPairs[i][1];
    try {
      refreshConversationView(mainLogSheet, conversationViewSheet);
      totalViewsRefreshed++;
    } catch (e) {
      Logger.log('ERROR: Failed to refresh view for "' + mainLogSheet + '" / "' + conversationViewSheet + '". Error: ' + e.toString());
      errorsEncountered++;
    }
  }

  var message = 'Finished refreshing all conversation views. ' + totalViewsRefreshed + ' views updated.';
  if (errorsEncountered > 0) {
    message += ' (' + errorsEncountered + ' views encountered errors. Check logs for details.)';
  }
  Logger.log(message);
  ui.alert('Refresh Complete', message, ui.ButtonSet.OK);
}

// Helper function to create a custom menu item in the spreadsheet
// This function needs to be run once manually after pasting the script
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Conversation Tools')
      .addItem('Refresh All Views', 'refreshAllConversationViews') 
      .addToUi();
}

/**
 * Runs the organization script for a specific project and then fetches 
 * the updated open threads for the UI.
 * This is the new function that the UI's "Refresh" button will call.
 * * @param {string} conversationViewSheetName The name of the sheet to refresh, 
 * e.g., "10083 Conversation View".
 */
function refreshAndGetOpenThreads(conversationViewSheetName) {
  // --- Step 1: Determine the main log sheet name from the conversation view name ---
  // This assumes your main log sheets are named "10083", "10084", etc.
  const mainLogSheetName = conversationViewSheetName.split(' ')[0]; // Extracts "10083"

  // --- Step 2: Call your existing organization script with the correct arguments ---
  Logger.log(`UI Refresh: Calling refreshConversationView for main log "${mainLogSheetName}" and view "${conversationViewSheetName}".`);
  refreshConversationView(mainLogSheetName, conversationViewSheetName);
  
  // --- Step 3: Now that the view is updated, get the fresh data and return it ---
  return getOpenThreads(conversationViewSheetName);
}