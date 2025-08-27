/**
 * A small test function to fetch the JSON for a single, specific comment thread.
 */
function testSingleCommentStatus() {
  // --- Data from your example ---
  const fileId = '15TSvC3y6eRUfTf1p6SOI7rximTy32YTO';
  const topLevelCommentId = 'AAABo20OAUk';
  
  try {
    // Fetch the full JSON package for the parent comment
    const fullTopLevelComment = Drive.Comments.get(fileId, topLevelCommentId, { fields: '*' });

    // Log the entire JSON object to the execution log
    Logger.log(`--- JSON for parent comment ${topLevelCommentId} ---`);
    Logger.log(JSON.stringify(fullTopLevelComment, null, 2));

  } catch (e) {
    Logger.log(`ERROR: Could not fetch comment. Details: ${e.toString()}`);
  }
}
/**
 * A final, accurate test to verify the update logic for a single comment.
 * This version passes the complete map of all logged comments to the target function.
 */
function testSingleCommentUpdate() {
  const fileId = '15TSv-C3y6eRUfTf1p6SOI7rximTy32YTO';
  const topLevelCommentId = 'AAABo20OAUk';
  const sheetName = '10084'; // Ensure this is the correct sheet name

  const sheet = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID).getSheetByName(sheetName);
  if (!sheet) {
    Logger.log(`ERROR: Could not find sheet named "${sheetName}".`);
    return;
  }

  // Get the complete, real map of ALL comments currently in the sheet.
  const allLoggedComments = getLoggedComments(sheet);
  
  if (!allLoggedComments[topLevelCommentId]) {
    Logger.log(`ERROR: Comment ${topLevelCommentId} was not found in the sheet.`);
    return;
  }

  Logger.log(`--- Starting Test: Found comment ${topLevelCommentId}. Now processing its file... ---`);
  
  // Call the function we want to test, providing the COMPLETE map of all logged comments.
  // This is the crucial change that makes the test accurate.
  _processFileCommentsAndLog(fileId, "Test File", "http://test.link", sheet, allLoggedComments);
  
  Logger.log("--- Test Complete. Check logs above for a 'SUCCESS: UPDATED STATUS' message. ---");
}

/**
 * A final, integrated test function. It first fetches the live comment data from the Drive API
 * and then immediately uses that data to test the update logic.
 */
function testSingleComment_FetchAndUpdate() {
  const fileId = '15TSvC3y6eRUfTf1p6SOI7rximTy32YTO';
  const sheetName = '10083'; // Ensure this is the correct sheet name

  try {
    const sheet = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID).getSheetByName(sheetName);
    if (!sheet) {
      Logger.log(`ERROR: Could not find sheet named "${sheetName}".`);
      return;
    }

    // --- Step 1: Fetch the LIVE data from Google Drive ---
    // This gets the full JSON package for all comments on the file.
    const commentsResponse = Drive.Comments.list(fileId, { fields: 'items' });
    if (!commentsResponse.items || commentsResponse.items.length === 0) {
      Logger.log("No comments found on the specified file.");
      return;
    }
    
    // Get the complete, real map of ALL comments currently logged in the sheet.
    const allLoggedComments = getLoggedComments(sheet);

    Logger.log("--- Starting Test: Processing all live comments found on the file... ---");

    // --- Step 2: Call the real function to process the live comments ---
    // This will now perfectly simulate what the main scraper does.
    _processFileCommentsAndLog(fileId, "Test File", "http://test.link", sheet, allLoggedComments);
    
    Logger.log("--- Test Complete. Check logs above for 'UPDATED STATUS' messages. ---");

  } catch (e) {
    Logger.log(`An unexpected error occurred during the test: ${e.toString()}`);
  }
}