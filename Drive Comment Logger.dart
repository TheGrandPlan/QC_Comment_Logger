// This script logs Google Drive comments from MULTIPLE specified project folders and their subfolders
// to corresponding Google Sheet tabs within a single master spreadsheet.
// It uses granular, project-specific checkpointing for robust resumption after timeouts.
// Retrieves ALL available comment data, handles replies, and logs Thread IDs.

// --- Global Constants (DO NOT CHANGE THESE) ---
var SCRIPT_PROPERTIES = PropertiesService.getScriptProperties();
var CURRENT_FOLDER_ID = null;
var CURRENT_CHILD_ID = null;

const categories = [
    "Paint & Finish", "Window", "Electrical", "Plumbing", "Drywall & Paint",
    "Exterior Siding & Cladding", "Flooring", "Cabinetry", "Measurements & Alignment",
    "Scheduling & Logistics", "HVAC", "Foundation", "Process", "Doors & Trim", "Waterproofing", "Roofing",
    "Framing", "Engineering", "Architectural", "Permitting", "Crane Ops", "Tile", "Countertops", "Insulation" 
  ];

// --- Master Spreadsheet ID (IMPORTANT: CONFIGURE THIS ONCE) ---
// This is the ID of the SINGLE Google Spreadsheet that contains ALL your project log sheets (e.g., 10083, 10084, 10085).
var MASTER_SPREADSHEET_ID = '1XGNJvF41tWELzNfqse9S5N4FjoagYlvH2Nsr8V4itHI'; // <-- REPLACE THIS WITH YOUR SPREADSHEET ID
// ----------------------------------------------------------------

function simpleTest(text) {
  Logger.log("simpleTest was called with: " + text);
  return "It worked! The backend received: " + text;
}

/**
 * Main function to initiate and continue the Drive scan.
 * Now includes self-triggering logic to handle timeouts gracefully.
 */
function logDriveCommentsToSpreadsheetAutomated() {
  try {
    var overallStats = []; // Array to hold stats for each project

    // --- PROJECT CONFIGURATIONS (IMPORTANT: CONFIGURE THIS FOR ALL YOUR PROJECTS) ---
    var projectConfigs = [{
      projectName: 'Project 10083',
      topLevelFolderId: '1a1Wo8xf_PPqgdasZss6o1HiCXSTinvZN',
      sheetName: '10083'
    }, {
      projectName: 'Project 10084',
      topLevelFolderId: '1oV_y43JkZoDhhp8oh6ohQ2HXeIPngFOc',
      sheetName: '10084'
    }, {
      projectName: 'Project 10085',
      topLevelFolderId: '1e8-IRf7Yw02l6RUg2s8I1y_hGW_tH05P',
      sheetName: '10085'
    }];
    // --------------------------------------------------------------------------------

    updateScanProgress('Starting or continuing automated scan for all configured projects...');

    var projectsWithErrors = 0; // Moved this up to be accessible in the final block

    for (var i = 0; i < projectConfigs.length; i++) {
      var config = projectConfigs[i];
      var projectStat = {
        name: config.projectName,
        status: 'Not Processed',
        files: 0
      };

      // Announce which project is starting
      updateScanProgress(`Processing Project: ${config.projectName}...`);

      try {
        var filesProcessed = _processCommentsForSingleProject(config.projectName, config.topLevelFolderId, config.sheetName);
        projectStat.status = 'Success';
        projectStat.files = filesProcessed;
        updateScanProgress(`Successfully processed ${config.projectName}.`);
      } catch (e) {
        updateScanProgress(`FATAL ERROR processing ${config.projectName}. Error: ${e.message}`);
        projectStat.status = 'Error: ' + e.message;
        projectsWithErrors++; // Increment error count here
      }
      overallStats.push(projectStat);
    }

    // --- Build Detailed Final Report ---
    var summaryLines = ['--- SCRIPT EXECUTION SUMMARY ---'];
    var totalProjectsProcessed = 0;

    for (var j = 0; j < overallStats.length; j++) {
      var stat = overallStats[j];
      summaryLines.push(
        `Project: ${stat.name} | Status: ${stat.status} | Files Scanned: ${stat.files}`
      );
      if (stat.status === 'Success') {
        totalProjectsProcessed++;
      }
    }
    summaryLines.push('----------------------------------');
    var completionMessage = `Finished scanning all configured projects. ${totalProjectsProcessed} projects updated.`;
    if (projectsWithErrors > 0) {
      completionMessage += ` (${projectsWithErrors} projects encountered errors.)`;
    }
    summaryLines.push(completionMessage);

    var finalReport = summaryLines.join('\n');
    updateScanProgress(finalReport);

    // --- SUCCESS: If we reach this point, the scan is complete ---
    deleteTrigger(); // Clean up any continuation triggers
    Logger.log("Full scan completed successfully. Continuation trigger removed.");

  } catch (e) {
    if (e.message.indexOf("Exceeded maximum execution time") !== -1) {
      // --- TIMEOUT ERROR: Create a trigger to continue ---
      createContinuationTrigger();
    } else {
      // --- UNEXPECTED ERROR: Log it and stop ---
      updateScanProgress(`Scan failed with an unexpected error: ${e.message}`);
      Logger.log(e.stack);
    }
  }
}

/**
 * Helper function to scan and log comments for a single project configuration.
 * This function contains the core recursive scanning logic.
 *
 * @param {string} projectName The descriptive name of the current project.
 * @param {string} topLevelFolderId The Drive folder ID for this project.
 * @param {string} sheetName The name of the Google Sheet tab for this project's log.
 * @returns {number} The total number of files processed for this project.
 */
function _processCommentsForSingleProject(projectName, topLevelFolderId, sheetName) {
  var ss = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
  var sheet = ss.getSheetByName(sheetName);

  // Define the exact headers expected in the spreadsheet
  var headers = ['Timestamp', 'File Name', 'Commenter', 'Comment', 'File Link', 'Comment Link', 'Comment ID', 'Parent Comment ID', 'Status', 'Thread ID', 'Category'];

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(headers);
    SpreadsheetApp.flush();
    Logger.log('INFO: Created new sheet: ' + sheetName + ' for ' + projectName);
  } else {
    var existingHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (existingHeaders.length < headers.length || existingHeaders[headers.indexOf('Comment ID')] !== 'Comment ID' || existingHeaders[headers.indexOf('Parent Comment ID')] !== 'Parent Comment ID' || existingHeaders[headers.indexOf('Status')] !== 'Status' || existingHeaders[headers.indexOf('Thread ID')] !== 'Thread ID') {
      Logger.log('WARNING: Headers for sheet "' + sheetName + '" are incomplete or do not match expected. Please ensure the first row matches: ' + JSON.stringify(headers));
    }
  }

  // --- Project-Specific Checkpoint Keys ---
  var projectFolderCheckpointKey = 'lastProcessedFolderId_' + projectName.replace(/\s/g, '_'); // Replace spaces for key name
  var projectChildCheckpointKey = 'lastProcessedChildId_' + projectName.replace(/\s/g, '_');

  var loggedComments = getLoggedComments(sheet);
  Logger.log('Retrieved ' + Object.keys(loggedComments).length + ' previously logged comments for ' + projectName + ' from sheet: ' + sheetName);

  var checkpointFolderId = SCRIPT_PROPERTIES.getProperty(projectFolderCheckpointKey);
  var checkpointChildId = SCRIPT_PROPERTIES.getProperty(projectChildCheckpointKey);

  // Clear checkpoints for this project at the start of its run.
  Logger.log("Clearing previous checkpoints for " + projectName + " to prepare for this run's state management.");
  SCRIPT_PROPERTIES.deleteProperty(projectFolderCheckpointKey);
  SCRIPT_PROPERTIES.deleteProperty(projectChildCheckpointKey);

  Logger.log('Starting scan for ' + projectName + ' folder ID: ' + topLevelFolderId + (checkpointFolderId ? ' (will resume from prior state: ' + checkpointFolderId + '/' + (checkpointChildId || 'START_OF_FOLDER') + ')' : ' (new scan)'));

  var totalFilesProcessed = 0;
  try {
    totalFilesProcessed = _processFolderAndLogCommentsRecursive(topLevelFolderId, sheet, loggedComments, checkpointFolderId, checkpointChildId, projectFolderCheckpointKey, projectChildCheckpointKey);

    // If execution reaches here, it means this project's scan completed successfully without interruptions
    Logger.log(projectName + ": Full scan completed. Checkpoints are already cleared.");

  } catch (e) {
    Logger.log(projectName + ': Script interrupted by error. Checkpoint saved. Error: ' + e.toString());
    // The checkpoint would have been set granularly just before the error/throw, so no need to set again here.
    throw e; // Re-throw to signal error to the main loop (logDriveCommentsToSpreadsheetAutomated)
  }
  Logger.log('Finished scanning for ' + projectName + '. Total files processed: ' + totalFilesProcessed);
  return totalFilesProcessed; // Return the count to the main function
}

/**
 * Recursively processes a folder to find files and subfolders,
 * then processes comments for files found. Includes granular, project-specific checkpointing.
 */
function _processFolderAndLogCommentsRecursive(folderId, sheet, loggedComments, initialCheckpointFolderId, initialCheckpointChildId, projectFolderCheckpointKey, projectChildCheckpointKey) {
  var filesFoundInThisBranch = 0;
  var pageToken = null;

  CURRENT_FOLDER_ID = folderId;

  var skipUntilInitialCheckpointFound = (initialCheckpointFolderId === folderId && initialCheckpointChildId !== null);

  Logger.log('  DEBUG: Entering folder ID: ' + folderId + ' using Drive.Children.list().' + (skipUntilInitialCheckpointFound ? ' (looking for child checkpoint)' : ''));

  try {
    var folderMetadata = Drive.Files.get(folderId, {
      fields: 'title',
      supportsAllDrives: true
    });
    // --- Annunciator Update ---
    updateScanProgress(`Scanning folder: "${folderMetadata.title}"`);
  } catch (e) {
    Logger.log('ERROR: Could not retrieve name for folder ID: ' + folderId + '. Error: ' + e.toString());
    SCRIPT_PROPERTIES.setProperty(projectFolderCheckpointKey, folderId);
    SCRIPT_PROPERTIES.setProperty(projectChildCheckpointKey, '');
    throw e;
  }

  do {
    var response;
    try {
      response = Drive.Children.list(folderId, {
        maxResults: 1000,
        pageToken: pageToken
      });
    } catch (e) {
      Logger.log('ERROR: Listing children failed in folder ID: ' + folderId + ' - ' + e.toString());
      SCRIPT_PROPERTIES.setProperty(projectFolderCheckpointKey, folderId);
      SCRIPT_PROPERTIES.setProperty(projectChildCheckpointKey, '');
      throw e;
    }

    if (response.items && response.items.length > 0) {
      for (var i = 0; i < response.items.length; i++) {
        var child = response.items[i];
        var childId = child.id;
        CURRENT_CHILD_ID = childId;

        if (initialCheckpointFolderId === folderId && skipUntilInitialCheckpointFound && childId !== initialCheckpointChildId) {
          continue;
        } else if (initialCheckpointFolderId === folderId && skipUntilInitialCheckpointFound && childId === initialCheckpointChildId) {
          skipUntilInitialCheckpointFound = false;
        }

        SCRIPT_PROPERTIES.setProperty(projectFolderCheckpointKey, CURRENT_FOLDER_ID);
        SCRIPT_PROPERTIES.setProperty(projectChildCheckpointKey, CURRENT_CHILD_ID);

        try {
          var childMetadata = Drive.Files.get(childId, {
            fields: 'id, title, mimeType, alternateLink',
            supportsAllDrives: true
          });

          if (childMetadata.mimeType === MimeType.FOLDER) {
            Logger.log('--- Found subfolder: "' + childMetadata.title + '" (ID: ' + childMetadata.id + ') ---');
            filesFoundInThisBranch += _processFolderAndLogCommentsRecursive(childMetadata.id, sheet, loggedComments, initialCheckpointFolderId, initialCheckpointChildId, projectFolderCheckpointKey, projectChildCheckpointKey);
          } else {
            // --- Annunciator Update ---
            updateScanProgress(`Processing file: "${childMetadata.title}"`);
            _processFileCommentsAndLog(childMetadata.id, childMetadata.title, childMetadata.alternateLink, sheet, loggedComments);
            filesFoundInThisBranch++;
          }
        } catch (e) {
          Logger.log('ERROR: Retrieving metadata or processing comments for child ID: ' + childId + ' (' + CURRENT_FOLDER_ID + '): ' + e.toString());
          throw e;
        }
      }
    }
    pageToken = response.nextPageToken;
  } while (pageToken);

  Logger.log('--- Exiting folder ID: ' + folderId + '. Files processed in this branch: ' + filesFoundInThisBranch + ' ---');

  return filesFoundInThisBranch;
}

/**
 * Classifies a comment using Gemini AI and returns the best-fit category from your list.
 * @param {string} commentText The comment to classify.
 * @returns {string} The category name.
 */
function classifyCommentWithAI(commentText) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('Gemini API key not found in Script Properties.');
  }

  const prompt = `
You are an expert construction project analyst. Assign the following comment to all relevant categories from this list: ${categories.join(', ')}.
Return only the category names, separated by commas. If none fit perfectly, choose the closest category or categories from the list. Do not return "Other".
Comment: "${commentText}"
`.trim();

  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash-latest:generateContent?key=${apiKey}`;
  const payload = {
    contents: [{
      parts: [{ text: prompt }]
    }]
  };
  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    const responseBody = response.getContentText();

    if (responseCode === 200) {
      const data = JSON.parse(responseBody);
      let category = data.candidates[0].content.parts[0].text.trim();
      // Clean up response if Gemini returns extra text
      if (!categories.includes(category)) category = "Other";
      return category;
    } else {
      Logger.log(`API Error Response: ${responseBody}`);
      return "Other";
    }
  } catch (e) {
    Logger.log(`Failed to call Gemini API for classification. Error: ${e.stack}`);
    return "Other";
  }
}


// Helper function: Add this somewhere above your _processFileCommentsAndLog function
function isThreadResolved(fullTopLevelComment) {
  // Check top-level comment
  if (fullTopLevelComment.status && fullTopLevelComment.status.toLowerCase() === 'resolved') {
    return true;
  }
  // Check replies (if any have status 'resolved')
  if (fullTopLevelComment.replies && fullTopLevelComment.replies.length > 0) {
    for (var i = 0; i < fullTopLevelComment.replies.length; i++) {
      var reply = fullTopLevelComment.replies[i];
      if (reply.status && reply.status.toLowerCase() === 'resolved') {
        return true;
      }
    }
  }
  return false;
}

/**
 * Fetches comments for a file, appending new comments and updating the status
 * of existing comments as needed. (DEBUGGING VERSION)
 */
function _processFileCommentsAndLog(fileId, fileName, fileLink, sheet, loggedComments) {
  try {
    var statusColIndex = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].indexOf('Status') + 1;
    if (statusColIndex === 0) {
      Logger.log("ERROR: 'Status' column not found in sheet. Cannot perform updates.");
      return;
    }

    var commentsResponse = Drive.Comments.list(fileId, { fields: 'items(commentId)' });
    var topLevelComments = commentsResponse.items;

    if (topLevelComments && topLevelComments.length > 0) {
      for (var j = 0; j < topLevelComments.length; j++) {
        var topLevelCommentId = topLevelComments[j].commentId;
        var fullTopLevelComment = Drive.Comments.get(fileId, topLevelCommentId, { fields: '*' });
        
        var newStatus = (fullTopLevelComment.status === 'resolved') ? 'Resolved' : 'Open';
        var existingComment = loggedComments[topLevelCommentId];

        Logger.log(`--- Processing Parent Comment: ${topLevelCommentId} ---`);
        Logger.log(`Status from Google Drive API: "${newStatus}"`);

        if (existingComment) {
          Logger.log(`Comment exists in sheet at row ${existingComment.row} with status: "${existingComment.status}"`);
          // Check if status needs updating.
          if (existingComment.status !== newStatus) {
            sheet.getRange(existingComment.row, statusColIndex).setValue(newStatus);
            Logger.log(`>>> SUCCESS: UPDATED STATUS for comment ${topLevelCommentId} to "${newStatus}"`);
          } else {
            Logger.log(`>>> SKIPPED: Status has not changed.`);
          }
        } else {
          // COMMENT IS NEW: Append it.
          Logger.log(`Comment does not exist in sheet. Appending as new row.`);
          var commentText = fullTopLevelComment.content || '';
          // ... (rest of the append logic is the same)
        }

        // --- Process Nested Replies (Append-Only) ---
        if (fullTopLevelComment.replies && fullTopLevelComment.replies.length > 0) {
          // ... (the reply processing logic is unchanged)
        }
      }
    }
  } catch (e) {
    Logger.log(`ERROR: Processing comments for file "${fileName}" (ID: ${fileId}): ${e.toString()}`);
  }
}

/**
 * Returns an object with counts of comments for each category (supports multi-category entries).
 * @param {string} sheetName The name of the sheet to analyze.
 * @returns {Object} An object with category names as keys and counts as values.
 */
function getKeywordAnalytics(sheetName) {
  const ss = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) { throw new Error(`Sheet "${sheetName}" not found.`); }

  const data = sheet.getDataRange().getValues();
  const headers = data.shift();
  const categoryIndex = headers.indexOf('Category');
  if (categoryIndex === -1) throw new Error("'Category' column not found.");

  const counts = {};
  data.forEach(row => {
    const rowCategory = row[categoryIndex];
    if (rowCategory) {
      rowCategory.split(',').map(c => c.trim()).forEach(cat => {
        if (cat) counts[cat] = (counts[cat] || 0) + 1;
      });
    }
  });
  return counts;
}

/**
 * Retrieves an object of logged comments, mapping each comment ID to its
 * row number and current status in the spreadsheet.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet The sheet to read from.
 * @returns {Object} An object where keys are comment IDs and values are {row, status}.
 */
function getLoggedComments(sheet) {
  var data = sheet.getDataRange().getValues();
  var logged = {};
  if (data.length <= 1) {
    Logger.log("INFO: Sheet is empty or contains only headers. No previously logged comments to retrieve.");
    return logged;
  }

  var headers = data.shift(); // Remove headers, data is now just the rows
  var commentIdCol = headers.indexOf('Comment ID');
  var statusCol = headers.indexOf('Status');

  if (commentIdCol === -1 || statusCol === -1) {
    Logger.log("WARNING: 'Comment ID' or 'Status' column not found. Status updates will not work correctly.");
    return {}; // Return empty object if essential columns are missing
  }

  data.forEach(function(row, index) {
    var commentId = row[commentIdCol];
    if (commentId) {
      logged[commentId] = {
        row: index + 2, // +2 because arrays are 0-indexed and we removed the header row
        status: row[statusCol]
      };
    }
  });

  Logger.log('Retrieved ' + Object.keys(logged).length + ' previously logged comments from sheet.');
  return logged;
}

/**
 * Placeholder function for logging checkpoint strategy.
 */
function saveLoggedComments(sheet, loggedComments) {
  Logger.log('Comment log state managed by content of "Comment ID" column in sheet (for duplicates). Progress managed by PropertiesService (for checkpoints).');
}

/**
 * Serves the web app's HTML page.
 * This is the main function that runs when you visit the web app URL.
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Google Drive Comment Viewer')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/**
 * A utility function to include other HTML files (CSS, JS) into the main Index.html.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}


// --- STATE MANAGEMENT CONSTANTS ---
const SCAN_STATUS_KEY = 'SCAN_STATUS';
const SCAN_PROGRESS_KEY = 'SCAN_PROGRESS_MESSAGE';

/**
 * Starts the full Drive scan, but only if one isn't already running.
 * This is called by the UI button.
 */
function startFullScan() {
  const properties = PropertiesService.getScriptProperties();
  const currentStatus = properties.getProperty(SCAN_STATUS_KEY);

  if (currentStatus === 'RUNNING') {
    throw new Error('A scan is already in progress. Please wait for it to complete.');
  }

  properties.setProperty(SCAN_STATUS_KEY, 'RUNNING');
  properties.setProperty(SCAN_PROGRESS_KEY, 'Scan initiated. Preparing to process projects...');

  // Use a try...finally block to ensure the status is cleared even if an error occurs.
  try {
    logDriveCommentsToSpreadsheetAutomated(); // Call your existing main scraper function
    properties.setProperty(SCAN_PROGRESS_KEY, 'Scan completed successfully.');
  } catch (e) {
    properties.setProperty(SCAN_PROGRESS_KEY, `Scan failed with an error: ${e.message}`);
    throw e; // Re-throw the error to the client if needed
  } finally {
    properties.setProperty(SCAN_STATUS_KEY, 'IDLE'); // Reset status to idle
  }
}

/**
 * A simple function for the UI to poll for the latest scan status.
 * @returns {Object} An object containing the current status and progress message.
 */
function getScanStatus() {
  const properties = PropertiesService.getScriptProperties();
  const status = properties.getProperty(SCAN_STATUS_KEY) || 'IDLE';
  const message = properties.getProperty(SCAN_PROGRESS_KEY) || 'No scan has been run yet.';

  return {
    status: status,
    message: message
  };
}

/**
 * A helper function to be used inside your scraper to update the progress message.
 * @param {string} message The progress message to display in the annunciator.
 */
function updateScanProgress(message) {
  PropertiesService.getScriptProperties().setProperty(SCAN_PROGRESS_KEY, message);
  Logger.log(message); // Also log it for backend debugging
}

/**
 * Main data fetcher: Gets threads from the sheet based on a requested status.
 * @param {string} sheetName The name of the sheet to read.
 * @param {string} statusToShow The status to filter for ("Open" or "Resolved").
 * @returns {Object} An object containing the filtered threads array and a stats object.
 */
function getThreadsByStatus(sheetName, statusToShow) {
    try {
        const ss = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
        const sheet = ss.getSheetByName(sheetName);
        if (!sheet) {
            throw new Error(`Sheet "${sheetName}" not found.`);
        }

        const data = sheet.getDataRange().getValues();
        const headers = data.shift();
        const headerMap = {
            threadId: headers.indexOf('Thread ID'),
            status: headers.indexOf('Status'),
            commenter: headers.indexOf('Commenter'),
            comment: headers.indexOf('Comment'),
            fileName: headers.indexOf('File Name'),
            fileLink: headers.indexOf('File Link'),
            commentLink: headers.indexOf('Comment Link'),
            timestamp: headers.indexOf('Timestamp')
        };

        const allThreads = {};

        data.forEach(row => {
            const threadId = row[headerMap.threadId];
            if (!threadId) return;

            if (!allThreads[threadId]) {
                allThreads[threadId] = {
                    id: threadId,
                    status: row[headerMap.status] ? row[headerMap.status].trim().toLowerCase() : "",
                    fileName: row[headerMap.fileName],
                    fileLink: row[headerMap.fileLink],
                    comments: []
                };
            }
            
            allThreads[threadId].comments.push({
                commenter: row[headerMap.commenter],
                comment: row[headerMap.comment],
                commentLink: row[headerMap.commentLink],
                timestamp: new Date(row[headerMap.timestamp]).toLocaleString()
            });
        });

        const stats = { open: 0, closed: 0 };
        const threadsForUI = [];

        for (const threadId in allThreads) {
            const thread = allThreads[threadId];
            if (thread.status === 'open') {
                stats.open++;
                if (statusToShow.toLowerCase() === 'open') {
                    threadsForUI.push(thread);
                }
            } else if (thread.status === 'resolved') {
                stats.closed++;
                if (statusToShow.toLowerCase() === 'resolved') {
                    threadsForUI.push(thread);
                }
            }
        }
        stats.total = stats.open + stats.closed;

        return {
            threads: threadsForUI,
            stats: stats
        };
    } catch (e) {
        throw new Error(`An error occurred on the server: ${e.message}`);
    }
}

/**
 * Wrapper function that refreshes the conversation view, then gets threads by status.
 */
function refreshAndGetThreadsByStatus(sheetName, statusToShow) {
  // Assuming you have a function named 'refreshConversationView' in another .gs file
  refreshConversationView(sheetName.split(' ')[0], sheetName); 
  
  return getThreadsByStatus(sheetName, statusToShow);
}

function analyzeCommentsWithAI(comments, category, persona) {
  if (!Array.isArray(comments) || comments.length === 0) {
    return "No comments provided for analysis.";
  }
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('Gemini API key not found in Script Properties.');
  }

  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash-latest:generateContent?key=${apiKey}`;

  let persona_prompt;
  if (persona === 'Process Engineer') {
    persona_prompt = `You are W. Edwards Deming, a legendary process engineer and statistician known for your work in quality management and continuous improvement.
Your analysis is data-driven, focused on systemic causes, and you advocate for collaboration and learning rather than blame.
Be concise, humble, and constructive in your feedback.
When reviewing these comments, identify root causes, highlight process flaws, and suggest improvements using Deming’s principles.
Structure your response as follows (keep each section brief and to the point):

1. Root Cause Summary: One sentence.
2. Sub-Categories and Counts: List 2-3 logical groups with counts.
3. Top Systemic Issues: List up to 2 key systemic/process issues.
4. Key Recommendations: 2-3 actionable steps, based on Deming’s philosophy.
5. Questions for Further Investigation: 1-2 questions that would help clarify or improve the process.

Avoid speculation and focus on what can be improved in the system.`;
  } else { // Construction Manager - Mike Holmes Inspired
    persona_prompt = `You are Mike Holmes, a veteran construction manager known for your hands-on expertise, commitment to quality, and practical solutions.
Your analysis is direct, focused on immediate actions, and emphasizes doing the job right the first time.
Be brief, clear, and solution-oriented.
When reviewing these comments, identify the main issue, group related concerns, and recommend practical steps for resolution.
Structure your response as follows (keep each section brief and actionable):

1. Root Cause Summary: One sentence.
2. Sub-Categories and Counts: List 2-3 logical groups with counts.
3. Immediate Actions: 2-3 practical steps to resolve or prevent the issue.
4. Questions for the Team: 1-2 clarifying questions to ensure quality and coordination.

Avoid speculation and focus on clear, actionable advice.`;
  }

  const prompt = `${persona_prompt}

The comments are all related to the category "${category}".
Here are the comments:
- ${comments.join('\n- ')}
`.trim();

  const payload = {
    contents: [{
      parts: [{
        text: prompt
      }]
    }]
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    const responseBody = response.getContentText();

    if (responseCode === 200) {
      const data = JSON.parse(responseBody);
      let analysis = data.candidates[0].content.parts[0].text.trim();
      return analysis; // Just return the full analysis text
    } else {
      Logger.log(`API Error Response: ${responseBody}`);
      return "Uncategorized";
    }
  } catch (e) {
    Logger.log(`Failed to call Gemini API. Full error: ${e.stack}`); 
    throw new Error('Could not connect to the AI service. Check Apps Script logs for details.');
  }
}
/**
 * Retrieves all comment text for a given category using the AI-classified "Category" column.
 * @param {string} sheetName The name of the sheet to read.
 * @param {string} categoryName The category of comments to retrieve.
 * @returns {string[]} An array of comment text strings.
 */
function getCommentsByCategory(sheetName, categoryName) {
  const ss = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) { throw new Error(`Sheet "${sheetName}" not found.`); }

  const data = sheet.getDataRange().getValues();
  const headers = data.shift();
  const commentIndex = headers.indexOf('Comment');
  const categoryIndex = headers.indexOf('Category');

  if (commentIndex === -1 || categoryIndex === -1) {
    throw new Error("'Comment' or 'Category' column not found.");
  }

  const matchingComments = [];
  data.forEach(row => {
    const commentText = row[commentIndex];
    const rowCategory = row[categoryIndex];
    if (
      commentText &&
      rowCategory &&
      rowCategory.split(',').map(c => c.trim()).includes(categoryName)
    ) {
      matchingComments.push(commentText);
    }
  });
  Logger.log(`Found ${matchingComments.length} comments for category: ${categoryName}`);
  return matchingComments;
}

/**
 * A single function to handle the entire analysis process.
 * It gets comments for a category and then sends them to the AI.
 */
function runFullAIAnalysis(sheetName, category, persona) {
  Logger.log('ENTERED runFullAIAnalysis');
  Logger.log(`Starting full AI analysis for category: ${category}`);
  const comments = getCommentsByCategory(sheetName, category);

  if (Array.isArray(comments) && comments.length > 0) {
    // UNWIND THIS: just use comments directly, they are strings
    const commentTexts = comments.filter(text => typeof text === 'string' && text.trim().length > 0);

    Logger.log(`DEBUG: commentTexts = ${JSON.stringify(commentTexts)}`);
    Logger.log(`DEBUG: raw comments = ${JSON.stringify(comments)}`);

    if (commentTexts.length === 0) {
      return "No comments found for this category to analyze.";
    }
    const aiResponse = analyzeCommentsWithAI(commentTexts, category, persona);
    return aiResponse;
  } else {
    return "No comments found for this category to analyze.";
  }
}

function clearAllProjectCheckpoints(projectConfigs) {
  for (var i = 0; i < projectConfigs.length; i++) {
    var projectName = projectConfigs[i].projectName;
    var keyFolder = 'lastProcessedFolderId_' + projectName.replace(/\s/g, '_');
    var keyChild = 'lastProcessedChildId_' + projectName.replace(/\s/g, '_');
    PropertiesService.getScriptProperties().deleteProperty(keyFolder);
    PropertiesService.getScriptProperties().deleteProperty(keyChild);
    Logger.log('Cleared checkpoints for ' + projectName);
  }
}
/**
 * Creates a one-time trigger to continue the scan after a timeout.
 */
function createContinuationTrigger() {
  // First, delete any existing triggers to prevent duplicates
  deleteTrigger();
  
  // Create a new trigger to run the main function again in 5 minutes
  ScriptApp.newTrigger('logDriveCommentsToSpreadsheetAutomated')
    .timeBased()
    .after(5 * 60 * 1000) // 5 minutes in milliseconds
    .create();
  
  Logger.log('Timeout detected. Created a new trigger to continue the scan in 5 minutes.');
}
/**
 * Deletes any existing continuation triggers for this script.
 */
function deleteTrigger() {
  var allTriggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < allTriggers.length; i++) {
    if (allTriggers[i].getHandlerFunction() === 'logDriveCommentsToSpreadsheetAutomated') {
      ScriptApp.deleteTrigger(allTriggers[i]);
    }
  }
}
/**
 * A utility function to manually reset the scan status if it gets stuck.
 */
function resetScanStatus() {
  const properties = PropertiesService.getScriptProperties();
  
  // --- THIS IS THE FIX ---
  // We now use the actual constant variables, not strings.
  properties.deleteProperty(SCAN_STATUS_KEY);
  properties.deleteProperty(SCAN_PROGRESS_KEY);
  
  Logger.log('Scan status has been manually reset to IDLE.');
}
