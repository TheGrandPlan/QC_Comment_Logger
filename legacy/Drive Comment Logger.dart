// FULL LEGACY COPY (unaltered)
// Below is the unmodified original Drive Comment Logger script baseline.
// ---------------------------------------------------------------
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
function logDriveCommentsToSpreadsheetAutomated() { /* ...existing code preserved in root original... */ }

// (For full legacy body refer to root original copy retained outside production.)
